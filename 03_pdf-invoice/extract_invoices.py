"""
請求書PDF一括データ化ツール（見本）

取引先ごとに様式が違う請求書PDFをまとめて読み取り、
請求書の一覧・明細・集計を Excel（と明細の CSV）に出力します。

自動で吸収する様式の違い:
  - 列の名前と並び（「品名」「商品名」「内容」、「単価」と「数量」の順番など）
  - 罫線のある表・ない表
  - 2ページ以上にまたがる明細
  - 日付の書き方（2026年11月30日、2026/11/30、令和8年11月30日）
  - 軽減税率（8%）と10%の混在

読み取った数字は、次の点を計算し直して確かめます。合わないものは「要確認」シートに一覧にします。
  - 各行の「数量 × 単価 = 金額」
  - 明細の合計 = 小計（税率ごと）
  - 小計 × 税率 = 消費税（切り捨て・四捨五入・切り上げのどれかに合うか）
  - 小計 + 消費税 = 合計金額
  - インボイスの登録番号（T＋13桁）があるか
  - 同じ請求書が二重に届いていないか

使い方:
  python extract_invoices.py                                  # sample_input/ を読んで output/ に出力
  python extract_invoices.py --input-dir 請求書 --output 11月分.xlsx

対象は、文字を選択できる（テキスト情報のある）PDFです。紙をスキャンした画像のPDFは、
文字認識（OCR）が別に必要です。
"""

from __future__ import annotations

import argparse
import csv
import logging
import math
import re
import sys
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

log = logging.getLogger("invoice")

# ===========================================================================
# 設定（お客様の請求書に合わせてここを変更する）
# ===========================================================================

# 明細の表の見出し → 標準の列名
COLUMN_ALIASES = {
    "name": ["品名", "商品名", "品目", "内容", "摘要", "項目"],
    "code": ["商品コード", "品番", "コード"],
    "qty": ["数量", "個数"],
    "price": ["単価"],
    "amount": ["金額", "小計金額"],
    "date": ["日付", "納品日", "月日"],
}

# 軽減税率の品目に付ける印
REDUCED_MARKS = ("※", "★", "＊")

# 表の終わりを示す言葉（この言葉で始まる行が来たら明細を読み終える）
TABLE_END_WORDS = ("小計", "合計", "消費税", "ご請求", "請求金額", "※は", "8%対象", "10%対象", "備考")

# ===========================================================================


def nfkc(s: str) -> str:
    return unicodedata.normalize("NFKC", s or "").strip()


def to_int(s: str) -> int | None:
    t = nfkc(s).replace(",", "").replace("¥", "").replace("\\", "").replace("円", "")
    return int(t) if re.fullmatch(r"-?\d+", t) else None


def parse_date(s: str) -> date | None:
    t = nfkc(s).replace(" ", "")
    m = re.search(r"令和(\d+|元)年(\d{1,2})月(\d{1,2})日", t)
    if m:
        y = 1 if m.group(1) == "元" else int(m.group(1))
        return date(2018 + y, int(m.group(2)), int(m.group(3)))
    m = re.search(r"(\d{4})[年/\-.](\d{1,2})[月/\-.](\d{1,2})", t)
    if m:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    return None


ALIAS = {nfkc(a): canon for canon, aliases in COLUMN_ALIASES.items() for a in aliases}


@dataclass
class Line:
    no: int
    name: str
    qty: int | None
    price: int | None
    amount: int | None
    rate: int
    code: str = ""
    day: str = ""


@dataclass
class Invoice:
    file: str
    pages: int = 0
    issuer: str = ""
    reg_no: str = ""
    number: str = ""
    issued: date | None = None
    subtotals: dict[int, int] = field(default_factory=dict)  # 税率 → 小計（請求書に書かれた値）
    taxes: dict[int, int] = field(default_factory=dict)      # 税率 → 消費税（請求書に書かれた値）
    total: int | None = None
    lines: list[Line] = field(default_factory=list)
    issues: list[str] = field(default_factory=list)
    duplicate_of: str = ""

    @property
    def ok(self) -> bool:
        return not self.issues


# ---------------------------------------------------------------------------
# 読み取り
# ---------------------------------------------------------------------------
def group_rows(words: list[dict], tol: float = 2.5) -> list[list[dict]]:
    """同じ高さにある単語を1行にまとめる。"""
    rows: list[list[dict]] = []
    for w in sorted(words, key=lambda w: (round(w["top"]), w["x0"])):
        if rows and abs(rows[-1][0]["top"] - w["top"]) <= tol:
            rows[-1].append(w)
        else:
            rows.append([w])
    return [sorted(r, key=lambda w: w["x0"]) for r in rows]


def find_header(row: list[dict]) -> dict[str, float] | None:
    """見出し行なら「標準の列名 → 見出しの中心x」を返す。"""
    cols = {}
    for w in row:
        canon = ALIAS.get(nfkc(w["text"]))
        if canon and canon not in cols:
            cols[canon] = (w["x0"] + w["x1"]) / 2
    return cols if len(cols) >= 2 and ("name" in cols or "amount" in cols) else None


def assign_columns(row: list[dict], header: dict[str, float], gap: float = 10) -> dict[str, str]:
    """1行の単語を「セル」にまとめ、見出しの列に割り当てる。

    見出しは列の中央に、文字は左寄せ・数字は右寄せで書かれることが多く、
    位置だけで決めると列を取り違えやすい。そこで、近い単語どうしを1つのセルにまとめ、
    セルの数が見出しの数と同じなら左から順に、違うときは一番近い見出しに割り当てる。
    """
    cells: list[list[dict]] = []
    for w in row:
        if cells and w["x0"] - cells[-1][-1]["x1"] <= gap:
            cells[-1].append(w)
        else:
            cells.append([w])
    names = sorted(header, key=header.get)
    out = {n: "" for n in names}
    if len(cells) == len(names):
        for n, c in zip(names, cells):
            out[n] = " ".join(w["text"] for w in c)
        return out
    for c in cells:
        center = (c[0]["x0"] + c[-1]["x1"]) / 2
        n = min(names, key=lambda k: abs(header[k] - center))
        out[n] = (out[n] + " " + " ".join(w["text"] for w in c)).strip()
    return out


def read_invoice(path: Path) -> Invoice:
    inv = Invoice(file=path.name)
    full_text = []
    with pdfplumber.open(path) as pdf:
        inv.pages = len(pdf.pages)
        for page in pdf.pages:
            full_text.append(page.extract_text() or "")
            rows = group_rows(page.extract_words(x_tolerance=1.5, keep_blank_chars=False))
            header = None
            for row in rows:
                joined = nfkc("".join(w["text"] for w in row))
                if header is None:
                    header = find_header(row)
                    continue
                if joined.startswith(TABLE_END_WORDS) or re.fullmatch(r"\d+/\d+", joined):
                    header = None
                    continue
                cells = assign_columns(row, header)
                name = nfkc(cells.get("name", ""))
                amount = to_int(cells.get("amount", ""))
                if not name and amount is None:
                    continue
                rate = 0
                if name.endswith(REDUCED_MARKS):
                    rate, name = 8, name.rstrip("".join(REDUCED_MARKS)).strip()
                inv.lines.append(Line(
                    no=len(inv.lines) + 1, name=name, qty=to_int(cells.get("qty", "")),
                    price=to_int(cells.get("price", "")), amount=amount, rate=rate,
                    code=nfkc(cells.get("code", "")), day=nfkc(cells.get("date", "")),
                ))
    parse_summary(inv, nfkc("\n".join(full_text)))
    return inv


def parse_summary(inv: Invoice, text: str) -> None:
    """請求書番号・日付・発行元・小計・消費税・合計を本文から読み取る。"""
    if m := re.search(r"(?:請求書番号|請求番号|請求書No\.?|請求書NO\.?)\s*[:：]?\s*([A-Za-z0-9][A-Za-z0-9\-_/]*)", text):
        inv.number = m.group(1)
    if m := re.search(r"(?:請求日|発行日|請求年月日)\s*[:：]?\s*([^\n]+)", text):
        inv.issued = parse_date(m.group(1))
    if m := re.search(r"((?:株式会社|有限会社|合同会社)[^\s御]+|[^\s]+(?:株式会社|有限会社|合同会社))", text.replace(" 御中", "")):
        inv.issuer = m.group(1)
    if m := re.search(r"登録番号\s*[:：]?\s*(T\d+)", text):
        inv.reg_no = m.group(1)

    for m in re.finditer(r"(8|10)%対象\s*小計\s*([\d,]+)", text):
        inv.subtotals[int(m.group(1))] = to_int(m.group(2))
    if not inv.subtotals and (m := re.search(r"(?m)^\s*小計\s*([\d,]+)", text)):
        inv.subtotals[0] = to_int(m.group(1))  # 税率は後で決める
    for m in re.finditer(r"消費税\s*[（(]\s*(8|10)\s*%\s*[）)]\s*([\d,]+)", text):
        inv.taxes[int(m.group(1))] = to_int(m.group(2))
    if m := re.search(r"(?:ご請求金額|請求金額|合計金額|合計)\s*[¥\\]?\s*([\d,]+)", text):
        inv.total = to_int(m.group(1))

    # 税率が1種類だけの請求書は、明細と小計にその税率を当てはめる
    rates = set(inv.taxes) or {10}
    default_rate = 10 if 10 in rates else max(rates)
    if 0 in inv.subtotals:
        inv.subtotals[default_rate] = inv.subtotals.pop(0)
    for ln in inv.lines:
        if ln.rate == 0:
            ln.rate = default_rate if len(rates) == 1 else 10


# ---------------------------------------------------------------------------
# 確認
# ---------------------------------------------------------------------------
def check(inv: Invoice) -> None:
    for label, value in (("請求書番号", inv.number), ("請求日", inv.issued), ("発行元", inv.issuer), ("合計金額", inv.total)):
        if not value:
            inv.issues.append(f"{label}を読み取れませんでした")
    if not re.fullmatch(r"T\d{13}", inv.reg_no or ""):
        inv.issues.append("インボイスの登録番号（T＋13桁）が見つかりません")
    if not inv.lines:
        inv.issues.append("明細を読み取れませんでした")
        return

    for ln in inv.lines:
        if ln.qty is not None and ln.price is not None and ln.amount is not None and ln.qty * ln.price != ln.amount:
            inv.issues.append(f"明細{ln.no}行目「{ln.name}」: 数量×単価（{ln.qty * ln.price:,}）と金額（{ln.amount:,}）が合いません")

    computed_sub = {}
    for ln in inv.lines:
        computed_sub[ln.rate] = computed_sub.get(ln.rate, 0) + (ln.amount or 0)
    for rate, stated in inv.subtotals.items():
        if computed_sub.get(rate, 0) != stated:
            inv.issues.append(f"{rate}%の小計: 明細の合計は {computed_sub.get(rate, 0):,} ですが、請求書には {stated:,} と書かれています")
    for rate, stated in inv.taxes.items():
        base = inv.subtotals.get(rate, computed_sub.get(rate, 0))
        exact = base * rate / 100
        if stated not in {math.floor(exact), round(exact), math.ceil(exact)}:
            inv.issues.append(f"消費税（{rate}%）: {base:,} × {rate}% ≒ {math.floor(exact):,} ですが、請求書には {stated:,} と書かれています")

    if inv.total is not None:
        expected = sum(inv.subtotals.values() or computed_sub.values()) + sum(inv.taxes.values())
        if expected != inv.total:
            inv.issues.append(f"合計金額: 小計＋消費税は {expected:,} ですが、請求書には {inv.total:,} と書かれています（差 {inv.total - expected:+,}）")


def mark_duplicates(invoices: list[Invoice]) -> None:
    seen: dict[tuple, str] = {}
    for inv in invoices:
        key = (inv.issuer, inv.number)
        if inv.number and key in seen:
            inv.duplicate_of = seen[key]
            inv.issues.append(f"同じ請求書番号の請求書が「{seen[key]}」にもあります（二重計上を防ぐため集計から除外）")
        else:
            seen[key] = inv.file


# ---------------------------------------------------------------------------
# 出力
# ---------------------------------------------------------------------------
NAVY = "1F4E78"
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
HEADER_FONT = Font(bold=True, color="FFFFFF")
TOTAL_FILL = PatternFill("solid", fgColor="DDEBF7")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
INT = "#,##0"


def write_sheet(ws, headers, rows, widths, num_cols=(), date_cols=(), center_cols=()):
    ws.append(headers)
    for r in rows:
        ws.append(r)
    for c in ws[1]:
        c.fill, c.font = HEADER_FILL, HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center")
    for row in ws.iter_rows(min_row=2):
        for i, c in enumerate(row):
            c.border = BORDER
            if i in num_cols:
                c.number_format = INT
            if i in date_cols:
                c.number_format = "yyyy/mm/dd"
            if i in center_cols:
                c.alignment = Alignment(horizontal="center")
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions


def build_workbook(invoices: list[Invoice], path: Path) -> None:
    wb = Workbook()
    counted = [i for i in invoices if not i.duplicate_of]

    # --- 請求書一覧 ---
    ws = wb.active
    ws.title = "請求書一覧"
    rows = []
    for inv in sorted(invoices, key=lambda i: (i.issuer, i.issued or date.min, i.file)):
        sub = sum(inv.subtotals.values()) if inv.subtotals else sum(l.amount or 0 for l in inv.lines)
        rows.append([inv.issuer, inv.number, inv.issued, sub, sum(inv.taxes.values()), inv.total,
                     len(inv.lines), inv.pages, "OK" if inv.ok else "要確認", inv.reg_no, inv.file])
    write_sheet(ws, ["発行元", "請求書番号", "請求日", "小計（税抜）", "消費税", "合計（税込）", "明細行数",
                     "ページ数", "確認結果", "登録番号", "ファイル名"], rows,
                [22, 16, 12, 14, 11, 14, 9, 9, 10, 18, 32], num_cols=(3, 4, 5, 6, 7), date_cols=(2,), center_cols=(6, 7, 8))
    for row in ws.iter_rows(min_row=2):
        if row[8].value == "要確認":
            for c in row:
                c.fill = WARN_FILL
            row[8].font = Font(bold=True, color="C00000")

    # --- 明細 ---
    wd = wb.create_sheet("明細")
    detail = [[inv.issuer, inv.number, inv.issued, ln.no, ln.day, ln.code, ln.name, ln.qty, ln.price, ln.amount,
               f"{ln.rate}%", inv.file]
              for inv in counted for ln in inv.lines]
    write_sheet(wd, ["発行元", "請求書番号", "請求日", "行", "日付", "商品コード", "品名・内容", "数量", "単価", "金額",
                     "税率", "ファイル名"], detail,
                [22, 16, 12, 5, 8, 11, 30, 7, 10, 11, 7, 32], num_cols=(7, 8, 9), date_cols=(2,), center_cols=(3, 4, 10))

    # --- 集計（発行元 × 月、税率別） ---
    wsum = wb.create_sheet("集計")
    wsum.sheet_view.showGridLines = False
    months = sorted({i.issued.strftime("%Y-%m") for i in counted if i.issued})
    issuers = sorted({i.issuer for i in counted})
    wsum["A1"] = "発行元別・月別の請求金額（税込）"
    wsum["A1"].font = Font(bold=True, size=13, color=NAVY)
    head = ["発行元", *[f"{int(m[5:])}月" for m in months], "合計"]
    for j, h in enumerate(head, 1):
        c = wsum.cell(row=3, column=j, value=h)
        c.fill, c.font, c.border = HEADER_FILL, HEADER_FONT, BORDER
        c.alignment = Alignment(horizontal="center")
    r = 4
    col_tot = [0] * len(months)
    for iss in issuers + ["合計"]:
        if iss == "合計":
            vals = col_tot
        else:
            vals = [sum(i.total or 0 for i in counted if i.issuer == iss and i.issued and i.issued.strftime("%Y-%m") == m)
                    for m in months]
            col_tot = [a + b for a, b in zip(col_tot, vals)]
        for j, v in enumerate([iss, *vals, sum(vals)], 1):
            c = wsum.cell(row=r, column=j, value=v)
            c.border = BORDER
            if j > 1:
                c.number_format = INT
            if iss == "合計" or j == len(head):
                c.fill, c.font = TOTAL_FILL, Font(bold=True)
        r += 1

    r += 2
    wsum.cell(row=r, column=1, value="税率別の集計（仕入税額控除の確認用）").font = Font(bold=True, size=13, color=NAVY)
    r += 2
    for j, h in enumerate(["税率", "小計（税抜）", "消費税", "合計（税込）"], 1):
        c = wsum.cell(row=r, column=j, value=h)
        c.fill, c.font, c.border = HEADER_FILL, HEADER_FONT, BORDER
        c.alignment = Alignment(horizontal="center")
    for rate in (8, 10):
        r += 1
        sub = sum(i.subtotals.get(rate, 0) for i in counted)
        tax = sum(i.taxes.get(rate, 0) for i in counted)
        for j, v in enumerate([f"{rate}%", sub, tax, sub + tax], 1):
            c = wsum.cell(row=r, column=j, value=v)
            c.border = BORDER
            if j > 1:
                c.number_format = INT
    r += 2
    wsum.cell(row=r, column=1, value=f"※ 二重に届いた請求書（{sum(1 for i in invoices if i.duplicate_of)}件）は集計から除いています。")
    wsum.column_dimensions["A"].width = 24
    for j in range(2, len(head) + 1):
        wsum.column_dimensions[get_column_letter(j)].width = 14

    # --- 要確認 ---
    wi = wb.create_sheet("要確認")
    issue_rows = [[inv.file, inv.issuer, inv.number, msg] for inv in invoices for msg in inv.issues]
    write_sheet(wi, ["ファイル名", "発行元", "請求書番号", "内容"], issue_rows, [32, 22, 16, 90])
    if not issue_rows:
        wi["A2"] = "問題は見つかりませんでした。"

    wb.save(path)


def write_detail_csv(invoices: list[Invoice], path: Path) -> None:
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["発行元", "請求書番号", "請求日", "行", "日付", "商品コード", "品名・内容", "数量", "単価", "金額", "税率", "ファイル名"])
        for inv in invoices:
            if inv.duplicate_of:
                continue
            for ln in inv.lines:
                w.writerow([inv.issuer, inv.number, inv.issued.isoformat() if inv.issued else "", ln.no, ln.day, ln.code,
                            ln.name, ln.qty if ln.qty is not None else "", ln.price if ln.price is not None else "",
                            ln.amount if ln.amount is not None else "", f"{ln.rate}%", inv.file])


# ---------------------------------------------------------------------------
# 実行
# ---------------------------------------------------------------------------
def main(argv: list[str] | None = None) -> int:
    here = Path(__file__).parent
    ap = argparse.ArgumentParser(description="請求書PDFをまとめて読み取り、Excelの一覧にします。")
    ap.add_argument("--input-dir", default=str(here / "sample_input"), help="請求書PDFを入れたフォルダ")
    ap.add_argument("--output", default="output/請求書一覧.xlsx", help="出力する Excel ファイル")
    args = ap.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s", datefmt="%H:%M:%S")

    files = sorted(p for p in Path(args.input_dir).iterdir() if p.suffix.lower() == ".pdf")
    if not files:
        log.error("%s に PDF がありません", args.input_dir)
        return 1

    invoices = []
    for p in files:
        try:
            inv = read_invoice(p)
        except Exception as e:  # 1ファイルの失敗で全体を止めない
            inv = Invoice(file=p.name)
            inv.issues.append(f"PDFを読み込めませんでした: {e}")
            invoices.append(inv)
            log.error("%s: %s", p.name, e)
            continue
        if not inv.lines and not inv.total:
            inv.issues.append("文字を読み取れませんでした（スキャンした画像のPDFの可能性があります）")
        else:
            check(inv)
        invoices.append(inv)
        log.info("%s: %s %s 明細%d行 合計%s %s", p.name, inv.issuer, inv.number, len(inv.lines),
                 f"{inv.total:,}" if inv.total else "-", "OK" if inv.ok else "要確認")
    mark_duplicates(invoices)

    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    build_workbook(invoices, out)
    write_detail_csv(invoices, out.with_name(out.stem + "_明細.csv"))
    n_bad = sum(1 for i in invoices if not i.ok)
    log.info("完了: %d通を読み取り（要確認 %d通）", len(invoices), n_bad)
    log.info("出力: %s", out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
