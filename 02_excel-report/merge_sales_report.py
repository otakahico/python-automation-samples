"""
売上ファイル統合・月次レポート作成ツール（見本）

店舗ごとに形式がバラバラな売上ファイル（Excel / CSV）を読み込み、
1つの表にまとめて、集計・グラフ付きの月次レポート（Excel）を作ります。

自動で吸収するバラつき:
  - 列名の違い（「日付」「売上日」「Date」など）
  - 表の上のタイトル行、空行、最終行の「合計」行
  - CSV の文字コード（UTF-8 / Shift_JIS）
  - 全角数字、桁区切りの「,」、「円」「¥」
  - 日付の書き方（2026/11/03、2026-11-03、2026年11月3日、Excel の日付）
  - カテゴリ名のゆれ（「飲料」「ﾄﾞﾘﾝｸ」→「ドリンク」など）
  - 同じ伝票の二重入力

おかしなデータは黙って直さず、「要確認」シートに行番号付きで一覧にします。

使い方:
  python merge_sales_report.py                              # sample_input/ を読んで output/ に出力
  python merge_sales_report.py --input-dir 売上データ        # 読み込むフォルダを指定
  python merge_sales_report.py --month 2026-11              # 対象月を指定（それ以外の行は除外）
  python merge_sales_report.py --output 11月レポート.xlsx    # 出力ファイル名を指定

お客様ごとに変わるのは、下の「設定」部分（列名の対応表・カテゴリの対応表・店舗名の取り出し方）です。
"""

from __future__ import annotations

import argparse
import logging
import re
import sys
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

log = logging.getLogger("report")

# ===========================================================================
# 設定（お客様のデータに合わせてここを変更する）
# ===========================================================================

# 標準の列名 → 各ファイルで使われている列名の候補
COLUMN_ALIASES: dict[str, list[str]] = {
    "receipt": ["伝票番号", "伝票No", "伝票NO", "レシート番号", "Receipt No", "ReceiptNo", "No"],
    "date": ["日付", "売上日", "販売日", "Date"],
    "product": ["商品名", "品名", "商品", "Item", "Product"],
    "category": ["カテゴリ", "カテゴリー", "分類", "部門", "Category"],
    "unit_price": ["単価", "価格", "販売単価", "Price", "Unit Price"],
    "quantity": ["数量", "個数", "販売数", "Qty", "Quantity"],
    "amount": ["金額", "売上金額", "売上", "小計", "Total", "Amount"],
}
REQUIRED_COLUMNS = ["date", "product", "quantity"]
COLUMN_LABELS = {"receipt": "伝票番号", "date": "日付", "product": "商品名", "category": "カテゴリ",
                 "unit_price": "単価", "quantity": "数量", "amount": "金額"}

# カテゴリ名のゆれ → 正式名（全角・半角の違いは自動で吸収されるので、言い換えだけ書けばよい）
CATEGORY_ALIASES: dict[str, str] = {
    "飲料": "ドリンク",
    "軽食": "フード",
    "スイーツ": "デザート",
    "グッズ": "物販",
}
CATEGORY_ORDER = ["ドリンク", "フード", "デザート", "物販"]

# ファイル名から店舗名を取り出す（例: 「11月_渋谷店_売上.xlsx」→「渋谷店」）
STORE_PATTERN = re.compile(r"([^_\s]+店)")

# 読み込むファイルの種類
INPUT_SUFFIXES = {".xlsx", ".xlsm", ".csv"}

# 「合計」「小計」などの集計行を見分ける言葉
TOTAL_ROW_WORDS = ("合計", "総計", "小計", "計")


# ===========================================================================
# データの形
# ===========================================================================
@dataclass
class Issue:
    store: str
    file: str
    row: int | None
    problem: str
    action: str  # 「除外」「取り込み（要確認）」「自動補完」など
    original: str = ""


@dataclass
class LoadResult:
    records: list[dict] = field(default_factory=list)
    issues: list[Issue] = field(default_factory=list)


# ===========================================================================
# 読み込み・整形
# ===========================================================================
def normalize_text(value) -> str:
    """全角英数・半角カナなどをそろえ、前後の空白を取る。"""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    return unicodedata.normalize("NFKC", str(value)).strip()


def header_key(text: str) -> str:
    return normalize_text(text).replace(" ", "").lower()


ALIAS_LOOKUP = {header_key(a): canon for canon, aliases in COLUMN_ALIASES.items() for a in aliases}


def parse_number(value) -> float | None:
    if isinstance(value, (int, float)) and not pd.isna(value):
        return float(value)
    text = normalize_text(value).replace(",", "").replace("円", "").replace("¥", "").replace("\\", "")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def parse_date(value) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not pd.isna(value) and 30000 < value < 80000:
        return date(1899, 12, 30) + timedelta(days=int(value))  # Excel のシリアル値
    text = normalize_text(value)
    if not text:
        return None
    m = re.fullmatch(r"(\d{4})\s*[年/\-.]\s*(\d{1,2})\s*[月/\-.]\s*(\d{1,2})\s*日?(?:\s+[\d:]+)?", text)
    if not m:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def normalize_category(value) -> str:
    text = normalize_text(value)
    return CATEGORY_ALIASES.get(text, text)


def read_raw(path: Path) -> pd.DataFrame:
    """ファイルを「見出しなし・すべてそのまま」の表として読み込む。"""
    if path.suffix.lower() == ".csv":
        for encoding in ("utf-8-sig", "cp932"):
            try:
                return pd.read_csv(path, header=None, dtype=object, encoding=encoding,
                                   skip_blank_lines=False, keep_default_na=False)
            except UnicodeDecodeError:
                continue
        raise ValueError("文字コードを判別できませんでした（UTF-8 / Shift_JIS 以外）")
    return pd.read_excel(path, header=None, dtype=object)


def find_header(raw: pd.DataFrame) -> tuple[int, dict[int, str]]:
    """先頭20行から見出し行を探し、「列番号 → 標準の列名」の対応を返す。"""
    best: tuple[int, dict[int, str]] = (-1, {})
    for i in range(min(20, len(raw))):
        mapping = {}
        for j, cell in enumerate(raw.iloc[i]):
            canon = ALIAS_LOOKUP.get(header_key(cell))
            if canon and canon not in mapping.values():
                mapping[j] = canon
        if len(mapping) > len(best[1]):
            best = (i, mapping)
    row, mapping = best
    missing = [COLUMN_LABELS[c] for c in REQUIRED_COLUMNS if c not in mapping.values()]
    if row < 0 or missing:
        raise ValueError(f"見出し行が見つかりません（足りない列: {'、'.join(missing) or '全部'}）")
    return row, mapping


def store_name_from(path: Path) -> str:
    m = STORE_PATTERN.search(path.stem)
    return m.group(1) if m else path.stem


def load_file(path: Path) -> LoadResult:
    result = LoadResult()
    store = store_name_from(path)
    raw = read_raw(path)
    header_row, mapping = find_header(raw)
    log.info("%s: 見出しは %d 行目、%d 列を認識", path.name, header_row + 1, len(mapping))

    def issue(row_no, problem, action, cells=None):
        original = " | ".join(normalize_text(c) for c in cells if normalize_text(c)) if cells is not None else ""
        result.issues.append(Issue(store, path.name, row_no, problem, action, original))

    seen_receipts: dict[str, tuple] = {}
    for i in range(header_row + 1, len(raw)):
        cells = raw.iloc[i].tolist()
        row_no = i + 1  # Excel / テキストエディタで見たときの行番号
        values = {canon: cells[j] for j, canon in mapping.items() if j < len(cells)}

        if all(normalize_text(c) == "" for c in cells):
            issue(row_no, "空行", "除外")
            continue
        first_texts = [normalize_text(values.get(k)) for k in ("receipt", "date", "product")]
        if any(t in TOTAL_ROW_WORDS or t.endswith("合計") for t in first_texts):
            issue(row_no, "合計行", "除外", cells)
            continue

        d = parse_date(values.get("date"))
        if d is None:
            issue(row_no, "日付を読み取れない", "除外", cells)
            continue
        product = normalize_text(values.get("product"))
        qty = parse_number(values.get("quantity"))
        if not product or qty is None:
            issue(row_no, "商品名または数量が空欄", "除外", cells)
            continue

        price = parse_number(values.get("unit_price"))
        amount = parse_number(values.get("amount"))
        if amount is None and price is not None:
            amount = price * qty
            issue(row_no, "金額が空欄", "単価×数量で補完して取り込み", cells)
        elif amount is None:
            issue(row_no, "金額も単価も空欄", "除外", cells)
            continue
        elif price is not None and abs(price * qty - amount) >= 1:
            issue(row_no, f"金額が単価×数量と合わない（{price * qty:,.0f} のはずが {amount:,.0f}）",
                  "元の金額のまま取り込み（要確認）", cells)

        category = normalize_category(values.get("category"))
        if CATEGORY_ORDER and category not in CATEGORY_ORDER:
            issue(row_no, f"未登録のカテゴリ「{category}」", "そのまま取り込み（要確認）", cells)

        receipt = normalize_text(values.get("receipt"))
        record = {
            "店舗": store,
            "伝票番号": receipt,
            "日付": d,
            "商品名": product,
            "カテゴリ": category,
            "単価": price,
            "数量": qty,
            "金額": amount,
            "元ファイル": path.name,
            "元の行": row_no,
        }
        if receipt:
            signature = (d, product, category, price, qty, amount)
            if receipt in seen_receipts:
                if seen_receipts[receipt] == signature:
                    issue(row_no, f"伝票 {receipt} の二重入力", "除外", cells)
                    continue
                issue(row_no, f"伝票番号 {receipt} が重複（内容は別）", "取り込み（要確認）", cells)
            seen_receipts[receipt] = signature
        result.records.append(record)
    return result


def load_all(input_dir: Path) -> tuple[pd.DataFrame, list[Issue]]:
    files = sorted(p for p in input_dir.iterdir()
                   if p.suffix.lower() in INPUT_SUFFIXES and not p.name.startswith(("~$", ".")))
    if not files:
        raise FileNotFoundError(f"{input_dir} に Excel / CSV ファイルがありません")
    records, issues = [], []
    for path in files:
        try:
            r = load_file(path)
        except Exception as e:  # 1ファイルの失敗で全体を止めない
            log.error("%s を読み込めませんでした: %s", path.name, e)
            issues.append(Issue(store_name_from(path), path.name, None, f"ファイルを読み込めない: {e}", "ファイルごと除外"))
            continue
        records += r.records
        issues += r.issues
    df = pd.DataFrame(records)
    if not df.empty:
        df["日付"] = pd.to_datetime(df["日付"])
    return df, issues


# ===========================================================================
# Excel 出力
# ===========================================================================
NAVY = "1F4E78"
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
HEADER_FONT = Font(bold=True, color="FFFFFF")
TOTAL_FILL = PatternFill("solid", fgColor="DDEBF7")
KPI_FILL = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
YEN = '#,##0"円"'
INT = "#,##0"
PCT = "0.0%"
WEEKDAYS = "月火水木金土日"


def write_table(ws: Worksheet, top: int, left: int, headers: list[str], rows: list[list],
                formats: dict[int, str] | None = None, total_last: bool = False) -> tuple[int, int]:
    """見出し付きの表を書き、(最初のデータ行, 最後のデータ行) を返す。"""
    formats = formats or {}
    for j, h in enumerate(headers):
        c = ws.cell(row=top, column=left + j, value=h)
        c.fill, c.font, c.border = HEADER_FILL, HEADER_FONT, BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, row in enumerate(rows, 1):
        for j, v in enumerate(row):
            c = ws.cell(row=top + i, column=left + j, value=v)
            c.border = BORDER
            if j in formats:
                c.number_format = formats[j]
            if total_last and i == len(rows):
                c.fill, c.font = TOTAL_FILL, Font(bold=True)
    return top + 1, top + len(rows)


def store_order(df: pd.DataFrame) -> list[str]:
    """すべてのシートで店舗を同じ順（売上の多い順）に並べる。"""
    return df.groupby("店舗")["金額"].sum().sort_values(ascending=False).index.tolist()


def set_widths(ws: Worksheet, widths: dict[str, float]) -> None:
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def build_summary(wb: Workbook, df: pd.DataFrame, issues: list[Issue], title: str) -> None:
    ws = wb.active
    ws.title = "サマリー"
    ws.sheet_view.showGridLines = False
    ws["A1"] = title
    ws["A1"].font = Font(size=16, bold=True, color=NAVY)
    period = f"{df['日付'].min():%Y/%m/%d} 〜 {df['日付'].max():%Y/%m/%d}"
    ws["A2"] = f"対象期間: {period}　／　作成日時: {datetime.now():%Y/%m/%d %H:%M}"
    ws["A2"].font = Font(color="595959")

    # --- 主要な数字 ---
    sales = df["金額"].sum()
    receipts = df["伝票番号"].replace("", pd.NA).dropna().nunique() or len(df)
    kpis = [("総売上", sales, YEN), ("伝票数", receipts, INT + '"件"'),
            ("販売数量", df["数量"].sum(), INT + '"個"'), ("客単価", sales / receipts, YEN)]
    for j, (label, value, fmt) in enumerate(kpis):
        col = 1 + j * 2
        lc = ws.cell(row=4, column=col, value=label)
        vc = ws.cell(row=5, column=col, value=value)
        ws.merge_cells(start_row=4, start_column=col, end_row=4, end_column=col + 1)
        ws.merge_cells(start_row=5, start_column=col, end_row=5, end_column=col + 1)
        lc.font, lc.fill = Font(color="595959"), KPI_FILL
        vc.font, vc.fill, vc.number_format = Font(size=18, bold=True, color=NAVY), KPI_FILL, fmt
        for c in (lc, vc):
            c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[5].height = 32

    # --- 店舗別 ---
    ws["A7"] = "店舗別"
    ws["A7"].font = Font(bold=True, size=12)
    g = df.groupby("店舗").agg(売上=("金額", "sum"), 伝票数=("伝票番号", "nunique"), 数量=("数量", "sum"))
    g = g.sort_values("売上", ascending=False)
    rows = [[s, r.売上, r.売上 / sales, r.伝票数, r.売上 / r.伝票数 if r.伝票数 else None] for s, r in g.iterrows()]
    rows.append(["合計", sales, 1.0, receipts, sales / receipts])
    store_first, store_last = write_table(ws, 8, 1, ["店舗", "売上", "構成比", "伝票数", "客単価"], rows,
                                          {1: YEN, 2: PCT, 3: INT, 4: YEN}, total_last=True)

    # --- カテゴリ別 ---
    cat_top = store_last + 3
    ws.cell(row=cat_top - 1, column=1, value="カテゴリ別").font = Font(bold=True, size=12)
    c = df.groupby("カテゴリ").agg(売上=("金額", "sum"), 数量=("数量", "sum"))
    order = [x for x in CATEGORY_ORDER if x in c.index] + sorted(set(c.index) - set(CATEGORY_ORDER))
    c = c.loc[order]
    rows = [[k, r.売上, r.売上 / sales, r.数量] for k, r in c.iterrows()]
    rows.append(["合計", sales, 1.0, df["数量"].sum()])
    cat_first, cat_last = write_table(ws, cat_top, 1, ["カテゴリ", "売上", "構成比", "数量"], rows,
                                      {1: YEN, 2: PCT, 3: INT}, total_last=True)

    # --- データの状態 ---
    note_row = cat_last + 3
    excluded = sum(1 for i in issues if i.action.endswith("除外") and i.problem != "空行")
    to_check = sum(1 for i in issues if "要確認" in i.action or "補完" in i.action)
    ws.cell(row=note_row - 1, column=1, value="データの状態").font = Font(bold=True, size=12)
    notes = [
        f"取り込んだ明細: {len(df):,} 行（{df['店舗'].nunique()} 店舗・{df['元ファイル'].nunique()} ファイル）",
        f"除外した行: {excluded} 行（合計行・二重入力など。空行は数えていません）",
        f"確認をおすすめする行: {to_check} 行 → 「要確認」シートをご覧ください",
    ]
    for k, text in enumerate(notes):
        ws.cell(row=note_row + k, column=1, value="・" + text)

    # --- グラフ ---
    bar = BarChart()
    bar.type = "bar"
    bar.title = "店舗別売上"
    bar.style = 10
    bar.legend = None
    bar.add_data(Reference(ws, min_col=2, min_row=store_first, max_row=store_last - 1), titles_from_data=False)
    bar.set_categories(Reference(ws, min_col=1, min_row=store_first, max_row=store_last - 1))
    bar.y_axis.numFmt = "#,##0"
    bar.y_axis.delete = False
    bar.x_axis.delete = False
    bar.x_axis.scaling.orientation = "maxMin"  # 表と同じ順に上から並べる
    bar.height, bar.width = 6.5, 13
    ws.add_chart(bar, "J4")

    pie = PieChart()
    pie.title = "カテゴリ別構成比"
    pie.add_data(Reference(ws, min_col=2, min_row=cat_first, max_row=cat_last - 1), titles_from_data=False)
    pie.set_categories(Reference(ws, min_col=1, min_row=cat_first, max_row=cat_last - 1))
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    pie.dataLabels.showVal = False
    pie.dataLabels.showCatName = False
    pie.dataLabels.showSerName = False
    pie.dataLabels.showLegendKey = False
    pie.height, pie.width = 6.5, 13
    ws.add_chart(pie, "J19")

    set_widths(ws, {"A": 14, "B": 14, "C": 10, "D": 10, "E": 12, "F": 10, "G": 10, "H": 10, "I": 3})


def build_daily(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("日別推移")
    stores = store_order(df)
    pivot = df.pivot_table(index="日付", columns="店舗", values="金額", aggfunc="sum", fill_value=0)
    full_range = pd.date_range(df["日付"].min(), df["日付"].max())
    pivot = pivot.reindex(full_range, fill_value=0)[stores]
    rows = [[d.date(), WEEKDAYS[d.weekday()], *[pivot.at[d, s] for s in stores], pivot.loc[d].sum()]
            for d in pivot.index]
    rows.append(["合計", "", *[pivot[s].sum() for s in stores], pivot.values.sum()])
    fmts = {0: "yyyy/mm/dd", **{k: YEN for k in range(2, len(stores) + 3)}}
    first, last = write_table(ws, 1, 1, ["日付", "曜日", *stores, "全店合計"], rows, fmts, total_last=True)
    for r in range(first, last):
        wd = ws.cell(row=r, column=2)
        wd.alignment = Alignment(horizontal="center")
        if wd.value in ("土", "日"):
            wd.font = Font(color="C00000" if wd.value == "日" else "0070C0", bold=True)
    ws.freeze_panes = "C2"

    line = LineChart()
    line.title = "日別売上の推移"
    line.style = 12
    line.add_data(Reference(ws, min_col=3, max_col=2 + len(stores), min_row=1, max_row=last - 1), titles_from_data=True)
    line.set_categories(Reference(ws, min_col=1, min_row=first, max_row=last - 1))
    for series in line.series:
        series.smooth = False  # 実際の値どおりの直線でつなぐ
    line.x_axis.number_format = "d"
    line.x_axis.title = "日"
    line.y_axis.title = "売上（円）"
    line.y_axis.numFmt = "#,##0"
    line.x_axis.delete = False
    line.y_axis.delete = False
    line.height, line.width = 9, 22
    ws.add_chart(line, f"{get_column_letter(len(stores) + 5)}2")
    set_widths(ws, {"A": 12, "B": 6, **{get_column_letter(3 + k): 13 for k in range(len(stores) + 1)}})


def build_crosstab(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("店舗×カテゴリ")
    stores = store_order(df)
    cats = [x for x in CATEGORY_ORDER if x in set(df["カテゴリ"])] + sorted(set(df["カテゴリ"]) - set(CATEGORY_ORDER))
    p = df.pivot_table(index="店舗", columns="カテゴリ", values="金額", aggfunc="sum", fill_value=0)
    p = p.reindex(index=stores, columns=cats, fill_value=0)
    rows = [[s, *[p.at[s, c] for c in cats], p.loc[s].sum()] for s in stores]
    rows.append(["合計", *[p[c].sum() for c in cats], p.values.sum()])
    write_table(ws, 1, 1, ["店舗＼カテゴリ", *cats, "合計"], rows,
                {k: YEN for k in range(1, len(cats) + 2)}, total_last=True)

    # 構成比（各店舗の中で、どのカテゴリがどれだけ売れたか）
    top = len(rows) + 4
    ws.cell(row=top - 1, column=1, value="店舗内の構成比").font = Font(bold=True, size=12)
    share = [[s, *[p.at[s, c] / p.loc[s].sum() for c in cats]] for s in stores]
    write_table(ws, top, 1, ["店舗＼カテゴリ", *cats], share, {k: PCT for k in range(1, len(cats) + 1)})
    set_widths(ws, {"A": 16, **{get_column_letter(2 + k): 14 for k in range(len(cats) + 1)}})


def build_ranking(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("商品ランキング")
    total = df["金額"].sum()
    g = (df.groupby(["商品名", "カテゴリ"]).agg(数量=("数量", "sum"), 売上=("金額", "sum"))
         .sort_values("売上", ascending=False).reset_index())
    rows, cum = [], 0.0
    for k, r in g.iterrows():
        cum += r.売上
        rows.append([k + 1, r.商品名, r.カテゴリ, r.数量, r.売上, r.売上 / total, cum / total])
    write_table(ws, 1, 1, ["順位", "商品名", "カテゴリ", "数量", "売上", "構成比", "累積構成比"], rows,
                {3: INT, 4: YEN, 5: PCT, 6: PCT})
    ws.freeze_panes = "A2"
    set_widths(ws, {"A": 6, "B": 22, "C": 12, "D": 10, "E": 14, "F": 10, "G": 12})


def build_data(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("統合データ")
    cols = ["店舗", "伝票番号", "日付", "商品名", "カテゴリ", "単価", "数量", "金額", "元ファイル", "元の行"]
    ws.append(cols)
    for r in df.sort_values(["日付", "店舗", "伝票番号"])[cols].itertuples(index=False):
        ws.append([r[0], r[1], r[2].date(), *r[3:]])
    for c in ws[1]:
        c.fill, c.font = HEADER_FILL, HEADER_FONT
        c.alignment = Alignment(horizontal="center")
    for row in ws.iter_rows(min_row=2):
        row[2].number_format = "yyyy/mm/dd"
        row[5].number_format = INT
        row[6].number_format = INT
        row[7].number_format = INT
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    set_widths(ws, {"A": 10, "B": 12, "C": 12, "D": 22, "E": 10, "F": 9, "G": 7, "H": 10, "I": 24, "J": 8})


def build_issues(wb: Workbook, issues: list[Issue]) -> None:
    ws = wb.create_sheet("要確認")
    shown = [i for i in issues if i.problem != "空行"]
    ws.append(["店舗", "ファイル", "行", "内容", "対応", "元のデータ"])
    for i in shown:
        ws.append([i.store, i.file, i.row, i.problem, i.action, i.original])
        if "要確認" in i.action:
            for c in ws[ws.max_row]:
                c.fill = PatternFill("solid", fgColor="FFF2CC")
    for c in ws[1]:
        c.fill, c.font = HEADER_FILL, HEADER_FONT
        c.alignment = Alignment(horizontal="center")
    blank = sum(1 for i in issues if i.problem == "空行")
    ws.cell(row=ws.max_row + 2, column=1, value=f"※ このほかに空行が {blank} 行あり、除外しています。黄色の行は内容のご確認をおすすめします。")
    ws.freeze_panes = "A2"
    if shown:
        ws.auto_filter.ref = f"A1:F{len(shown) + 1}"
    set_widths(ws, {"A": 10, "B": 24, "C": 6, "D": 46, "E": 30, "F": 70})


def build_report(df: pd.DataFrame, issues: list[Issue], path: Path, title: str) -> None:
    wb = Workbook()
    build_summary(wb, df, issues, title)
    build_daily(wb, df)
    build_crosstab(wb, df)
    build_ranking(wb, df)
    build_data(wb, df)
    build_issues(wb, issues)
    wb.save(path)


# ===========================================================================
# 実行
# ===========================================================================
def main(argv: list[str] | None = None) -> int:
    here = Path(__file__).parent
    ap = argparse.ArgumentParser(description="店舗ごとの売上ファイルをまとめて月次レポートを作ります。")
    ap.add_argument("--input-dir", default=str(here / "sample_input"), help="売上ファイルを入れたフォルダ")
    ap.add_argument("--output", default="output/月次売上レポート.xlsx", help="出力する Excel ファイル")
    ap.add_argument("--month", help="対象月（例: 2026-11）。指定するとそれ以外の月の行は除外")
    ap.add_argument("--title", help="レポートの見出し（省略時は対象月から自動で作成）")
    args = ap.parse_args(argv)

    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s", datefmt="%H:%M:%S")

    df, issues = load_all(Path(args.input_dir))
    if df.empty:
        log.error("取り込めるデータが1行もありませんでした。")
        return 1

    if args.month:
        target = pd.Period(args.month, freq="M")
        outside = df["日付"].dt.to_period("M") != target
        for r in df[outside].itertuples():
            issues.append(Issue(r.店舗, r.元ファイル, r.元の行, f"対象月（{args.month}）以外の日付", "除外"))
        df = df[~outside]
        if df.empty:
            log.error("%s のデータがありませんでした。", args.month)
            return 1

    months = sorted(df["日付"].dt.to_period("M").unique())
    title = args.title or (f"{months[0].year}年{months[0].month}月 売上レポート" if len(months) == 1
                           else f"売上レポート（{months[0]} 〜 {months[-1]}）")

    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    build_report(df, issues, out, title)

    log.info("取り込み %d 行 / 売上合計 %s 円", len(df), f"{df['金額'].sum():,.0f}")
    for kind in ("除外", "要確認"):
        n = sum(1 for i in issues if kind in i.action and i.problem != "空行")
        log.info("%s: %d 行", kind, n)
    log.info("出力: %s", out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
