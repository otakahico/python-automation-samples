"""
見本用の請求書PDFを作るスクリプト

取引先ごとに様式が違う請求書を再現します。会社名・品目・金額はすべて架空です。

  python make_sample_pdfs.py      # sample_input/ に請求書PDFを作成

各社の様式の違い:
  サンプル食品 : 罫線付きの表。列は「品名・数量・単価・金額」。明細が多い月は2ページになる
  ミドリ商事   : 列の並びが違う（商品コード・商品名・単価・数量・金額）。
                 軽減税率（8%）と10%の品目が混ざり、税率ごとに小計と消費税を書く
  ハヤシ物流   : 罫線のない表。列は「日付・内容・金額」（数量・単価なし）。日付が和暦（令和）

わざと混ぜている問題:
  ・ミドリ商事の1通は、ご請求金額が計算と合わない（入力ミス）
  ・サンプル食品の1通は、同じ請求書が「再送」として二重に届いている
"""

from __future__ import annotations

import random
import shutil
from dataclasses import dataclass, field
from pathlib import Path

from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas

OUT_DIR = Path(__file__).parent / "sample_input"
FONT = "IPAGothic"
pdfmetrics.registerFont(TTFont(FONT, "/usr/share/fonts/opentype/ipafont-gothic/ipag.ttf"))

PAGE_W, PAGE_H = A4
LEFT = 20 * mm
RIGHT = PAGE_W - 20 * mm
CUSTOMER = "カフェ・ソレイユ 御中"  # 請求先（架空）


def yen(n: int) -> str:
    return f"{n:,}"


def reiwa(y: int, m: int, d: int) -> str:
    return f"令和{y - 2018}年{m}月{d}日"


@dataclass
class Invoice:
    vendor: str
    number: str
    date: tuple[int, int, int]
    lines: list[dict] = field(default_factory=list)
    total_override: int | None = None  # 入力ミスを再現するときだけ使う


# ---------------------------------------------------------------------------
# 共通の描画部品
# ---------------------------------------------------------------------------
def text(c: Canvas, x, y, s, size=10, right=False):
    c.setFont(FONT, size)
    (c.drawRightString if right else c.drawString)(x, y, s)


def draw_header(c: Canvas, title_y, number_label, number, date_label, date_str, issuer_lines):
    text(c, PAGE_W / 2 - 18 * mm, title_y, "請 求 書", 22)
    text(c, LEFT, title_y - 16 * mm, CUSTOMER, 13)
    c.line(LEFT, title_y - 17.5 * mm, LEFT + 75 * mm, title_y - 17.5 * mm)
    text(c, RIGHT, title_y - 2 * mm, f"{number_label}：{number}", 9.5, right=True)
    text(c, RIGHT, title_y - 7 * mm, f"{date_label}：{date_str}", 9.5, right=True)
    y = title_y - 16 * mm
    for s in issuer_lines:
        text(c, RIGHT, y, s, 9.5, right=True)
        y -= 5 * mm


def draw_table(c: Canvas, top, cols, rows, grid=True, row_h=7 * mm):
    """cols: [(見出し, 幅mm, 右寄せ)]。表の下端のyを返す。"""
    xs = [LEFT]
    for _, w, _ in cols:
        xs.append(xs[-1] + w * mm)
    y = top
    if grid:
        c.setFillGray(0.88)
        c.rect(xs[0], y - row_h, xs[-1] - xs[0], row_h, stroke=0, fill=1)
        c.setFillGray(0)
    for i, (h, _, _) in enumerate(cols):
        text(c, (xs[i] + xs[i + 1]) / 2 - len(h) * 2.4, y - row_h + 2.2 * mm, h, 9.5)
    if not grid:
        c.line(xs[0], y - row_h, xs[-1], y - row_h)
    y -= row_h
    for r in rows:
        for i, (_, _, right) in enumerate(cols):
            v = r[i]
            if right:
                text(c, xs[i + 1] - 2 * mm, y - row_h + 2.2 * mm, v, 9.5, right=True)
            else:
                text(c, xs[i] + 2 * mm, y - row_h + 2.2 * mm, v, 9.5)
        y -= row_h
    if grid:
        for k in range(len(rows) + 2):
            c.line(xs[0], top - k * row_h, xs[-1], top - k * row_h)
        for x in xs:
            c.line(x, top, x, y)
    return y


def draw_totals(c: Canvas, y, items, bold_last=True):
    for k, (label, value) in enumerate(items):
        size = 11 if bold_last and k == len(items) - 1 else 9.5
        text(c, RIGHT - 45 * mm, y, label, size)
        text(c, RIGHT, y, value, size, right=True)
        y -= 6.5 * mm
    return y


# ---------------------------------------------------------------------------
# 取引先ごとの様式
# ---------------------------------------------------------------------------
def render_sample_foods(inv: Invoice, path: Path):
    """罫線付き。1ページ15行を超えると2ページ目に続く。"""
    c = Canvas(str(path), pagesize=A4)
    per_page = 15
    chunks = [inv.lines[i:i + per_page] for i in range(0, len(inv.lines), per_page)]
    y_, m_, d_ = inv.date
    for p, chunk in enumerate(chunks):
        if p == 0:
            draw_header(c, PAGE_H - 25 * mm, "請求書番号", inv.number, "請求日", f"{y_}年{m_}月{d_}日",
                        ["株式会社サンプル食品", "東京都千代田区架空町1-2-3", "TEL 03-0000-0000",
                         "登録番号 T0000000000001"])
            top = PAGE_H - 80 * mm
            text(c, LEFT, top + 6 * mm, "下記のとおりご請求申し上げます。", 9.5)
        else:
            text(c, LEFT, PAGE_H - 20 * mm, f"請求書番号：{inv.number}（続き）", 9.5)
            top = PAGE_H - 30 * mm
        rows = [[l["name"], str(l["qty"]), yen(l["price"]), yen(l["qty"] * l["price"])] for l in chunk]
        bottom = draw_table(c, top, [("品名", 80, False), ("数量", 20, True), ("単価", 30, True), ("金額", 40, True)], rows)
        if p == len(chunks) - 1:
            sub = sum(l["qty"] * l["price"] for l in inv.lines)
            tax = sub * 10 // 100
            draw_totals(c, bottom - 10 * mm, [("小計", yen(sub)), ("消費税（10%）", yen(tax)),
                                              ("合計金額", "¥" + yen(sub + tax))])
        text(c, PAGE_W / 2, 12 * mm, f"{p + 1} / {len(chunks)}", 8)
        c.showPage()
    c.save()


def render_midori(inv: Invoice, path: Path):
    """列の並びが違い、軽減税率8%と10%が混在。"""
    c = Canvas(str(path), pagesize=A4)
    y_, m_, d_ = inv.date
    draw_header(c, PAGE_H - 25 * mm, "請求番号", inv.number, "発行日", f"{y_}/{m_:02d}/{d_:02d}",
                ["ミドリ商事株式会社", "大阪府大阪市架空区4-5-6", "登録番号 T0000000000002"])
    rows = []
    for l in inv.lines:
        mark = "※" if l["rate"] == 8 else ""
        rows.append([l["code"], l["name"] + mark, yen(l["price"]), str(l["qty"]), yen(l["qty"] * l["price"])])
    bottom = draw_table(c, PAGE_H - 80 * mm,
                        [("商品コード", 28, False), ("商品名", 62, False), ("単価", 26, True), ("数量", 18, True), ("金額", 36, True)],
                        rows)
    text(c, LEFT, bottom - 5 * mm, "※は軽減税率（8%）対象品目です。", 8.5)
    sub8 = sum(l["qty"] * l["price"] for l in inv.lines if l["rate"] == 8)
    sub10 = sum(l["qty"] * l["price"] for l in inv.lines if l["rate"] == 10)
    tax8, tax10 = sub8 * 8 // 100, sub10 * 10 // 100
    total = inv.total_override if inv.total_override is not None else sub8 + sub10 + tax8 + tax10
    draw_totals(c, bottom - 14 * mm, [("8%対象 小計", yen(sub8)), ("消費税（8%）", yen(tax8)),
                                      ("10%対象 小計", yen(sub10)), ("消費税（10%）", yen(tax10)),
                                      ("ご請求金額", "¥" + yen(total))])
    c.showPage()
    c.save()


def render_hayashi(inv: Invoice, path: Path):
    """罫線なし。数量・単価がなく、日付は和暦。"""
    c = Canvas(str(path), pagesize=A4)
    y_, m_, d_ = inv.date
    draw_header(c, PAGE_H - 25 * mm, "請求書No.", inv.number, "請求日", reiwa(y_, m_, d_),
                ["有限会社ハヤシ物流", "神奈川県横浜市架空区7-8-9", "登録番号 T0000000000003"])
    rows = [[f"{l['m']}/{l['d']}", l["name"], yen(l["price"])] for l in inv.lines]
    bottom = draw_table(c, PAGE_H - 80 * mm, [("日付", 25, False), ("内容", 105, False), ("金額", 40, True)],
                        rows, grid=False)
    sub = sum(l["price"] for l in inv.lines)
    tax = sub * 10 // 100
    c.line(RIGHT - 50 * mm, bottom - 3 * mm, RIGHT, bottom - 3 * mm)
    draw_totals(c, bottom - 9 * mm, [("小計", yen(sub)), ("消費税（10%）", yen(tax)), ("合計", "¥" + yen(sub + tax))])
    c.showPage()
    c.save()


# ---------------------------------------------------------------------------
# データ作成
# ---------------------------------------------------------------------------
FOODS = [("コーヒー豆 ブラジル 1kg", 3200), ("コーヒー豆 エチオピア 1kg", 3800), ("牛乳 1L×12", 2640),
         ("グラニュー糖 1kg", 380), ("強力粉 2.5kg", 1150), ("無塩バター 450g", 1480),
         ("クリームチーズ 1kg", 2350), ("抹茶パウダー 100g", 1600), ("紙カップ 12oz×50", 900),
         ("ストロー×100", 450), ("生クリーム 1L", 1320), ("チョコレート 1kg", 2780)]
MIDORI = [("F-101", "冷凍クロワッサン生地×40", 4200, 8), ("F-118", "ベーコン 500g", 980, 8),
          ("F-120", "ミックスリーフ 1kg", 1250, 8), ("G-201", "業務用洗剤 4L", 1680, 10),
          ("G-230", "ペーパータオル×24", 2400, 10), ("G-245", "ゴミ袋 45L×100", 1100, 10),
          ("F-133", "ハム 1kg", 2100, 8), ("G-260", "アルコール消毒 5L", 3200, 10)]
HAYASHI = [("定期配送（午前便）", 4500), ("定期配送（午後便）", 4500), ("冷蔵配送 追加料金", 1800),
           ("緊急配送", 6800), ("資材回収", 3000)]


def build_invoices(rng: random.Random) -> list[tuple[str, Invoice]]:
    out = []
    for k, (m, d, n_lines) in enumerate([(9, 30, 8), (10, 31, 18), (11, 30, 10)]):
        inv = Invoice("sample", f"SF-2026{m:02d}-{k + 101:03d}", (2026, m, d))
        for _ in range(n_lines):
            name, price = rng.choice(FOODS)
            inv.lines.append({"name": name, "price": price, "qty": rng.randint(1, 6)})
        out.append((f"サンプル食品_2026{m:02d}.pdf", inv))
    for k, (m, d) in enumerate([(9, 25), (10, 25), (11, 25)]):
        inv = Invoice("midori", f"INV-{4580 + k}", (2026, m, d))
        for code, name, price, rate in rng.sample(MIDORI, 6):
            inv.lines.append({"code": code, "name": name, "price": price, "qty": rng.randint(1, 5), "rate": rate})
        if m == 10:
            correct = None  # 下で計算
            sub8 = sum(l["qty"] * l["price"] for l in inv.lines if l["rate"] == 8)
            sub10 = sum(l["qty"] * l["price"] for l in inv.lines if l["rate"] == 10)
            correct = sub8 + sub10 + sub8 * 8 // 100 + sub10 * 10 // 100
            inv.total_override = correct + 900  # 入力ミス
        out.append((f"ミドリ商事_請求書_{m}月.pdf", inv))
    for k, (m, d) in enumerate([(9, 26), (10, 27), (11, 25)]):
        inv = Invoice("hayashi", f"H-{112 + k}", (2026, m, d))
        for day in sorted(rng.sample(range(1, 29), 5)):
            name, price = rng.choice(HAYASHI)
            inv.lines.append({"m": m, "d": day, "name": name, "price": price})
        out.append((f"hayashi_{2026}{m:02d}.pdf", inv))
    return out


RENDER = {"sample": render_sample_foods, "midori": render_midori, "hayashi": render_hayashi}


def main() -> None:
    OUT_DIR.mkdir(exist_ok=True)
    rng = random.Random(20261207)
    for name, inv in build_invoices(rng):
        RENDER[inv.vendor](inv, OUT_DIR / name)
    # 同じ請求書が「再送」で二重に届いたケース
    shutil.copy(OUT_DIR / "サンプル食品_202611.pdf", OUT_DIR / "サンプル食品_202611_再送.pdf")
    for p in sorted(OUT_DIR.glob("*.pdf")):
        print("作成:", p.name)


if __name__ == "__main__":
    main()
