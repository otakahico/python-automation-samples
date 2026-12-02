"""
見本用の売上ファイルを作るスクリプト

実際の現場でよくある「店舗ごとに形式がバラバラなファイル」を再現します。
データはすべて架空のものです。

  python make_sample_data.py            # sample_input/ に3店舗分のファイルを作成

各ファイルの「くせ」:
  渋谷店 (.xlsx) : 表の上にタイトル行がある。最終行に「合計」行がある
  新宿店 (.csv)  : 文字コードが Shift_JIS。列名が違う。金額に「,」や全角数字が混ざる。
                   空行と、同じ伝票の二重入力がある
  横浜店 (.xlsx) : 列名が英語。日付が「2026年11月3日」の文字列。カテゴリ名がゆれている
                   （飲料 / ﾄﾞﾘﾝｸ など）。金額が「単価×数量」と合わない行がある
"""

from __future__ import annotations

import csv
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook

OUT_DIR = Path(__file__).parent / "sample_input"
YEAR, MONTH = 2026, 11

# (商品名, カテゴリ, 単価)
PRODUCTS = [
    ("ブレンドコーヒー", "ドリンク", 450),
    ("カフェラテ", "ドリンク", 520),
    ("抹茶ラテ", "ドリンク", 580),
    ("アイスティー", "ドリンク", 420),
    ("クロワッサン", "フード", 280),
    ("サンドイッチ", "フード", 650),
    ("キッシュ", "フード", 720),
    ("チーズケーキ", "デザート", 550),
    ("ガトーショコラ", "デザート", 580),
    ("季節のタルト", "デザート", 680),
    ("コーヒー豆 200g", "物販", 1800),
    ("ドリップバッグ 5袋", "物販", 980),
]

# 店舗ごとの売れ行きの違い（1日あたりの明細行数）
STORE_VOLUME = {"渋谷店": (14, 22), "新宿店": (18, 28), "横浜店": (10, 16)}
STORE_PREFIX = {"渋谷店": "SB", "新宿店": "SJ", "横浜店": "YK"}


def days_in_month() -> list[date]:
    d = date(YEAR, MONTH, 1)
    days = []
    while d.month == MONTH:
        days.append(d)
        d += timedelta(days=1)
    return days


def generate_rows(store: str, rng: random.Random) -> list[tuple]:
    lo, hi = STORE_VOLUME[store]
    rows = []
    seq = 0
    for d in days_in_month():
        n = rng.randint(lo, hi) + (4 if d.weekday() >= 5 else 0)  # 土日は多め
        for _ in range(n):
            name, cat, price = rng.choice(PRODUCTS)
            qty = rng.choices([1, 2, 3, 4], weights=[60, 25, 10, 5])[0]
            seq += 1
            receipt = f"{STORE_PREFIX[store]}-{seq:05d}"
            rows.append((receipt, d, name, cat, price, qty, price * qty))
    return rows


def make_shibuya(rng: random.Random) -> None:
    rows = generate_rows("渋谷店", rng)
    wb = Workbook()
    ws = wb.active
    ws.title = "売上明細"
    ws.append([f"{YEAR}年{MONTH}月 売上明細（渋谷店）"])
    ws.append([])
    ws.append(["伝票番号", "日付", "商品名", "カテゴリ", "単価", "数量", "金額"])
    for r in rows:
        ws.append(list(r))
    ws.append(["合計", None, None, None, None, sum(r[5] for r in rows), sum(r[6] for r in rows)])
    for row in ws.iter_rows(min_row=4, min_col=2, max_col=2):
        row[0].number_format = "yyyy/mm/dd"
    wb.save(OUT_DIR / f"{MONTH}月_渋谷店_売上.xlsx")


def make_shinjuku(rng: random.Random) -> None:
    rows = generate_rows("新宿店", rng)
    to_zenkaku = str.maketrans("0123456789", "０１２３４５６７８９")
    out = []
    for i, (receipt, d, name, cat, price, qty, amount) in enumerate(rows):
        amount_text = f"{amount:,}"
        if i % 9 == 0:
            amount_text = str(amount).translate(to_zenkaku)  # 全角数字
        out.append([receipt, d.strftime("%Y/%m/%d"), name, cat, f"{price:,}", qty, amount_text])
        if i % 40 == 7:
            out.append(out[-1][:])  # 同じ行を二重に入力してしまった
        if i % 55 == 20:
            out.append([""] * 7)  # 空行
    with open(OUT_DIR / f"{MONTH}月_新宿店_売上.csv", "w", newline="", encoding="cp932") as f:
        w = csv.writer(f)
        w.writerow(["伝票No", "売上日", "品名", "分類", "価格", "個数", "売上金額"])
        w.writerows(out)


def make_yokohama(rng: random.Random) -> None:
    rows = generate_rows("横浜店", rng)
    category_variants = {
        "ドリンク": ["ドリンク", "飲料", "ﾄﾞﾘﾝｸ"],
        "フード": ["フード", "軽食"],
        "デザート": ["デザート", "スイーツ"],
        "物販": ["物販", "グッズ"],
    }
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["Receipt No", "Date", "Item", "Category", "Price", "Qty", "Total"])
    for i, (receipt, d, name, cat, price, qty, amount) in enumerate(rows):
        cat_text = rng.choice(category_variants[cat])
        if i % 70 == 33:
            amount += 100  # 入力ミス：単価×数量と合わない
        ws.append([receipt, f"{d.year}年{d.month}月{d.day}日", name, cat_text, price, qty, amount])
    wb.save(OUT_DIR / f"{MONTH}月_横浜店_売上.xlsx")


def main() -> None:
    OUT_DIR.mkdir(exist_ok=True)
    rng = random.Random(20261130)  # 毎回同じデータになるよう固定
    make_shibuya(rng)
    make_shinjuku(rng)
    make_yokohama(rng)
    for p in sorted(OUT_DIR.iterdir()):
        print("作成:", p.name)


if __name__ == "__main__":
    main()
