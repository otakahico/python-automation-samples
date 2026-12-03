"""
商品情報収集ツール（見本）

公開されているウェブサイトの商品一覧を巡回し、商品名・価格・在庫・評価などを
集めて Excel（.xlsx）と CSV に出力します。

対象サイト: https://books.toscrape.com/
  スクレイピング練習用として公開されているデモサイトです。

使い方:
  python scrape_books.py                     # 全ページ（1000件）を取得
  python scrape_books.py --max-pages 3       # 先頭3ページ（60件）だけ取得
  python scrape_books.py --details           # 各商品の詳細ページも取得（在庫数・UPCなど）
  python scrape_books.py --out-dir output    # 出力先フォルダを指定

別のサイトに対応させるときは、parse_list_page() と parse_detail_page() の
2つの関数を書き換えます。巡回・再試行・待ち時間・Excel出力の部分はそのまま使えます。
"""

from __future__ import annotations

import argparse
import csv
import logging
import re
import sys
import time
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path
from urllib.parse import urljoin, urlparse
from urllib.robotparser import RobotFileParser

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

DEFAULT_START_URL = "https://books.toscrape.com/catalogue/page-1.html"
USER_AGENT = "Mozilla/5.0 (compatible; ProductInfoCollector/1.0)"

log = logging.getLogger("scraper")


# ---------------------------------------------------------------------------
# 取得するデータの形
# ---------------------------------------------------------------------------
@dataclass
class Product:
    title: str
    price: float | None
    rating: int | None
    in_stock: bool
    url: str
    image_url: str
    # 以下は --details を付けたときだけ埋まる
    category: str = ""
    stock_count: int | None = None
    upc: str = ""
    review_count: int | None = None
    description: str = ""


# Excel・CSV の見出し（日本語）。Product の項目名と対応させる。
COLUMN_LABELS = {
    "title": "商品名",
    "price": "価格（£）",
    "rating": "評価（星）",
    "in_stock": "在庫あり",
    "category": "カテゴリ",
    "stock_count": "在庫数",
    "upc": "UPC",
    "review_count": "レビュー数",
    "url": "商品ページURL",
    "image_url": "画像URL",
    "description": "商品説明",
}

RATING_WORDS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}


# ---------------------------------------------------------------------------
# 通信まわり（再試行・待ち時間・robots.txt の確認）
# ---------------------------------------------------------------------------
class PoliteFetcher:
    """相手サイトに負担をかけないよう、間隔を空けて取得するクラス。"""

    def __init__(self, delay: float, timeout: float = 20):
        self.delay = delay
        self.timeout = timeout
        self._last_request = 0.0
        self._robots: dict[str, RobotFileParser] = {}

        self.session = requests.Session()
        self.session.headers["User-Agent"] = USER_AGENT
        retry = Retry(
            total=4,
            backoff_factor=1.5,  # 1.5秒, 3秒, 6秒… と待ってから再試行
            status_forcelist=(429, 500, 502, 503, 504),
            allowed_methods=("GET",),
        )
        self.session.mount("https://", HTTPAdapter(max_retries=retry))
        self.session.mount("http://", HTTPAdapter(max_retries=retry))

    def allowed(self, url: str) -> bool:
        """robots.txt で取得が禁止されていないか確認する。"""
        parts = urlparse(url)
        base = f"{parts.scheme}://{parts.netloc}"
        if base not in self._robots:
            rp = RobotFileParser()
            try:
                resp = self.session.get(base + "/robots.txt", timeout=self.timeout)
                # robots.txt が無い（404 など）場合は制限なしとして扱う
                rp.parse(resp.text.splitlines() if resp.status_code == 200 else [])
            except requests.RequestException:
                rp.parse([])
            self._robots[base] = rp
        return self._robots[base].can_fetch(USER_AGENT, url)

    def get_soup(self, url: str) -> BeautifulSoup:
        if not self.allowed(url):
            raise PermissionError(f"robots.txt で取得が禁止されています: {url}")
        wait = self.delay - (time.monotonic() - self._last_request)
        if wait > 0:
            time.sleep(wait)
        resp = self.session.get(url, timeout=self.timeout)
        self._last_request = time.monotonic()
        resp.raise_for_status()
        resp.encoding = resp.apparent_encoding or "utf-8"
        return BeautifulSoup(resp.text, "html.parser")


# ---------------------------------------------------------------------------
# サイトごとの読み取り処理（別サイト対応時はここを書き換える）
# ---------------------------------------------------------------------------
def parse_price(text: str) -> float | None:
    m = re.search(r"[\d,]+(?:\.\d+)?", text)
    return float(m.group().replace(",", "")) if m else None


def parse_list_page(soup: BeautifulSoup, page_url: str) -> tuple[list[Product], str | None]:
    """一覧ページから商品と「次のページ」のURLを取り出す。"""
    products = []
    for card in soup.select("article.product_pod"):
        link = card.select_one("h3 a")
        rating_tag = card.select_one("p.star-rating")
        rating_word = next(
            (c for c in (rating_tag.get("class", []) if rating_tag else []) if c in RATING_WORDS),
            None,
        )
        img = card.select_one("img")
        products.append(
            Product(
                title=link.get("title", link.get_text(strip=True)),
                price=parse_price(card.select_one("p.price_color").get_text()),
                rating=RATING_WORDS.get(rating_word),
                in_stock="In stock" in card.select_one("p.availability").get_text(),
                url=urljoin(page_url, link["href"]),
                image_url=urljoin(page_url, img["src"]) if img else "",
            )
        )
    next_link = soup.select_one("li.next a")
    next_url = urljoin(page_url, next_link["href"]) if next_link else None
    return products, next_url


def parse_detail_page(soup: BeautifulSoup, product: Product) -> None:
    """詳細ページから追加情報を読み取り、product に書き込む。"""
    crumbs = soup.select("ul.breadcrumb li a")
    if len(crumbs) >= 3:
        product.category = crumbs[2].get_text(strip=True)

    table = {
        row.th.get_text(strip=True): row.td.get_text(strip=True)
        for row in soup.select("table.table tr")
        if row.th and row.td
    }
    product.upc = table.get("UPC", "")
    if m := re.search(r"(\d+) available", table.get("Availability", "")):
        product.stock_count = int(m.group(1))
    if table.get("Number of reviews", "").isdigit():
        product.review_count = int(table["Number of reviews"])

    desc = soup.select_one("#product_description + p")
    product.description = desc.get_text(strip=True) if desc else ""


# ---------------------------------------------------------------------------
# 巡回処理
# ---------------------------------------------------------------------------
def collect(fetcher: PoliteFetcher, start_url: str, max_pages: int | None, details: bool) -> list[Product]:
    products: list[Product] = []
    url: str | None = start_url
    page = 0
    while url and (max_pages is None or page < max_pages):
        page += 1
        log.info("一覧 %d ページ目を取得中: %s", page, url)
        try:
            items, url = parse_list_page(fetcher.get_soup(url), url)
        except (requests.RequestException, PermissionError) as e:
            log.error("一覧ページの取得に失敗したため、ここで終了します: %s", e)
            break
        products.extend(items)

    if details:
        for i, p in enumerate(products, 1):
            log.info("詳細 %d/%d: %s", i, len(products), p.title[:50])
            try:
                parse_detail_page(fetcher.get_soup(p.url), p)
            except (requests.RequestException, PermissionError) as e:
                # 1件の失敗で全体を止めず、記録して次へ進む
                log.warning("詳細ページを取得できませんでした（スキップ）: %s (%s)", p.url, e)
    return products


# ---------------------------------------------------------------------------
# 出力処理
# ---------------------------------------------------------------------------
def output_columns(details: bool) -> list[str]:
    detail_only = {"category", "stock_count", "upc", "review_count", "description"}
    return [k for k in COLUMN_LABELS if details or k not in detail_only]


def to_cell(value):
    if isinstance(value, bool):
        return "○" if value else "×"
    return value


def write_csv(products: list[Product], path: Path, columns: list[str]) -> None:
    # utf-8-sig にすると、Excel でダブルクリックして開いても文字化けしない
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow([COLUMN_LABELS[c] for c in columns])
        for p in products:
            d = asdict(p)
            writer.writerow([to_cell(d[c]) if d[c] is not None else "" for c in columns])


HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
COLUMN_WIDTHS = {"title": 45, "url": 40, "image_url": 40, "description": 60, "category": 18, "upc": 18}


def style_header(ws, ncols: int) -> None:
    for col in range(1, ncols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"


def write_xlsx(products: list[Product], path: Path, columns: list[str], source_url: str) -> None:
    wb = Workbook()

    # --- シート1: 商品一覧 ---
    ws = wb.active
    ws.title = "商品一覧"
    ws.append([COLUMN_LABELS[c] for c in columns])
    for p in products:
        d = asdict(p)
        ws.append([to_cell(d[c]) for c in columns])
    style_header(ws, len(columns))
    ws.auto_filter.ref = ws.dimensions

    for idx, key in enumerate(columns, 1):
        letter = get_column_letter(idx)
        ws.column_dimensions[letter].width = COLUMN_WIDTHS.get(key, 12)
        for row in range(2, ws.max_row + 1):
            cell = ws[f"{letter}{row}"]
            if key == "price":
                cell.number_format = "#,##0.00"
            elif key in ("url", "image_url") and cell.value:
                cell.hyperlink = cell.value
                cell.font = Font(color="0563C1", underline="single")
            elif key in ("in_stock", "rating", "stock_count", "review_count"):
                cell.alignment = Alignment(horizontal="center")

    # --- シート2: 集計 ---
    ss = wb.create_sheet("集計")
    prices = [p.price for p in products if p.price is not None]
    ss.append(["項目", "値"])
    ss.append(["取得件数", len(products)])
    ss.append(["平均価格（£）", round(sum(prices) / len(prices), 2) if prices else ""])
    ss.append(["最高価格（£）", max(prices) if prices else ""])
    ss.append(["最低価格（£）", min(prices) if prices else ""])
    ss.append(["在庫ありの件数", sum(p.in_stock for p in products)])
    ss.append(["取得元", source_url])
    ss.append(["取得日時", datetime.now().strftime("%Y-%m-%d %H:%M")])
    ss.append([])

    ss.append(["評価（星）", "件数", "平均価格（£）"])
    rating_header_row = ss.max_row
    for star in range(5, 0, -1):
        group = [p.price for p in products if p.rating == star and p.price is not None]
        ss.append([f"{'★' * star}{'☆' * (5 - star)}", len(group), round(sum(group) / len(group), 2) if group else ""])

    categories = sorted({p.category for p in products if p.category})
    if categories:
        ss.append([])
        ss.append(["カテゴリ", "件数", "平均価格（£）"])
        cat_header_row = ss.max_row
        rows = []
        for cat in categories:
            group = [p.price for p in products if p.category == cat and p.price is not None]
            rows.append([cat, len(group), round(sum(group) / len(group), 2) if group else ""])
        for r in sorted(rows, key=lambda r: -r[1]):
            ss.append(r)
    else:
        cat_header_row = None

    style_header(ss, 2)
    for header_row in filter(None, (rating_header_row, cat_header_row)):
        for col in range(1, 4):
            cell = ss.cell(row=header_row, column=col)
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
    # 数字の表示をそろえる（価格は小数2桁、件数は桁区切り）
    for row in ss.iter_rows(min_row=2):
        label = row[0].value
        if label in ("平均価格（£）", "最高価格（£）", "最低価格（£）"):
            row[1].number_format = "#,##0.00"
        elif isinstance(row[1].value, (int, float)):
            row[1].number_format = "#,##0"
        if isinstance(row[1].value, str):
            row[1].alignment = Alignment(horizontal="left")  # 取得元・取得日時は左寄せで右へはみ出させる
        if len(row) > 2 and isinstance(row[2].value, (int, float)):
            row[2].number_format = "#,##0.00"
    ss.column_dimensions["A"].width = 22
    ss.column_dimensions["B"].width = 12
    ss.column_dimensions["C"].width = 16

    wb.save(path)


# ---------------------------------------------------------------------------
# 実行
# ---------------------------------------------------------------------------
def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="商品一覧を巡回して Excel / CSV に出力します。")
    ap.add_argument("--start-url", default=DEFAULT_START_URL, help="巡回を始める一覧ページのURL")
    ap.add_argument("--max-pages", type=int, default=None, help="取得する一覧ページ数の上限（省略時は最後まで）")
    ap.add_argument("--details", action="store_true", help="各商品の詳細ページも取得する")
    ap.add_argument("--delay", type=float, default=1.0, help="アクセスの間隔（秒）。既定は1秒")
    ap.add_argument("--out-dir", default="output", help="出力先フォルダ")
    ap.add_argument("--name", default="products", help="出力ファイル名（拡張子なし）")
    args = ap.parse_args(argv)

    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s", datefmt="%H:%M:%S")

    fetcher = PoliteFetcher(delay=args.delay)
    started = time.monotonic()
    products = collect(fetcher, args.start_url, args.max_pages, args.details)
    if not products:
        log.error("商品を1件も取得できませんでした。URLやネットワークを確認してください。")
        return 1

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    columns = output_columns(args.details)
    xlsx_path = out_dir / f"{args.name}.xlsx"
    csv_path = out_dir / f"{args.name}.csv"
    write_xlsx(products, xlsx_path, columns, args.start_url)
    write_csv(products, csv_path, columns)

    log.info("完了: %d件を取得しました（%.0f秒）", len(products), time.monotonic() - started)
    log.info("出力: %s / %s", xlsx_path, csv_path)
    return 0


if __name__ == "__main__":
    sys.exit(main())
