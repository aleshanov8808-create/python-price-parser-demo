#!/usr/bin/env python3
"""Парсер товаров и цен с учебного сайта-песочницы books.toscrape.com.

Демо-проект для портфолио. Собирает книги (название, цена, наличие, рейтинг,
категория, ссылка), проходит постраничную навигацию и сохраняет результат
в оформленный Excel-файл и, по желанию, в CSV или Google Таблицу.

Пример:
    python parser.py --category Travel --category Poetry --details --output output/books.xlsx
"""
from __future__ import annotations

import argparse
import csv
import logging
import sys
import time
from dataclasses import asdict, dataclass, fields
from pathlib import Path
from typing import Iterable, Iterator
from urllib.parse import urljoin
from urllib.robotparser import RobotFileParser

import requests
from bs4 import BeautifulSoup, Tag
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

BASE_URL = "https://books.toscrape.com/"
DEFAULT_USER_AGENT = (
    "PriceParserDemo/1.0 (portfolio demo; polite scraper; +https://books.toscrape.com)"
)
RATING_WORDS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}

log = logging.getLogger("price-parser")


@dataclass
class Product:
    """Одна позиция каталога."""

    title: str
    category: str
    price: float
    currency: str
    in_stock: bool
    stock_qty: int | None
    rating: int
    upc: str | None
    url: str


COLUMNS: dict[str, str] = {
    "title": "Название",
    "category": "Категория",
    "price": "Цена",
    "currency": "Валюта",
    "in_stock": "В наличии",
    "stock_qty": "Остаток, шт.",
    "rating": "Рейтинг (1–5)",
    "upc": "Артикул (UPC)",
    "url": "Ссылка",
}


# --------------------------------------------------------------------------- #
# Сеть
# --------------------------------------------------------------------------- #
class PoliteClient:
    """HTTP-клиент с User-Agent, паузами, повторами и проверкой robots.txt."""

    def __init__(self, delay: float = 1.0, timeout: float = 15.0,
                 user_agent: str = DEFAULT_USER_AGENT) -> None:
        self.delay = delay
        self.timeout = timeout
        self.user_agent = user_agent
        self.session = requests.Session()
        self.session.headers.update({"User-Agent": user_agent, "Accept-Language": "ru,en;q=0.8"})
        retry = Retry(total=3, backoff_factor=1.0, status_forcelist=(429, 500, 502, 503, 504),
                      allowed_methods=("GET",))
        self.session.mount("https://", HTTPAdapter(max_retries=retry))
        self._last_request = 0.0
        self._robots: dict[str, RobotFileParser | None] = {}
        self.requests_made = 0

    def allowed(self, url: str) -> bool:
        """Проверяет robots.txt сайта (если файла нет — считаем, что можно)."""
        root = "/".join(url.split("/")[:3])
        if root not in self._robots:
            rp = RobotFileParser()
            try:
                resp = self.session.get(urljoin(root, "/robots.txt"), timeout=self.timeout)
                if resp.status_code == 200:
                    rp.parse(resp.text.splitlines())
                    self._robots[root] = rp
                else:
                    self._robots[root] = None
            except requests.RequestException:
                self._robots[root] = None
        rp_or_none = self._robots[root]
        return True if rp_or_none is None else rp_or_none.can_fetch(self.user_agent, url)

    def get(self, url: str) -> BeautifulSoup | None:
        """Скачивает страницу и возвращает разобранный HTML или None при ошибке."""
        if not self.allowed(url):
            log.warning("robots.txt запрещает %s — пропускаю", url)
            return None
        wait = self.delay - (time.monotonic() - self._last_request)
        if wait > 0 and self._last_request:
            time.sleep(wait)
        try:
            resp = self.session.get(url, timeout=self.timeout)
            self._last_request = time.monotonic()
            self.requests_made += 1
            resp.raise_for_status()
        except requests.RequestException as exc:
            self._last_request = time.monotonic()
            log.error("Не удалось загрузить %s: %s", url, exc)
            return None
        resp.encoding = resp.apparent_encoding or "utf-8"
        return BeautifulSoup(resp.text, "lxml")


# --------------------------------------------------------------------------- #
# Разбор страниц
# --------------------------------------------------------------------------- #
def parse_price(text: str) -> tuple[float, str]:
    """'£51.77' -> (51.77, 'GBP')."""
    text = text.strip()
    symbols = {"£": "GBP", "$": "USD", "€": "EUR", "₽": "RUB"}
    currency = symbols.get(text[:1], "")
    number = "".join(ch for ch in text if ch.isdigit() or ch in ".,").replace(",", ".")
    return float(number), currency


def list_categories(client: PoliteClient) -> dict[str, str]:
    """Словарь «название категории -> URL» с главной страницы."""
    soup = client.get(BASE_URL)
    if soup is None:
        return {}
    result: dict[str, str] = {}
    for a in soup.select(".side_categories ul li ul li a"):
        result[a.get_text(strip=True)] = urljoin(BASE_URL, a["href"])
    return result


def iter_listing_pages(client: PoliteClient, start_url: str, max_pages: int | None) -> Iterator[tuple[str, BeautifulSoup]]:
    """Идёт по страницам каталога, пока есть кнопка «next»."""
    url: str | None = start_url
    page_no = 0
    while url:
        if max_pages is not None and page_no >= max_pages:
            break
        soup = client.get(url)
        page_no += 1
        if soup is None:
            break
        yield url, soup
        nxt = soup.select_one("li.next a")
        url = urljoin(url, nxt["href"]) if nxt else None


def parse_product_card(card: Tag, page_url: str, category: str) -> Product | None:
    """Разбирает карточку товара в списке. При ошибке возвращает None."""
    try:
        link = card.select_one("h3 a")
        title = link["title"].strip()
        url = urljoin(page_url, link["href"])
        price, currency = parse_price(card.select_one(".price_color").get_text())
        in_stock = "in stock" in card.select_one(".availability").get_text(" ", strip=True).lower()
        rating_classes = card.select_one("p.star-rating")["class"]
        rating = next((RATING_WORDS[c] for c in rating_classes if c in RATING_WORDS), 0)
        return Product(title, category, price, currency, in_stock, None, rating, None, url)
    except (AttributeError, KeyError, TypeError, ValueError) as exc:
        log.warning("Пропущена карточка с неожиданной разметкой: %s", exc)
        return None


def enrich_from_details(client: PoliteClient, product: Product) -> None:
    """Заходит на страницу товара: остаток, артикул, точная категория."""
    soup = client.get(product.url)
    if soup is None:
        return
    table = {row.th.get_text(strip=True): row.td.get_text(" ", strip=True)
             for row in soup.select("table.table tr") if row.th and row.td}
    product.upc = table.get("UPC")
    avail = table.get("Availability", "")
    digits = "".join(ch for ch in avail.split("(")[-1] if ch.isdigit()) if "(" in avail else ""
    product.stock_qty = int(digits) if digits else (0 if "out of stock" in avail.lower() else None)
    crumbs = [a.get_text(strip=True) for a in soup.select("ul.breadcrumb li a")]
    if len(crumbs) >= 3:
        product.category = crumbs[2]


def scrape(client: PoliteClient, categories: list[str] | None, max_pages: int | None,
           details: bool, limit: int | None) -> list[Product]:
    products: list[Product] = []
    if categories:
        known = list_categories(client)
        lower = {k.lower(): (k, v) for k, v in known.items()}
        starts: list[tuple[str, str]] = []
        for name in categories:
            if name.lower() not in lower:
                log.error("Категория «%s» не найдена. Доступные: %s", name, ", ".join(known))
                continue
            starts.append(lower[name.lower()])
    else:
        starts = [("Все книги", urljoin(BASE_URL, "catalogue/page-1.html"))]

    for cat_name, start_url in starts:
        for page_url, soup in iter_listing_pages(client, start_url, max_pages):
            cards = soup.select("article.product_pod")
            log.info("Категория «%s»: %s — карточек %d", cat_name, page_url.replace(BASE_URL, ""), len(cards))
            for card in cards:
                product = parse_product_card(card, page_url, cat_name)
                if product is None:
                    continue
                if details:
                    enrich_from_details(client, product)
                products.append(product)
                if limit is not None and len(products) >= limit:
                    return products
    return products


def apply_filters(products: Iterable[Product], max_price: float | None,
                  min_rating: int | None, in_stock_only: bool) -> list[Product]:
    out = []
    for p in products:
        if max_price is not None and p.price > max_price:
            continue
        if min_rating is not None and p.rating < min_rating:
            continue
        if in_stock_only and not p.in_stock:
            continue
        out.append(p)
    return out


# --------------------------------------------------------------------------- #
# Выгрузка
# --------------------------------------------------------------------------- #
def save_csv(products: list[Product], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh, delimiter=";")
        writer.writerow(COLUMNS.values())
        for p in products:
            row = asdict(p)
            writer.writerow([_cell_value(row[f.name]) for f in fields(Product)])
    log.info("CSV сохранён: %s", path)


def _cell_value(value: object) -> object:
    if isinstance(value, bool):
        return "Да" if value else "Нет"
    return "" if value is None else value


HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
THIN = Side(style="thin", color="BFBFBF")


def _style_header(ws, row: int, ncols: int) -> None:
    for col in range(1, ncols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=THIN)


def _autosize(ws, min_width: int = 8, max_width: int = 60) -> None:
    for col_cells in ws.columns:
        length = max((len(str(c.value)) for c in col_cells if c.value is not None), default=0)
        letter = get_column_letter(col_cells[0].column)
        ws.column_dimensions[letter].width = max(min_width, min(max_width, length + 3))


def save_excel(products: list[Product], path: Path, source_note: str) -> None:
    """Сохраняет товары на лист «Товары» и сводку по категориям на лист «Сводка»."""
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Товары"

    names = [f.name for f in fields(Product)]
    ws.append(list(COLUMNS.values()))
    for p in products:
        row = asdict(p)
        ws.append([_cell_value(row[n]) for n in names])
    _style_header(ws, 1, len(names))

    last_row = max(2, len(products) + 1)
    price_col = names.index("price") + 1
    url_col = names.index("url") + 1
    for r in range(2, len(products) + 2):
        ws.cell(row=r, column=price_col).number_format = '#,##0.00" £"'
        link = ws.cell(row=r, column=url_col)
        link.hyperlink = link.value
        link.font = Font(color="0563C1", underline="single")
        if r % 2 == 0:
            for c in range(1, len(names) + 1):
                if ws.cell(row=r, column=c).fill.fgColor.rgb in (None, "00000000"):
                    ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor="F2F6FA")

    if products:
        table = Table(displayName="Tovary", ref=f"A1:{get_column_letter(len(names))}{last_row}")
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(table)  # таблица Excel уже включает автофильтр
        ws.conditional_formatting.add(
            f"{get_column_letter(price_col)}2:{get_column_letter(price_col)}{last_row}",
            ColorScaleRule(start_type="min", start_color="C6EFCE",
                           mid_type="percentile", mid_value=50, mid_color="FFEB9C",
                           end_type="max", end_color="F8CBAD"),
        )
    ws.freeze_panes = "A2"
    _autosize(ws)

    # ---- Сводка ----
    sm = wb.create_sheet("Сводка")
    sm["A1"] = "Сводка по категориям"
    sm["A1"].font = Font(bold=True, size=14, color="1F4E78")
    sm["A2"] = source_note
    sm["A2"].font = Font(italic=True, color="7F7F7F")

    by_cat: dict[str, list[Product]] = {}
    for p in products:
        by_cat.setdefault(p.category, []).append(p)

    headers = ["Категория", "Товаров", "Средняя цена, £", "Мин. цена, £", "Макс. цена, £", "В наличии"]
    start = 4
    for i, h in enumerate(headers, start=1):
        sm.cell(row=start, column=i, value=h)
    _style_header(sm, start, len(headers))
    r = start
    for cat, items in sorted(by_cat.items(), key=lambda kv: -len(kv[1])):
        r += 1
        prices = [p.price for p in items]
        values = [cat, len(items), round(sum(prices) / len(prices), 2), min(prices), max(prices),
                  sum(1 for p in items if p.in_stock)]
        for i, v in enumerate(values, start=1):
            sm.cell(row=r, column=i, value=v)
            if i in (3, 4, 5):
                sm.cell(row=r, column=i).number_format = "#,##0.00"
    if by_cat:
        r += 1
        prices = [p.price for p in products]
        totals = ["Итого", len(products), round(sum(prices) / len(prices), 2), min(prices), max(prices),
                  sum(1 for p in products if p.in_stock)]
        for i, v in enumerate(totals, start=1):
            c = sm.cell(row=r, column=i, value=v)
            c.font = Font(bold=True)
            c.border = Border(top=Side(style="medium", color="1F4E78"))
            if i in (3, 4, 5):
                c.number_format = "#,##0.00"

        chart = BarChart()
        chart.type = "col"
        chart.title = "Средняя цена по категориям, £"
        chart.y_axis.title = "£"
        chart.legend = None
        data = Reference(sm, min_col=3, min_row=start, max_row=r - 1)
        cats = Reference(sm, min_col=1, min_row=start + 1, max_row=r - 1)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.height, chart.width = 8, 18
        chart.y_axis.scaling.min = 0
        chart.y_axis.scaling.max = 60
        sm.add_chart(chart, "H4")
    _autosize(sm)
    sm.column_dimensions["A"].width = 26

    wb.save(path)
    log.info("Excel сохранён: %s (листов: %d)", path, len(wb.sheetnames))


def save_google_sheet(products: list[Product], sheet_id: str, credentials: Path,
                      worksheet: str = "Товары") -> None:
    """Выгрузка в Google Таблицу через сервисный аккаунт (gspread).

    Нужен JSON-ключ сервисного аккаунта; таблицу надо открыть для его e-mail.
    """
    import gspread  # импорт здесь, чтобы без Google-выгрузки пакет был не нужен

    gc = gspread.service_account(filename=str(credentials))
    sh = gc.open_by_key(sheet_id)
    try:
        ws = sh.worksheet(worksheet)
        ws.clear()
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(worksheet, rows=len(products) + 10, cols=len(COLUMNS))
    names = [f.name for f in fields(Product)]
    rows = [list(COLUMNS.values())] + [[_cell_value(asdict(p)[n]) for n in names] for p in products]
    ws.update(rows, value_input_option="USER_ENTERED")
    ws.format("A1:I1", {"textFormat": {"bold": True}})
    ws.freeze(rows=1)
    log.info("Google Таблица обновлена: лист «%s», строк %d", worksheet, len(products))


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description="Парсер товаров и цен books.toscrape.com (демо) с выгрузкой в Excel.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    p.add_argument("-c", "--category", action="append",
                   help="категория (можно указать несколько раз). Без параметра — весь каталог")
    p.add_argument("--list-categories", action="store_true", help="показать список категорий и выйти")
    p.add_argument("-p", "--max-pages", type=int, default=None, help="максимум страниц на категорию")
    p.add_argument("-n", "--limit", type=int, default=None, help="максимум товаров всего")
    p.add_argument("--details", action="store_true", help="заходить на страницу товара (остаток, артикул)")
    p.add_argument("--max-price", type=float, default=None, help="оставить товары не дороже указанной цены")
    p.add_argument("--min-rating", type=int, choices=range(1, 6), default=None, help="минимальный рейтинг")
    p.add_argument("--in-stock", action="store_true", help="только товары в наличии")
    p.add_argument("-d", "--delay", type=float, default=1.0, help="пауза между запросами, сек")
    p.add_argument("-o", "--output", type=Path, default=Path("output/books.xlsx"), help="файл Excel")
    p.add_argument("--csv", type=Path, default=None, help="дополнительно сохранить CSV")
    p.add_argument("--gsheet", default=None, help="ID Google Таблицы для выгрузки")
    p.add_argument("--gsheet-credentials", type=Path, default=None, help="JSON-ключ сервисного аккаунта Google")
    p.add_argument("-v", "--verbose", action="store_true", help="подробный лог")
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    logging.basicConfig(level=logging.DEBUG if args.verbose else logging.INFO,
                        format="%(asctime)s  %(levelname)-7s %(message)s", datefmt="%H:%M:%S")
    client = PoliteClient(delay=args.delay)

    if args.list_categories:
        for name in list_categories(client):
            print(name)
        return 0

    started = time.monotonic()
    products = scrape(client, args.category, args.max_pages, args.details, args.limit)
    if not products:
        log.error("Ничего не собрано.")
        return 1
    before = len(products)
    products = apply_filters(products, args.max_price, args.min_rating, args.in_stock)
    log.info("Собрано товаров: %d, после фильтров: %d, запросов к сайту: %d, время: %.1f с",
             before, len(products), client.requests_made, time.monotonic() - started)

    note = "Демо-проект. Источник: books.toscrape.com — учебная песочница для парсинга, цены вымышленные."
    save_excel(products, args.output, note)
    if args.csv:
        save_csv(products, args.csv)
    if args.gsheet:
        if not args.gsheet_credentials:
            log.error("Для Google Таблицы укажите --gsheet-credentials путь/к/ключу.json")
            return 2
        save_google_sheet(products, args.gsheet, args.gsheet_credentials)
    return 0


if __name__ == "__main__":
    sys.exit(main())
