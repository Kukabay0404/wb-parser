from __future__ import annotations

import json
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Any

import requests
from openpyxl import Workbook


SEARCH_QUERY = "пальто из натуральной шерсти"
FULL_CATALOG_PATH = Path("full_catalog.xlsx")
FILTERED_CATALOG_PATH = Path("filtered_catalog.xlsx")

SEARCH_URL = "https://search.wb.ru/exactmatch/ru/common/v4/search"
CATALOG_URL_TEMPLATE = "https://www.wildberries.ru/catalog/{article}/detail.aspx"
SELLER_URL_TEMPLATE = "https://www.wildberries.ru/seller/{seller_id}"

REQUEST_HEADERS = {
    "User-Agent": "Mozilla/5.0",
    "Accept": "application/json,text/plain,*/*",
    "Referer": "https://www.wildberries.ru/",
}

SEARCH_DESTINATION = -1257786
SEARCH_CURRENCY = "rub"
SEARCH_PAGE_SIZE = 100
MAX_SEARCH_PAGES = 100
REQUEST_TIMEOUT = 20
DETAIL_TIMEOUT = 10
MAX_RETRIES = 6
DETAIL_WORKERS = 8
COUNTRY_NAME = "Россия"
COUNTRY_FIELD_NAME = "Страна производства"

XLSX_HEADERS = [
    "Ссылка на товар",
    "Артикул",
    "Название",
    "Цена",
    "Описание",
    "Ссылки на изображения",
    "Характеристики",
    "Название селлера",
    "Ссылка на селлера",
    "Размеры",
    "Остатки",
    "Рейтинг",
    "Количество отзывов",
    "Страна производства",
]

BASKET_HOST_CACHE: dict[int, str] = {}


def create_session() -> requests.Session:
    session = requests.Session()
    session.headers.update(REQUEST_HEADERS)
    return session


def fetch_json(
    session: requests.Session,
    url: str,
    *,
    params: dict[str, Any] | None = None,
    timeout: int = REQUEST_TIMEOUT,
    retries: int = MAX_RETRIES,
) -> dict[str, Any]:
    last_error: Exception | None = None

    for attempt in range(1, retries + 1):
        try:
            response = session.get(url, params=params, timeout=timeout)
            if response.status_code == 429:
                time.sleep(attempt * 2)
                continue

            response.raise_for_status()
            return response.json()
        except (requests.RequestException, ValueError) as exc:
            last_error = exc
            if attempt < retries:
                time.sleep(attempt)

    raise RuntimeError(f"Failed to fetch JSON from {url}") from last_error


def build_search_params(query: str, page: int) -> dict[str, Any]:
    return {
        "appType": 1,
        "curr": SEARCH_CURRENCY,
        "dest": SEARCH_DESTINATION,
        "query": query,
        "resultset": "catalog",
        "sort": "popular",
        "spp": 30,
        "page": page,
    }


def search_page(session: requests.Session, query: str, page: int) -> list[dict[str, Any]]:
    payload = fetch_json(session, SEARCH_URL, params=build_search_params(query, page))
    return payload.get("products", [])[:SEARCH_PAGE_SIZE]


def collect_search_products(session: requests.Session, query: str) -> list[dict[str, Any]]:
    products: list[dict[str, Any]] = []
    seen_articles: set[int] = set()

    for page in range(1, MAX_SEARCH_PAGES + 1):
        page_items = search_page(session, query, page)
        if not page_items:
            break

        new_items = 0
        for item in page_items:
            article = item.get("id")
            if not isinstance(article, int) or article in seen_articles:
                continue

            seen_articles.add(article)
            products.append(item)
            new_items += 1

        if new_items == 0:
            break

        time.sleep(0.3)

    return products


def extract_price(product: dict[str, Any]) -> float | None:
    prices: list[float] = []

    for size in product.get("sizes", []):
        price_info = size.get("price") or {}
        raw_price = price_info.get("product")
        if isinstance(raw_price, (int, float)):
            prices.append(raw_price / 100)

    return min(prices) if prices else None


def extract_rating(product: dict[str, Any]) -> float | None:
    rating = product.get("reviewRating") or product.get("rating")
    return float(rating) if isinstance(rating, (int, float)) else None


def build_sizes(product: dict[str, Any]) -> str:
    labels: list[str] = []
    seen: set[str] = set()

    for size in product.get("sizes", []):
        name = str(size.get("name") or "").strip()
        original_name = str(size.get("origName") or "").strip()

        if name and original_name and name != original_name:
            label = f"{name} ({original_name})"
        else:
            label = name or original_name

        if label and label not in seen:
            seen.add(label)
            labels.append(label)

    return ", ".join(labels)


def build_characteristics(card: dict[str, Any]) -> dict[str, list[dict[str, str | None]]]:
    result: dict[str, list[dict[str, str | None]]] = {}

    for group in card.get("grouped_options") or []:
        group_name = group.get("group_name") or "Other"
        options = []

        for option in group.get("options", []):
            options.append(
                {
                    "name": option.get("name"),
                    "value": option.get("value"),
                }
            )

        result[group_name] = options

    return result


def extract_country(characteristics: dict[str, list[dict[str, str | None]]]) -> str | None:
    for options in characteristics.values():
        for option in options:
            if option.get("name") == COUNTRY_FIELD_NAME:
                return option.get("value")
    return None


def find_basket_host(session: requests.Session, article: int) -> str:
    volume = article // 100000
    part = article // 1000

    cached_host = BASKET_HOST_CACHE.get(volume)
    if cached_host:
        cached_url = f"{cached_host}/vol{volume}/part{part}/{article}/info/ru/card.json"
        try:
            response = session.get(cached_url, timeout=DETAIL_TIMEOUT)
            if response.status_code == 200:
                return cached_host
        except requests.RequestException:
            pass

    for basket_number in range(1, 101):
        basket_host = f"https://basket-{basket_number:02d}.wbbasket.ru"
        card_url = f"{basket_host}/vol{volume}/part{part}/{article}/info/ru/card.json"

        try:
            response = session.get(card_url, timeout=DETAIL_TIMEOUT)
            if response.status_code == 200:
                BASKET_HOST_CACHE[volume] = basket_host
                return basket_host
        except requests.RequestException:
            continue

    raise RuntimeError(f"Basket host not found for article {article}")


def fetch_card(session: requests.Session, article: int) -> tuple[dict[str, Any], str]:
    basket_host = find_basket_host(session, article)
    volume = article // 100000
    part = article // 1000
    card_url = f"{basket_host}/vol{volume}/part{part}/{article}/info/ru/card.json"
    card = fetch_json(session, card_url, timeout=DETAIL_TIMEOUT)
    return card, basket_host


def build_images(article: int, basket_host: str, photo_count: int) -> str:
    volume = article // 100000
    part = article // 1000
    images = [
        f"{basket_host}/vol{volume}/part{part}/{article}/images/big/{index}.webp"
        for index in range(1, photo_count + 1)
    ]
    return ", ".join(images)


def build_product_row(session: requests.Session, product: dict[str, Any]) -> dict[str, Any]:
    article = product["id"]
    seller_id = product.get("supplierId")

    try:
        card, basket_host = fetch_card(session, article)
    except RuntimeError:
        card = {}
        basket_host = ""

    characteristics = build_characteristics(card)
    photo_count = (card.get("media") or {}).get("photo_count", 0)

    return {
        "link": CATALOG_URL_TEMPLATE.format(article=article),
        "article": article,
        "name": card.get("imt_name") or product.get("name"),
        "price": extract_price(product),
        "description": card.get("description"),
        "images": build_images(article, basket_host, photo_count) if basket_host else "",
        "characteristics": characteristics,
        "seller_name": product.get("supplier"),
        "seller_link": SELLER_URL_TEMPLATE.format(seller_id=seller_id) if seller_id else None,
        "sizes": build_sizes(product),
        "total_stock": product.get("totalQuantity"),
        "rating": extract_rating(product),
        "feedbacks": product.get("feedbacks"),
        "country": extract_country(characteristics),
    }


def build_product_row_in_worker(product: dict[str, Any]) -> dict[str, Any]:
    session = create_session()
    return build_product_row(session, product)


def collect_full_catalog(query: str) -> list[dict[str, Any]]:
    session = create_session()
    search_products = collect_search_products(session, query)

    rows: list[dict[str, Any]] = []
    with ThreadPoolExecutor(max_workers=DETAIL_WORKERS) as executor:
        futures = [executor.submit(build_product_row_in_worker, product) for product in search_products]
        for future in as_completed(futures):
            rows.append(future.result())

    rows.sort(key=lambda item: item["article"])
    return rows


def matches_filtered_requirements(row: dict[str, Any]) -> bool:
    price = row.get("price")
    rating = row.get("rating")
    country = row.get("country")

    if not isinstance(price, (int, float)):
        return False
    if not isinstance(rating, (int, float)):
        return False

    return rating >= 4.5 and price <= 10000 and country == COUNTRY_NAME


def write_xlsx(rows: list[dict[str, Any]], output_path: Path, sheet_title: str) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = sheet_title
    sheet.append(XLSX_HEADERS)

    for row in rows:
        sheet.append(
            [
                row.get("link"),
                row.get("article"),
                row.get("name"),
                row.get("price"),
                row.get("description"),
                row.get("images"),
                json.dumps(row.get("characteristics"), ensure_ascii=False),
                row.get("seller_name"),
                row.get("seller_link"),
                row.get("sizes"),
                row.get("total_stock"),
                row.get("rating"),
                row.get("feedbacks"),
                row.get("country"),
            ]
        )

    workbook.save(output_path)


def main() -> None:
    full_catalog = collect_full_catalog(SEARCH_QUERY)
    filtered_catalog = [row for row in full_catalog if matches_filtered_requirements(row)]

    write_xlsx(full_catalog, FULL_CATALOG_PATH, "Full catalog")
    write_xlsx(filtered_catalog, FILTERED_CATALOG_PATH, "Filtered catalog")

    print(f"Query: {SEARCH_QUERY}")
    print(f"Full catalog items: {len(full_catalog)}")
    print(f"Filtered catalog items: {len(filtered_catalog)}")
    print(f"Saved: {FULL_CATALOG_PATH}")
    print(f"Saved: {FILTERED_CATALOG_PATH}")


if __name__ == "__main__":
    main()
