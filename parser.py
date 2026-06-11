import requests
import openpyxl
import time
import json
import sys
from datetime import datetime
from dataclasses import dataclass, asdict
from openpyxl.styles import Font, PatternFill, Alignment
import browser_cookie3

COOKIES_AVAILABLE = True

CONFIG = {
    "dest": "123585586",
    "sort": "popular",
    "pages": 10,
    "delay": 1.5,
    "browser": "firefox",
    "output_format": "both",
}

@dataclass
class Product:
    id: int
    name: str
    brand: str
    price_original: int
    price_sale: int
    discount_pct: int
    rating: float
    reviews: int
    supplier: str
    supplier_rating: float
    delivery_days: int
    url: str


def get_cookies() -> dict:
    if not COOKIES_AVAILABLE:
        return {}

    domain = "wildberries.ru"

    try:
        if CONFIG["browser"] == "firefox":
            jar = browser_cookie3.firefox(domain_name=domain)
        elif CONFIG["browser"] == "chrome":
            jar = browser_cookie3.chrome(domain_name=domain)
        elif CONFIG["browser"] == "edge":
            jar = browser_cookie3.edge(domain_name=domain)
        else:
            jar = browser_cookie3.firefox(domain_name=domain)

        cookies = {c.name: c.value for c in jar}
        important = ["_wbauid", "wbx-validation-key", "BasketUID", "xcid"]
        found = [k for k in important if k in cookies]

        if found:
            print(f"✅ Куки получены из {CONFIG['browser']}: найдено {len(cookies)} штук")
        else:
            print(f"⚠ Куки получены, но важные (_wbauid и др.) не найдены.")

        return cookies

    except Exception as e:
        print(f"⚠ Не удалось получить куки: {e}")
        print("  Попробуй: 1) закрой браузер  2) запусти снова")
        return {}


def get_headers() -> dict:
    return {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/124.0.0.0 Safari/537.36"
        ),
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "ru-RU,ru;q=0.9",
        "Referer": "https://www.wildberries.ru/catalog/0/search.aspx",
        "Origin": "https://www.wildberries.ru",
        "x-spa-version": "9.3.163",
        "Connection": "keep-alive",
    }


def fetch_page(session, query, page, cookies):
    url = "https://www.wildberries.ru/__internal/search/exactmatch/ru/common/v18/search"

    params = {
        "query": query,
        "resultset": "catalog",
        "appType": "1",
        "curr": "rub",
        "dest": CONFIG["dest"],
        "lang": "ru",
        "locale": "ru",
        "sort": CONFIG["sort"],
        "spp": "30",
        "suppressSpellcheck": "false",
        "uclusters": "2",
        "mdg": "100",
        "page": page,
    }

    try:
        resp = session.get(url, params=params, cookies=cookies, timeout=15, stream=False)
        print(f"  Страница {page}: статус {resp.status_code}", end="")

        if resp.status_code != 200:
            return []
        data = resp.json()
        items = data.get("products", [])
        if not items:
            items = data.get("data", {}).get("products", [])
        print(f"  Товаров: {len(items)}")
        return items

    except Exception as e:
        print(f"\n  Ошибка: {e}")
        return []


def parse_product(item: dict) -> Product | None:
    try:
        price_basic = 0
        price_sale = 0
        delivery = 0

        sizes = item.get("sizes", [])
        if sizes:
            best_size = sizes[0]
            for size in sizes:
                p = size.get("price", {})
                if p.get("product", 0) > 0:
                    best_size = size
                    break

            price_info = best_size.get("price", {})
            price_basic = price_info.get("basic", 0) // 100
            price_sale  = price_info.get("product", 0) // 100
            delivery    = best_size.get("time2", 0)

        if not price_basic:
            price_basic = item.get("priceU", 0) // 100
        if not price_sale:
            price_sale = item.get("salePriceU", 0) // 100

        discount = 0
        if price_basic > 0 and price_sale > 0:
            discount = round((1 - price_sale / price_basic) * 100)

        return Product(
            id=item.get("id", 0),
            name=item.get("name", ""),
            brand=item.get("brand", ""),
            price_original=price_basic,
            price_sale=price_sale,
            discount_pct=discount,
            rating=item.get("reviewRating", 0.0),
            reviews=item.get("feedbacks", 0),
            supplier=item.get("supplier", ""),
            supplier_rating=item.get("supplierRating", 0.0),
            delivery_days=delivery,
            url=f"https://www.wildberries.ru/catalog/{item.get('id', 0)}/detail.aspx",
        )

    except Exception as e:
        print(f"  ⚠ Ошибка парсинга товара {item.get('id')}: {e}")
        return None


def parse_wb(query: str) -> list[Product]:
    print(f"\nПарсим WB по запросу: «{query}»")
    print(f"   Страниц: {CONFIG['pages']} | Сортировка: {CONFIG['sort']}\n")

    cookies = get_cookies()
    session = requests.Session()
    session.headers.update(get_headers())

    products = []

    for page in range(1, CONFIG["pages"] + 1):
        items = fetch_page(session, query, page, cookies)

        if not items:
            break

        for item in items:
            product = parse_product(item)
            if product:
                products.append(product)

        time.sleep(CONFIG["delay"])

    print(f"\n Итого собрано: {len(products)} товаров")
    return products


def save_excel(products: list[Product], filename: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Товары WB"

    # Заголовки
    headers = [
        "ID", "Название", "Бренд",
        "Цена (до скидки)", "Цена (со скидкой)", "Скидка %",
        "Рейтинг", "Отзывы",
        "Продавец", "Рейтинг продавца",
        "Срок доставки (дней)", "Ссылка"
    ]


    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4472C4")

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    for row, p in enumerate(products, 2):
        values = [
            p.id, p.name, p.brand,
            p.price_original, p.price_sale, p.discount_pct,
            p.rating, p.reviews,
            p.supplier, p.supplier_rating,
            p.delivery_days, p.url
        ]
        for col, val in enumerate(values, 1):
            ws.cell(row=row, column=col, value=val)

    col_widths = [12, 45, 20, 18, 18, 12, 10, 10, 25, 18, 18, 55]
    for col, width in enumerate(col_widths, 1):
        ws.column_dimensions[
            openpyxl.utils.get_column_letter(col)
        ].width = width

    ws.auto_filter.ref = ws.dimensions

    wb.save(filename)
    print(f"Excel сохранён: {filename}")


def save_json(products: list[Product], filename: str):
    data = [asdict(p) for p in products]
    with open(filename, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f"JSON сохранён: {filename}")


def main():
    query = input("\nВведи поисковый запрос: ").strip()
    if not query:
        print("Запрос не может быть пустым.")
        sys.exit(1)

    products = parse_wb(query)

    if not products:
        print("Товары не найдены.")

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_query = query.replace(" ", "_").lower()[:30]
    base_name = f"wb_{safe_query}_{timestamp}"

    if CONFIG["output_format"] in ("excel", "both"):
        save_excel(products, f"{base_name}.xlsx")

    if CONFIG["output_format"] in ("json", "both"):
        save_json(products, f"{base_name}.json")

    prices = [p.price_sale for p in products if p.price_sale > 0]
    if prices:
        print(f"\nСтатистика по «{query}»:")
        print(f"   Товаров:       {len(products)}")
        print(f"   Мин. цена:     {min(prices):,} ₽")
        print(f"   Макс. цена:    {max(prices):,} ₽")
        print(f"   Средняя цена:  {sum(prices) // len(prices):,} ₽")
        top = sorted(products, key=lambda x: x.reviews, reverse=True)[:3]
        print(f"\nТоп-3 по отзывам:")
        for i, p in enumerate(top, 1):
            print(f"   {i}. {p.name[:40]} — {p.reviews} отзывов, {p.price_sale:,} ₽")


if __name__ == "__main__":
    main()