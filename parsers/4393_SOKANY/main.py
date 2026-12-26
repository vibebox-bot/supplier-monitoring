
import os
import re
import sys
import time
import uuid
import base64
import requests

from datetime import datetime
from zoneinfo import ZoneInfo
from urllib.parse import urljoin, urlparse, urlunparse, parse_qs

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter


# ==========================================================
# НАСТРОЙКИ
# ==========================================================

SUPPLIER = "4393_SOKANY"
BASE_URL = "https://flipmart.com.ua/"
OUTPUT_DIR = os.path.join("output", SUPPLIER)
FILE_PATH = os.path.join(OUTPUT_DIR, f"{SUPPLIER}_LIVE.xlsx")

GOOGLE_SCRIPT_URL = os.getenv("GOOGLE_SCRIPT_URL", "").strip()
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY", "").strip()

BATCH_SIZE = 200
REQUEST_DELAY = 0.2
TIMEOUT = 40

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "ru-RU,ru;q=0.9,uk;q=0.8,en;q=0.7",
}

session = requests.Session()
session.headers.update(HEADERS)


# ==========================================================
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# ==========================================================

def clean_text(value):
    if not value:
        return ""
    return re.sub(r"\s+", " ", value).strip()


def normalize_url(url):
    if not url:
        return ""

    absolute = urljoin(BASE_URL, url)
    parsed = urlparse(absolute)

    return urlunparse((
        parsed.scheme,
        parsed.netloc,
        parsed.path,
        parsed.params,
        parsed.query,
        ""
    ))


def get_page(url):
    try:
        response = session.get(url, timeout=TIMEOUT)
        response.raise_for_status()
        response.encoding = response.apparent_encoding or "utf-8"
        return BeautifulSoup(response.text, "html.parser")

    except requests.RequestException as error:
        print(f"  ⚠️ Ошибка загрузки страницы: {url}")
        print(f"     {error}")
        return None


def parse_price(value):
    if not value:
        return ""

    value = value.replace("\xa0", " ")
    value = value.replace(",", ".")

    match = re.search(r"\d+(?:\.\d+)?", value)

    if not match:
        return ""

    try:
        return round(float(match.group()), 2)
    except (ValueError, TypeError):
        return ""


def unique_product_url(url):
    """
    Для идентификации товара используем URL.
    Параметры product_id сохраняются.
    """
    return normalize_url(url)


# ==========================================================
# ПОЛУЧЕНИЕ КАТЕГОРИЙ
# ==========================================================


def get_categories():
    print("\n📂 Загружаем карту сайта...")

    sitemap_url = (
        BASE_URL
        + "index.php?route=information/sitemap"
    )

    soup = get_page(sitemap_url)

    if not soup:
        raise RuntimeError(
            "Не удалось загрузить карту сайта."
        )

    heading = soup.find(
        "h1",
        string=lambda value: value and "Карта сайта" in value
    )

    if not heading:
        raise RuntimeError(
            "На странице не найдена карта сайта."
        )

    sitemap_row = heading.find_next("div", class_="row")

    if not sitemap_row:
        raise RuntimeError(
            "Не найден блок со списком карты сайта."
        )

    categories = {}

    for link in sitemap_row.select(
        'a[href*="route=product/category"]'
    ):
        href = link.get("href")

        if not href:
            continue

        url = normalize_url(href)
        name = clean_text(link.get_text(" ", strip=True))

        if not name:
            continue

        categories[url] = name

    if not categories:
        raise RuntimeError(
            "В карте сайта не найдены категории товаров."
        )

    print(
        f"✅ Найдено уникальных категорий: "
        f"{len(categories)}"
    )

    for index, (url, name) in enumerate(
        categories.items(),
        start=1
    ):
        print(f"  {index}. {name}")

    return list(categories.items())



# ==========================================================
# ПОЛУЧЕНИЕ ТОВАРОВ ИЗ КАТЕГОРИЙ
# ==========================================================

def get_product_links(category_url, category_name):
    print(f"\n📁 Категория: {category_name}")

    page_queue = [category_url]
    visited_pages = set()
    product_links = set()

    while page_queue:
        page_url = page_queue.pop(0)

        if page_url in visited_pages:
            continue

        visited_pages.add(page_url)

        soup = get_page(page_url)

        if not soup:
            continue

        cards = soup.select(".product-block-inner")

        print(
            f"  📄 Страница {len(visited_pages)}: "
            f"карточек найдено {len(cards)}"
        )

        for card in cards:
            link = card.select_one(".image a")

            if not link:
                link = card.select_one(".caption h4 a")

            if not link:
                continue

            href = link.get("href")

            if not href:
                continue

            product_url = normalize_url(href)

            if "route=product/product" in product_url:
                product_links.add(product_url)

        # Собираем все страницы пагинации
        for link in soup.select("ul.pagination li a"):
            href = link.get("href")

            if not href:
                continue

            next_url = normalize_url(href)

            if next_url not in visited_pages and next_url not in page_queue:
                page_queue.append(next_url)

        time.sleep(REQUEST_DELAY)

    print(f"  ✅ Товаров найдено: {len(product_links)}")

    return product_links


# ==========================================================
# ПОЛУЧЕНИЕ АРТИКУЛА ИЗ ХАРАКТЕРИСТИК
# ==========================================================

def get_product_specifications(soup):
    sku = ""
    model = ""
    brand = ""

    specs = soup.select_one(".fm-pd-specs-mini")

    if not specs:
        return sku, model, brand

    for row in specs.find_all("div", recursive=False):
        label = row.find("span")

        if not label:
            continue

        label_text = clean_text(label.get_text(" ", strip=True)).lower()

        value_element = row.find(["strong", "a"])

        if not value_element:
            continue

        value = clean_text(value_element.get_text(" ", strip=True))

        if label_text.startswith("sku"):
            sku = value

        elif label_text.startswith("модель"):
            model = value

        elif label_text.startswith("бренд"):
            brand = value

    return sku, model, brand


# ==========================================================
# ПАРСИНГ ОДНОГО ТОВАРА
# ==========================================================

def parse_product(url):
    soup = get_page(url)

    if not soup:
        return None

    title_element = soup.select_one("h1")

    if not title_element:
        return None

    title = clean_text(title_element.get_text(" ", strip=True))

    sku, model, brand = get_product_specifications(soup)

    # Сначала SKU, если его нет — модель
    article = sku or model

    price_element = soup.select_one(".fm-pd-price.product-price")

    if not price_element:
        price_element = soup.select_one(".fm-pd-price")

    price = ""

    if price_element:
        price = parse_price(price_element.get_text(" ", strip=True))

    stock_element = soup.select_one(".fm-pd-specs-mini .fm-p-stock")

    if not stock_element:
        stock_element = soup.select_one(".fm-p-stock")

    availability = ""

    if stock_element:
        availability = clean_text(
            stock_element.get_text(" ", strip=True)
        )

    image_element = soup.select_one("#fm-pd-main-img")

    image_url = ""

    if image_element:
        image_url = normalize_url(image_element.get("src", ""))

    product_id = ""

    id_element = soup.select_one('input[name="product_id"]')

    if id_element:
        product_id = id_element.get("value", "")

    if not article:
        print(f"  ⚠️ Нет SKU и модели: {title}")

    return {
        "sku": article,
        "title": title,
        "price": price,
        "currency": "",
        "availability": availability,
        "url": unique_product_url(url),
        "brand": brand,
        "model": model,
        "product_id": product_id,
        "image": image_url,
    }


# ==========================================================
# СОЗДАНИЕ EXCEL
# ==========================================================

def save_excel(products):
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    wb = Workbook()

    # Первый лист — информация о парсинге
    info = wb.active
    info.title = "Информация о парсинге"

    # Второй лист — товары
    ws = wb.create_sheet("Товары")

    now = datetime.now(ZoneInfo("Europe/Kyiv"))

    info.append(["Параметр", "Значение"])
    info.append(["Поставщик", SUPPLIER])
    info.append(["Дата парсинга", now.strftime("%d.%m.%Y")])
    info.append(["Время парсинга", now.strftime("%H:%M:%S")])
    info.append(["Количество товаров", len(products)])

    headers = ["SKU", "TITLE", "PRICE", "STATUS", "URL"]
    ws.append(headers)

    for product in products:
        ws.append([
            product["sku"],
            product["title"],
            product["price"],
            product["availability"],
            product["url"],
        ])

    # Оформление заголовков
    for sheet in (info, ws):
        for cell in sheet[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

    # Ширина колонок информации
    info.column_dimensions["A"].width = 28
    info.column_dimensions["B"].width = 30

    # Ширина колонок товаров
    widths = {
        "A": 22,
        "B": 65,
        "C": 14,
        "D": 22,
        "E": 85,
    }

    for column, width in widths.items():
        ws.column_dimensions[column].width = width

    # Выравнивание данных
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(
                vertical="center",
                wrap_text=False
            )

    # Цена — числовой формат
    for cell in ws["C"][1:]:
        cell.number_format = "0.00"

    # Сохраняем через временный файл
    temp_path = FILE_PATH + ".tmp"

    wb.save(temp_path)
    os.replace(temp_path, FILE_PATH)

    print(f"\n📗 Excel сохранён: {FILE_PATH}")

    return FILE_PATH


# ==========================================================
# GOOGLE SHEETS / GOOGLE DRIVE
# ==========================================================

def send_google_request(payload):
    if not GOOGLE_SCRIPT_URL:
        raise RuntimeError("Не задан GOOGLE_SCRIPT_URL.")

    if not GOOGLE_API_KEY:
        raise RuntimeError("Не задан GOOGLE_API_KEY.")

    payload["api_key"] = GOOGLE_API_KEY

    response = requests.post(
        GOOGLE_SCRIPT_URL,
        json=payload,
        timeout=120
    )

    response.raise_for_status()

    try:
        result = response.json()
    except ValueError:
        raise RuntimeError(
            f"Google Script вернул некорректный ответ: "
            f"{response.text[:500]}"
        )

    if result.get("status") == "error" or result.get("success") is False:
        raise RuntimeError(f"Ошибка Google Script: {result}")

    return result



def upload_excel_to_drive(file_path, products_count):
    print("\n☁️ Загружаем Excel в Google Drive...")

    with open(file_path, "rb") as file:
        encoded_file = base64.b64encode(
            file.read()
        ).decode("utf-8")

    filename = os.path.basename(file_path)

    result = send_google_request({
        "action": "upload_excel",
        "supplier": SUPPLIER,
        "filename": filename,
        "file_base64": encoded_file,
        "products_count": products_count,
    })

    print("✅ Excel отправлен в Google Drive.")

    return result



def send_products_to_google(products):
    print("\n📤 Отправляем товары в Google Sheets...")

    upload_id = str(uuid.uuid4())

    send_google_request({
        "action": "start_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id,
    })

    for start in range(0, len(products), BATCH_SIZE):
        batch = products[start:start + BATCH_SIZE]

        payload_products = []

        for product in batch:
            payload_products.append({
                "sku": product["sku"],
                "title": product["title"],
                "price": product["price"],
                "currency": "",
                "availability": product["availability"],
                "url": product["url"],
            })

        send_google_request({
            "action": "upload_batch",
            "supplier": SUPPLIER,
            "upload_id": upload_id,
            "products": payload_products,
        })

        sent = min(start + len(batch), len(products))

        print(f"  📦 Отправлено: {sent}/{len(products)}")

    send_google_request({
        "action": "finish_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id,
        "expected_count": len(products),
    })

    print("✅ Товары переданы в Google Sheets.")


# ==========================================================
# ОСНОВНОЙ ЗАПУСК
# ==========================================================

def run_parser():
    started = time.time()

    print("=" * 60)
    print("🚀 ПАРСЕР 4393_SOKANY — FLIPMART")
    print("=" * 60)

    try:
        categories = get_categories()

        all_product_links = set()

        # Собираем ссылки на товары из всех категорий
        for index, (category_url, category_name) in enumerate(
            categories,
            start=1
        ):
            print(
                f"\n🔎 CATEGORY {index}/{len(categories)}"
            )

            links = get_product_links(
                category_url,
                category_name
            )

            all_product_links.update(links)

        print("\n" + "=" * 60)
        print(f"🔗 Всего уникальных ссылок: {len(all_product_links)}")
        print("=" * 60)

        products_by_url = {}

        # Открываем каждую карточку товара
        for index, url in enumerate(
            sorted(all_product_links),
            start=1
        ):
            print(
                f"\n[{index}/{len(all_product_links)}] "
                f"Товар: {url}"
            )

            product = parse_product(url)

            if not product:
                print("  ⚠️ Не удалось получить данные товара.")
                continue

            products_by_url[product["url"]] = product

            print(
                f"  ✅ {product['sku']} | "
                f"{product['title']} | "
                f"{product['price']} | "
                f"{product['availability']}"
            )

            time.sleep(REQUEST_DELAY)

        products = list(products_by_url.values())

        if not products:
            raise RuntimeError(
                "Не получено ни одного товара. "
                "Excel и Google Sheets не обновлялись."
            )

        print("\n" + "=" * 60)
        print(f"✅ Уникальных товаров: {len(products)}")
        print("=" * 60)

        # Сначала сохраняем Excel
        file_path = save_excel(products)

        # Затем загружаем Excel в Google Drive
        upload_excel_to_drive(file_path, len(products))

        # После этого отправляем товары в Google Sheets
        send_products_to_google(products)

        elapsed = round(time.time() - started, 2)

        print("\n" + "=" * 60)
        print("🎉 ПАРСИНГ УСПЕШНО ЗАВЕРШЁН")
        print(f"📦 Товаров: {len(products)}")
        print(f"⏱ Время выполнения: {elapsed} сек.")
        print(f"📗 Excel: {file_path}")
        print("=" * 60)

    except Exception as error:
        print("\n" + "=" * 60)
        print("❌ ОШИБКА ПАРСЕРА")
        print(str(error))
        print("=" * 60)
        raise


if __name__ == "__main__":
    run_parser()
