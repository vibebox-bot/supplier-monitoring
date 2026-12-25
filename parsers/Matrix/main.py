
import os
import re
import time
import uuid
import base64
import threading
import requests

from datetime import datetime
from zoneinfo import ZoneInfo
from urllib.parse import urljoin
from concurrent.futures import ThreadPoolExecutor, as_completed
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment


SUPPLIER = "Matrix"
BASE = "https://matrix7km.com"
BASE_UA = BASE + "/ua"

EMAIL = os.getenv("MATRIX_EMAIL", "")
PASSWORD = os.getenv("MATRIX_PASSWORD", "")

GOOGLE_SCRIPT_URL = os.getenv("GOOGLE_SCRIPT_URL", "")
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY", "")

CATEGORY_LIMIT = None
MAX_WORKERS = 5

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 Chrome/131.0 Safari/537.36"
    )
}

thread_local = threading.local()
main_session = requests.Session()
main_session.headers.update(HEADERS)


def clean(value):
    return re.sub(r"\s+", " ", str(value or "")).strip()


def get_session():
    if not hasattr(thread_local, "session"):
        session = requests.Session()
        session.headers.update(HEADERS)

        for cookie in main_session.cookies:
            session.cookies.set_cookie(cookie)

        thread_local.session = session

    return thread_local.session


# =========================
# LOGIN
# =========================

def login():

    if not EMAIL or not PASSWORD:
        raise Exception("Не заданы MATRIX_EMAIL или MATRIX_PASSWORD")

    print("🔐 Авторизация Matrix...")

    main_session.get(
        BASE_UA + "/index.php?route=account/login",
        timeout=30
    )

    response = main_session.post(
        BASE_UA + "/index.php?route=account/login",
        data={
            "email": EMAIL,
            "password": PASSWORD
        },
        headers={
            "Referer": BASE_UA + "/index.php?route=account/login"
        },
        timeout=30,
        allow_redirects=True
    )

    print("LOGIN:", response.status_code)

    check = main_session.get(
        BASE_UA + "/index.php?route=account/account",
        timeout=30
    )

    if "Вихід" not in check.text and "Особистий кабінет" not in check.text:
        raise Exception("Не удалось авторизоваться на Matrix")

    print("✅ LOGIN OK")


# =========================
# USD
# =========================

def switch_currency():

    print("💲 Переключаем валюту на USD...")

    response = main_session.post(
        BASE_UA + "/index.php?route=common/currency/currency",
        data={
            "code": "USD",
            "redirect": BASE_UA
        },
        headers={
            "Referer": BASE_UA
        },
        timeout=30,
        allow_redirects=True
    )

    response.raise_for_status()

    soup = BeautifulSoup(response.text, "html.parser")

    active = soup.select_one(
        "#additional-currency button.currency-select.active"
    )

    if active and active.get("name") == "USD":
        print("✅ Валюта USD активна")
    else:
        print("⚠️ Не удалось подтвердить валюту на главной странице")


# =========================
# HTTP
# =========================

def get_soup(url, session=None):

    if session is None:
        session = main_session

    for attempt in range(3):
        try:
            response = session.get(url, timeout=30)

            if response.status_code == 200:
                return BeautifulSoup(response.text, "html.parser")

            if response.status_code == 404:
                return None

            print(f"⚠️ HTTP {response.status_code}: {url}")

        except Exception as e:
            print(f"⚠️ Ошибка загрузки: {e}")

        time.sleep(1)

    return None


# =========================
# CATEGORIES
# =========================

def get_categories():

    print("📂 Загружаем каталог...")

    soup = get_soup(BASE_UA)

    if not soup:
        raise Exception("Не удалось открыть каталог Matrix")

    menu = soup.select_one("nav.ds-menu-catalog-inner")

    if not menu:
        raise Exception("Меню каталога не найдено")

    top_ul = menu.find("ul")

    if not top_ul:
        raise Exception("Список категорий не найден")

    categories = []
    seen = set()

    for li in top_ul.find_all("li", recursive=False):

        link = li.find(
            "a",
            class_="ds-menu-maincategories-item-title"
        )

        if not link:
            continue

        href = link.get("href", "").strip()

        if not href:
            continue

        url = urljoin(BASE_UA + "/", href)

        if url in seen:
            continue

        seen.add(url)

        categories.append({
            "name": clean(link.get_text()),
            "url": url
        })

    if CATEGORY_LIMIT:
        categories = categories[:CATEGORY_LIMIT]

    print(f"📂 Найдено категорий: {len(categories)}")

    return categories


# =========================
# CATEGORY PAGES
# =========================

def get_category_links(category):

    result = []
    seen = set()
    page = 1

    while True:

        separator = "&" if "?" in category["url"] else "?"
        url = (
            category["url"]
            if page == 1
            else f"{category['url']}{separator}page={page}"
        )

        soup = get_soup(url)

        if not soup:
            break

        products = soup.select(
            ".content-block .ds-module-title"
        )

        if not products:
            break

        added = 0

        for link in products:

            href = link.get("href", "").strip()

            if not href:
                continue

            product_url = urljoin(url, href)

            if product_url in seen:
                continue

            seen.add(product_url)
            result.append(product_url)
            added += 1

        print(
            f"   📄 {category['name']}: "
            f"страница {page}, найдено {added}"
        )

        if added == 0:
            break

        page += 1
        time.sleep(0.1)

    return result


# =========================
# PRODUCT
# =========================

def parse_product(url):

    result = {
        "sku": "",
        "title": "",
        "price": "",
        "currency": "USD",
        "availability": "Неизвестно",
        "url": url
    }

    try:

        session = get_session()
        soup = get_soup(url, session)

        if not soup:
            print(f"⚠️ Страница недоступна: {url}")
            return result

        # Название
        h1 = soup.select_one("h1")

        if h1:
            result["title"] = clean(h1.get_text())

        # Артикул
        for span in soup.select("span"):

            txt = clean(span.get_text())

            if "Код товару" in txt:

                code = span.select_one(".light-text")

                if code:
                    result["sku"] = clean(code.get_text())

                break

        # Цена в USD
        price_el = soup.select_one(
            ".ds-product-main-price .ds-price-new"
        )

        if price_el:

            price_text = clean(price_el.get_text())

            match = re.search(
                r"(\d[\d\s\u00a0]*(?:[.,]\d{1,2})?)",
                price_text
            )

            if match:
                result["price"] = re.sub(
                    r"[\s\u00a0]",
                    "",
                    match.group(1)
                ).replace(",", ".")

        if not result["price"]:
            print(f"⚠️ {result['sku']}: цена не найдена")

        # Наличие
        sold = soup.select_one(
            ".ds-product-stickers .ds-module-sticker_sold"
        )

        notify = soup.select_one(
            ".ds-stock-notifier-btn"
        )

        stock = soup.select_one(
            ".stock-layer-over-image.ds-product-main-stock"
        )

        cart = soup.select_one("#button-cart")

        if sold or notify:
            result["availability"] = "Нет в наличии"

        elif stock and cart:
            result["availability"] = "В наличии"

        else:
            result["availability"] = "Неизвестно"
            print(f"⚠️ {result['sku']}: наличие не определено")

    except Exception as e:
        print(f"❌ Ошибка товара {url}: {e}")

    return result


# =========================
# GOOGLE SCRIPT
# =========================

def send_google_request(data):

    data["api_key"] = GOOGLE_API_KEY

    response = requests.post(
        GOOGLE_SCRIPT_URL,
        json=data,
        timeout=120
    )

    response.raise_for_status()

    try:
        result = response.json()
    except Exception:
        raise Exception("Google Script вернул некорректный ответ")

    if not result.get("success"):
        raise Exception(str(result))

    return result


def upload_to_google(products):

    upload_id = str(uuid.uuid4())

    print("☁️ Начинаем передачу в Google Таблицу...")

    send_google_request({
        "action": "start_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id
    })

    batch_size = 200

    for start in range(0, len(products), batch_size):

        batch = products[start:start + batch_size]

        send_google_request({
            "action": "upload_batch",
            "supplier": SUPPLIER,
            "upload_id": upload_id,
            "products": batch
        })

        print(
            f"☁️ Передано: "
            f"{min(start + len(batch), len(products))}/{len(products)}"
        )

    send_google_request({
        "action": "finish_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id,
        "expected_count": len(products)
    })

    print("✅ Данные переданы в Google Таблицу")


# =========================
# EXCEL
# =========================

def save_excel(products):

    os.makedirs("output", exist_ok=True)

    now = datetime.now(ZoneInfo("Europe/Kyiv"))

    filename = f"Matrix_{now.strftime('%Y-%m-%d_%H-%M-%S')}.xlsx"
    filepath = os.path.join("output", filename)

    wb = Workbook()

    # =========================
    # ИНФОРМАЦИЯ О ПАРСИНГЕ
    # =========================

    info = wb.active
    info.title = "Информация о парсинге"

    info.append(["Параметр", "Значение"])
    info.append(["Поставщик", SUPPLIER])
    info.append(["Дата парсинга", now.strftime("%d.%m.%Y")])
    info.append(["Время парсинга", now.strftime("%H:%M:%S")])
    info.append(["Количество товаров", len(products)])
    info.append(["Валюта", "USD"])

    info.column_dimensions["A"].width = 25
    info.column_dimensions["B"].width = 30

    for cell in info[1]:
        cell.font = Font(bold=True)

    # =========================
    # ТОВАРЫ
    # =========================

    ws = wb.create_sheet("Товары")

    ws.append([
        "Артикул",
        "Название",
        "Цена",
        "Валюта",
        "Наличие",
        "Ссылка"
    ])

    for p in products:
        ws.append([
            p["sku"],
            p["title"],
            p["price"],
            p["currency"],
            p["availability"],
            p["url"]
        ])

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    widths = {
        "A": 20,
        "B": 65,
        "C": 16,
        "D": 12,
        "E": 20,
        "F": 85
    }

    for column, width in widths.items():
        ws.column_dimensions[column].width = width

    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(vertical="center")

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top")

    # =========================
    # БЕЗОПАСНОЕ СОХРАНЕНИЕ
    # =========================

    tmp = filepath + ".tmp"

    wb.save(tmp)
    os.replace(tmp, filepath)

    print(f"📁 Excel сохранён: {filepath}")

    # =========================
    # ОТПРАВКА EXCEL В GOOGLE DRIVE
    # =========================

    with open(filepath, "rb") as file:
        file_base64 = base64.b64encode(
            file.read()
        ).decode("utf-8")

    send_google_request({
        "action": "upload_excel",
        "supplier": SUPPLIER,
        "filename": filename,
        "products_count": len(products),
        "file_base64": file_base64
    })

    print("✅ Excel передан в Google Drive")

# =========================
# MAIN
# =========================

def run_parser():

    print("🔥 MATRIX: запуск парсера")

    if not GOOGLE_SCRIPT_URL or not GOOGLE_API_KEY:
        raise Exception("Не заданы Google API настройки")

    login()
    switch_currency()

    categories = get_categories()

    if not categories:
        raise Exception("Категории Matrix не найдены")

    all_urls = []
    seen_urls = set()

    print("🔎 Собираем ссылки из категорий...")

    for index, category in enumerate(categories, 1):

        print(
            f"📂 Категория {index}/{len(categories)}: "
            f"{category['name']}"
        )

        urls = get_category_links(category)

        for url in urls:
            if url not in seen_urls:
                seen_urls.add(url)
                all_urls.append(url)

    print(f"📦 Всего уникальных товаров: {len(all_urls)}")

    if not all_urls:
        raise Exception("Не найдено ни одного товара")

    print("🔎 Проверяем карточки товаров...")

    results = []

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:

        futures = {
            executor.submit(parse_product, url): url
            for url in all_urls
        }

        for index, future in enumerate(as_completed(futures), 1):

            try:
                product = future.result()
                results.append(product)

            except Exception as e:
                url = futures[future]
                print(f"❌ Ошибка обработки {url}: {e}")

            if index % 100 == 0:
                print(
                    f"📊 Проверено: {index}/{len(all_urls)}"
                )

    # Убираем страницы без названия
    results = [
        p for p in results
        if p["title"]
    ]

    # Сортируем по исходному порядку ссылок
    order = {
        url: index
        for index, url in enumerate(all_urls)
    }

    results.sort(
        key=lambda p: order.get(p["url"], 999999)
    )

    print(f"✅ Проверка завершена: {len(results)} товаров")

    if not results:
        raise Exception("Не удалось получить карточки товаров")

    save_excel(results)
    upload_to_google(results)

    print("🎉 MATRIX: работа завершена")


if __name__ == "__main__":
    run_parser()
