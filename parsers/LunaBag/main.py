import os
import sys
import json
import re
import time
import uuid
import base64
import requests

from datetime import datetime
from zoneinfo import ZoneInfo
from urllib.parse import urljoin, urlparse, parse_qs, urlencode, urlunparse

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment


# ==========================================================
# НАСТРОЙКИ
# ==========================================================

SUPPLIER = "LunaBag"
USER = sys.argv[1] if len(sys.argv) > 1 else "-"

BASE = "https://lunabag.com.ua"

BATCH_SIZE = 200

# CATEGORY_LIMIT = 2
CATEGORY_LIMIT = None

OUTPUT_DIR = os.path.abspath("output/LunaBag")
FILE_PATH = os.path.join(OUTPUT_DIR, "LunaBag_LIVE.xlsx")
STATUS_PATH = os.path.join(OUTPUT_DIR, "status.json")
LOCK_FILE = os.path.join(OUTPUT_DIR, "lock.txt")

GOOGLE_SCRIPT_URL = os.environ.get("GOOGLE_SCRIPT_URL", "")
GOOGLE_API_KEY = os.environ.get("GOOGLE_API_KEY", "")

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 "
        "(KHTML, like Gecko) "
        "Chrome/140.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "uk-UA,uk;q=0.9,en;q=0.8"
}

session = requests.Session()
session.headers.update(HEADERS)


# ==========================================================
# LOCK
# ==========================================================

def is_locked():
    if not os.path.exists(LOCK_FILE):
        return False

    try:
        age = time.time() - os.path.getmtime(LOCK_FILE)

        if age > 3600:
            os.remove(LOCK_FILE)
            return False

        return True

    except OSError:
        return False


def set_lock(state):
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    if state:
        with open(LOCK_FILE, "w", encoding="utf-8") as f:
            f.write(str(time.time()))
    else:
        if os.path.exists(LOCK_FILE):
            os.remove(LOCK_FILE)


# ==========================================================
# STATUS
# ==========================================================

def save_status(running=False, progress=0, user="", file_path=""):
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    data = {
        "running": running,
        "progress": progress,
        "user": user,
        "time": datetime.now(
            ZoneInfo("Europe/Kyiv")
        ).strftime("%Y-%m-%d %H:%M:%S"),
        "file_path": file_path
    }

    tmp = STATUS_PATH + ".tmp"

    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    os.replace(tmp, STATUS_PATH)


# ==========================================================
# CLEAN
# ==========================================================

def clean(text):
    if not text:
        return ""

    return re.sub(r"\s+", " ", text).strip()


# ==========================================================
# URL
# ==========================================================

def normalize_url(url):
    if not url:
        return ""

    url = url.strip()
    url = urljoin(BASE, url)

    parsed = urlparse(url)
    parsed = parsed._replace(fragment="")

    return urlunparse(parsed)


def page_url(base_url, page):
    if page == 1:
        return base_url

    parsed = urlparse(base_url)

    query = parse_qs(
        parsed.query,
        keep_blank_values=True
    )

    query["page"] = [str(page)]

    new_query = urlencode(
        query,
        doseq=True
    )

    return urlunparse((
        parsed.scheme,
        parsed.netloc,
        parsed.path,
        parsed.params,
        new_query,
        ""
    ))


# ==========================================================
# HTTP
# ==========================================================

def get_soup(url):
    for attempt in range(3):
        try:
            response = session.get(
                url,
                timeout=40
            )

            if response.status_code == 200:
                return BeautifulSoup(
                    response.text,
                    "html.parser"
                )

        except requests.RequestException as error:
            print(f"Ошибка запроса: {error}")

        time.sleep(2)

    return BeautifulSoup("", "html.parser")


# ==========================================================
# GOOGLE APPS SCRIPT
# ==========================================================

def post_to_google(payload):
    if not GOOGLE_SCRIPT_URL or not GOOGLE_API_KEY:
        raise RuntimeError(
            "Не заданы GOOGLE_SCRIPT_URL или GOOGLE_API_KEY"
        )

    payload["api_key"] = GOOGLE_API_KEY

    response = requests.post(
        GOOGLE_SCRIPT_URL,
        json=payload,
        timeout=120
    )

    response.raise_for_status()

    try:
        result = response.json()
    except ValueError as error:
        raise RuntimeError(
            "Google Apps Script вернул некорректный JSON"
        ) from error

    if not result.get("success"):
        raise RuntimeError(
            "Google Apps Script: " + str(result)
        )

    return result


# ==========================================================
# CURRENCY USD
# ==========================================================

def set_currency_usd():
    try:
        response = session.get(
            BASE,
            timeout=30
        )

        response.raise_for_status()

        soup = BeautifulSoup(
            response.text,
            "html.parser"
        )

        form = soup.select_one("#form-currency")

        if not form:
            print("⚠ Форма переключения валюты не найдена")
            return

        action = form.get("action", "").strip()

        if not action:
            action = (
                BASE
                + "/index.php?route=common/currency/currency"
            )

        action = normalize_url(action)

        payload = {}

        for inp in form.select("input"):
            name = inp.get("name")

            if not name:
                continue

            payload[name] = inp.get("value", "")

        payload["code"] = "USD"

        if "redirect" not in payload:
            payload["redirect"] = BASE

        session.post(
            action,
            data=payload,
            headers={"Referer": BASE},
            timeout=30,
            allow_redirects=True
        )

        print("💵 Валюта установлена: USD")

    except requests.RequestException as error:
        raise RuntimeError(
            f"Не удалось переключить валюту на USD: {error}"
        ) from error


# ==========================================================
# CATEGORIES
# ==========================================================

def get_categories():
    soup = get_soup(BASE)

    categories = []
    seen = set()

    menu = soup.select_one("nav.ds-menu-catalog-inner")

    if not menu:
        print("⚠ Категории не найдены")
        return categories

    def add_category(url):
        url = normalize_url(url)

        if not url:
            return

        parsed = urlparse(url)

        if parsed.netloc.lower() != urlparse(BASE).netloc.lower():
            return

        if url.startswith("javascript:"):
            return

        if "route=product/product" in url:
            return

        if "route=account/" in url:
            return

        if "route=checkout/" in url:
            return

        if "route=information/" in url:
            return

        if url not in seen:
            seen.add(url)
            categories.append(url)

    for a in menu.select("a[href]"):
        href = a.get("href", "").strip()

        if not href or href == "#":
            continue

        if href.startswith("javascript:"):
            continue

        add_category(href)

    print(f"📂 Категорий: {len(categories)}")

    return categories


# ==========================================================
# PAGINATION
# ==========================================================

def get_last_page(soup):
    pages = [1]

    for a in soup.select("ul.pagination a[href]"):
        href = a.get("href", "")

        if not href:
            continue

        parsed = urlparse(href)
        query = parse_qs(parsed.query)

        if "page" not in query:
            continue

        for value in query["page"]:
            try:
                page = int(value)

                if page > 0:
                    pages.append(page)

            except ValueError:
                pass

    return max(pages)


# ==========================================================
# PRODUCT PAGE STATUS
# ==========================================================

def get_product_status(url):
    if not url:
        return ""

    soup = get_soup(url)

    status_element = soup.select_one(
        ".ds-product-main-stock"
    )

    if status_element:
        return clean(
            status_element.get_text(" ", strip=True)
        )

    return ""


# ==========================================================
# PRODUCT CARD
# ==========================================================

def parse_card(card):
    result = {
        "sku": "",
        "title": "",
        "price": "",
        "availability": "",
        "url": ""
    }

    # Название и ссылка
    title_element = card.select_one(".ds-module-title")

    if title_element:
        result["title"] = clean(
            title_element.get_text(" ", strip=True)
        )

        href = title_element.get("href", "").strip()
        result["url"] = normalize_url(href)

    # Артикул
    code_element = card.select_one(".ds-module-code")

    if code_element:
        result["sku"] = clean(
            code_element.get_text(" ", strip=True)
        )

        result["sku"] = re.sub(
            r"^\s*Код\s+товару\s*:\s*",
            "",
            result["sku"],
            flags=re.I
        ).strip()

    # Наличие
    status_element = card.select_one(".ds-module-stock")

    if status_element:
        result["availability"] = clean(
            status_element.get_text(" ", strip=True)
        )

    # Цена
    price_element = card.select_one(".ds-price-new")

    if price_element:
        result["price"] = clean(
            price_element.get_text(" ", strip=True)
        )

    # Дополнительная проверка наличия на странице товара
    if not result["availability"] and result["url"]:
        result["availability"] = get_product_status(
            result["url"]
        )

    return result


# ==========================================================
# PARSE CATEGORY
# ==========================================================

def parse_category(cat_url):
    all_items = []

    first_page = get_soup(cat_url)
    last_page = get_last_page(first_page)

    for page in range(1, last_page + 1):
        if page == 1:
            soup = first_page
        else:
            url = page_url(cat_url, page)
            soup = get_soup(url)

        cards = soup.select(
            "div.ds-module-item.product-layout"
        )

        for card in cards:
            product = parse_card(card)

            if not product["title"]:
                continue

            if not product["url"]:
                continue

            all_items.append(product)

        time.sleep(0.2)

    return all_items


# ==========================================================
# EXCEL
# ==========================================================


def save_excel(all_products):
    now = datetime.now(ZoneInfo("Europe/Kyiv"))

    filename = f"LunaBag_{now.strftime('%Y-%m-%d_%H-%M-%S')}.xlsx"

    wb = Workbook()

    # Первый лист — информация о парсинге
    info = wb.active
    info.title = "Информация о парсинге"

    info.append(["Параметр", "Значение"])
    info.append(["Поставщик", SUPPLIER])
    info.append(["Дата", now.strftime("%d.%m.%Y")])
    info.append(["Время", now.strftime("%H:%M:%S")])
    info.append(["Количество товаров", len(all_products)])

    # Второй лист — товары
    ws = wb.create_sheet("Товары")

    ws.append([
        "SKU",
        "Название",
        "Цена",
        "Валюта",
        "Наличие",
        "Ссылка"
    ])

    for product in all_products:
        ws.append([
            product["sku"],
            product["title"],
            product["price"],
            "USD",
            product["availability"],
            product["url"]
        ])

    # Оформление первого листа
    for cell in info[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    info.column_dimensions["A"].width = 28
    info.column_dimensions["B"].width = 35

    info.freeze_panes = "A2"
    info.auto_filter.ref = info.dimensions

    for row in info.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top")

    # Оформление второго листа
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    widths = {
        "A": 22,
        "B": 65,
        "C": 18,
        "D": 12,
        "E": 25,
        "F": 85
    }

    for column, width in widths.items():
        ws.column_dimensions[column].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top")

    # Безопасное локальное сохранение
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    tmp = FILE_PATH + ".tmp"

    wb.save(tmp)
    os.replace(tmp, FILE_PATH)

    print(f"📁 Excel сохранён: {FILE_PATH}")

    # Отправка Excel в Google Drive
    try:
        with open(FILE_PATH, "rb") as file:
            excel_base64 = base64.b64encode(
                file.read()
            ).decode("utf-8")

        post_to_google({
            "action": "upload_excel",
            "supplier": SUPPLIER,
            "filename": filename,
            "file_base64": excel_base64,
            "products_count": len(all_products)
        })

        print("📤 Excel успешно отправлен в Google Drive")

    except Exception as error:
        print(f"⚠️ Excel сохранён локально, но не загружен в Google Drive: {error}")



# ==========================================================
# GOOGLE SHEETS
# ==========================================================

def send_to_google(products):
    if not products:
        raise RuntimeError(
            "Нет уникальных товаров для отправки в Google Sheets"
        )

    upload_id = str(uuid.uuid4())

    print("Начинаем передачу в Google Таблицу...")

    post_to_google({
        "action": "start_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id
    })

    for start in range(0, len(products), BATCH_SIZE):
        batch = products[start:start + BATCH_SIZE]

        post_to_google({
            "action": "upload_batch",
            "supplier": SUPPLIER,
            "upload_id": upload_id,
            "products": batch
        })

        print(
            "Передано:",
            min(start + len(batch), len(products)),
            "/",
            len(products)
        )

    post_to_google({
        "action": "finish_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id,
        "expected_count": len(products)
    })

    print("Google Таблица обновлена!")


# ==========================================================
# MAIN
# ==========================================================

def run_parser():
    if is_locked():
        print("🔒 LunaBag: парсер уже выполняется. Запуск пропущен.")
        return

    set_lock(True)

    try:
        save_status(True, 0, USER, FILE_PATH)

        print("🔥 LunaBag: запуск парсера")

        # Переключение валюты
        set_currency_usd()

        # Получение категорий
        categories = get_categories()

        if CATEGORY_LIMIT:
            categories = categories[:CATEGORY_LIMIT]

        total = len(categories)

        if total == 0:
            raise RuntimeError(
                "Не найдены категории LunaBag"
            )

        all_products = []
        seen_urls = set()

        # Сбор товаров
        for i, category in enumerate(categories, 1):
            progress = int(i / total * 100)

            save_status(
                True,
                progress,
                USER,
                FILE_PATH
            )

            print(
                f"📂 Категория {i}/{total}: {category}"
            )

            items = parse_category(category)

            for product in items:
                url = product["url"]

                if not url or url in seen_urls:
                    continue

                seen_urls.add(url)
                all_products.append(product)

            print(
                f"📦 Всего уникальных товаров: {len(all_products)}"
            )

            time.sleep(0.2)

        if not all_products:
            raise RuntimeError(
                "LunaBag: не найдено ни одного товара"
            )

        # Google Sheets — товары уникальны по URL
        unique_products = []

        for product in all_products:
            unique_products.append({
                "sku": product["sku"],
                "title": product["title"],
                "price": product["price"],
                "currency": "USD",
                "availability": product["availability"],
                "url": product["url"]
            })

        print("Всего товаров для Excel:", len(all_products))
        print("Уникальных товаров для Google:", len(unique_products))

        # Сначала Excel и Google Drive
        save_excel(all_products)

        # Затем Google Sheets
        send_to_google(unique_products)

        save_status(False, 100, USER, FILE_PATH)

        print("✅ LunaBag: проверка завершена успешно!")

    except Exception as error:
        print("❌ Ошибка LunaBag:", error)
        save_status(False, 0, USER, FILE_PATH)
        raise

    finally:
        set_lock(False)


# ==========================================================
# START
# ==========================================================

if __name__ == "__main__":
    run_parser()
