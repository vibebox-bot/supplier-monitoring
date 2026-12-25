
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
from urllib.parse import urljoin

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment


# ==========================================================
# НАСТРОЙКИ
# ==========================================================

SUPPLIER = "240_Tec-Star"
SUPPLIER_NAME = "Харьковская 240 Tec-Star"

USER = sys.argv[1] if len(sys.argv) > 1 else "-"

BASE = "https://tec-star.com.ua"

BATCH_SIZE = 200

# CATEGORY_LIMIT = 2
CATEGORY_LIMIT = None

OUTPUT_DIR = os.path.abspath("output/240_Tec-Star")
FILE_PATH = os.path.join(OUTPUT_DIR, "240_Tec-Star_LIVE.xlsx")
STATUS_PATH = os.path.join(OUTPUT_DIR, "status.json")
LOCK_FILE = os.path.join(OUTPUT_DIR, "lock.txt")

GOOGLE_SCRIPT_URL = os.environ.get("GOOGLE_SCRIPT_URL", "")
GOOGLE_API_KEY = os.environ.get("GOOGLE_API_KEY", "")

HEADERS = {
    "User-Agent": "Mozilla/5.0"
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
# HTTP
# ==========================================================

def get_soup(url):
    for attempt in range(3):
        try:
            response = session.get(
                url,
                timeout=30
            )

            if response.status_code == 200:
                return BeautifulSoup(
                    response.text,
                    "html.parser"
                )

        except requests.RequestException as error:
            print(f"Ошибка запроса: {error}")

        time.sleep(1)

    return BeautifulSoup("", "html.parser")


def clean(text):
    return re.sub(r"\s+", " ", text).strip() if text else ""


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
# CATEGORIES
# ==========================================================

def get_categories():
    soup = get_soup(BASE)

    categories = []

    menu = soup.select_one("ul.sc-megamenu-list")

    if not menu:
        print("⚠ Меню категорий не найдено")
        return categories

    def walk(li):
        a = li.select_one(":scope > a")

        if a:
            href = a.get("href", "").strip()

            if href:
                href = urljoin(BASE, href)
                categories.append(href)

        child = li.select_one(
            ":scope > div.sc-megamenu-child"
        )

        if child:
            for item in child.select(":scope > ul > li"):
                walk(item)

    for li in menu.select(":scope > li"):
        walk(li)

    categories = list(dict.fromkeys(categories))

    print(f"📂 Категорий: {len(categories)}")

    return categories


# ==========================================================
# PAGINATION
# ==========================================================

def get_last_page(soup):
    pages = [1]

    for a in soup.select("ul.pagination a"):
        href = a.get("href", "")

        match = re.search(
            r"[?&]page=(\d+)",
            href
        )

        if match:
            pages.append(int(match.group(1)))

    return max(pages)


# ==========================================================
# PRODUCT PARSING
# ==========================================================

def parse_product(url):
    soup = get_soup(url)

    sku = ""
    title = ""
    price = ""
    status = ""

    # Название
    h1 = soup.select_one("h1")

    if h1:
        title = clean(h1.get_text())

    # SKU
    for div in soup.select(".sc-product-info-item"):
        text = clean(div.get_text())

        if "Код товару" in text:
            sku = (
                text
                .replace("Код товару:", "")
                .replace("Код товару", "")
                .strip()
            )
            break

    # Цена
    price_element = soup.select_one(".sc-module-price")

    if price_element:
        price = clean(price_element.get_text())

    # Наличие
    button = soup.select_one(
        "#button-cart .sc-btn-text"
    )

    if button:
        status = clean(button.get_text())

    if not status:
        button = soup.select_one(
            ".sc-stock-notifier-btn .sc-btn-text"
        )

        if button:
            status = clean(button.get_text())

    return {
        "sku": sku,
        "title": title,
        "price": price,
        "availability": status,
        "url": url
    }


# ==========================================================
# PARSE CATEGORY
# ==========================================================

def parse_category(cat_url):
    all_items = []

    first_page = get_soup(cat_url)
    last_page = get_last_page(first_page)

    for page in range(1, last_page + 1):

        if page == 1:
            url = cat_url
        else:
            separator = "&" if "?" in cat_url else "?"
            url = f"{cat_url}{separator}page={page}"

        soup = get_soup(url)

        cards = soup.select("div.product-layout")

        print(
            f"📄 Страница {page}/{last_page}: "
            f"{len(cards)} товаров"
        )

        for card in cards:
            a = card.select_one("a.sc-module-title")

            if not a:
                continue

            href = a.get("href", "").strip()

            if not href:
                continue

            product_url = urljoin(BASE, href)

            product = parse_product(product_url)

            if not product["title"]:
                continue

            all_items.append(product)

        time.sleep(0.2)

    return all_items


# ==========================================================
# EXCEL
# ==========================================================

def save_excel(all_products):
    now = datetime.now(ZoneInfo("Europe/Kyiv"))

    filename = (
        f"240_Tec-Star_"
        f"{now.strftime('%Y-%m-%d_%H-%M-%S')}.xlsx"
    )

    wb = Workbook()

    # Первый лист — информация о парсинге
    info = wb.active
    info.title = "Информация о парсинге"

    info.append(["Параметр", "Значение"])
    info.append(["Поставщик", SUPPLIER_NAME])
    info.append(["Код поставщика", SUPPLIER])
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
            "",
            product["availability"],
            product["url"]
        ])

    # Оформление информации
    for cell in info[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    info.column_dimensions["A"].width = 28
    info.column_dimensions["B"].width = 40

    info.freeze_panes = "A2"
    info.auto_filter.ref = info.dimensions

    for row in info.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top")

    # Оформление товаров
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    widths = {
        "A": 22,
        "B": 65,
        "C": 20,
        "D": 12,
        "E": 30,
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

    # Отправка полного Excel в Google Drive
    with open(FILE_PATH, "rb") as file:
        excel_base64 = base64.b64encode(
            file.read()
        ).decode("utf-8")

    post_to_google({
        "action": "upload_excel",
        "supplier": SUPPLIER,
        "filename": filename,
        "file": excel_base64
    })

    print("📤 Excel отправлен в Google Drive")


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
        print("🔒 Tec-Star: парсер уже выполняется. Запуск пропущен.")
        return

    set_lock(True)

    try:
        save_status(True, 0, USER, FILE_PATH)

        print("🔥 Харьковская 240 Tec-Star: запуск парсера")

        categories = get_categories()

        if CATEGORY_LIMIT:
            categories = categories[:CATEGORY_LIMIT]

        total = len(categories)

        if total == 0:
            raise RuntimeError(
                "Не найдены категории Tec-Star"
            )

        all_products = []
        seen_urls = set()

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
                f"📦 Всего уникальных товаров: "
                f"{len(all_products)}"
            )

            time.sleep(0.2)

        if not all_products:
            raise RuntimeError(
                "Tec-Star: не найдено ни одного товара"
            )

        # Уникальные товары по URL
        unique_products = []

        for product in all_products:
            unique_products.append({
                "sku": product["sku"],
                "title": product["title"],
                "price": product["price"],
                "currency": "",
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

        print("✅ Харьковская 240 Tec-Star: проверка завершена успешно!")

    except Exception as error:
        print("❌ Ошибка Tec-Star:", error)
        save_status(False, 0, USER, FILE_PATH)
        raise

    finally:
        set_lock(False)


# ==========================================================
# START
# ==========================================================

if __name__ == "__main__":
    run_parser()
