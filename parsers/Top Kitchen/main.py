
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
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment


# ==========================================================
# НАСТРОЙКИ
# ==========================================================

SUPPLIER = "Top Kitchen"
USER = sys.argv[1] if len(sys.argv) > 1 else "-"

BASE = "https://www.top-kitchen.com.ua"
BATCH_SIZE = 200

# CATEGORY_LIMIT = 1
CATEGORY_LIMIT = None

OUTPUT_DIR = os.path.abspath("output/top_kitchen")
FILE_PATH = os.path.join(OUTPUT_DIR, "top_kitchen_LIVE.xlsx")
STATUS_PATH = os.path.join(OUTPUT_DIR, "status.json")
LOCK_FILE = os.path.join(OUTPUT_DIR, "lock.txt")

GOOGLE_SCRIPT_URL = os.environ.get("GOOGLE_SCRIPT_URL", "")
GOOGLE_API_KEY = os.environ.get("GOOGLE_API_KEY", "")

HEADERS = {
    "User-Agent": "Mozilla/5.0",
    "Accept": "text/html,application/xhtml+xml,application/json,*/*"
}

session = requests.Session()
session.headers.update(HEADERS)

VISITED_CATEGORIES = set()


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
    for attempt in range(1, 4):
        try:
            response = session.get(
                url,
                timeout=30,
                allow_redirects=True
            )

            if url.rstrip("/") == BASE.rstrip("/"):
                print("\n========== ДИАГНОСТИКА TOP KITCHEN ==========")
                print("Запрошенный URL:", url)
                print("Итоговый URL:", response.url)
                print("HTTP статус:", response.status_code)
                print("Content-Type:", response.headers.get("Content-Type"))
                print("Размер HTML:", len(response.text))
                print(
                    "Есть category-module:",
                    "category-module" in response.text
                )
                print("Начало HTML:", response.text[:500])
                print("============================================\n")

            if response.status_code == 200:
                return BeautifulSoup(
                    response.text,
                    "html.parser"
                )

            print(
                f"⚠️ HTTP {response.status_code}: "
                f"{url} (попытка {attempt}/3)"
            )

        except requests.RequestException as error:
            print(
                f"⚠️ Ошибка запроса "
                f"(попытка {attempt}/3): {error}"
            )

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

def clean(text):
    return re.sub(r"\s+", " ", text).strip() if text else ""


# ==========================================================
# CATEGORIES
# ==========================================================

def get_categories():
    soup = get_soup(BASE)

    categories = []
    seen = set()

    for a in soup.select(
        "#category-module a.list-group__a, "
        "#category-module a.list-group__children-a"
    ):
        href = a.get("href", "").strip()

        if not href:
            continue

        if not href.startswith("http"):
            href = BASE.rstrip("/") + "/" + href.lstrip("/")

        if href in seen:
            continue

        seen.add(href)

        categories.append({
            "name": clean(a.get_text()),
            "url": href
        })

    return categories


# ==========================================================
# PRODUCT PARSING
# ==========================================================


def parse_product(url):
    soup = get_soup(url)

    # Название
    title = ""

    h1 = soup.select_one("h1")

    if h1:
        title = clean(h1.get_text())

    # Код товара
    sku = ""

    model = soup.select_one(".product-data__item.model")

    if model:
        txt = clean(model.get_text())
        sku = txt.replace("Код Товара:", "").strip()

    # Артикул
    article = ""

    art = soup.select_one(".product-data__item.sku")

    if art:
        txt = clean(art.get_text())
        article = txt.replace("Артикул:", "").strip()

    # Итоговый артикул для мониторинга:
    # сначала настоящий артикул, если его нет — код товара
    product_article = article or sku

    # Цена
    price = ""

    price_element = soup.select_one(".product-page__price")

    if price_element:
        price = clean(price_element.get_text())

    # Наличие
    status = ""

    qty = soup.select_one(".qty-indicator__bar")

    if qty:
        status = clean(qty.get("title", ""))

    return {
        "sku": product_article,
        "article": article,
        "title": title,
        "price": price,
        "availability": status,
        "url": url
    }


def parse_category(cat_url):
    if cat_url in VISITED_CATEGORIES:
        return []

    VISITED_CATEGORIES.add(cat_url)

    result = []
    seen_products = set()

    page = 1

    while True:
        if page == 1:
            url = cat_url
        else:
            sep = "&" if "?" in cat_url else "?"
            url = f"{cat_url}{sep}page={page}"

        soup = get_soup(url)

        products = soup.select("a.product-thumb__name")

        if not products:
            break

        added = 0

        for a in products:
            href = a.get("href", "").strip()

            if not href:
                continue

            if not href.startswith("http"):
                href = BASE.rstrip("/") + "/" + href.lstrip("/")

            if href in seen_products:
                continue

            seen_products.add(href)

            result.append(parse_product(href))
            added += 1

            time.sleep(0.05)

        if added == 0:
            break

        page += 1

    return result


# ==========================================================
# EXCEL
# ==========================================================


def save_excel(all_products):
    now = datetime.now(ZoneInfo("Europe/Kyiv"))
    timestamp = now.strftime("%Y-%m-%d_%H-%M-%S")
    filename = f"top_kitchen_{timestamp}.xlsx"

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
        "Артикул",
        "Название",
        "Цена",
        "Валюта",
        "Наличие",
        "Ссылка"
    ])

    for product in all_products:
        ws.append([
            product["sku"],
            product["article"],
            product["title"],
            product["price"],
            "",
            product["availability"],
            product["url"]
        ])

    # Оформление информации
    for cell in info[1]:
        cell.font = Font(bold=True)

    info.column_dimensions["A"].width = 25
    info.column_dimensions["B"].width = 35

    # Оформление товаров
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    widths = {
        "A": 20,
        "B": 20,
        "C": 65,
        "D": 20,
        "E": 12,
        "F": 25,
        "G": 85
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
        "file_base64": excel_base64,
        "products_count": len(all_products)
    })

    print("📤 Excel успешно отправлен в Google Drive")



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
        print("Парсер уже выполняется. Запуск пропущен.")
        return

    set_lock(True)

    try:
        save_status(True, 0, USER, FILE_PATH)

        print("🔥 Top Kitchen: запуск парсера")

        categories = get_categories()

        print(f"📂 Категорий: {len(categories)}")

        if CATEGORY_LIMIT:
            categories = categories[:CATEGORY_LIMIT]

        total = len(categories)

        if total == 0:
            raise RuntimeError(
                "Не найдены категории Top Kitchen"
            )

        all_products = []
        seen_urls = set()

        for i, category in enumerate(categories, 1):
            save_status(
                True,
                int(i / total * 100),
                USER,
                FILE_PATH
            )

            items = parse_category(category["url"])

            for product in items:
                url = product["url"]

                if url in seen_urls:
                    continue

                seen_urls.add(url)

                if not product["title"]:
                    continue

                all_products.append(product)

            time.sleep(0.2)

        if not all_products:
            raise RuntimeError(
                "Top Kitchen: не найдено ни одного товара"
            )

        # Уникальные товары по URL
        unique_products = []

        for product in all_products:
            unique_products.append({
                "sku": product["article"],
                "title": product["title"],
                "price": product["price"],
                "currency": "",
                "availability": product["availability"],
                "url": product["url"]
            })

        print("Всего товаров для Excel:", len(all_products))
        print("Уникальных товаров для Google:", len(unique_products))

        # Сначала Excel и Google Drive
        try:
            save_excel(all_products)
        except Exception as error:
            print("Предупреждение: Excel не загружен:", error)

        # Затем Google Sheets
        send_to_google(unique_products)

        save_status(False, 100, USER, FILE_PATH)

        print("✅ Top Kitchen: проверка завершена успешно!")

    except Exception as error:
        print("❌ Ошибка Top Kitchen:", error)
        save_status(False, 0, USER, FILE_PATH)
        raise

    finally:
        set_lock(False)


if __name__ == "__main__":
    run_parser()
