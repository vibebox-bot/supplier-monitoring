
import os
import json
import re
import time
import uuid
import base64
import requests
import sys

from io import BytesIO
from datetime import datetime
from zoneinfo import ZoneInfo
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment

print("🔥 Melad")

# =========================
# НАСТРОЙКИ
# =========================

USER = sys.argv[1] if len(sys.argv) > 1 else "-"

BASE = "https://melad.com.ua"
SUPPLIER = "Melad"

CATEGORY_LIMIT = None
# CATEGORY_LIMIT = 2

EMAIL = os.getenv("MELAD_EMAIL", "")
PASSWORD = os.getenv("MELAD_PASSWORD", "")

GOOGLE_SCRIPT_URL = os.getenv("GOOGLE_SCRIPT_URL", "")
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY", "")

OUTPUT_DIR = os.path.abspath("output/Melad")
FILE_PATH = os.path.join(OUTPUT_DIR, "Melad_LIVE.xlsx")
STATUS_PATH = os.path.join(OUTPUT_DIR, "status.json")
LOCK_FILE = os.path.join(OUTPUT_DIR, "lock.txt")

HEADERS = {
    "User-Agent": "Mozilla/5.0"
}

session = requests.Session()
session.headers.update(HEADERS)


# =========================
# LOCK
# =========================

def is_locked():

    if not os.path.exists(LOCK_FILE):
        return False

    try:
        age = time.time() - os.path.getmtime(LOCK_FILE)

        if age > 3600:
            os.remove(LOCK_FILE)
            return False

        return True

    except Exception:
        return False


def set_lock(state):

    if state:
        os.makedirs(OUTPUT_DIR, exist_ok=True)

        with open(LOCK_FILE, "w", encoding="utf-8") as f:
            f.write(str(time.time()))

    else:
        if os.path.exists(LOCK_FILE):
            os.remove(LOCK_FILE)


# =========================
# STATUS
# =========================

def save_status(running=False, progress=0, user="", file_path="", error=""):

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    data = {
        "running": running,
        "progress": progress,
        "user": user,
        "time": datetime.now(ZoneInfo("Europe/Kyiv")).strftime("%Y-%m-%d %H:%M:%S"),
        "file_path": file_path,
        "error": error
    }

    tmp = STATUS_PATH + ".tmp"

    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    os.replace(tmp, STATUS_PATH)


# =========================
# LOGIN
# =========================

def login():

    if not EMAIL or not PASSWORD:
        raise RuntimeError("Не заданы MELAD_EMAIL или MELAD_PASSWORD")

    login_url = BASE + "/login/"

    response = session.get(login_url, timeout=30)
    response.raise_for_status()

    soup = BeautifulSoup(response.text, "html.parser")

    payload = {}

    form = soup.select_one("form")

    if form:
        for inp in form.select("input"):
            name = inp.get("name")

            if name:
                payload[name] = inp.get("value", "")

    payload["email"] = EMAIL
    payload["password"] = PASSWORD

    response = session.post(
        login_url,
        data=payload,
        headers={"Referer": login_url},
        allow_redirects=True,
        timeout=30
    )

    response.raise_for_status()

    account = session.get(BASE, timeout=30)
    account.raise_for_status()

    page = account.text.lower()

    if "logout" in page or "выход" in page:
        print("✅ LOGIN OK")
    else:
        raise RuntimeError("Не удалось подтвердить авторизацию Melad")


# =========================
# HTTP
# =========================

def get_soup(url):

    last_error = None

    for attempt in range(3):

        try:
            response = session.get(url, timeout=40)
            response.raise_for_status()

            return BeautifulSoup(response.text, "html.parser")

        except Exception as e:
            last_error = e
            print(f"⚠ Ошибка загрузки: {url} ({attempt + 1}/3)")
            time.sleep(2)

    raise RuntimeError(f"Не удалось загрузить страницу {url}: {last_error}")


def clean(t):
    return re.sub(r"\s+", " ", t).strip() if t else ""


# =========================
# CATEGORIES
# =========================

def get_categories():

    soup = get_soup(BASE)

    categories = []

    menu = soup.select_one("#menu .navbar-nav")

    if not menu:
        raise RuntimeError("Не найдено меню категорий Melad")

    def walk(container):

        for li in container.find_all("li", recursive=False):

            a = li.find("a", recursive=False)

            if a:
                href = a.get("href", "").strip()

                if href:
                    from urllib.parse import urljoin

                    href = urljoin(BASE + "/", href)

                    if href.startswith("http"):
                        categories.append(href)

            child = li.find(
                "div",
                class_="dropdown-menu",
                recursive=False
            )

            if child:
                inner = child.find("div", class_="dropdown-inner")

                if inner:
                    for ul in inner.find_all("ul", recursive=False):
                        walk(ul)

    walk(menu)

    categories = list(dict.fromkeys(categories))

    categories = [
        url for url in categories
        if url.startswith("http://") or url.startswith("https://")
    ]

    if not categories:
        raise RuntimeError("Список категорий Melad пуст")

    print(f"📂 Categories: {len(categories)}")

    return categories


# =========================
# LAST PAGE
# =========================

def get_last_page(soup):

    pages = [1]

    for a in soup.select("ul.pagination a"):

        href = a.get("href", "")

        match = re.search(r"[?&]page=(\d+)", href)

        if match:
            pages.append(int(match.group(1)))

    return max(pages)


# =========================
# PARSE CATEGORY
# =========================



def parse_category(cat_url):

    all_items = []

    first_page = get_soup(cat_url)

    last_page = get_last_page(first_page)

    print(f"📄 Страниц: {last_page}")

    for page in range(1, last_page + 1):

        if page == 1:
            url = cat_url
        else:
            if "?" in cat_url:
                url = f"{cat_url}&page={page}"
            else:
                url = f"{cat_url}?page={page}"

        soup = first_page if page == 1 else get_soup(url)

        cards = soup.select("div.product-layout")

        print(f"   Страница {page}/{last_page}: {len(cards)} товаров")

        for card in cards:

            sku = ""
            title = ""
            price = ""
            status = ""
            url_product = ""

            # URL + TITLE
            title_el = card.select_one(".caption > a")

            if title_el:
                title = clean(title_el.get_text())

                href = title_el.get("href", "").strip()

                if href.startswith("/"):
                    href = BASE + href

                url_product = href

            # SKU
            sku_el = card.select_one(".kod_sku b")

            if sku_el:
                sku = clean(sku_el.get_text())

            # PRICE
            price_new = card.select_one(".price-new")

            if price_new:
                price = clean(price_new.get_text())
            else:
                price_el = card.select_one(".price")

                if price_el:
                    price = clean(price_el.get_text())

                    prices = re.findall(
                        r"\d+(?:[.,]\d+)?",
                        price
                    )

                    if len(prices) > 1:
                        price = prices[-1]

            # STATUS
            status_el = card.select_one(".add_to_cart span")

            if status_el:
                status = clean(status_el.get_text())

            all_items.append([
                sku,
                title,
                price,
                status,
                url_product
            ])

    return all_items




# =========================
# GOOGLE SHEETS API
# =========================

def send_google_request(data):

    if not GOOGLE_SCRIPT_URL or not GOOGLE_API_KEY:
        raise RuntimeError("Не заданы GOOGLE_SCRIPT_URL или GOOGLE_API_KEY")

    payload = {
        "api_key": GOOGLE_API_KEY,
        **data
    }

    response = requests.post(
        GOOGLE_SCRIPT_URL,
        json=payload,
        timeout=120
    )

    response.raise_for_status()

    try:
        result = response.json()
    except Exception:
        raise RuntimeError(
            f"Google Script вернул не JSON: {response.text[:500]}"
        )

    if not result.get("success"):
        raise RuntimeError(
            f"Ошибка Google Script: {result}"
        )

    return result


def upload_to_google(products, excel_base64, filename):

    upload_id = str(uuid.uuid4())

    print("📤 Начинаем передачу в Google Таблицу...")

    send_google_request({
        "action": "start_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id
    })

    batch_size = 200
    total = len(products)

    for start in range(0, total, batch_size):

        batch = products[start:start + batch_size]

        send_google_request({
            "action": "upload_batch",
            "supplier": SUPPLIER,
            "upload_id": upload_id,
            "products": batch
        })

        print(
            f"📦 Отправлено: {min(start + len(batch), total)}/{total}"
        )

    send_google_request({
        "action": "finish_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id,
        "expected_count": total
    })

    print("✅ Товары записаны в Google Таблицу")

    send_google_request({
        "action": "upload_excel",
        "supplier": SUPPLIER,
        "filename": filename,
        "products_count": total,
        "file_base64": excel_base64
    })

    print("✅ Excel отправлен на Google Drive")


# =========================
# MAIN
# =========================

def run_parser():

    if is_locked():
        print("⚠ Парсер уже запущен")
        return

    set_lock(True)

    try:

        save_status(True, 0, USER, FILE_PATH)

        login()

        cats = get_categories()

        if CATEGORY_LIMIT:
            cats = cats[:CATEGORY_LIMIT]

        total_categories = len(cats)

        products = []
        seen = set()

        for i, cat in enumerate(cats, 1):

            save_status(
                True,
                int(i / total_categories * 80),
                USER,
                FILE_PATH
            )

            print(f"\n📂 Категория {i}/{total_categories}: {cat}")

            items = parse_category(cat)

            for sku, title, price, status, url in items:

                if not title or not url:
                    continue

                key = url.strip().lower()

                if not key or key in seen:
                    continue

                seen.add(key)

                products.append({
                    "sku": str(sku or url or title).strip(),
                    "title": str(title or ""),
                    "price": str(price or ""),
                    "currency": "",
                    "availability": str(status or "Неизвестно"),
                    "url": str(url or "")
                })

            print(f"📦 Уникальных товаров: {len(products)}")

            time.sleep(0.2)

        if not products:
            raise RuntimeError(
                "Не найдено ни одного товара. Загрузка отменена."
            )

        print(f"\n✅ Собрано уникальных товаров: {len(products)}")

        # =========================
        # EXCEL
        # =========================

        now = datetime.now(ZoneInfo("Europe/Kyiv"))

        filename = (
            "Melad_" +
            now.strftime("%Y-%m-%d_%H-%M-%S") +
            ".xlsx"
        )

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

        for product in products:
            ws.append([
                product["sku"],
                product["title"],
                product["price"],
                product["currency"],
                product["availability"],
                product["url"]
            ])

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        widths = {
            "A": 20,
            "B": 65,
            "C": 16,
            "D": 12,
            "E": 25,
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

        os.makedirs(OUTPUT_DIR, exist_ok=True)

        tmp = FILE_PATH + ".tmp"

        wb.save(tmp)
        os.replace(tmp, FILE_PATH)

        print(f"📁 Excel сохранён: {FILE_PATH}")

        # Excel в памяти для Google Drive
        excel_buffer = BytesIO()
        wb.save(excel_buffer)

        excel_base64 = base64.b64encode(
            excel_buffer.getvalue()
        ).decode("utf-8")

        # =========================
        # GOOGLE UPLOAD
        # =========================

        save_status(True, 90, USER, FILE_PATH)

        upload_to_google(
            products,
            excel_base64,
            filename
        )

        save_status(False, 100, USER, FILE_PATH)

        print("\n🎉 Melad успешно завершил проверку!")

    except Exception as e:

        save_status(
            False,
            0,
            USER,
            FILE_PATH,
            str(e)
        )

        print(f"\n❌ ОШИБКА MELAD: {e}")
        raise

    finally:
        set_lock(False)


if __name__ == "__main__":
    run_parser()
