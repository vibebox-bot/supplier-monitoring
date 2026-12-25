
import os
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
import sys

USER = sys.argv[1] if len(sys.argv) > 1 else "-"

print("🔥 Харьковская 4399-4400")

BASE = "https://jumpex.com.ua"
SUPPLIER = "4399-4400"
SUPPLIER_NAME = "Харьковская 4399-4400"

EMAIL = os.getenv("JUMPEX_EMAIL", "")
PASSWORD = os.getenv("JUMPEX_PASSWORD", "")

# =========================
# ⚙️ SWITCH
# =========================

# CATEGORY_LIMIT = 1
CATEGORY_LIMIT = None

OUTPUT_DIR = os.path.abspath("output/4399-4400")
FILE_PATH = os.path.join(OUTPUT_DIR, "4399-4400_LIVE.xlsx")
STATUS_PATH = os.path.join(OUTPUT_DIR, "status.json")
LOCK_FILE = os.path.join(OUTPUT_DIR, "lock.txt")

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/138.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
    "Accept-Language": "ru,en-US;q=0.9,en;q=0.8",
    "Connection": "keep-alive",
    "Referer": BASE + "/",
    "Upgrade-Insecure-Requests": "1"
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

def save_status(running=False, progress=0, user="", file_path=""):

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    data = {
        "running": running,
        "progress": progress,
        "user": user,
        "time": datetime.now(ZoneInfo("Europe/Kyiv")).strftime("%Y-%m-%d %H:%M:%S"),
        "file_path": file_path
    }

    tmp = STATUS_PATH + ".tmp"

    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    os.replace(tmp, STATUS_PATH)

# =========================
# HTTP
# =========================

def get_soup(url):

    for attempt in range(3):

        try:

            r = session.get(
                url,
                timeout=30,
                allow_redirects=True
            )

            if r.status_code == 200:
                return BeautifulSoup(r.text, "html.parser")

            print(f"⚠️ HTTP {r.status_code}: {url}")

        except Exception as e:
            print(f"⚠️ Ошибка запроса: {e}")

        time.sleep(1)

    return BeautifulSoup("", "html.parser")


# =========================
# LOGIN
# =========================

def login():

    if not EMAIL or not PASSWORD:
        print("❌ Не заданы JUMPEX_EMAIL или JUMPEX_PASSWORD")
        return False

    soup = get_soup(BASE + "/login")

    form = soup.select_one("form[action*='loginsave']")

    if not form:
        print("❌ LOGIN FORM NOT FOUND")
        return False

    payload = {}

    for inp in form.select("input[name]"):
        payload[inp["name"]] = inp.get("value", "")

    payload["username"] = EMAIL
    payload["passwd"] = PASSWORD
    payload["remember"] = "yes"

    action = form.get("action", "/user/loginsave")

    if not action.startswith("http"):
        action = BASE + action

    try:

        r = session.post(
            action,
            data=payload,
            allow_redirects=True,
            timeout=30
        )

    except Exception as e:
        print(f"❌ LOGIN ERROR: {e}")
        return False

    if "/login" in r.url:
        print("❌ LOGIN FAILED")
        return False

    print("✅ LOGIN OK")
    return True


# =========================
# HELPERS
# =========================

def clean(t):
    return re.sub(r"\s+", " ", t).strip() if t else ""


# =========================
# CATEGORIES
# =========================

def get_categories():

    soup = get_soup(BASE)

    cats = []
    seen = set()

    for a in soup.select(".catalog_treenameClass a[href]"):

        href = a.get("href", "").strip()

        if not href:
            continue

        if href.startswith("/"):
            href = BASE + href

        if href == BASE:
            continue

        if href in seen:
            continue

        seen.add(href)

        cats.append({
            "name": clean(a.get_text()),
            "url": href
        })

    return cats


# =========================
# PARSE CATEGORY
# =========================

def parse_category(cat_url):

    result = []

    page = 0
    last_products = None

    while True:

        url = f"{cat_url}?start={page}"

        soup = get_soup(url)

        products = []

        for a in soup.select("div.product .name a"):

            href = a.get("href", "").strip()

            if not href:
                continue

            if href.startswith("/"):
                href = BASE + href

            if href not in products:
                products.append(href)

        if not products:
            break

        current_products = tuple(products)

        if current_products == last_products:
            break

        last_products = current_products

        for href in products:

            result.append(parse_product(href))

            time.sleep(0.05)

        if len(products) < 12:
            break

        page += 12

    return result


# =========================
# PARSE PRODUCT
# =========================

def parse_product(url):

    soup = get_soup(url)

    h1 = soup.select_one("h1")
    title = clean(h1.get_text()) if h1 else ""

    sku = ""

    sku_tag = soup.select_one(".prod-ean")

    if sku_tag:
        sku = clean(
            sku_tag.get_text().replace("Артикул:", "")
        )

    price = ""

    p = soup.select_one("#block_price")

    if p:
        price = clean(p.get_text())

    status = ""

    s = soup.select_one(".avail") or soup.select_one(".prod-not-avail")

    if s:
        status = clean(s.get_text())

    return [sku, title, price, status, url]


# =========================
# GOOGLE SHEETS
# =========================

def send_to_google(ws):

    google_url = os.getenv("GOOGLE_SCRIPT_URL")
    google_key = os.getenv("GOOGLE_API_KEY")

    if not google_url or not google_key:
        raise Exception("Не заданы настройки Google Sheets")

    now = datetime.now(ZoneInfo("Europe/Kyiv"))

    wb = ws.parent
    ws.title = "Товары"

    # =========================
    # СОБИРАЕМ ТОВАРЫ
    # =========================

    products = []

    for row in ws.iter_rows(min_row=2, values_only=True):

        sku, title, price, status, url = row

        if not title:
            continue

        url = str(url or "").strip()


        products.append({
            "sku": str(sku or url).strip(),
            "title": str(title or ""),
            "price": str(price or ""),
            "currency": "",
            "availability": str(status or "Неизвестно"),
            "url": url
        })

    if not products:
        raise Exception("Нет товаров для отправки в Google Таблицу")

    total = len(products)

    print(f"📤 Подготовлено товаров: {total}")

    # =========================
    # ИНФОРМАЦИЯ В EXCEL
    # =========================

    info_ws = wb.create_sheet("Информация о парсинге", 0)

    info_ws.append(["Параметр", "Значение"])
    info_ws.append(["Поставщик", SUPPLIER_NAME])
    info_ws.append(["Дата парсинга", now.strftime("%d.%m.%Y")])
    info_ws.append(["Время парсинга", now.strftime("%H:%M:%S")])
    info_ws.append(["Количество товаров", total])

    info_ws.column_dimensions["A"].width = 25
    info_ws.column_dimensions["B"].width = 30

    # =========================
    # СОХРАНЕНИЕ EXCEL
    # =========================

    tmp = FILE_PATH + ".tmp"

    wb.save(tmp)
    os.replace(tmp, FILE_PATH)

    # =========================
    # ОТПРАВКА ЗАПРОСОВ
    # =========================

    upload_id = str(uuid.uuid4())

    def send_request(payload):

        payload["api_key"] = google_key

        response = requests.post(
            google_url,
            json=payload,
            timeout=120
        )

        response.raise_for_status()

        result = response.json()

        if not result.get("success"):
            raise Exception(f"Ошибка Google Sheets: {result}")

        return result

    # =========================
    # НАЧАЛО ЗАГРУЗКИ
    # =========================

    print("🚀 Начинаем загрузку в Google Таблицу...")

    send_request({
        "action": "start_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id
    })

    print("✅ Временная загрузка создана")

    # =========================
    # ОТПРАВКА ПАРТИЯМИ ПО 200
    # =========================

    batch_size = 200

    for start in range(0, total, batch_size):

        batch = products[start:start + batch_size]

        send_request({
            "action": "upload_batch",
            "supplier": SUPPLIER,
            "upload_id": upload_id,
            "products": batch
        })

        sent = min(start + len(batch), total)

        print(
            f"📦 Отправлено: {sent}/{total} "
            f"({len(batch)} товаров в партии)"
        )

    # =========================
    # ЗАВЕРШЕНИЕ И СРАВНЕНИЕ
    # =========================

    print("🔄 Завершаем загрузку и сравнение...")

    result = send_request({
        "action": "finish_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id,
        "expected_count": total
    })

    print(f"✅ Товары обновлены: {result}")

    # =========================
    # EXCEL НА GOOGLE ДИСК
    # =========================

    filename = f"{SUPPLIER}_{now.strftime('%d-%m-%Y_%H-%M-%S')}.xlsx"

    with open(FILE_PATH, "rb") as file:
        excel_base64 = base64.b64encode(
            file.read()
        ).decode("utf-8")

    upload_payload = {
        "action": "upload_excel",
        "supplier": SUPPLIER,
        "filename": filename,
        "products_count": total,
        "file_base64": excel_base64
    }

    print("📤 Отправляем Excel на Google Диск...")

    upload_result = send_request(upload_payload)

    print(f"✅ Excel сохранён: {filename}")
    print(f"📥 Ссылка: {upload_result.get('download_url')}")

# =========================
# MAIN
# =========================

def run_parser():

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    if is_locked():
        print("⚠️ Парсер уже запущен")
        return

    set_lock(True)

    try:

        save_status(True, 0, USER, FILE_PATH)

        if not login():

            print("❌ Не удалось авторизоваться")
            raise Exception("Не удалось авторизоваться")

        wb = Workbook()
        ws = wb.active

        ws.append([
            "SKU",
            "TITLE",
            "PRICE",
            "STATUS",
            "URL"
        ])

        seen = set()

        cats = get_categories()

        print(f"📂 Категорий: {len(cats)}")

        if CATEGORY_LIMIT:
            cats = cats[:CATEGORY_LIMIT]

        total = len(cats)

        if total == 0:
            raise Exception("Категории не найдены")

        for i, cat in enumerate(cats, 1):

            print(f"📂 [{i}/{total}] {cat['name']}")

            save_status(
                True,
                int(i / total * 100),
                USER,
                FILE_PATH
            )

            items = parse_category(cat["url"])

            for sku, title, price, status, url in items:

                # Уникальность по ссылке товара
                key = url

                if not key or key in seen:
                    continue

                seen.add(key)

                if not title:
                    continue

                ws.append([
                    sku,
                    title,
                    price,
                    status,
                    url
                ])

            time.sleep(0.2)

        if ws.max_row <= 1:
            raise Exception("Парсер не собрал ни одного товара")

        os.makedirs(OUTPUT_DIR, exist_ok=True)

        tmp = FILE_PATH + ".tmp"

        wb.save(tmp)
        os.replace(tmp, FILE_PATH)

        print(f"📊 Excel сохранён. Товаров: {ws.max_row - 1}")

        # Отправляем товары в Google Таблицу и Excel на Диск
        send_to_google(ws)

        save_status(False, 100, USER, FILE_PATH)

        print("✅ Готово. Харьковская 4399-4400")

    except Exception as e:

        print(f"❌ ОШИБКА: {e}")

        save_status(False, 0, USER, FILE_PATH)

        raise

    finally:

        set_lock(False)


if __name__ == "__main__":
    run_parser()
