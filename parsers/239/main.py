
import os
import sys
import re
import json
import time
import base64
import requests

from datetime import datetime
from urllib.parse import urljoin, urlparse, parse_qs, urlencode, urlunparse
from bs4 import BeautifulSoup
from openpyxl import Workbook
from io import BytesIO


# =====================================================
# НАСТРОЙКИ
# =====================================================

USER = sys.argv[1] if len(sys.argv) > 1 else "-"

print("🔥 STARTED Masterberg / Харьковская 239")

BASE = "https://masterberg.com.ua"
SUPPLIER = "239"

CATEGORY_LIMIT = None
BATCH_SIZE = 200

EMAIL = os.getenv("MASTERBERG_EMAIL", "")
PASSWORD = os.getenv("MASTERBERG_PASSWORD", "")

GOOGLE_SCRIPT_URL = os.getenv("GOOGLE_SCRIPT_URL", "")
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY", "")

OUTPUT_DIR = os.path.abspath("output/239")
FILE_PATH = os.path.join(OUTPUT_DIR, "239_LIVE.xlsx")
STATUS_PATH = os.path.join(OUTPUT_DIR, "status.json")
LOCK_FILE = os.path.join(OUTPUT_DIR, "lock.txt")

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "uk-UA,uk;q=0.9,ru;q=0.8,en;q=0.7"
}

session = requests.Session()
session.headers.update(HEADERS)


# =====================================================
# LOCK
# =====================================================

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

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    if state:

        with open(LOCK_FILE, "w", encoding="utf-8") as f:
            f.write(str(time.time()))

    elif os.path.exists(LOCK_FILE):
        os.remove(LOCK_FILE)


# =====================================================
# STATUS
# =====================================================

def save_status(running=False, progress=0, user="", file_path=""):

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    data = {
        "running": running,
        "progress": progress,
        "user": user,
        "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "file_path": file_path
    }

    tmp = STATUS_PATH + ".tmp"

    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    os.replace(tmp, STATUS_PATH)


# =====================================================
# LOGIN
# =====================================================


def login():

    if not EMAIL or not PASSWORD:
        raise RuntimeError(
            "Не заданы MASTERBERG_EMAIL и MASTERBERG_PASSWORD"
        )

    login_url = BASE + "/login/"

    response = session.get(login_url, timeout=30)
    response.raise_for_status()

    soup = BeautifulSoup(response.text, "html.parser")

    login_form = None

    for form in soup.select("form"):

        names = {
            inp.get("name")
            for inp in form.select("input[name]")
        }

        if "email" in names and "password" in names:
            login_form = form
            break

    if not login_form:
        raise RuntimeError(
            "Не найдена форма авторизации Masterberg"
        )

    payload = {}

    for inp in login_form.select("input[name]"):
        name = inp.get("name")
        payload[name] = inp.get("value", "")

    payload["email"] = EMAIL
    payload["password"] = PASSWORD

    action = login_form.get("action") or login_url
    post_url = urljoin(login_url, action)

    response = session.post(
        post_url,
        data=payload,
        headers={"Referer": login_url},
        timeout=30,
        allow_redirects=True
    )

    response.raise_for_status()

    if "/login" in response.url.lower():
        raise RuntimeError(
            "Авторизация Masterberg не пройдена. "
            "Проверь логин и пароль."
        )

    print("✅ MASTERBERG LOGIN SUCCESS")
    print("🔗 LOGIN URL:", response.url)


# =====================================================
# HTTP
# =====================================================

def get_soup(url):

    for attempt in range(3):

        try:

            response = session.get(url, timeout=30)

            if response.status_code == 200:
                return BeautifulSoup(response.text, "html.parser")

            print(
                f"⚠️ HTTP {response.status_code}: {url}"
            )

        except requests.RequestException as error:

            print(f"⚠️ Request error: {error}")

        time.sleep(attempt + 1)

    raise RuntimeError(f"Не удалось загрузить страницу: {url}")


def clean(value):

    return re.sub(r"\s+", " ", value).strip() if value else ""


# =====================================================
# PRICE
# =====================================================

def parse_price(value):

    value = clean(value)

    currency = ""

    if "₴" in value or "грн" in value.lower():
        currency = "UAH"

    elif "$" in value:
        currency = "USD"

    elif "€" in value:
        currency = "EUR"

    numbers = re.findall(r"\d[\d\s]*(?:[.,]\d+)?", value)

    if not numbers:
        return "", currency

    raw = numbers[0].replace(" ", "").replace(",", ".")

    try:
        price = f"{float(raw):.2f}"
    except ValueError:
        price = ""

    return price, currency


# =====================================================
# AVAILABILITY
# =====================================================

def parse_availability(value):

    value = clean(value)
    low = value.lower()

    if not value:
        return "Не указано"

    if any(x in low for x in (
        "нет в наличии",
        "нет в продаже",
        "недоступен",
        "отсутствует"
    )):
        return "Нет в наличии"

    if any(x in low for x in (
        "купить",
        "в корзину",
        "заказать",
        "в наличии"
    )):
        return "В наличии"

    return value


# =====================================================
# GOOGLE APPS SCRIPT
# =====================================================

def google_request(payload):

    if not GOOGLE_SCRIPT_URL or not GOOGLE_API_KEY:
        raise RuntimeError(
            "Не заданы GOOGLE_SCRIPT_URL или GOOGLE_API_KEY"
        )

    payload["api_key"] = GOOGLE_API_KEY

    response = requests.post(
        GOOGLE_SCRIPT_URL,
        json=payload,
        timeout=180
    )

    response.raise_for_status()

    try:
        result = response.json()
    except ValueError:
        raise RuntimeError(
            "Google Apps Script вернул не JSON: "
            + response.text[:500]
        )

    if isinstance(result, dict):
        if result.get("success") is False or result.get("error"):
            raise RuntimeError(str(result))

    return result


def send_to_google(products):

    upload_id = (
        SUPPLIER + "_" +
        datetime.now().strftime("%Y%m%d%H%M%S")
    )

    print(f"📤 GOOGLE UPLOAD: {len(products)} products")

    google_request({
        "action": "start_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id
    })

    for start in range(0, len(products), BATCH_SIZE):

        batch = products[start:start + BATCH_SIZE]

        google_request({
            "action": "upload_batch",
            "supplier": SUPPLIER,
            "upload_id": upload_id,
            "products": batch
        })

        print(
            f"📦 Uploaded {min(start + len(batch), len(products))}"
            f" / {len(products)}"
        )

    google_request({
        "action": "finish_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id,
        "expected_count": len(products)
    })

    print("✅ GOOGLE SHEETS UPLOAD COMPLETED")


# =====================================================
# EXCEL UPLOAD TO GOOGLE DRIVE
# =====================================================



def upload_excel_to_google(products):

    now = datetime.now()

    date_text = now.strftime("%Y-%m-%d")
    time_text = now.strftime("%H:%M:%S")

    filename = f"239_{now.strftime('%Y-%m-%d_%H-%M-%S')}.xlsx"

    wb = Workbook()

    # ---------------------------------------------
    # ИНФОРМАЦИЯ О ПАРСИНГЕ
    # ---------------------------------------------

    info_ws = wb.active
    info_ws.title = "Информация о парсинге"

    info_ws.append(["Параметр", "Значение"])
    info_ws.append(["Поставщик", "Харьковская 239"])
    info_ws.append(["Дата парсинга", date_text])
    info_ws.append(["Время парсинга", time_text])
    info_ws.append(["Количество товаров", len(products)])

    info_ws.column_dimensions["A"].width = 25
    info_ws.column_dimensions["B"].width = 30

    # ---------------------------------------------
    # ТОВАРЫ
    # ---------------------------------------------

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

    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 55
    ws.column_dimensions["C"].width = 15
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 22
    ws.column_dimensions["F"].width = 70

    # ---------------------------------------------
    # СОХРАНЕНИЕ И ЗАГРУЗКА В GOOGLE DRIVE
    # ---------------------------------------------

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    tmp_file = FILE_PATH + ".tmp"

    wb.save(tmp_file)
    os.replace(tmp_file, FILE_PATH)

    with open(FILE_PATH, "rb") as f:
        file_base64 = base64.b64encode(f.read()).decode("utf-8")

    google_request({
        "action": "upload_excel",
        "supplier": SUPPLIER,
        "filename": filename,
        "products_count": len(products),
        "file_base64": file_base64
    })

    print(f"✅ Excel сохранён и загружен: {filename}")




# =====================================================
# CATEGORIES
# =====================================================

def get_categories():

    soup = get_soup(BASE)

    categories = []
    seen = set()

    for a in soup.select(
        "#menu-list a.dropdown-img, "
        "#menu-list .dropdown-menu-simple a"
    ):

        href = a.get("href", "").strip()

        if not href or href.startswith("javascript"):
            continue

        if "route=product/category" in href:

            match = re.search(r"path=([\d_]+)", href)

            if not match:
                continue

            url = (
                BASE +
                "/index.php?route=product/category&path=" +
                match.group(1)
            )

        else:
            url = urljoin(BASE + "/", href)

        if url not in seen:
            seen.add(url)
            categories.append(url)

    print("📂 TOTAL CATEGORIES:", len(categories))

    return categories


# =====================================================
# LAST PAGE
# =====================================================

def get_last_page(soup):

    pages = [1]

    # Страницы из ссылок пагинации
    for a in soup.select("ul.pagination a[href]"):

        href = a.get("href", "")

        match = re.search(r"[?&]page=(\d+)", href)

        if match:
            pages.append(int(match.group(1)))

    # Общее количество товаров из текста:
    # "Показано с 61 по 75 из 311"
    text = clean(soup.get_text(" ", strip=True))

    match = re.search(
        r"Показано\s+с\s+\d+\s+по\s+\d+\s+из\s+(\d+)",
        text,
        re.IGNORECASE
    )

    if match:

        total_products = int(match.group(1))

        # Ищем количество товаров на странице
        shown = re.search(
            r"Показано\s+с\s+(\d+)\s+по\s+(\d+)\s+из\s+\d+",
            text,
            re.IGNORECASE
        )

        if shown:

            first = int(shown.group(1))
            last = int(shown.group(2))
            per_page = last - first + 1

            if per_page > 0:
                pages.append(
                    (total_products + per_page - 1) // per_page
                )

    return max(pages)

# =====================================================
# PARSE CATEGORY
# =====================================================


def parse_category(cat_url):
    items = []
    first = get_soup(cat_url)
    last_page = get_last_page(first)

    seen_urls = set()

    for page in range(1, last_page + 1):

        if page == 1:
            soup = first
        else:
            parsed = urlparse(cat_url)
            params = parse_qs(parsed.query)
            params["page"] = [str(page)]
            query = urlencode(params, doseq=True)
            page_url = urlunparse(parsed._replace(query=query))

            if not parsed.query:
                page_url = cat_url + f"?page={page}"

            soup = get_soup(page_url)

        cards = soup.select("div.product-thumb")

        for card in cards:
            a = card.select_one(
                ".product-name a[href*='product_id='], "
                ".image-carousel-category a[href*='product_id='], "
                "a[href*='product_id=']"
            )

            if not a:
                continue

            href = a.get("href", "").strip()
            
            url = urljoin(BASE, href)

            if not href or url in seen_urls:
                continue

            name_el = card.select_one(".product-name a")

            title = clean(name_el.get_text()) if name_el else ""

            if not title:
                image = card.select_one(".image img")
                title = clean(
                    image.get("alt", "") or image.get("title", "")
                ) if image else ""


            if not title:
                continue

            sku_el = card.select_one(".product-model")
            sku = clean(sku_el.get_text()) if sku_el else ""

            price_el = card.select_one("p.price span")
            price_text = clean(price_el.get_text()) if price_el else ""
            price, currency = parse_price(price_text)

            btn = card.select_one(".actions .cart button span")
            status_text = clean(btn.get_text()) if btn else ""
            availability = parse_availability(status_text)

            items.append({
                "sku": sku,
                "title": title,
                "price": price,
                "currency": currency,
                "availability": availability,
                "url": url
            })

            seen_urls.add(url)

        # Дополнительный поиск карточек по product_id
        for a in soup.select('a[href*="product_id="]'):

            href = a.get("href", "").strip()
            url = urljoin(BASE, href)

            if not href or url in seen_urls:
                continue

            card = a.find_parent("div", class_="product-thumb")

            if not card:
                continue

            name_link = card.select_one(".product-name a")

            if not name_link:
                continue

            title = clean(name_link.get_text())

            if not title:
                continue

            sku_el = card.select_one(".product-model")
            sku = clean(sku_el.get_text()) if sku_el else ""

            price_el = card.select_one("p.price span")
            price_text = clean(price_el.get_text()) if price_el else ""
            price, currency = parse_price(price_text)

            btn = card.select_one(".actions .cart button span")
            status_text = clean(btn.get_text()) if btn else ""
            availability = parse_availability(status_text)

            items.append({
                "sku": sku,
                "title": title,
                "price": price,
                "currency": currency,
                "availability": availability,
                "url": url
            })

            seen_urls.add(url)

    print(
        f"📊 CATEGORY CHECK: {len(items)} товаров собрано из {last_page} страниц"
    )

    return items

# =====================================================
# MAIN
# =====================================================

def run_parser():

    if is_locked():
        print("⚠️ PARSER ALREADY RUNNING")
        return

    set_lock(True)

    try:

        os.makedirs(OUTPUT_DIR, exist_ok=True)

        save_status(True, 0, USER, FILE_PATH)

        login()

        categories = get_categories()

        if CATEGORY_LIMIT:
            categories = categories[:CATEGORY_LIMIT]

        total_categories = len(categories)

        if total_categories == 0:
            raise RuntimeError("Категории не найдены")

        products_by_url = {}

        for index, category in enumerate(categories, 1):

            progress = int(index / total_categories * 100)

            save_status(
                True,
                progress,
                USER,
                FILE_PATH
            )

            print(
                f"📂 CATEGORY {index}/{total_categories}: {category}"
            )

            items = parse_category(category)

            for product in items:

                url = product["url"]

                # URL — уникальный ключ товара
                products_by_url[url] = product

            print(
                f"📦 CATEGORY PRODUCTS: {len(items)}"
            )

            time.sleep(0.2)

        products = list(products_by_url.values())
        if not products:
            raise RuntimeError(
                "Masterberg: товары не найдены. "
                "Проверь авторизацию и структуру страниц."
            )

        print("📊 UNIQUE PRODUCTS:", len(products))

        # ---------------------------------------------
        # GOOGLE SHEETS
        # ---------------------------------------------

        send_to_google(products)

        # ---------------------------------------------
        # GOOGLE DRIVE EXCEL
        # ---------------------------------------------
        upload_excel_to_google(products)

        save_status(
            False,
            100,
            USER,
            FILE_PATH
        )

        print("✅ DONE Masterberg")
        print("📊 TOTAL PRODUCTS:", len(products))

    except Exception as error:

        save_status(
            False,
            0,
            USER,
            FILE_PATH
        )

        print("❌ PARSER ERROR:", str(error))
        raise

    finally:

        set_lock(False)


if __name__ == "__main__":
    run_parser()
