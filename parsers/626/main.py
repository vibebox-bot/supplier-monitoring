import os
import re
import sys
import json
import time
import base64
import uuid
import requests

from datetime import datetime
from zoneinfo import ZoneInfo
from urllib.parse import urljoin, urlparse, parse_qs, urlencode, urlunparse

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter


# =====================================================
# НАСТРОЙКИ
# =====================================================

SUPPLIER = "626"
SUPPLIER_NAME = "Фабричная 626"

BASE = "https://venera7km.com.ua"

CATEGORY_LIMIT = None
BATCH_SIZE = 200

EMAIL = os.getenv("FABRICHNAYA_626_EMAIL", "")
PASSWORD = os.getenv("FABRICHNAYA_626_PASSWORD", "")

OUTPUT_DIR = os.path.abspath("output/626")
FILE_PATH = os.path.join(OUTPUT_DIR, "626_LIVE.xlsx")

STATUS_PATH = os.path.join(OUTPUT_DIR, "status.json")
LOCK_FILE = os.path.join(OUTPUT_DIR, "lock.txt")

GOOGLE_SCRIPT_URL = os.getenv("GOOGLE_SCRIPT_URL", "")
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY", "")

TIMEZONE = ZoneInfo("Europe/Kyiv")

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                  "AppleWebKit/537.36 (KHTML, like Gecko) "
                  "Chrome/131.0.0.0 Safari/537.36",
    "Accept-Language": "ru-RU,ru;q=0.9,uk;q=0.8,en-US;q=0.7,en;q=0.6",
}

session = requests.Session()
session.headers.update(HEADERS)

START_TIME = None


# =====================================================
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# =====================================================

def now():
    return datetime.now(TIMEZONE)


def clean(value):
    return re.sub(r"\s+", " ", str(value or "")).strip()


def log(message):
    print(message, flush=True)


def make_absolute_url(url):
    if not url:
        return ""

    return urljoin(BASE, url.strip())


def parse_price(value):
    """
    Преобразует цену в число и отдельно определяет валюту.
    """

    value = clean(value)

    currency = ""

    if "$" in value or "USD" in value.upper():
        currency = "USD"
    elif "₴" in value or "грн" in value.lower() or "UAH" in value.upper():
        currency = "UAH"
    elif "€" in value or "EUR" in value.upper():
        currency = "EUR"

    normalized = value.replace("\xa0", "").replace(" ", "")
    normalized = normalized.replace(",", ".")

    match = re.search(r"\d+(?:\.\d+)?", normalized)

    if not match:
        return None, currency

    try:
        return round(float(match.group()), 2), currency
    except ValueError:
        return None, currency


def update_page_url(url, page):
    """
    Корректно заменяет параметр page, не дублируя его.
    """

    parsed = urlparse(url)
    params = parse_qs(parsed.query)

    params["page"] = [str(page)]

    return urlunparse((
        parsed.scheme,
        parsed.netloc,
        parsed.path,
        parsed.params,
        urlencode(params, doseq=True),
        parsed.fragment
    ))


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

    except OSError:
        return False


def set_lock(state):

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    if state:
        with open(LOCK_FILE, "w", encoding="utf-8") as file:
            file.write(str(time.time()))
    else:
        if os.path.exists(LOCK_FILE):
            os.remove(LOCK_FILE)


# =====================================================
# STATUS
# =====================================================

def save_status(
    running=False,
    progress=0,
    user="-",
    file_path="",
    products_count=0
):

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    data = {
        "running": running,
        "progress": progress,
        "user": user,
        "time": now().strftime("%Y-%m-%d %H:%M:%S"),
        "file_path": file_path,
        "products_count": products_count
    }

    tmp = STATUS_PATH + ".tmp"

    with open(tmp, "w", encoding="utf-8") as file:
        json.dump(data, file, ensure_ascii=False, indent=2)

    os.replace(tmp, STATUS_PATH)


# =====================================================
# HTTP
# =====================================================

def get_soup(url):

    last_error = None

    for attempt in range(3):

        try:
            response = session.get(url, timeout=40)

            if response.status_code == 200:
                return BeautifulSoup(response.text, "html.parser")

            last_error = f"HTTP {response.status_code}: {url}"

            if response.status_code in (403, 429, 503):
                time.sleep(3 * (attempt + 1))
            else:
                time.sleep(1)

        except requests.RequestException as error:
            last_error = str(error)
            time.sleep(2)

    raise RuntimeError(
        f"Не удалось загрузить страницу: {url}. {last_error}"
    )


# =====================================================
# LOGIN
# =====================================================

def login():

    if not EMAIL or not PASSWORD:
        raise RuntimeError(
            "Не заданы FABRICHNAYA_626_EMAIL и FABRICHNAYA_626_PASSWORD"
        )

    login_url = BASE + "/login-ru"

    log("Авторизация на сайте...")

    response = session.get(login_url, timeout=40)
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
        timeout=40
    )

    response.raise_for_status()

    account = session.get(BASE, timeout=40)
    account.raise_for_status()

    page_text = account.text.lower()

    if "logout" in page_text or "выход" in page_text:
        log("Авторизация успешна.")
    else:
        raise RuntimeError(
            "Не удалось подтвердить авторизацию на сайте."
        )


# =====================================================
# CATEGORIES
# =====================================================

def get_categories():

    soup = get_soup(BASE)

    categories = []

    menu = soup.select_one("ul.ds-menu-catalog-items")

    if not menu:
        raise RuntimeError(
            "Не найдено меню категорий: ul.ds-menu-catalog-items"
        )

    for li in menu.find_all("li", recursive=False):

        link = li.select_one(
            "a.ds-menu-maincategories-item-title"
        )

        if not link:
            continue

        href = make_absolute_url(link.get("href", ""))

        if href and href not in categories:
            categories.append(href)

    log(f"Найдено категорий: {len(categories)}")

    return categories


# =====================================================
# PAGINATION
# =====================================================

def get_last_page(soup):

    pages = [1]

    for link in soup.select("ul.pagination a"):

        href = link.get("href", "")

        match = re.search(r"[?&]page=(\d+)", href)

        if match:
            pages.append(int(match.group(1)))

    return max(pages)


# =====================================================
# PARSE CATEGORY
# =====================================================

def parse_category(category_url):

    products = []

    first_page = get_soup(category_url)

    last_page = get_last_page(first_page)

    log(f"Страниц в категории: {last_page}")

    for page in range(1, last_page + 1):

        if page == 1:
            soup = first_page
        else:
            page_url = update_page_url(category_url, page)
            soup = get_soup(page_url)

        cards = soup.select("div.ds-module-item.product-layout")

        for card in cards:

            title_element = card.select_one("a.ds-module-title")

            if not title_element:
                continue

            title = clean(title_element.get_text())

            url = make_absolute_url(
                title_element.get("href", "")
            )

            sku_element = card.select_one(".ds-module-code")

            sku = ""

            if sku_element:
                sku = clean(
                    sku_element.get_text()
                ).replace("Код товара:", "").strip()

            price_element = card.select_one(".ds-price-new")

            raw_price = ""

            if price_element:
                raw_price = clean(price_element.get_text())

            price, currency = parse_price(raw_price)

            stock = card.select_one(".ds-module-stock")

            if stock:
                status = clean(stock.get_text())
            else:
                button = card.select_one(".ds-module-cart button")
                status = clean(button.get_text()) if button else ""

            if not title or not url:
                continue

            products.append({
                "sku": sku,
                "title": title,
                "price": price if price is not None else "",
                "currency": currency,
                "availability": status,
                "url": url
            })

    return products


# =====================================================
# GOOGLE APPS SCRIPT
# =====================================================

def post_to_google(payload):

    if not GOOGLE_SCRIPT_URL:
        raise RuntimeError("Не задан GOOGLE_SCRIPT_URL")

    if not GOOGLE_API_KEY:
        raise RuntimeError("Не задан GOOGLE_API_KEY")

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
            f"Google Apps Script вернул некорректный ответ: "
            f"{response.text[:500]}"
        )

    if not result.get("success"):
        raise RuntimeError(
            f"Google Apps Script: {result}"
        )

    return result


# =====================================================
# UNIQUE PRODUCTS
# =====================================================

def get_unique_products(products):

    unique = {}
    duplicates = 0

    for product in products:

        url = product["url"]

        if not url:
            continue

        if url in unique:
            duplicates += 1

        unique[url] = product

    return list(unique.values()), duplicates


# =====================================================
# GOOGLE SHEETS UPLOAD
# =====================================================


def send_to_google(products):

    log("Начинаем передачу в Google Таблицу...")

    # Создаём единый ID для всей загрузки
    upload_id = str(uuid.uuid4())

    log(f"ID загрузки: {upload_id}")

    # Начинаем загрузку
    post_to_google({
        "action": "start_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id
    })

    total = len(products)

    # Передаём товары партиями
    for start in range(0, total, BATCH_SIZE):

        batch = products[start:start + BATCH_SIZE]

        post_to_google({
            "action": "upload_batch",
            "supplier": SUPPLIER,
            "upload_id": upload_id,
            "products": batch
        })

        uploaded = min(start + len(batch), total)

        log(f"Передано: {uploaded} / {total}")

    # Завершаем загрузку
    post_to_google({
        "action": "finish_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id,
        "expected_count": total
    })

    log("Google Таблица обновлена!")



# =====================================================
# EXCEL
# =====================================================

def style_sheet(ws):

    header_font = Font(
        bold=True,
        color="FFFFFF"
    )

    for cell in ws[1]:
        cell.font = header_font
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    widths = {}

    for row in ws.iter_rows():

        for cell in row:

            cell.alignment = Alignment(
                vertical="center"
            )

            if cell.value is not None:
                length = len(str(cell.value))
                widths[cell.column] = max(
                    widths.get(cell.column, 0),
                    min(length + 2, 60)
                )

    for column, width in widths.items():
        ws.column_dimensions[
            get_column_letter(column)
        ].width = max(width, 12)


def create_excel(products, started_at, finished_at, duplicates):

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    wb = Workbook()

    info = wb.active
    info.title = "Информация о парсинге"

    duration = round(
        (finished_at - started_at).total_seconds(),
        2
    )

    info.append(["Параметр", "Значение"])
    info.append(["Поставщик", SUPPLIER_NAME])
    info.append(["Код поставщика", SUPPLIER])
    info.append(["Начало парсинга", started_at.strftime("%Y-%m-%d %H:%M:%S")])
    info.append(["Завершение парсинга", finished_at.strftime("%Y-%m-%d %H:%M:%S")])
    info.append(["Длительность, сек.", duration])
    info.append(["Товаров в Excel", len(products)])
    info.append(["Повторяющихся URL", duplicates])
    info.append(["Статус", "Успешно"])

    style_sheet(info)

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

    style_sheet(ws)

    tmp_path = FILE_PATH + ".tmp"

    wb.save(tmp_path)

    os.replace(tmp_path, FILE_PATH)

    log(f"Excel сохранён: {FILE_PATH}")


# =====================================================
# GOOGLE DRIVE EXCEL UPLOAD
# =====================================================

def upload_excel(products):

    log("Загружаем Excel в Google Drive...")

    filename = (
        f"626_{now().strftime('%Y-%m-%d_%H-%M-%S')}.xlsx"
    )

    with open(FILE_PATH, "rb") as file:
        excel_base64 = base64.b64encode(
            file.read()
        ).decode("utf-8")

    post_to_google({
        "action": "upload_excel",
        "supplier": SUPPLIER,
        "filename": filename,
        "file_base64": excel_base64,
        "products_count": len(products)
    })

    log("Excel успешно отправлен в Google Drive!")


# =====================================================
# MAIN
# =====================================================

def run_parser():

    global START_TIME

    user = sys.argv[1] if len(sys.argv) > 1 else "-"

    if is_locked():
        raise RuntimeError(
            "Парсер уже выполняется. Обнаружен активный lock-файл."
        )

    set_lock(True)

    try:

        START_TIME = now()

        log("===================================")
        log(f"Запуск парсера: {SUPPLIER_NAME}")
        log(f"Время начала: {START_TIME.strftime('%Y-%m-%d %H:%M:%S')}")
        log("===================================")

        save_status(
            True,
            0,
            user,
            FILE_PATH
        )

        login()

        categories = get_categories()

        if CATEGORY_LIMIT:
            categories = categories[:CATEGORY_LIMIT]

        total_categories = len(categories)

        if total_categories == 0:
            raise RuntimeError("Не найдено ни одной категории.")

        all_products = []

        for index, category in enumerate(categories, 1):

            log(
                f"Категория {index}/{total_categories}: {category}"
            )

            products = parse_category(category)

            all_products.extend(products)

            progress = int(
                index / total_categories * 100
            )

            save_status(
                True,
                progress,
                user,
                FILE_PATH,
                len(all_products)
            )

            log(
                f"Получено товаров: {len(products)}. "
                f"Всего: {len(all_products)}"
            )

            time.sleep(0.2)

        if not all_products:
            raise RuntimeError("Парсер не собрал ни одного товара.")

        unique_products, duplicates = get_unique_products(
            all_products
        )

        log(f"Всего подготовлено товаров: {len(all_products)}")
        log(f"Уникальных товаров для Google: {len(unique_products)}")
        log(f"Повторяющихся URL: {duplicates}")

        finished_at = now()

        create_excel(
            all_products,
            START_TIME,
            finished_at,
            duplicates
        )

        upload_excel(all_products)

        send_to_google(unique_products)

        save_status(
            False,
            100,
            user,
            FILE_PATH,
            len(all_products)
        )

        log("===================================")
        log(f"{SUPPLIER_NAME}: проверка завершена успешно!")
        log("===================================")

    except Exception as error:

        save_status(
            False,
            0,
            user,
            FILE_PATH
        )

        log(f"ОШИБКА ПАРСЕРА: {error}")

        raise

    finally:
        set_lock(False)


if __name__ == "__main__":
    run_parser()
