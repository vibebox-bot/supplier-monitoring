
import os
import re
import sys
import json
import time
import uuid
import base64
import requests

from datetime import datetime
from zoneinfo import ZoneInfo
from urllib.parse import urljoin, urlsplit, urlunsplit

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# =====================================================
# НАСТРОЙКИ
# =====================================================

SUPPLIER = "4425-4426_Gold_Top"
SUPPLIER_NAME = "Харьковская 4425-4426 Gold Top"

BASE = "https://gold-tor.com.ua"

CATEGORY_LIMIT = None
BATCH_SIZE = 200

EMAIL = os.getenv("GOLD_TOP_4425_4426_EMAIL", "")
PASSWORD = os.getenv("GOLD_TOP_4425_4426_PASSWORD", "")

GOOGLE_SCRIPT_URL = os.getenv("GOOGLE_SCRIPT_URL", "")
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY", "")

USER = sys.argv[1] if len(sys.argv) > 1 else "-"

TIMEZONE = ZoneInfo("Europe/Kyiv")

OUTPUT_DIR = os.path.abspath(
    f"output/{SUPPLIER}"
)

FILE_PATH = os.path.join(
    OUTPUT_DIR,
    f"{SUPPLIER}_LIVE.xlsx"
)

STATUS_PATH = os.path.join(
    OUTPUT_DIR,
    "status.json"
)

LOCK_FILE = os.path.join(
    OUTPUT_DIR,
    "lock.txt"
)

PRICE_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": (
        "text/html,application/xhtml+xml,"
        "application/xml;q=0.9,image/avif,"
        "image/webp,image/apng,*/*;q=0.8"
    ),
    "Accept-Language": (
        "uk-UA,uk;q=0.9,ru;q=0.8,en-US;q=0.7,en;q=0.6"
    ),
    "Connection": "keep-alive",
    "Upgrade-Insecure-Requests": "1",
}

session = requests.Session()
session.headers.update(PRICE_HEADERS)


# =====================================================
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# =====================================================

def now():
    return datetime.now(TIMEZONE)


def clean(value):
    return re.sub(
        r"\s+",
        " ",
        str(value or "")
    ).strip()


def normalize_url(url):
    if not url:
        return ""

    url = urljoin(BASE, url.strip())

    parts = urlsplit(url)

    return urlunsplit((
        parts.scheme,
        parts.netloc,
        parts.path.rstrip("/"),
        "",
        ""
    ))


def parse_price(price_text):
    """
    Преобразует цену в число и определяет валюту.
    """

    text = clean(price_text)

    if not text:
        return "", ""

    upper = text.upper()

    currency = ""

    if "$" in text or "USD" in upper:
        currency = "USD"

    elif "€" in text or "EUR" in upper:
        currency = "EUR"

    elif "₴" in text or "ГРН" in upper or "UAH" in upper:
        currency = "UAH"

    elif "₽" in text or "РУБ" in upper or "RUB" in upper:
        currency = "RUB"

    elif "PLN" in upper or "ZŁ" in upper:
        currency = "PLN"

    number = re.sub(
        r"[^\d,.]",
        "",
        text
    )

    if not number:
        return "", currency

    if "," in number and "." in number:
        if number.rfind(",") > number.rfind("."):
            number = number.replace(".", "")
            number = number.replace(",", ".")
        else:
            number = number.replace(",", "")

    elif "," in number:
        parts = number.split(",")

        if len(parts[-1]) in (1, 2):
            number = number.replace(",", ".")
        else:
            number = number.replace(",", "")

    try:
        return round(float(number), 2), currency

    except (ValueError, TypeError):
        return "", currency


# =====================================================
# STATUS
# =====================================================

def save_status(
    running=False,
    progress=0,
    message="",
    file_path=""
):
    os.makedirs(
        OUTPUT_DIR,
        exist_ok=True
    )

    data = {
        "supplier": SUPPLIER,
        "supplier_name": SUPPLIER_NAME,
        "running": running,
        "progress": progress,
        "message": message,
        "user": USER,
        "time": now().strftime("%Y-%m-%d %H:%M:%S"),
        "file_path": file_path or FILE_PATH
    }

    tmp = STATUS_PATH + ".tmp"

    with open(
        tmp,
        "w",
        encoding="utf-8"
    ) as f:
        json.dump(
            data,
            f,
            ensure_ascii=False,
            indent=2
        )

    os.replace(
        tmp,
        STATUS_PATH
    )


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

    os.makedirs(
        OUTPUT_DIR,
        exist_ok=True
    )

    if state:

        with open(
            LOCK_FILE,
            "w",
            encoding="utf-8"
        ) as f:
            f.write(str(time.time()))

    elif os.path.exists(LOCK_FILE):
        os.remove(LOCK_FILE)


# =====================================================
# HTTP
# =====================================================

def get_soup(url, referer=None):

    for attempt in range(3):

        try:
            headers = {
                "User-Agent": PRICE_HEADERS["User-Agent"],
                "Accept": PRICE_HEADERS["Accept"],
                "Accept-Language": PRICE_HEADERS["Accept-Language"],
                "Connection": "keep-alive",
            }

            if referer:
                headers["Referer"] = referer

            response = session.get(
                url,
                headers=headers,
                timeout=40,
                allow_redirects=True
            )

            if response.status_code == 200:
                return BeautifulSoup(
                    response.text,
                    "html.parser"
                )

            if response.status_code == 429:
                print(
                    f"⚠️ HTTP 429. Попытка {attempt + 1}/3"
                )

                time.sleep(5 * (attempt + 1))
                continue

            if response.status_code in (403, 503):
                raise RuntimeError(
                    f"Доступ заблокирован: HTTP {response.status_code}"
                )

            print(
                f"⚠️ HTTP {response.status_code}: {url}"
            )

        except requests.RequestException as e:
            print(
                f"⚠️ Ошибка запроса: {e}"
            )

            if attempt == 2:
                raise

            time.sleep(3)

    raise RuntimeError(
        f"Не удалось загрузить страницу: {url}"
    )


# =====================================================
# АВТОРИЗАЦИЯ
# =====================================================

def login():

    print("🔐 Авторизация на Gold Top...")

    if not EMAIL or not PASSWORD:
        raise RuntimeError(
            "Не заданы GOLD_TOP_4425_4426_EMAIL "
            "и GOLD_TOP_4425_4426_PASSWORD"
        )

    login_url = BASE + "/my-account/"

    time.sleep(2)

    response = session.get(
        login_url,
        timeout=40,
        allow_redirects=True
    )

    if response.status_code != 200:
        raise RuntimeError(
            f"Ошибка страницы авторизации: HTTP {response.status_code}"
        )

    soup = BeautifulSoup(
        response.text,
        "html.parser"
    )

    form = soup.select_one(
        "form.woocommerce-form-login"
    )

    if not form:
        form = soup.select_one(
            "form.woocommerce-form.woocommerce-form-login"
        )

    if not form:
        os.makedirs(OUTPUT_DIR, exist_ok=True)

        with open(
            os.path.join(OUTPUT_DIR, "login_debug.html"),
            "w",
            encoding="utf-8"
        ) as f:
            f.write(response.text)

        raise RuntimeError(
            "Форма авторизации не найдена"
        )

    nonce = form.select_one(
        "input[name='woocommerce-login-nonce']"
    )

    if not nonce:
        raise RuntimeError(
            "Не найден nonce авторизации"
        )

    nonce_value = clean(
        nonce.get("value", "")
    )

    if not nonce_value:
        raise RuntimeError(
            "Nonce авторизации пустой"
        )

    action = form.get("action") or (
        login_url + "?action=login"
    )

    action = urljoin(
        login_url,
        action
    )

    payload = {
        "username": EMAIL,
        "password": PASSWORD,
        "woocommerce-login-nonce": nonce_value,
        "_wp_http_referer": "/my-account/",
        "login": "Увійти",
        "rememberme": "forever"
    }

    headers = {
        "User-Agent": PRICE_HEADERS["User-Agent"],
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": PRICE_HEADERS["Accept-Language"],
        "Content-Type": "application/x-www-form-urlencoded",
        "Referer": login_url,
        "Origin": BASE,
    }

    time.sleep(1)

    response = session.post(
        action,
        data=payload,
        headers=headers,
        timeout=40,
        allow_redirects=True
    )

    if response.status_code == 429:
        raise RuntimeError(
            "Сайт ограничил авторизацию: HTTP 429"
        )

    response_soup = BeautifulSoup(
        response.text,
        "html.parser"
    )

    response_text = response_soup.get_text(
        " ",
        strip=True
    ).lower()

    success_markers = [
        "вийти",
        "вихід",
        "выйти",
        "logout",
        "мій акаунт",
        "мій обліковий запис",
        "my account"
    ]

    if any(
        marker in response_text
        for marker in success_markers
    ):
        print("✅ Авторизация успешна")
        return True

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    with open(
        os.path.join(OUTPUT_DIR, "login_after_post.html"),
        "w",
        encoding="utf-8"
    ) as f:
        f.write(response.text)

    raise RuntimeError(
        "Не удалось подтвердить авторизацию"
    )


# =====================================================
# КАТЕГОРИИ
# =====================================================

def get_categories():

    print("📂 Загружаем категории...")

    soup = get_soup(
        BASE + "/",
        referer=BASE + "/my-account/"
    )

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    with open(
        os.path.join(OUTPUT_DIR, "category_debug.html"),
        "w",
        encoding="utf-8"
    ) as f:
        f.write(str(soup))

    menu = soup.select_one(
        "ul#menu-category-menu-marketplace-2"
    )

    if menu:
        links = menu.select(
            "li.item-level-0 a[href*='/product-category/']"
        )
    else:
        links = soup.select(
            "a[href*='/product-category/']"
        )

    categories = []
    seen = set()

    for link in links:

        url = normalize_url(
            link.get("href", "")
        )

        if not url:
            continue

        if "/product-category/" not in url:
            continue

        if url in seen:
            continue

        name = clean(
            link.get_text(" ", strip=True)
        )

        if not name:
            continue

        seen.add(url)

        categories.append({
            "name": name,
            "url": url
        })

    print(
        f"📂 Найдено категорий: {len(categories)}"
    )

    if not categories:
        raise RuntimeError(
            "Категории не найдены. Проверьте авторизацию и структуру сайта."
        )

    return categories


# =====================================================
# ТОВАРЫ В КАТЕГОРИИ
# =====================================================

def parse_category(category):

    category_url = category["url"]
    category_name = category["name"]

    print(
        f"\n📁 Категория: {category_name}"
    )

    result = []

    seen_skus = set()
    seen_urls = set()

    page = 1
    next_url = category_url

    while True:

        print(
            f"   Страница {page}: {next_url}"
        )

        soup = get_soup(
            next_url,
            referer=category_url
        )

        cards = soup.select(
            "div.wd-product"
        )

        if not cards:
            break

        added = 0

        for card in cards:

            product_link = card.select_one(
                "h3.wd-entities-title a[href]"
            )

            if not product_link:
                continue

            url = normalize_url(
                product_link.get("href", "")
            )

            if not url:
                continue

            title = clean(
                product_link.get_text(
                    " ",
                    strip=True
                )
            )

            if not title:
                continue

            sku_element = card.select_one(
                "[data-product_sku]"
            )

            sku = ""

            if sku_element:
                sku = clean(
                    sku_element.get("data-product_sku", "")
                )

            sku_key = sku.lower()
            url_key = url.lower()

            # Дедупликация по SKU, если он есть.
            # Если SKU отсутствует — по URL.

            if sku_key:

                if sku_key in seen_skus:
                    continue

            elif url_key in seen_urls:
                continue

            price_element = card.select_one(
                ".price .woocommerce-Price-amount"
            )

            price_text = ""

            if price_element:
                price_text = clean(
                    price_element.get_text(
                        " ",
                        strip=True
                    )
                )

            price, currency = parse_price(
                price_text
            )

            status = ""

            status_element = card.select_one(
                ".wd-add-btn .wd-action-text"
            )

            if status_element:
                status = clean(
                    status_element.get_text(
                        " ",
                        strip=True
                    )
                )

            if not status:

                button = card.select_one(
                    ".wd-add-btn a"
                )

                if button:
                    status = clean(
                        button.get_text(
                            " ",
                            strip=True
                        )
                    )

            if sku_key:
                seen_skus.add(sku_key)

            seen_urls.add(url_key)

            result.append({
                "sku": sku,
                "title": title,
                "price": price,
                "currency": currency,
                "availability": status,
                "url": url
            })

            added += 1

        print(
            f"   Добавлено товаров: {added}"
        )

        load_more = soup.select_one(
            "a.wd-products-load-more[href]"
        )

        if not load_more:
            break

        next_href = normalize_url(
            load_more.get("href", "")
        )

        if not next_href or next_href == next_url:
            break

        next_url = next_href
        page += 1

        if page > 100:
            print(
                "⚠️ Достигнут лимит в 100 страниц"
            )
            break

        time.sleep(0.3)

    print(
        f"   Всего в категории: {len(result)}"
    )

    return result


# =====================================================
# EXCEL
# =====================================================

def style_worksheet(ws, widths):

    header_fill = PatternFill(
        "solid",
        fgColor="1F4E78"
    )

    header_font = Font(
        bold=True,
        color="FFFFFF"
    )

    for cell in ws[1]:

        cell.fill = header_fill
        cell.font = header_font

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )

    ws.row_dimensions[1].height = 30

    for index, width in enumerate(widths, 1):

        ws.column_dimensions[
            get_column_letter(index)
        ].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for row in ws.iter_rows(min_row=2):

        for cell in row:

            cell.alignment = Alignment(
                vertical="center"
            )


def create_excel(products):

    wb = Workbook()

    info = wb.active
    info.title = "Информация о парсинге"

    info.append([
        "Параметр",
        "Значение"
    ])

    started = now()

    info_data = [
        ("Поставщик", SUPPLIER_NAME),
        ("Код поставщика", SUPPLIER),
        ("Дата парсинга", started.strftime("%d.%m.%Y")),
        ("Время парсинга", started.strftime("%H:%M:%S")),
        ("Количество товаров", len(products)),
        ("Источник", BASE),
    ]

    for row in info_data:
        info.append(list(row))

    style_worksheet(
        info,
        [28, 55]
    )

    ws = wb.create_sheet(
        "Товары"
    )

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

    style_worksheet(
        ws,
        [20, 55, 15, 12, 22, 65]
    )

    for row in ws.iter_rows(
        min_row=2,
        min_col=3,
        max_col=3
    ):
        row[0].number_format = "0.00"

    os.makedirs(
        OUTPUT_DIR,
        exist_ok=True
    )

    tmp_path = FILE_PATH + ".tmp"

    wb.save(tmp_path)

    os.replace(
        tmp_path,
        FILE_PATH
    )

    print(
        f"📊 Excel сохранён: {FILE_PATH}"
    )


# =====================================================
# GOOGLE SHEETS / DRIVE
# =====================================================

def google_request(payload):

    if not GOOGLE_SCRIPT_URL:
        raise RuntimeError(
            "Не задан GOOGLE_SCRIPT_URL"
        )

    if not GOOGLE_API_KEY:
        raise RuntimeError(
            "Не задан GOOGLE_API_KEY"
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
            f"Google Script вернул не JSON: {response.text[:500]}"
        )

    if not result.get("success"):
        raise RuntimeError(
            f"Ошибка Google Script: {result}"
        )

    return result


def send_to_google(products):

    print("\n☁️ Отправка данных в Google...")

    upload_id = str(uuid.uuid4())

    # ---------------------------------
    # START UPLOAD
    # ---------------------------------

    start_result = google_request({
        "action": "start_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id
    })

    print(
        f"✅ Сессия загрузки создана: {upload_id}"
    )

    # ---------------------------------
    # UPLOAD BATCHES
    # ---------------------------------

    total = len(products)

    for start in range(0, total, BATCH_SIZE):

        batch = products[
            start:start + BATCH_SIZE
        ]

        google_request({
            "action": "upload_batch",
            "supplier": SUPPLIER,
            "upload_id": upload_id,
            "products": batch
        })

        uploaded = min(
            start + len(batch),
            total
        )

        print(
            f"   Google Sheets: {uploaded}/{total}"
        )

    # ---------------------------------
    # FINISH UPLOAD
    # ---------------------------------

    google_request({
        "action": "finish_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id,
        "expected_count": total
    })

    print(
        "✅ Данные переданы в Google Таблицу"
    )

    # ---------------------------------
    # UPLOAD EXCEL TO DRIVE
    # ---------------------------------

    with open(
        FILE_PATH,
        "rb"
    ) as f:
        file_base64 = base64.b64encode(
            f.read()
        ).decode("utf-8")

    filename = (
        f"{SUPPLIER}_"
        f"{now().strftime('%Y-%m-%d_%H-%M-%S')}.xlsx"
    )

    google_request({
        "action": "upload_excel",
        "supplier": SUPPLIER,
        "filename": filename,
        "file_base64": file_base64,
        "products_count": total
    })

    print(
        "✅ Excel отправлен в Google Drive"
    )


# =====================================================
# ОСНОВНОЙ ЗАПУСК
# =====================================================

def run_parser():

    if is_locked():
        print(
            "⚠️ Парсер уже выполняется. Запуск пропущен."
        )
        return

    set_lock(True)

    try:

        started = now()

        print("=" * 50)
        print(
            f"Поставщик: {SUPPLIER_NAME}"
        )
        print(
            f"Время начала: {started.strftime('%Y-%m-%d %H:%M:%S')} Kyiv"
        )
        print("=" * 50)

        save_status(
            True,
            0,
            "Авторизация",
            FILE_PATH
        )

        # ---------------------------------
        # LOGIN
        # ---------------------------------

        login()

        # ---------------------------------
        # CATEGORIES
        # ---------------------------------

        categories = get_categories()

        if CATEGORY_LIMIT:
            categories = categories[:CATEGORY_LIMIT]

        total_categories = len(categories)

        # ---------------------------------
        # PARSING
        # ---------------------------------

        all_products = []

        global_seen_skus = set()
        global_seen_urls = set()

        for index, category in enumerate(
            categories,
            1
        ):

            progress = int(
                (index - 1) / total_categories * 80
            )

            save_status(
                True,
                progress,
                f"Категория {index}/{total_categories}",
                FILE_PATH
            )

            print(
                f"\n[{index}/{total_categories}] {category['name']}"
            )

            products = parse_category(
                category
            )

            for product in products:

                sku = clean(
                    product["sku"]
                ).lower()

                url = normalize_url(
                    product["url"]
                ).lower()

                if sku:

                    if sku in global_seen_skus:
                        continue

                    global_seen_skus.add(sku)

                elif url in global_seen_urls:
                    continue

                if url:
                    global_seen_urls.add(url)

                all_products.append(product)

            print(
                f"📦 Всего собрано: {len(all_products)}"
            )

            time.sleep(0.2)

        if not all_products:
            raise RuntimeError(
                "Не найдено ни одного товара. "
                "Загрузка в Google отменена."
            )

        # ---------------------------------
        # EXCEL
        # ---------------------------------

        save_status(
            True,
            85,
            "Формирование Excel",
            FILE_PATH
        )

        create_excel(all_products)

        # ---------------------------------
        # GOOGLE
        # ---------------------------------

        save_status(
            True,
            90,
            "Отправка в Google",
            FILE_PATH
        )

        send_to_google(all_products)

        # ---------------------------------
        # SUCCESS
        # ---------------------------------

        finished = now()

        save_status(
            False,
            100,
            "Успешно завершено",
            FILE_PATH
        )

        print("\n" + "=" * 50)
        print("✅ ПАРСИНГ УСПЕШНО ЗАВЕРШЁН")
        print(
            f"Поставщик: {SUPPLIER_NAME}"
        )
        print(
            f"Товаров: {len(all_products)}"
        )
        print(
            f"Время завершения: {finished.strftime('%Y-%m-%d %H:%M:%S')} Kyiv"
        )
        print("=" * 50)

    except Exception as e:

        print(
            f"\n❌ ОШИБКА ПАРСЕРА: {e}"
        )

        save_status(
            False,
            0,
            f"Ошибка: {str(e)}",
            FILE_PATH
        )

        raise

    finally:
        set_lock(False)


# =====================================================
# START
# =====================================================

if __name__ == "__main__":
    run_parser()
