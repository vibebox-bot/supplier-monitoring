
import os
import re
import sys
import time
import json
import uuid
import base64
from datetime import datetime
from zoneinfo import ZoneInfo
from urllib.parse import urljoin, urlparse, parse_qs, urlencode, urlunparse
from decimal import Decimal, InvalidOperation

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment


# ==========================================================
# D-TOP ELECTRONICS — SUPPLIER MONITORING
# ==========================================================

SUPPLIER = "DTOP"

BASE = "https://www.dtopelectronics.com.ua"
LOGIN_URL = BASE + "/index.php?route=account/login"
ACCOUNT_URL = BASE + "/index.php?route=account/account"

EMAIL = os.getenv("DTOP_EMAIL", "").strip()
PASSWORD = os.getenv("DTOP_PASSWORD", "").strip()

GOOGLE_SCRIPT_URL = os.getenv("GOOGLE_SCRIPT_URL", "").strip()
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY", "").strip()

CATEGORY_LIMIT = None
BATCH_SIZE = 200

OUTPUT_DIR = os.path.abspath("output/DTOP")
os.makedirs(OUTPUT_DIR, exist_ok=True)

now_kyiv = datetime.now(ZoneInfo("Europe/Kyiv"))
timestamp = now_kyiv.strftime("%d-%m-%Y_%H-%M-%S")

FILE_PATH = os.path.join(
    OUTPUT_DIR,
    f"DTOP_{timestamp}.xlsx"
)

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
# HELPERS
# ==========================================================

def clean(value):
    return re.sub(r"\s+", " ", value or "").strip()


def absolute_url(href, current_url=BASE):
    if not href:
        return ""

    href = href.strip()

    if href.startswith(("javascript:", "mailto:", "tel:", "#")):
        return ""

    return urljoin(current_url, href)


def normalize_category_url(href, current_url=BASE):
    url = absolute_url(href, current_url)

    if not url:
        return ""

    parsed = urlparse(url)

    if parsed.netloc.lower() != urlparse(BASE).netloc.lower():
        return ""

    params = parse_qs(parsed.query)

    if params.get("route", [""])[0] != "product/category":
        return ""

    path = params.get("path", [""])[0]

    if not path:
        return ""

    query = urlencode({
        "route": "product/category",
        "path": path,
    })

    return urlunparse((
        urlparse(BASE).scheme,
        urlparse(BASE).netloc,
        "/index.php",
        "",
        query,
        "",
    ))


def make_page_url(category_url, page):
    parsed = urlparse(category_url)
    params = parse_qs(parsed.query)
    params["page"] = [str(page)]

    return urlunparse((
        parsed.scheme,
        parsed.netloc,
        parsed.path,
        parsed.params,
        urlencode(params, doseq=True),
        "",
    ))


def get_soup(url, retries=3):
    for attempt in range(1, retries + 1):
        try:
            response = session.get(url, timeout=40)
            response.raise_for_status()

            if (
                not response.encoding
                or response.encoding.lower() == "iso-8859-1"
            ):
                response.encoding = response.apparent_encoding

            return BeautifulSoup(response.text, "html.parser")

        except requests.RequestException as exc:
            print(
                f"⚠ Ошибка загрузки ({attempt}/{retries}): "
                f"{url} — {exc}",
                flush=True
            )

            if attempt < retries:
                time.sleep(attempt)

    return None


def parse_price(raw_price):
    """
    Выделяет числовую цену и валюту из текста карточки.
    """
    text = clean(raw_price)

    if not text:
        return "", ""

    currency = ""

    lower = text.lower()

    if "грн" in lower or "грив" in lower or "₴" in text:
        currency = "UAH"
    elif "$" in text or "usd" in lower or "дол" in lower:
        currency = "USD"
    elif "€" in text or "eur" in lower:
        currency = "EUR"

    # Берём первое ценовое значение.
    match = re.search(
        r"\d[\d\s]*(?:[.,]\d{1,2})?",
        text
    )

    if not match:
        return "", currency

    number = match.group(0).replace(" ", "").replace(",", ".")

    try:
        value = Decimal(number)
        return str(value), currency
    except InvalidOperation:
        return "", currency


# ==========================================================
# LOGIN
# ==========================================================

def login():
    print("🔐 Авторизация D-Top...", flush=True)

    if not EMAIL or not PASSWORD:
        raise RuntimeError(
            "Не заданы DTOP_EMAIL или DTOP_PASSWORD в GitHub Secrets."
        )

    try:
        home = session.get(BASE + "/", timeout=40)
        home.raise_for_status()
    except requests.RequestException as exc:
        raise RuntimeError(
            f"Не удалось открыть главную страницу D-Top: {exc}"
        )

    soup = get_soup(LOGIN_URL)

    if soup is None:
        raise RuntimeError("Не удалось открыть форму авторизации.")

    page_text = clean(soup.get_text(" ", strip=True)).lower()

    lock_messages = (
        "превысила допустимое количество попыток входа",
        "превышено допустимое количество попыток входа",
        "слишком много попыток входа",
        "too many login attempts",
        "too many attempts",
    )

    if any(message in page_text for message in lock_messages):
        raise RuntimeError(
            "D-Top сообщает о блокировке входа. "
            "Новые попытки не выполнялись."
        )

    form = soup.select_one('form[action*="account/login"]')

    if not form:
        raise RuntimeError("Форма авторизации не найдена.")

    payload = {}

    for inp in form.select("input[name]"):
        name = inp.get("name")
        input_type = (inp.get("type") or "").lower()

        if name and input_type == "hidden":
            payload[name] = inp.get("value", "")

    payload["email"] = EMAIL
    payload["password"] = PASSWORD

    action = absolute_url(
        form.get("action", ""),
        LOGIN_URL
    ) or LOGIN_URL

    # Только одна отправка формы за запуск.
    try:
        response = session.post(
            action,
            data=payload,
            headers={"Referer": LOGIN_URL},
            timeout=40,
            allow_redirects=True,
        )
        response.raise_for_status()
    except requests.RequestException as exc:
        raise RuntimeError(
            f"Ошибка отправки формы входа: {exc}. "
            "Повторной попытки не будет."
        )

    response_soup = BeautifulSoup(
        response.text,
        "html.parser"
    )

    response_text = clean(
        response_soup.get_text(" ", strip=True)
    ).lower()

    if any(message in response_text for message in lock_messages):
        raise RuntimeError(
            "Сайт сообщил о блокировке входа. "
            "Повторных попыток не будет."
        )

    error_el = (
        response_soup.select_one(".alert-danger")
        or response_soup.select_one(".text-danger")
    )

    if error_el:
        raise RuntimeError(
            "Сайт отклонил авторизацию: "
            + clean(error_el.get_text(" ", strip=True))
        )

    try:
        account = session.get(ACCOUNT_URL, timeout=40)
        account.raise_for_status()
    except requests.RequestException as exc:
        raise RuntimeError(
            f"Не удалось проверить личный кабинет: {exc}"
        )

    account_soup = BeautifulSoup(
        account.text,
        "html.parser"
    )

    account_text = clean(
        account_soup.get_text(" ", strip=True)
    ).lower()

    if any(message in account_text for message in lock_messages):
        raise RuntimeError("D-Top сообщил о блокировке входа.")

    login_form = account_soup.select_one(
        'form[action*="account/login"]'
    )

    if login_form:
        raise RuntimeError(
            "Авторизация не подтверждена. "
            "Повторной отправки пароля не будет."
        )

    print("✅ Авторизация подтверждена", flush=True)


# ==========================================================
# CATEGORY DISCOVERY
# ==========================================================

def get_categories():
    print("📂 Поиск категорий...", flush=True)

    categories = set()
    checked = set()
    queue = [BASE]

    while queue:
        url = queue.pop(0)

        if url in checked:
            continue

        checked.add(url)

        soup = get_soup(url)

        if soup is None:
            print(f"⚠ Не удалось просканировать: {url}")
            continue

        for a in soup.select("a[href]"):
            category_url = normalize_category_url(
                a.get("href", ""),
                url
            )

            if category_url and category_url not in categories:
                categories.add(category_url)
                queue.append(category_url)

        if len(checked) % 25 == 0:
            print(
                f"📂 Проверено страниц: {len(checked)}; "
                f"категорий найдено: {len(categories)}",
                flush=True
            )

    result = sorted(categories)

    print(
        f"✅ Найдено категорий: {len(result)}",
        flush=True
    )

    return result


# ==========================================================
# PAGINATION
# ==========================================================

def get_last_page(soup):
    pages = [1]

    for a in soup.select(
        "ul.pagination a[href], .pagination a[href]"
    ):
        href = a.get("href", "")

        try:
            params = parse_qs(urlparse(href).query)
            page_values = params.get("page", [])

            if page_values:
                pages.append(int(page_values[0]))
        except (ValueError, TypeError):
            pass

    return max(pages)


# ==========================================================
# PRODUCT CARD
# ==========================================================

def parse_product_card(card, category_url):
    title_el = card.select_one(".product-thumb__name")

    if not title_el:
        title_el = card.select_one(
            ".product-thumb__image a[title]"
        )

    if not title_el:
        return None

    title = clean(
        title_el.get("title", "")
        or title_el.get_text(" ", strip=True)
    )

    product_url = absolute_url(
        title_el.get("href", ""),
        category_url
    )

    if not product_url:
        image_link = card.select_one(
            ".product-thumb__image a[href]"
        )

        if image_link:
            product_url = absolute_url(
                image_link.get("href", ""),
                category_url
            )

    if not title or not product_url:
        return None

    price_el = (
        card.select_one(".product-thumb__price .price-new")
        or card.select_one(".product-thumb__price")
    )

    raw_price = (
        clean(price_el.get_text(" ", strip=True))
        if price_el else ""
    )

    price, currency = parse_price(raw_price)

    status_el = card.select_one(".qty-indicator__text")

    availability = (
        clean(status_el.get_text(" ", strip=True))
        if status_el else ""
    )

    return {
        "sku": "",
        "title": title,
        "price": price,
        "currency": currency,
        "availability": availability,
        "url": product_url,
    }


# ==========================================================
# PRODUCT SKU
# ==========================================================

def get_product_sku(product_url):
    soup = get_soup(product_url)

    if soup is None:
        print(
            f"⚠ Не удалось открыть карточку: {product_url}",
            flush=True
        )
        return ""

    sku_el = soup.select_one(
        ".product-data .dtop-code__value"
    )

    if sku_el:
        return clean(sku_el.get_text(" ", strip=True))

    for item in soup.select(".product-data__item"):
        label = item.select_one(".product-data__item-div")

        if label and clean(
            label.get_text()
        ).lower() == "артикул":

            value = item.select_one(
                ".dtop-code__value, span"
            )

            if value:
                return clean(
                    value.get_text(" ", strip=True)
                )

    return ""


# ==========================================================
# CATEGORY PARSING
# ==========================================================

def parse_category(category_url):
    products = []

    first_soup = get_soup(category_url)

    if first_soup is None:
        print(f"⚠ Категория недоступна: {category_url}")
        return products

    last_page = get_last_page(first_soup)

    print(
        f"📄 Страниц: {last_page} — {category_url}",
        flush=True
    )

    for page in range(1, last_page + 1):
        page_url = (
            category_url
            if page == 1
            else make_page_url(category_url, page)
        )

        soup = (
            first_soup
            if page == 1
            else get_soup(page_url)
        )

        if soup is None:
            print(f"⚠ Пропущена страница: {page_url}")
            continue

        cards = soup.select("div.product-thumb")

        if not cards:
            cards = soup.select(
                ".product-layout .uni-item, "
                ".product-layout .product-thumb"
            )

        for card in cards:
            item = parse_product_card(card, page_url)

            if item:
                products.append(item)

    return products


# ==========================================================
# EXCEL
# ==========================================================

def save_excel(rows):
    wb = Workbook()

    # =====================================================
    # ИНФОРМАЦИЯ О ПАРСИНГЕ
    # =====================================================

    ws_info = wb.active
    ws_info.title = "Информация о парсинге"

    now = datetime.now(ZoneInfo("Europe/Kyiv"))

    info = [
        ["Параметр", "Значение"],
        ["Поставщик", SUPPLIER],
        ["Дата парсинга", now.strftime("%d.%m.%Y")],
        ["Время парсинга", now.strftime("%H:%M:%S")],
        ["Количество товаров", len(rows)]
    ]

    for row in info:
        ws_info.append(row)

    ws_info.column_dimensions["A"].width = 25
    ws_info.column_dimensions["B"].width = 30

    for cell in ws_info[1]:
        cell.font = Font(bold=True)

    # =====================================================
    # ТОВАРЫ
    # =====================================================

    ws = wb.create_sheet("Товары")

    headers = [
        "Артикул",
        "Название",
        "Цена",
        "Валюта",
        "Наличие",
        "Ссылка"
    ]

    ws.append(headers)

    for item in rows:
        ws.append([
            item.get("sku", ""),
            item.get("title", ""),
            item.get("price", ""),
            item.get("currency", ""),
            item.get("availability", ""),
            item.get("url", "")
        ])

    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    widths = [18, 50, 15, 12, 20, 70]

    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(row=1, column=index).column_letter].width = width

    tmp = FILE_PATH + ".tmp"
    wb.save(tmp)
    os.replace(tmp, FILE_PATH)

# ==========================================================
# GOOGLE APPS SCRIPT
# ==========================================================

def google_request(payload):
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
            "Google Apps Script вернул ответ не в JSON."
        )

    if result.get("status") == "error" or result.get("success") is False:
        raise RuntimeError(
            "Ошибка Google Apps Script: "
            + str(result)
        )

    return result


def send_to_google(products):
    save_excel(products)
    
    if not GOOGLE_SCRIPT_URL or not GOOGLE_API_KEY:
        raise RuntimeError(
            "Не заданы GOOGLE_SCRIPT_URL или GOOGLE_API_KEY."
        )

    total = len(products)
    upload_id = str(uuid.uuid4())

    print(
        f"☁️ Отправка в Google Sheets: {total} товаров",
        flush=True
    )

    google_request({
        "action": "start_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id,
    })

    for start in range(0, total, BATCH_SIZE):
        batch = products[start:start + BATCH_SIZE]

        google_request({
            "action": "upload_batch",
            "supplier": SUPPLIER,
            "upload_id": upload_id,
            "products": batch,
        })

        sent = min(start + len(batch), total)

        print(
            f"☁️ Отправлено: {sent}/{total}",
            flush=True
        )

    google_request({
        "action": "finish_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id,
        "expected_count": total,
    })

    print("✅ Данные записаны в Google Sheets", flush=True)

    with open(FILE_PATH, "rb") as file:
        file_base64 = base64.b64encode(
            file.read()
        ).decode("utf-8")

    google_request({
        "action": "upload_excel",
        "supplier": SUPPLIER,
        "filename": os.path.basename(FILE_PATH),
        "products_count": total,
        "file_base64": file_base64,
    })

    print("✅ Полный Excel отправлен в Google Drive", flush=True)


# ==========================================================
# MAIN
# ==========================================================

def run_parser():
    print("🔥 D-Top Electronics — запуск мониторинга", flush=True)

    if not EMAIL or not PASSWORD:
        raise RuntimeError(
            "Проверь GitHub Secrets DTOP_EMAIL и DTOP_PASSWORD."
        )

    login()

    categories = get_categories()

    if CATEGORY_LIMIT:
        categories = categories[:CATEGORY_LIMIT]

    if not categories:
        raise RuntimeError(
            "Категории не найдены. Загрузка остановлена."
        )

    products_by_url = {}
    total_categories = len(categories)

    for index, category_url in enumerate(categories, 1):
        print(
            f"\n📂 Категория {index}/{total_categories}",
            flush=True
        )

        category_products = parse_category(category_url)

        for item in category_products:
            key = item["url"]

            if key not in products_by_url:
                products_by_url[key] = item

        print(
            f"📦 Уникальных товаров собрано: "
            f"{len(products_by_url)}",
            flush=True
        )

        time.sleep(0.15)

    if not products_by_url:
        raise RuntimeError(
            "Товары не найдены. Данные не отправлены."
        )

    items = list(products_by_url.values())
    total_products = len(items)

    print(
        f"\n🔎 Получение артикулов: {total_products} товаров",
        flush=True
    )

    for index, item in enumerate(items, 1):
        item["sku"] = get_product_sku(item["url"])

        # Если артикул не найден, используем ссылку как идентификатор.
        if not item["sku"]:
            item["sku"] = item["url"]

        if index % 20 == 0 or index == total_products:
            print(
                f"🔎 Карточки: {index}/{total_products}",
                flush=True
            )

        time.sleep(0.1)


    send_to_google(items)

    print(
        f"\n✅ D-Top завершил работу. "
        f"Товаров: {total_products}",
        flush=True
    )


def main():
    try:
        run_parser()
    except Exception as exc:
        print(
            f"\n❌ КРИТИЧЕСКАЯ ОШИБКА D-Top: {exc}",
            flush=True
        )
        raise


if __name__ == "__main__":
    main()
