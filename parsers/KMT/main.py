
import os
import sys
import json
import time
import uuid
import base64
import requests
import xml.etree.ElementTree as ET

from datetime import datetime
from zoneinfo import ZoneInfo
from urllib.parse import urljoin
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment


# ==========================================================
# НАСТРОЙКИ
# ==========================================================

SUPPLIER = "KMT"
SUPPLIER_NAME = "Харьковская КМТ"

USER = sys.argv[1] if len(sys.argv) > 1 else "-"

FEED_URL = (
    "https://kmt5.com.ua/feed/"
    "alsj9tvf74xcmfavjl7rhkljz3os3kwy"
)

LOGIN_URL = "https://kmt5.com.ua/login/"
LOGIN_AJAX_URL = "https://kmt5.com.ua/login/?ajax=1"

ACCOUNT_URL = "https://kmt5.com.ua/my-account/"

KMT_LOGIN = os.getenv("KMT_LOGIN", "")
KMT_PASSWORD = os.getenv("KMT_PASSWORD", "")

PRODUCT_LIMIT = None

BATCH_SIZE = 200

TIMEZONE = ZoneInfo("Europe/Kyiv")

OUTPUT_DIR = os.path.abspath("output/KMT")
FILE_PATH = os.path.join(OUTPUT_DIR, "KMT_LIVE.xlsx")
STATUS_PATH = os.path.join(OUTPUT_DIR, "status.json")
LOCK_FILE = os.path.join(OUTPUT_DIR, "lock.txt")

GOOGLE_SCRIPT_URL = os.getenv("GOOGLE_SCRIPT_URL", "")
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY", "")


# ==========================================================
# SESSION
# ==========================================================

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0 Safari/537.36"
    ),
    "Accept": (
        "text/html,application/xhtml+xml,"
        "application/xml,text/xml,*/*;q=0.8"
    ),
    "Accept-Language": "uk-UA,uk;q=0.9,ru;q=0.8,en;q=0.7"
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

    except Exception:
        return False


def set_lock(state):
    if state:
        os.makedirs(OUTPUT_DIR, exist_ok=True)

        with open(LOCK_FILE, "w", encoding="utf-8") as f:
            f.write(str(time.time()))

    elif os.path.exists(LOCK_FILE):
        try:
            os.remove(LOCK_FILE)
        except Exception:
            pass


# ==========================================================
# STATUS
# ==========================================================

def save_status(
    running=False,
    progress=0,
    user="",
    file_path="",
    error=False,
    error_message=""
):
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    data = {
        "running": running,
        "progress": progress,
        "user": user,
        "time": datetime.now(TIMEZONE).strftime(
            "%Y-%m-%d %H:%M:%S"
        ),
        "file_path": file_path,
        "error": error,
        "error_message": error_message
    }

    tmp = STATUS_PATH + ".tmp"

    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    os.replace(tmp, STATUS_PATH)


# ==========================================================
# HELPERS
# ==========================================================

def clean(value):
    if value is None:
        return ""

    return " ".join(str(value).split()).strip()


def post_to_google(payload):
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
    except Exception:
        raise RuntimeError(
            f"Google Apps Script вернул некорректный ответ: "
            f"{response.text[:500]}"
        )

    if result.get("success") is not True:
        raise RuntimeError(
            f"Ошибка Google Apps Script: {result}"
        )

    return result


# ==========================================================
# XML
# ==========================================================

def download_feed():
    last_error = ""

    for attempt in range(3):
        try:
            response = session.get(FEED_URL, timeout=60)

            if response.status_code != 200:
                last_error = f"HTTP {response.status_code}"
                time.sleep(2)
                continue

            content = response.content

            if not content:
                last_error = "XML feed пустой"
                time.sleep(2)
                continue

            return content

        except Exception as e:
            last_error = str(e)
            time.sleep(2)

    raise RuntimeError(
        "Не удалось загрузить XML: " + last_error
    )


def local_name(tag):
    if not isinstance(tag, str):
        return ""

    if "}" in tag:
        return tag.split("}", 1)[1]

    return tag


def get_child_text(element, wanted_name):
    wanted_name = wanted_name.lower()

    for child in element:
        if local_name(child.tag).lower() == wanted_name:
            return clean(child.text)

    return ""


def get_params(offer):
    result = {}

    for child in offer:
        if local_name(child.tag).lower() != "param":
            continue

        name = clean(child.attrib.get("name", ""))
        value = clean(child.text)

        if name:
            result[name.lower()] = value

    return result


def parse_xml(xml_content):
    try:
        root = ET.fromstring(xml_content)

    except ET.ParseError as e:
        raise RuntimeError(f"XML повреждён: {e}")

    offers = [
        element
        for element in root.iter()
        if local_name(element.tag).lower() == "offer"
    ]

    if not offers:
        raise RuntimeError("В XML отсутствуют <offer>")

    if PRODUCT_LIMIT:
        offers = offers[:PRODUCT_LIMIT]

    result = []

    for offer in offers:
        vendor_code = get_child_text(offer, "vendorCode")

        params = get_params(offer)
        product_code = params.get("код", "")

        title = get_child_text(offer, "name")
        url = get_child_text(offer, "url")

        available = clean(
            offer.attrib.get("available", "")
        ).lower()

        if available == "true":
            status = "В наявності"

        elif available == "false":
            status = "Немає в наявності"

        else:
            status = available

        if not title:
            continue

        result.append({
            "CODE": vendor_code,
            "PRODUCT_CODE": product_code,
            "TITLE": title,
            "PRICE": "",
            "STATUS": status,
            "URL": url
        })

    if not result:
        raise RuntimeError(
            "После обработки XML не получено товаров"
        )

    return result


# ==========================================================
# LOGIN
# ==========================================================

def login_kmt():
    print("🔐 Авторизация КМТ...")

    if not KMT_LOGIN or not KMT_PASSWORD:
        raise RuntimeError(
            "Не заданы KMT_LOGIN или KMT_PASSWORD в GitHub Secrets"
        )

    response = session.get(LOGIN_URL, timeout=30)

    if response.status_code != 200:
        raise RuntimeError(
            f"Страница входа: HTTP {response.status_code}"
        )

    login_headers = {
        "Referer": LOGIN_URL,
        "Origin": "https://kmt5.com.ua",
        "X-Requested-With": "XMLHttpRequest",
        "Content-Type": (
            "application/x-www-form-urlencoded; charset=UTF-8"
        ),
        "Accept": (
            "application/json,text/javascript,"
            "text/html,*/*;q=0.01"
        )
    }

    payload = {
        "email": KMT_LOGIN,
        "password": KMT_PASSWORD
    }

    response = session.post(
        LOGIN_AJAX_URL,
        data=payload,
        headers=login_headers,
        timeout=30
    )

    if response.status_code != 200:
        raise RuntimeError(
            f"Авторизация: HTTP {response.status_code}"
        )

    try:
        data = response.json()
    except Exception:
        data = {}

    if data.get("success") is not True:
        raise RuntimeError(
            "КМТ не подтвердил авторизацию"
        )

    check = session.get(ACCOUNT_URL, timeout=30)

    if check.status_code != 200:
        raise RuntimeError(
            "Не удалось проверить авторизацию"
        )

    print("✅ Авторизация успешна")


# ==========================================================
# PRICE
# ==========================================================

def get_site_price(url):
    if not url:
        return ""

    try:
        response = session.get(url, timeout=15)

        if response.status_code != 200:
            return ""

        if len(response.text.strip()) < 500:
            return ""

        soup = BeautifulSoup(
            response.text,
            "html.parser"
        )

        price_element = soup.select_one(
            ".bb-price .opt[data-baseprice]"
        )

        if price_element:
            price = clean(
                price_element.get("data-baseprice", "")
            )

            if price:
                return price

        price_element = soup.select_one(
            ".opt[data-baseprice]"
        )

        if price_element:
            price = clean(
                price_element.get("data-baseprice", "")
            )

            if price:
                return price

        return ""

    except Exception:
        return ""


# ==========================================================
# EXCEL
# ==========================================================

def save_excel(items):
    if not items:
        raise RuntimeError(
            "Попытка сохранить пустой результат"
        )

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    wb = Workbook()

    info = wb.active
    info.title = "Информация о парсинге"

    now = datetime.now(TIMEZONE).strftime(
        "%Y-%m-%d %H:%M:%S"
    )

    info.append(["Параметр", "Значение"])
    info.append(["Поставщик", SUPPLIER_NAME])
    info.append(["Код поставщика", SUPPLIER])
    info.append(["Время парсинга", now])
    info.append(["Количество товаров", len(items)])

    ws = wb.create_sheet("Товары")

    headers = [
        "SKU",
        "Артикул",
        "Название",
        "Цена",
        "Валюта",
        "Наличие",
        "Ссылка"
    ]

    ws.append(headers)

    for item in items:
        ws.append([
            item["CODE"],
            item["PRODUCT_CODE"],
            item["TITLE"],
            item["PRICE"],
            "",
            item["STATUS"],
            item["URL"]
        ])

    for sheet in (info, ws):
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

        for cell in sheet[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

        for column in sheet.columns:
            max_length = max(
                len(str(cell.value or ""))
                for cell in column
            )

            letter = column[0].column_letter

            sheet.column_dimensions[letter].width = min(
                max(max_length + 2, 12),
                55
            )

        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(
                    vertical="center"
                )

    tmp = FILE_PATH + ".tmp"

    wb.save(tmp)
    os.replace(tmp, FILE_PATH)

    print(f"📁 Excel сохранён: {FILE_PATH}")


# ==========================================================
# GOOGLE DRIVE
# ==========================================================



def upload_excel_to_drive(products_count):
    with open(FILE_PATH, "rb") as f:
        encoded_file = base64.b64encode(
            f.read()
        ).decode("utf-8")

    post_to_google({
        "action": "upload_excel",
        "supplier": SUPPLIER,
        "filename": os.path.basename(FILE_PATH),
        "file_base64": encoded_file,
        "products_count": products_count
    })

    print("☁️ Excel загружен в Google Drive")




# ==========================================================
# GOOGLE SHEETS
# ==========================================================

def send_to_google(items):
    unique_products = []
    seen_urls = set()

    for item in items:
        url = item["URL"]

        if not url or url in seen_urls:
            continue

        seen_urls.add(url)

        unique_products.append({
            "sku": item["CODE"],
            "title": item["TITLE"],
            "price": item["PRICE"],
            "currency": "",
            "availability": item["STATUS"],
            "url": url
        })

    upload_id = str(uuid.uuid4())

    post_to_google({
        "action": "start_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id
    })

    for start in range(0, len(unique_products), BATCH_SIZE):
        batch = unique_products[
            start:start + BATCH_SIZE
        ]

        post_to_google({
            "action": "upload_batch",
            "supplier": SUPPLIER,
            "upload_id": upload_id,
            "products": batch
        })

        print(
            f"📤 Google Sheets: "
            f"{min(start + len(batch), len(unique_products))}"
            f"/{len(unique_products)}"
        )

    post_to_google({
        "action": "finish_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id,
        "expected_count": len(unique_products)
    })

    print(
        f"✅ В Google Sheets отправлено "
        f"{len(unique_products)} уникальных товаров"
    )


# ==========================================================
# RUN
# ==========================================================

def run_parser():
    if is_locked():
        print("⏳ Парсер уже выполняется")
        return

    set_lock(True)

    try:
        save_status(
            True, 0, USER, FILE_PATH, False, ""
        )

        print("🔥 Харьковская КМТ")

        # XML
        xml_content = download_feed()
        products = parse_xml(xml_content)

        print(f"📦 Получено товаров из XML: {len(products)}")

        # Авторизация
        login_kmt()

        # Цены
        total = len(products)

        price_found = 0
        price_missing = 0

        for index, product in enumerate(products, 1):
            price = get_site_price(product["URL"])

            product["PRICE"] = price

            if price:
                price_found += 1
            else:
                price_missing += 1

            progress = int(index / total * 100)

            if (
                index == 1
                or index % 10 == 0
                or index == total
            ):
                save_status(
                    True,
                    progress,
                    USER,
                    FILE_PATH,
                    False,
                    ""
                )

                print(
                    f"🔄 {index}/{total} "
                    f"| Цены найдены: {price_found} "
                    f"| Без цены: {price_missing}"
                )

        if not products:
            raise RuntimeError(
                "Парсер завершился: товаров получено 0"
            )

        # Сначала Excel
        save_excel(products)

        # Затем Google Drive
        upload_excel_to_drive(len(products))

        # Затем Google Sheets
        send_to_google(products)

        save_status(
            False,
            100,
            USER,
            FILE_PATH,
            False,
            ""
        )

        print("========================================")
        print("✅ ХАРЬКОВСКАЯ КМТ ГОТОВА")
        print(f"📦 Всего товаров: {total}")
        print(f"💰 Цены найдены: {price_found}")
        print(f"⚠️ Без цены: {price_missing}")

    except Exception as e:
        error_message = str(e)

        print(f"❌ ОШИБКА: {error_message}")

        save_status(
            False,
            100,
            USER,
            FILE_PATH,
            True,
            error_message
        )

        raise

    finally:
        set_lock(False)


if __name__ == "__main__":
    run_parser()
