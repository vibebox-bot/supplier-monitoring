
import os
import re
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

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# =====================================================
# НАСТРОЙКИ
# =====================================================

SUPPLIER = "211_Opera"
SUPPLIER_NAME = "Харьковская 211 Opera"

FEED_URL = (
    "https://211.in.ua/"
    "index.php?route=extension/feed/unixml/prom"
)

BASE = "https://211.in.ua/"

BATCH_SIZE = 200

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

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": (
        "application/xml,text/xml,"
        "application/xhtml+xml,*/*"
    ),
    "Accept-Language": "uk-UA,uk;q=0.9,ru;q=0.8",
}

session = requests.Session()
session.headers.update(HEADERS)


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


def get_text(element, tag):
    if element is None:
        return ""

    child = element.find(tag)

    if child is None:
        return ""

    return clean(child.text)


def normalize_url(url):
    if not url:
        return ""

    return urljoin(
        BASE,
        clean(url)
    )


def parse_price(value):

    text = clean(value)

    if not text:
        return ""

    number = re.sub(
        r"[^\d,.]",
        "",
        text
    )

    if not number:
        return ""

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
        return round(float(number), 2)

    except (ValueError, TypeError):
        return ""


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

        age = (
            time.time() -
            os.path.getmtime(LOCK_FILE)
        )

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
# ЗАГРУЗКА XML-ФИДА
# =====================================================

def download_feed():

    print("Загружаем XML-фид Opera...")

    for attempt in range(3):

        try:

            response = session.get(
                FEED_URL,
                timeout=180
            )

            print(
                f"HTTP статус фида: {response.status_code}"
            )

            response.raise_for_status()

            if not response.content:
                raise RuntimeError(
                    "XML-фид пустой"
                )

            try:

                root = ET.fromstring(
                    response.content
                )

            except ET.ParseError as e:

                raise RuntimeError(
                    f"Ошибка чтения XML: {e}"
                )

            if root.tag != "yml_catalog":
                raise RuntimeError(
                    f"Неожиданный корневой элемент XML: {root.tag}"
                )

            shop = root.find("shop")

            if shop is None:
                raise RuntimeError(
                    "В XML не найден элемент shop"
                )

            offers_element = shop.find("offers")

            if offers_element is None:
                raise RuntimeError(
                    "В XML не найден элемент offers"
                )

            offers = offers_element.findall("offer")

            if not offers:
                raise RuntimeError(
                    "В XML нет товаров"
                )

            print(
                f"Дата фида: {root.get('date', '')}"
            )

            print(
                f"Товаров в XML: {len(offers)}"
            )

            return root, offers

        except Exception as e:

            print(
                f"Ошибка загрузки фида "
                f"(попытка {attempt + 1}/3): {e}"
            )

            if attempt == 2:
                raise

            time.sleep(5 * (attempt + 1))

    raise RuntimeError(
        "Не удалось загрузить XML-фид"
    )


# =====================================================
# ПАРСИНГ ТОВАРОВ
# =====================================================

def parse_products(offers):

    print("\nОбрабатываем товары...")

    products = []

    seen_urls = set()

    skipped = 0

    total = len(offers)

    for index, offer in enumerate(offers, 1):

        sku = get_text(
            offer,
            "vendorCode"
        )

        title = get_text(
            offer,
            "name"
        )

        url = normalize_url(
            get_text(
                offer,
                "url"
            )
        )

        price_raw = get_text(
            offer,
            "price"
        )

        currency = get_text(
            offer,
            "currencyId"
        )

        available = clean(
            offer.get("available", "")
        ).lower()

        in_stock = clean(
            offer.get("in_stock", "")
        ).lower()

        quantity_raw = get_text(
            offer,
            "quantity_in_stock"
        )

        price = parse_price(
            price_raw
        )

        if not title or not url:
            skipped += 1
            continue

        # Ключ товара — ссылка.
        # Одинаковые артикулы не удаляем,
        # если ссылки у товаров разные.

        url_key = url.lower()

        if url_key in seen_urls:
            skipped += 1
            continue

        seen_urls.add(url_key)

        # ---------------------------------
        # НАЛИЧИЕ
        # ---------------------------------

        quantity = ""

        if quantity_raw:

            try:
                quantity = int(
                    float(quantity_raw.replace(",", "."))
                )

            except (ValueError, TypeError):
                quantity = ""

        if (
            available == "true"
            and in_stock == "true"
        ):

            if quantity != "":
                availability = (
                    f"В наличии ({quantity} шт.)"
                )
            else:
                availability = "В наличии"

        else:
            availability = "Нет в наличии"

        # ---------------------------------
        # ТОВАР
        # ---------------------------------

        products.append({
            "sku": sku,
            "title": title,
            "price": price,
            "currency": currency,
            "availability": availability,
            "url": url
        })

        if index % 1000 == 0:

            print(
                f"Обработано: {index}/{total}"
            )

    print("\nРезультат обработки XML:")
    print(
        f"Всего в фиде: {total}"
    )
    print(
        f"Подготовлено товаров: {len(products)}"
    )
    print(
        f"Пропущено / дубликатов: {skipped}"
    )

    if not products:
        raise RuntimeError(
            "После обработки не осталось товаров"
        )

    return products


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

    print("\nФормируем Excel...")

    wb = Workbook()

    # ---------------------------------
    # ИНФОРМАЦИЯ О ПАРСИНГЕ
    # ---------------------------------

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
        ("Источник", FEED_URL),
    ]

    for row in info_data:
        info.append(list(row))

    style_worksheet(
        info,
        [28, 75]
    )

    # ---------------------------------
    # ТОВАРЫ
    # ---------------------------------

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
        [20, 60, 15, 12, 25, 75]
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
        f"Excel сохранён: {FILE_PATH}"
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
            f"Google Script вернул не JSON: "
            f"{response.text[:500]}"
        )

    if not result.get("success"):

        raise RuntimeError(
            f"Ошибка Google Script: {result}"
        )

    return result


def send_to_google(products):

    print("\nОтправляем данные в Google...")

    upload_id = str(
        uuid.uuid4()
    )

    total = len(products)

    # ---------------------------------
    # START UPLOAD
    # ---------------------------------

    google_request({
        "action": "start_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id
    })

    print(
        "Сессия загрузки создана"
    )

    # ---------------------------------
    # UPLOAD BATCHES
    # ---------------------------------

    for start in range(
        0,
        total,
        BATCH_SIZE
    ):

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
            f"Google Sheets: {uploaded}/{total}"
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
        "Данные переданы в Google Таблицу"
    )

    # ---------------------------------
    # UPLOAD EXCEL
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
        "Excel отправлен в Google Drive"
    )


# =====================================================
# ОСНОВНОЙ ЗАПУСК
# =====================================================

def run_parser():

    if is_locked():

        print(
            "Парсер уже выполняется. Запуск пропущен."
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
            f"Время начала: "
            f"{started.strftime('%Y-%m-%d %H:%M:%S')} Kyiv"
        )
        print("=" * 50)

        save_status(
            True,
            0,
            "Загрузка XML-фида",
            FILE_PATH
        )

        # ---------------------------------
        # DOWNLOAD FEED
        # ---------------------------------

        root, offers = download_feed()

        # ---------------------------------
        # PARSE PRODUCTS
        # ---------------------------------

        save_status(
            True,
            30,
            "Обработка товаров",
            FILE_PATH
        )

        products = parse_products(
            offers
        )

        # ---------------------------------
        # EXCEL
        # ---------------------------------

        save_status(
            True,
            70,
            "Формирование Excel",
            FILE_PATH
        )

        create_excel(products)

        # ---------------------------------
        # GOOGLE
        # ---------------------------------

        save_status(
            True,
            85,
            "Отправка в Google",
            FILE_PATH
        )

        send_to_google(products)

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
        print("ПАРСИНГ УСПЕШНО ЗАВЕРШЁН")
        print(
            f"Поставщик: {SUPPLIER_NAME}"
        )
        print(
            f"Товаров: {len(products)}"
        )
        print(
            f"Время завершения: "
            f"{finished.strftime('%Y-%m-%d %H:%M:%S')} Kyiv"
        )
        print("=" * 50)

    except Exception as e:

        print(
            f"\nОШИБКА ПАРСЕРА: {e}"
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
