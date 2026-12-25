
import os
import re
import sys
import uuid
import base64
import requests

from io import BytesIO
from datetime import datetime
from zoneinfo import ZoneInfo
from urllib.parse import quote

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter


# ==========================================================
# НАСТРОЙКИ
# ==========================================================

SUPPLIER = "226_JARVIZ"
SUPPLIER_NAME = "Харьковская 226 Jarviz"

SHEET_ID = "1lZ_tfCTJiAfWS_KjBZEmv2SKpxLCnHdWxoAZjDm_ueE"
GID = "1280063598"

SHEET_URL = (
    f"https://docs.google.com/spreadsheets/d/{SHEET_ID}"
    f"/export?format=xlsx&gid={GID}"
)

OUTPUT_DIR = os.path.join("output", SUPPLIER)
OUTPUT_FILE = os.path.join(OUTPUT_DIR, f"{SUPPLIER}_LIVE.xlsx")

GOOGLE_SCRIPT_URL = os.getenv("GOOGLE_SCRIPT_URL", "")
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY", "")

BATCH_SIZE = 200
TIMEZONE = ZoneInfo("Europe/Kyiv")

USER = sys.argv[1] if len(sys.argv) > 1 else "-"


# ==========================================================
# ВРЕМЯ
# ==========================================================

def now():
    return datetime.now(TIMEZONE)


# ==========================================================
# СКАЧИВАНИЕ ТАБЛИЦЫ
# ==========================================================

def download_sheet():
    print("Загружаем таблицу Jarviz...")

    response = requests.get(
        SHEET_URL,
        headers={"User-Agent": "Mozilla/5.0"},
        timeout=120
    )
    response.raise_for_status()

    if not response.content.startswith(b"PK"):
        raise RuntimeError(
            "Google Sheets не вернул XLSX-файл. "
            "Возможно, таблица больше не доступна для просмотра."
        )

    return load_workbook(
        BytesIO(response.content),
        data_only=True,
        rich_text=True
    )


# ==========================================================
# ЧТЕНИЕ АКТУАЛЬНОЙ ЦЕНЫ
# ==========================================================

def get_cell_text(value):
    if value is None:
        return ""
    return str(value).strip()


def get_price_from_cell(cell):
    value = cell.value

    if value is None:
        return ""

    # Google Sheets XLSX может содержать форматированный текст
    # с отдельными зачёркнутыми фрагментами.
    try:
        from openpyxl.cell.rich_text import CellRichText, TextBlock

        if isinstance(value, CellRichText):
            active_parts = []

            for part in value:
                if isinstance(part, TextBlock):
                    text = part.text
                    strike = bool(
                        part.font and part.font.strike
                    )

                    if not strike:
                        active_parts.append(text)

                else:
                    active_parts.append(str(part))

            active_text = " ".join(active_parts)

            prices = re.findall(
                r"\d+(?:[.,]\d+)?",
                active_text.replace("\xa0", " ")
            )

            if prices:
                return normalize_price(prices[-1])

    except Exception:
        pass

    # Если форматирование не сохранилось,
    # используем последнюю указанную цену.
    text = str(value).replace("\xa0", " ")

    prices = re.findall(
        r"\d+(?:[.,]\d+)?",
        text
    )

    if not prices:
        return ""

    return normalize_price(prices[-1])


def normalize_price(value):
    value = str(value).replace(",", ".").strip()

    try:
        return f"{float(value):.2f}"
    except (ValueError, TypeError):
        return ""


# ==========================================================
# ПОЛУЧЕНИЕ ТОВАРОВ
# ==========================================================

def get_products():
    workbook = download_sheet()
    sheet = workbook.active

    products = []
    seen = set()

    for row in range(2, sheet.max_row + 1):
        name = get_cell_text(sheet.cell(row, 1).value)
        price_cell = sheet.cell(row, 3)
        availability = get_cell_text(sheet.cell(row, 4).value)

        if not name:
            continue

        price = get_price_from_cell(price_cell)

        # Пропускаем заголовки категорий
        if not price:
            continue

        # Наименование является артикулом и ключом товара
        key = re.sub(r"\s+", " ", name).strip().casefold()

        if key in seen:
            continue

        seen.add(key)

        # В URL передаём стабильный идентификатор по названию.
        # Реальной ссылки на карточку товара в источнике нет.
        product_key = "jarviz://" + quote(key, safe="")

        products.append({
            "sku": name,
            "title": name,
            "price": price,
            "currency": "USD",
            "availability": availability or "Не указано",
            "url": product_key
        })

    workbook.close()

    print(f"Найдено уникальных товаров: {len(products)}")

    if not products:
        raise RuntimeError("Товары в таблице не найдены.")

    return products


# ==========================================================
# СОЗДАНИЕ EXCEL
# ==========================================================

def save_excel(products):
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    workbook = Workbook()

    info = workbook.active
    info.title = "Информация о парсинге"

    info.append(["Параметр", "Значение"])
    info.append(["Поставщик", SUPPLIER_NAME])
    info.append(["Код", SUPPLIER])
    info.append(["Дата проверки", now().strftime("%d.%m.%Y %H:%M:%S")])
    info.append(["Количество товаров", len(products)])

    goods = workbook.create_sheet("Товары")

    headers = [
        "Артикул",
        "Название",
        "Цена",
        "Валюта",
        "Наличие",
        "Ссылка"
    ]

    goods.append(headers)

    for product in products:
        goods.append([
            product["sku"],
            product["title"],
            float(product["price"]),
            product["currency"],
            product["availability"],
            product["url"]
        ])

    for sheet in workbook.worksheets:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

        for cell in sheet[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

        for column in sheet.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)

            for cell in column:
                cell.alignment = Alignment(
                    vertical="center",
                    wrap_text=True
                )

                if cell.value is not None:
                    max_length = max(
                        max_length,
                        len(str(cell.value))
                    )

            sheet.column_dimensions[column_letter].width = min(
                max(max_length + 2, 12),
                65
            )

    for cell in goods["C"][1:]:
        cell.number_format = "0.00"

    temp_file = OUTPUT_FILE + ".tmp"

    workbook.save(temp_file)
    workbook.close()

    os.replace(temp_file, OUTPUT_FILE)

    print(f"Excel сохранён: {OUTPUT_FILE}")


# ==========================================================
# ОТПРАВКА EXCEL В GOOGLE DRIVE
# ==========================================================

def upload_excel():
    if not GOOGLE_SCRIPT_URL or not GOOGLE_API_KEY:
        raise RuntimeError("Не заданы GOOGLE_SCRIPT_URL или GOOGLE_API_KEY")

    with open(OUTPUT_FILE, "rb") as file:
        encoded = base64.b64encode(file.read()).decode("utf-8")

    response = requests.post(
        GOOGLE_SCRIPT_URL,
        json={
            "action": "upload_excel",
            "api_key": GOOGLE_API_KEY,
            "supplier": SUPPLIER,
            "filename": os.path.basename(OUTPUT_FILE),
            "file": encoded
        },
        timeout=180
    )

    response.raise_for_status()

    result = response.json()

    if not result.get("success"):
        raise RuntimeError(f"Ошибка загрузки Excel: {result}")

    print("Excel загружен в Google Drive.")


# ==========================================================
# ОТПРАВКА ТОВАРОВ В GOOGLE SHEETS
# ==========================================================

def post_to_google(action, payload):
    response = requests.post(
        GOOGLE_SCRIPT_URL,
        json={
            "action": action,
            "api_key": GOOGLE_API_KEY,
            **payload
        },
        timeout=120
    )

    response.raise_for_status()

    result = response.json()

    if not result.get("success"):
        raise RuntimeError(f"Ошибка Google Sheets: {result}")

    return result


def upload_to_google(products):
    upload_id = str(uuid.uuid4())

    print("Начинаем загрузку товаров в Google Sheets...")

    post_to_google("start_upload", {
        "supplier": SUPPLIER,
        "upload_id": upload_id
    })

    for start in range(0, len(products), BATCH_SIZE):
        batch = products[start:start + BATCH_SIZE]

        post_to_google("upload_batch", {
            "supplier": SUPPLIER,
            "upload_id": upload_id,
            "products": batch
        })

        print(
            f"Отправлено: "
            f"{min(start + len(batch), len(products))}/{len(products)}"
        )

    post_to_google("finish_upload", {
        "supplier": SUPPLIER,
        "upload_id": upload_id,
        "expected_count": len(products)
    })

    print("Товары загружены в Google Sheets.")


# ==========================================================
# ЗАПУСК
# ==========================================================

def run_parser():
    print("=" * 55)
    print(f"Поставщик: {SUPPLIER_NAME}")
    print(f"Пользователь: {USER}")
    print(f"Начало: {now().strftime('%d.%m.%Y %H:%M:%S')}")
    print("=" * 55)

    products = get_products()

    # Сначала сохраняем полный Excel
    save_excel(products)

    # Затем отправляем Excel в Drive
    upload_excel()

    # После этого отправляем товары в Google Sheets
    upload_to_google(products)

    print("=" * 55)
    print("ПАРСИНГ УСПЕШНО ЗАВЕРШЁН")
    print(f"Товаров: {len(products)}")
    print(f"Завершение: {now().strftime('%d.%m.%Y %H:%M:%S')}")
    print("=" * 55)


if __name__ == "__main__":
    run_parser()
