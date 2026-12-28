
import os
import uuid
import base64
import math
import requests
import xml.etree.ElementTree as ET

from datetime import datetime
from zoneinfo import ZoneInfo
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment


SUPPLIER = "Mobimag"

PRICE_URL = os.environ.get("MOBIMAG_FEED_URL")

BATCH_SIZE = 200

OUTPUT_DIR = os.path.abspath("output/Mobimag")
FILE_PATH = os.path.join(OUTPUT_DIR, "Mobimag_LIVE.xlsx")


def clean_value(value):
    if value is None:
        return ""
    return str(value).strip()


def parse_price(value):
    try:
        price = float(
            str(value).replace(",", ".").replace(" ", "").strip()
        )
        if not math.isfinite(price) or price < 0:
            return None
        return price
    except (ValueError, TypeError):
        return None


def normalize_availability(value):
    return (
        "В наличии"
        if str(value).strip().lower() == "true"
        else "Нет в наличии"
    )


def get_products():
    if not PRICE_URL:
        raise RuntimeError("Не задан MOBIMAG_FEED_URL")

    print("Загружаем прайс Mobimag...")

    response = requests.get(
        PRICE_URL,
        headers={"User-Agent": "Mozilla/5.0"},
        timeout=180
    )

    print("HTTP статус прайса:", response.status_code)
    print("Размер XML:", len(response.content), "байт")

    response.raise_for_status()

    try:
        root = ET.fromstring(response.content)
    except ET.ParseError as error:
        raise RuntimeError("Ошибка чтения XML: " + str(error))

    all_products = []

    for offer in root.findall(".//offer"):
        product = {
            "sku": clean_value(offer.findtext("vendorCode")),
            "title": clean_value(offer.findtext("name")),
            "price": parse_price(offer.findtext("price")),
            "currency": clean_value(offer.findtext("currencyId")),
            "availability": normalize_availability(
                offer.get("available", "false")
            ),
            "url": clean_value(offer.findtext("url"))
        }

        all_products.append(product)

    if not all_products:
        raise RuntimeError("В XML Mobimag не найдены товары!")

    unique_products = []
    seen_urls = set()

    for product in all_products:
        url = product["url"]

        if not url or url in seen_urls:
            continue

        seen_urls.add(url)
        unique_products.append(product)

    print("Всего товаров в XML:", len(all_products))
    print("Уникальных товаров по URL:", len(unique_products))
    print(
        "Повторных или пустых URL:",
        len(all_products) - len(unique_products)
    )

    return all_products, unique_products


def post_to_google(payload):
    script_url = os.environ.get("GOOGLE_SCRIPT_URL")
    api_key = os.environ.get("GOOGLE_API_KEY")

    if not script_url or not api_key:
        raise RuntimeError(
            "Не заданы GOOGLE_SCRIPT_URL или GOOGLE_API_KEY"
        )

    payload["api_key"] = api_key

    response = requests.post(
        script_url,
        json=payload,
        timeout=120
    )

    response.raise_for_status()

    try:
        result = response.json()
    except ValueError as error:
        raise RuntimeError(
            "Google Apps Script вернул некорректный JSON: "
            + response.text[:500]
        ) from error

    if not result.get("success"):
        raise RuntimeError(
            "Google Apps Script: " + str(result)
        )

    return result


def send_to_google(products):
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


def upload_excel(all_products):
    now = datetime.now(ZoneInfo("Europe/Kyiv"))

    filename = "Mobimag_" + now.strftime("%Y-%m-%d_%H-%M-%S") + ".xlsx"

    wb = Workbook()

    info = wb.active
    info.title = "Информация о парсинге"

    info.append(["Параметр", "Значение"])
    info.append(["Поставщик", SUPPLIER])
    info.append(["Дата", now.strftime("%d.%m.%Y")])
    info.append(["Время", now.strftime("%H:%M:%S")])
    info.append(["Количество товаров", len(all_products)])

    ws = wb.create_sheet("Товары")

    ws.append([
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
            product["title"],
            product["price"] if product["price"] is not None else "",
            product["currency"],
            product["availability"],
            product["url"]
        ])

    for cell in info[1]:
        cell.font = Font(bold=True)

    info.column_dimensions["A"].width = 25
    info.column_dimensions["B"].width = 35

    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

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

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top")

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    temp_path = FILE_PATH + ".tmp"
    wb.save(temp_path)
    os.replace(temp_path, FILE_PATH)

    print(f"Excel сохранён: {FILE_PATH}")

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

    print("Excel успешно отправлен в Google Drive")


def main():
    print("Mobimag: запуск парсера")

    all_products, unique_products = get_products()

    upload_excel(all_products)
    send_to_google(unique_products)

    print("Mobimag: проверка завершена успешно!")


if __name__ == "__main__":
    main()
