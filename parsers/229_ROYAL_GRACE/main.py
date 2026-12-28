
import os
import uuid
import base64
import math
import requests

from io import BytesIO
from datetime import datetime
from zoneinfo import ZoneInfo

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment


SUPPLIER = "229_ROYAL_GRACE"

PRICE_URL = (
    "https://royalgrace.com.ua/content/export/wholesale/"
    "royalgrace.com.ua_1679091c5a880faf6fb5e6087eb1b2dc.xlsx"
)

BATCH_SIZE = 200

OUTPUT_DIR = os.path.abspath("output/229_ROYAL_GRACE")
FILE_PATH = os.path.join(
    OUTPUT_DIR,
    "229_ROYAL_GRACE_LIVE.xlsx"
)


def clean_value(value):
    if value is None:
        return ""

    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    return str(value).strip()


def parse_price(value):
    if value is None or value == "":
        return None

    try:
        if isinstance(value, (int, float)):
            price = float(value)
        else:
            price_text = (
                str(value)
                .replace("\xa0", "")
                .replace(" ", "")
                .replace(",", ".")
                .strip()
            )

            price = float(price_text)

        if not math.isfinite(price) or price < 0:
            return None

        return price

    except (ValueError, TypeError):
        return None


def normalize_availability(value):
    status = clean_value(value).lower()

    if not status:
        return "Не указано"

    if any(word in status for word in (
        "немає",
        "нема",
        "відсут",
        "нет в наличии",
        "нет"
    )):
        return "Нет в наличии"

    if any(word in status for word in (
        "наяв",
        "есть в наличии",
        "в наличии"
    )):
        return "В наличии"

    return clean_value(value)


def get_products():
    print("Загружаем прайс ROYAL GRACE...")

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/131.0.0.0 Safari/537.36"
        ),
        "Accept": (
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet,application/octet-stream,*/*"
        ),
        "Referer": "https://royalgrace.com.ua/",
        "Cache-Control": "no-cache, no-store",
        "Pragma": "no-cache"
    }

    try:
        response = requests.get(
            PRICE_URL,
            headers=headers,
            timeout=180
        )

        print("HTTP статус прайса:", response.status_code)
        print(
            "Content-Type:",
            response.headers.get("Content-Type", "")
        )
        print(
            "Размер файла:",
            len(response.content),
            "байт"
        )

        response.raise_for_status()

    except requests.RequestException as error:
        raise RuntimeError(
            f"Не удалось загрузить прайс ROYAL GRACE: {error}"
        ) from error

    if not response.content.startswith(b"PK"):
        preview = response.text[:500].replace("\n", " ").strip()

        raise RuntimeError(
            "ROYAL GRACE вернул не XLSX-файл.\n"
            f"Content-Type: {response.headers.get('Content-Type', '')}\n"
            f"Ответ сервера: {preview}"
        )

    try:
        wb = load_workbook(
            BytesIO(response.content),
            read_only=True,
            data_only=True
        )

    except Exception as error:
        raise RuntimeError(
            f"Не удалось прочитать Excel ROYAL GRACE: {error}"
        ) from error

    try:
        ws = None
        headers_map = None

        required_columns = {
            "Артикул",
            "Название (UA)",
            "Цена",
            "Наличие",
            "Ссылка"
        }

        for sheet in wb.worksheets:
            first_row = next(
                sheet.iter_rows(
                    min_row=1,
                    max_row=1,
                    values_only=True
                ),
                None
            )

            if not first_row:
                continue

            current_headers = {
                clean_value(value): index
                for index, value in enumerate(first_row)
                if value is not None
            }

            if required_columns.issubset(current_headers):
                ws = sheet
                headers_map = current_headers
                break

        if ws is None:
            raise RuntimeError(
                "В прайсе ROYAL GRACE не найден лист "
                "с необходимыми колонками: "
                + ", ".join(sorted(required_columns))
            )

        print("Лист с товарами:", ws.title)

        products = []

        for row in ws.iter_rows(
            min_row=2,
            values_only=True
        ):
            sku = clean_value(
                row[headers_map["Артикул"]]
            )

            title = clean_value(
                row[headers_map["Название (UA)"]]
            )

            price_raw = row[headers_map["Цена"]]

            currency = (
                clean_value(row[headers_map["Валюта"]])
                if "Валюта" in headers_map
                else ""
            )

            availability_raw = row[
                headers_map["Наличие"]
            ]

            url = clean_value(
                row[headers_map["Ссылка"]]
            )

            if not sku or not title or not url:
                continue

            price = parse_price(price_raw)

            if price is None:
                continue

            if not url.startswith(("http://", "https://")):
                continue

            if not currency:
                currency = "UAH"

            availability = normalize_availability(
                availability_raw
            )

            products.append({
                "sku": sku,
                "title": title,
                "price": price,
                "currency": currency,
                "availability": availability,
                "url": url
            })

        if not products:
            raise RuntimeError(
                "Не удалось получить товары из прайса ROYAL GRACE! "
                "Передача пустого списка запрещена."
            )

        print(
            "Всего подготовлено товаров:",
            len(products)
        )

        unique_products = []
        seen_urls = set()

        for product in products:
            url = product["url"]

            if url not in seen_urls:
                seen_urls.add(url)
                unique_products.append(product)

        print(
            "Уникальных товаров для Google:",
            len(unique_products)
        )

        print(
            "Повторяющихся URL:",
            len(products) - len(unique_products)
        )

        return products, unique_products

    finally:
        wb.close()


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

    timestamp = now.strftime("%Y-%m-%d_%H-%M-%S")

    filename = f"229_ROYAL_GRACE_{timestamp}.xlsx"

    wb = Workbook()

    info = wb.active
    info.title = "Информация о парсинге"

    info.append(["Параметр", "Значение"])
    info.append(["Поставщик", SUPPLIER])
    info.append(["Дата", now.strftime("%d.%m.%Y")])
    info.append(["Время", now.strftime("%H:%M:%S")])
    info.append(["Количество товаров", len(all_products)])
    info.append(["Валюта", "UAH"])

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
            product["price"],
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

    print(f"📁 Excel сохранён: {FILE_PATH}")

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

    print("📤 Excel успешно отправлен в Google Drive")


def main():
    print("Харьковская 229 — ROYAL GRACE: запуск парсера")

    all_products, unique_products = get_products()

    try:
        upload_excel(all_products)

    except Exception as error:
        print(
            "Предупреждение: Excel не загружен:",
            error
        )

    send_to_google(unique_products)

    print(
        "Харьковская 229 — ROYAL GRACE: "
        "проверка завершена успешно!"
    )


if __name__ == "__main__":
    main()
