
import os
import uuid
import base64
import requests
from datetime import datetime
from zoneinfo import ZoneInfo
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment

SUPPLIER = "EUROMAX"

# URL берём из GitHub Secrets
PRICE_URLS = [
    os.getenv("EUROMAX_PRICE_URL", "").strip(),
    os.getenv("EUROMAX_PRICE_API_URL", "").strip()
]

PRICE_URLS = [url for url in PRICE_URLS if url]

BATCH_SIZE = 200
OUTPUT_DIR = os.path.abspath("output/EUROMAX")
FILE_PATH = os.path.join(OUTPUT_DIR, "EUROMAX_LIVE.xlsx")


def get_products():
    print("Загружаем прайс EUROMAX...")

    if not PRICE_URLS:
        raise RuntimeError(
            "Не заданы EUROMAX_PRICE_URL и EUROMAX_PRICE_API_URL "
            "в GitHub Secrets."
        )

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/131.0.0.0 Safari/537.36"
        ),
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": (
            "ru-RU,ru;q=0.9,uk-UA;q=0.8,uk;q=0.7,"
            "en-US;q=0.6,en;q=0.5"
        ),
        "Referer": "https://euromax.od.ua/",
        "Origin": "https://euromax.od.ua",
        "Cache-Control": "no-cache",
        "Pragma": "no-cache",
        "Connection": "keep-alive"
    }

    errors = []

    for index, price_url in enumerate(PRICE_URLS, start=1):

        source_name = (
            "основной price.json"
            if index == 1
            else "резервный price-api.php"
        )

        print()
        print("=" * 50)
        print(f"Пробуем источник: {source_name}")
        print("=" * 50)

        response = None

        try:
            request_params = None

            # Для резервного API добавляем актуальный параметр v,
            # как это делает страница прайса на сайте.
            if "price-api.php" in price_url:
                request_params = {
                    "v": int(datetime.now().timestamp() * 1000)
                }

            response = requests.get(
                price_url,
                headers=headers,
                params=request_params,
                timeout=180
            )

            print("HTTP статус прайса:", response.status_code)
            print(
                "Content-Type:",
                response.headers.get("Content-Type", "")
            )

            response.raise_for_status()

            data = response.json()

            if not isinstance(data, dict):
                raise RuntimeError(
                    "Ожидался JSON-объект."
                )

            products_data = data.get("products")

            if not isinstance(products_data, list):
                raise RuntimeError(
                    "В прайсе отсутствует список products."
                )

            if not products_data:
                raise RuntimeError(
                    "Источник вернул пустой список товаров."
                )

            print("Версия прайса:", data.get("version"))
            print("Товаров в источнике:", len(products_data))

            products = []

            for item in products_data:

                if not isinstance(item, (list, tuple)) or len(item) < 10:
                    continue

                sku = str(item[0]).strip()
                title = str(item[1]).strip()
                price_raw = str(item[4]).strip()
                availability_raw = str(item[6]).strip().lower()
                url = str(item[9]).strip()

                if not sku or not title or not price_raw or not url:
                    continue

                try:
                    price = float(
                        price_raw.replace(",", ".").replace(" ", "")
                    )
                except ValueError:
                    continue

                if "відсут" in availability_raw:
                    availability = "Нет в наличии"
                elif "наяв" in availability_raw:
                    availability = "В наличии"
                else:
                    availability = availability_raw

                products.append({
                    "sku": sku,
                    "title": title,
                    "price": price,
                    "currency": "USD",
                    "availability": availability,
                    "url": url
                })

            if not products:
                raise RuntimeError(
                    "Не удалось подготовить ни одного товара."
                )

            print("Всего подготовлено товаров:", len(products))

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

            print()
            print(f"Успешно используем источник: {source_name}")

            return products, unique_products

        except Exception as error:

            if response is not None:
                preview = response.text[:500].replace("\n", " ").strip()

                error_message = (
                    f"{error}\n"
                    f"Начало ответа сервера: {preview}"
                )
            else:
                error_message = str(error)

            errors.append(
                f"{source_name}: {error_message}"
            )

            print(f"Ошибка источника {source_name}:")
            print(error_message)

            if index < len(PRICE_URLS):
                print()
                print("Переключаемся на резервный источник...")

    raise RuntimeError(
        "Не удалось загрузить прайс EUROMAX ни из одного источника.\n\n"
        + "\n\n".join(errors)
    )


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

    result = response.json()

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
    filename = f"EUROMAX_{timestamp}.xlsx"

    wb = Workbook()

    # Первый лист — информация о парсинге
    info = wb.active
    info.title = "Информация о парсинге"

    info.append(["Параметр", "Значение"])
    info.append(["Поставщик", SUPPLIER])
    info.append(["Дата", now.strftime("%d.%m.%Y")])
    info.append(["Время", now.strftime("%H:%M:%S")])
    info.append(["Количество товаров", len(all_products)])
    info.append(["Валюта", "USD"])

    # Второй лист — товары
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

    # Оформление листа с информацией
    for cell in info[1]:
        cell.font = Font(bold=True)

    info.column_dimensions["A"].width = 25
    info.column_dimensions["B"].width = 35

    # Оформление таблицы товаров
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

    # Сохраняем локальный Excel безопасно
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    temp_path = FILE_PATH + ".tmp"
    wb.save(temp_path)
    os.replace(temp_path, FILE_PATH)

    print(f"📁 Excel сохранён: {FILE_PATH}")

    # Отправляем Excel в Google Drive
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
    print("EUROMAX: запуск парсера")

    all_products, unique_products = get_products()

    try:
        upload_excel(all_products)
    except Exception as error:
        print("Предупреждение: Excel не загружен:", error)

    send_to_google(unique_products)

    print("EUROMAX: проверка завершена успешно!")


if __name__ == "__main__":
    main()
