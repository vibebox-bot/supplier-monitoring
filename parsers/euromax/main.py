
import os
import uuid
import base64
import requests
from datetime import datetime
from io import BytesIO
from openpyxl import Workbook

SUPPLIER = "EUROMAX"
PRICE_URL = "https://euromax.od.ua/price.json"
BATCH_SIZE = 200



def get_products():
    print("Загружаем прайс EUROMAX...")

    try:
        response = requests.get(
            PRICE_URL,
            headers={
                "User-Agent": "Mozilla/5.0",
                "Accept": "application/json, text/plain, */*",
                "Cache-Control": "no-cache"
            },
            timeout=180
        )

        print("HTTP статус прайса:", response.status_code)
        print("Content-Type:", response.headers.get("Content-Type", ""))

        response.raise_for_status()

    except requests.RequestException as error:
        raise RuntimeError(
            f"Не удалось загрузить прайс EUROMAX: {error}"
        ) from error

    try:
        data = response.json()

    except requests.exceptions.JSONDecodeError as error:
        preview = response.text[:500].replace("\n", " ").strip()

        raise RuntimeError(
            "EUROMAX вернул не JSON.\n"
            f"HTTP: {response.status_code}\n"
            f"Content-Type: {response.headers.get('Content-Type', '')}\n"
            f"Начало ответа сервера: {preview}"
        ) from error

    if not isinstance(data, dict):
        raise RuntimeError(
            "Неверная структура прайса EUROMAX: ожидался JSON-объект."
        )

    products_data = data.get("products")

    if not isinstance(products_data, list):
        raise RuntimeError(
            "В прайсе EUROMAX отсутствует список products."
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
            "Не удалось получить товары из прайса EUROMAX!"
        )

    print("Всего подготовлено товаров:", len(products))

    unique_products = []
    seen_urls = set()

    for product in products:
        url = product["url"]

        if url not in seen_urls:
            seen_urls.add(url)
            unique_products.append(product)

    print("Уникальных товаров для Google:", len(unique_products))
    print("Повторяющихся URL:", len(products) - len(unique_products))

    return products, unique_products



def post_to_google(payload):
    script_url = os.environ.get("GOOGLE_SCRIPT_URL")
    api_key = os.environ.get("GOOGLE_API_KEY")

    if not script_url or not api_key:
        raise RuntimeError("Не заданы GOOGLE_SCRIPT_URL или GOOGLE_API_KEY")

    payload["api_key"] = api_key

    response = requests.post(
        script_url,
        json=payload,
        timeout=120
    )
    response.raise_for_status()

    result = response.json()

    if not result.get("success"):
        raise RuntimeError("Google Apps Script: " + str(result))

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


def upload_excel(products):
    print("Создаём полный Excel...")

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "EUROMAX"

    sheet.append([
        "Артикул",
        "Наименование",
        "Опт USD",
        "Наличие",
        "Ссылка"
    ])

    for product in products:
        sheet.append([
            product["sku"],
            product["title"],
            product["price"],
            product["availability"],
            product["url"]
        ])

    output = BytesIO()
    workbook.save(output)

    filename = "EUROMAX_" + datetime.now().strftime("%Y%m%d_%H%M%S") + ".xlsx"

    post_to_google({
        "action": "upload_excel",
        "supplier": SUPPLIER,
        "filename": filename,
        "products_count": len(products),
        "file_base64": base64.b64encode(output.getvalue()).decode("utf-8")
    })

    print("Excel отправлен на Google Drive!")


def main():
    print("EUROMAX: запуск парсера")

    all_products, unique_products = get_products()

    send_to_google(unique_products)

    try:
        upload_excel(all_products)
    except Exception as error:
        print("Предупреждение: Excel не загружен:", error)

    print("EUROMAX: проверка завершена успешно!")


if __name__ == "__main__":
    main()
