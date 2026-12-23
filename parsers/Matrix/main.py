
import os
import re
import time
import uuid
import base64
import requests
import xml.etree.ElementTree as ET

from datetime import datetime
from urllib.parse import quote
from concurrent.futures import ThreadPoolExecutor, as_completed
from openpyxl import Workbook


SUPPLIER = "Matrix"
BASE = "https://matrix7km.com"

FEED_URL = os.getenv("MATRIX_FEED_URL", "")
GOOGLE_SCRIPT_URL = os.getenv("GOOGLE_SCRIPT_URL", "")
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY", "")

G_NS = "http://base.google.com/ns/1.0"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 Chrome/131.0 Safari/537.36"
    )
}


def clean(value):
    return re.sub(r"\s+", " ", str(value or "")).strip()


def get_xml_products():
    print("📥 Загружаем XML Matrix...")

    response = requests.get(
        FEED_URL,
        headers=HEADERS,
        timeout=120
    )
    response.raise_for_status()

    root = ET.fromstring(response.content)

    products = []
    seen = set()

    for entry in root.findall(".//{http://www.w3.org/2005/Atom}entry"):

        code_el = entry.find(f"{{{G_NS}}}code")
        title_el = entry.find(f"{{{G_NS}}}title")

        code = clean(code_el.text if code_el is not None else "")
        title = clean(title_el.text if title_el is not None else "")

        if not code:
            continue

        url = BASE + "/" + quote(code.lower(), safe="-_")

        if url.lower() in seen:
            continue

        seen.add(url.lower())

        products.append({
            "sku": code,
            "title": title,
            "url": url
        })

    print(f"📦 Товаров в XML: {len(products)}")

    return products


def parse_product(product):
    code = product["sku"]
    url = product["url"]

    result = {
        "sku": code,
        "title": product["title"],
        "price": "",
        "currency": "USD",
        "availability": "Не удалось проверить",
        "url": url
    }

    try:
        response = requests.get(
            url,
            headers=HEADERS,
            timeout=30
        )

        if response.status_code != 200:
            print(f"⚠️ {code}: HTTP {response.status_code}")
            return result

        from bs4 import BeautifulSoup

        soup = BeautifulSoup(response.text, "html.parser")

        # Проверяем код товара на странице
        page_text = clean(soup.get_text(" ", strip=True))

        code_match = re.search(
            r"Код товара:\s*([A-Za-z0-9_-]+)",
            page_text,
            re.IGNORECASE
        )

        if code_match:
            page_code = code_match.group(1).strip()

            if page_code.lower() != code.lower():
                print(f"⚠️ {code}: код страницы не совпадает")
                return result

        # Название
        h1 = soup.find("h1")

        if h1:
            result["title"] = clean(h1.get_text())

        # Берём текст основного блока после названия
        start = page_text.find(result["title"])

        if start >= 0:
            product_text = page_text[start + len(result["title"]):]
        else:
            product_text = page_text

        # Отсекаем похожие товары
        for marker in [
            "Похожие товары",
            "Похожие",
            "Схожі товари",
            "Схожі"
        ]:
            pos = product_text.find(marker)

            if pos >= 0:
                product_text = product_text[:pos]

        # Наличие
        text_lower = product_text.lower()

        if (
            "нет в наличии" in text_lower
            or "немає в наявності" in text_lower
            or "out of stock" in text_lower
        ):
            result["availability"] = "Нет в наличии"

        elif (
            "в наличии" in text_lower
            or "є в наявності" in text_lower
            or "in stock" in text_lower
        ):
            result["availability"] = "В наличии"

        # ЦЕНА
        price_el = soup.select_one(
            ".ds-product-main-price .ds-price-new"
        )

        if price_el:
            price_text = clean(price_el.get_text())
            price_match = re.search(
                r"(\d[\d\s\u00a0]*(?:[.,]\d{1,2})?)",
                price_text
            )

            if price_match:
                result["price"] = re.sub(
                    r"[\s\u00a0]",
                    "",
                    price_match.group(1)
                ).replace(",", ".")

        if not result["price"]:
            print(f"⚠️ {code}: цена не найдена")

        # НАЛИЧИЕ
        sold_el = soup.select_one(
            ".ds-product-stickers .ds-module-sticker_sold"
        )

        stock_el = soup.select_one(
            ".stock-layer-over-image.ds-product-main-stock"
        )

        cart_button = soup.select_one("#button-cart")
        notify_button = soup.select_one(".ds-stock-notifier-btn")

        if sold_el or notify_button:
            result["availability"] = "Нет в наличии"
        elif stock_el and cart_button:
            result["availability"] = "В наличии"
        else:
            result["availability"] = "Неизвестно"

        if result["availability"] == "Неизвестно":
            print(f"⚠️ {code}: наличие не определено")

    except Exception as e:
        print(f"❌ {code}: {e}")

    return result


def send_google_request(data):
    data["api_key"] = GOOGLE_API_KEY

    response = requests.post(
        GOOGLE_SCRIPT_URL,
        json=data,
        timeout=120
    )

    response.raise_for_status()

    try:
        result = response.json()
    except Exception:
        raise Exception("Google Script вернул некорректный ответ")

    if not result.get("success"):
        raise Exception(str(result))

    return result


def upload_to_google(products):
    upload_id = str(uuid.uuid4())

    print("☁️ Начинаем передачу в Google Таблицу...")

    send_google_request({
        "action": "start_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id
    })

    batch_size = 200

    for start in range(0, len(products), batch_size):
        batch = products[start:start + batch_size]

        send_google_request({
            "action": "upload_batch",
            "supplier": SUPPLIER,
            "upload_id": upload_id,
            "products": batch
        })

        print(
            f"☁️ Передано: "
            f"{min(start + len(batch), len(products))}/{len(products)}"
        )

    send_google_request({
        "action": "finish_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id,
        "expected_count": len(products)
    })

    print("✅ Данные переданы в Google Таблицу")


def save_excel(products):
    os.makedirs("output", exist_ok=True)

    now = datetime.now()

    filename = (
        f"Matrix_{now.strftime('%Y-%m-%d_%H-%M-%S')}.xlsx"
    )

    filepath = os.path.join("output", filename)

    wb = Workbook()

    info = wb.active
    info.title = "Информация о парсинге"

    info.append(["Поставщик", SUPPLIER])
    info.append(["Дата", now.strftime("%d.%m.%Y")])
    info.append(["Время", now.strftime("%H:%M:%S")])
    info.append(["Количество товаров", len(products)])

    ws = wb.create_sheet("Товары")

    ws.append([
        "Артикул",
        "Название",
        "Цена",
        "Валюта",
        "Наличие",
        "Ссылка"
    ])

    for p in products:
        ws.append([
            p["sku"],
            p["title"],
            p["price"],
            p["currency"],
            p["availability"],
            p["url"]
        ])

    wb.save(filepath)

    print(f"📁 Excel сохранён: {filepath}")

    with open(filepath, "rb") as f:
        file_base64 = base64.b64encode(f.read()).decode("utf-8")

    send_google_request({
        "action": "upload_excel",
        "supplier": SUPPLIER,
        "filename": filename,
        "products_count": len(products),
        "file_base64": file_base64
    })

    print("✅ Excel передан в Google Drive")


def run_parser():
    print("🔥 MATRIX: запуск парсера")

    if not FEED_URL:
        raise Exception("Не задан MATRIX_FEED_URL")

    if not GOOGLE_SCRIPT_URL or not GOOGLE_API_KEY:
        raise Exception("Не заданы Google API настройки")

    raw_products = get_xml_products()

    if not raw_products:
        raise Exception("XML не содержит товаров")

    results = []

    print("🔎 Проверяем карточки товаров...")

    with ThreadPoolExecutor(max_workers=5) as executor:

        futures = {
            executor.submit(parse_product, p): p
            for p in raw_products
        }

        for index, future in enumerate(as_completed(futures), 1):
            try:
                results.append(future.result())
            except Exception as e:
                product = futures[future]

                results.append({
                    "sku": product["sku"],
                    "title": product["title"],
                    "price": "",
                    "currency": "UAH",
                    "availability": "Не удалось проверить",
                    "url": product["url"]
                })

            if index % 100 == 0:
                print(f"📊 Проверено: {index}/{len(raw_products)}")

    # Сортируем по исходному порядку XML
    order = {
        p["sku"]: i
        for i, p in enumerate(raw_products)
    }

    results.sort(key=lambda p: order.get(p["sku"], 999999))

    print(f"✅ Проверка завершена: {len(results)} товаров")

    upload_to_google(results)

    save_excel(results)

    print("🎉 MATRIX: работа завершена")


if __name__ == "__main__":
    run_parser()
