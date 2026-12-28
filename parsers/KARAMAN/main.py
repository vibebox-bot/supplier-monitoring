
import os
import re
import sys
import time
import uuid
import base64
from datetime import datetime
from zoneinfo import ZoneInfo
from decimal import Decimal, InvalidOperation
from urllib.parse import urljoin

import requests
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment


# ==========================================================
# KARAMAN — SUPPLIER MONITORING
# ==========================================================

SUPPLIER = "KARAMAN"

BASE = "https://karaman.com.ua"
LOGIN_URL = BASE + "/index.php?route=account/login"

FEED_URL = os.getenv("KARAMAN_FEED_URL", "").strip()

if not FEED_URL:
    raise RuntimeError("Не задан KARAMAN_FEED_URL")

EMAIL = os.getenv("KARAMAN_EMAIL", "").strip()
PASSWORD = os.getenv("KARAMAN_PASSWORD", "").strip()

GOOGLE_SCRIPT_URL = os.getenv("GOOGLE_SCRIPT_URL", "").strip()
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY", "").strip()

BATCH_SIZE = 200

OUTPUT_DIR = os.path.abspath("output/KARAMAN")
os.makedirs(OUTPUT_DIR, exist_ok=True)

timestamp = datetime.now(ZoneInfo("Europe/Kyiv")).strftime("%d-%m-%Y_%H-%M-%S")
FILE_PATH = os.path.join(OUTPUT_DIR, f"KARAMAN_{timestamp}.xlsx")

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "uk-UA,uk;q=0.9,ru;q=0.8,en;q=0.7",
}

session = requests.Session()
session.headers.update(HEADERS)


# ==========================================================
# HELPERS
# ==========================================================

def clean(value):
    return re.sub(r"\s+", " ", str(value or "")).strip()


def parse_price(value):
    text = clean(value)

    if not text:
        return ""

    text = text.replace(" ", "").replace(",", ".")

    match = re.search(r"\d+(?:\.\d+)?", text)

    if not match:
        return ""

    try:
        number = Decimal(match.group(0))
        return str(number)
    except InvalidOperation:
        return ""


def absolute_url(value):
    value = clean(value)

    if not value:
        return ""

    if value.startswith(("http://", "https://")):
        return value

    return urljoin(BASE + "/", value)


# ==========================================================
# LOGIN
# ==========================================================

def login():
    print("🔐 Авторизация Karaman...", flush=True)

    if not EMAIL or not PASSWORD:
        raise RuntimeError(
            "Не заданы KARAMAN_EMAIL или KARAMAN_PASSWORD."
        )

    from bs4 import BeautifulSoup

    # Открываем главную страницу
    response = session.get(BASE + "/", timeout=40)
    response.raise_for_status()

    # Открываем страницу авторизации
    response = session.get(LOGIN_URL, timeout=40)
    response.raise_for_status()

    soup = BeautifulSoup(response.text, "html.parser")

    # Ищем форму входа
    form = soup.select_one("#account-login form")

    if not form:
        form = soup.select_one('form[action*="account/login"]')

    if not form:
        form = soup.find(
            "form",
            lambda f: (
                f
                and f.find("input", {"name": "email"})
                and f.find("input", {"name": "password"})
            )
        )

    if not form:
        raise RuntimeError(
            "Форма входа Karaman не найдена. "
            "Проверьте доступность страницы авторизации."
        )

    # Собираем скрытые поля формы
    payload = {}

    for inp in form.select("input[name]"):
        name = inp.get("name")
        input_type = (inp.get("type") or "").lower()

        if name and input_type == "hidden":
            payload[name] = inp.get("value", "")

    # Добавляем логин и пароль
    payload["email"] = EMAIL
    payload["password"] = PASSWORD

    action = absolute_url(form.get("action", "")) or LOGIN_URL

    print("📨 Отправка данных авторизации...", flush=True)

    response = session.post(
        action,
        data=payload,
        headers={"Referer": LOGIN_URL},
        timeout=40,
        allow_redirects=True,
    )
    response.raise_for_status()

    soup = BeautifulSoup(response.text, "html.parser")

    # Проверяем сообщения об ошибке
    error = (
        soup.select_one(".alert-danger")
        or soup.select_one(".text-danger")
    )

    if error:
        raise RuntimeError(
            "Karaman отклонил вход: "
            + clean(error.get_text(" ", strip=True))
        )

    # Проверяем доступ к личному кабинету
    account = session.get(
        BASE + "/index.php?route=account/account",
        timeout=40
    )
    account.raise_for_status()

    account_soup = BeautifulSoup(account.text, "html.parser")

    if account_soup.select_one('form[action*="account/login"]'):
        raise RuntimeError(
            "Авторизация Karaman не подтверждена. "
            "Сайт снова показывает форму входа."
        )

    print("✅ Авторизация подтверждена", flush=True)

# ==========================================================
# DOWNLOAD EXCEL FEED
# ==========================================================

def download_feed():
    print("📥 Скачивание прайса Karaman...", flush=True)

    response = session.get(FEED_URL, timeout=180)
    response.raise_for_status()

    content_type = response.headers.get("Content-Type", "").lower()

    if "html" in content_type or response.content[:20].lower().startswith(b"<!doctype html"):
        raise RuntimeError(
            "Вместо Excel сайт вернул HTML. "
            "Проверь авторизацию и доступ к выгрузке."
        )

    if not response.content.startswith(b"PK"):
        raise RuntimeError(
            "Полученный файл не похож на XLSX. "
            "Загрузка остановлена."
        )

    with open(FILE_PATH, "wb") as file:
        file.write(response.content)

    print(f"✅ Файл скачан: {FILE_PATH}", flush=True)


# ==========================================================
# READ EXCEL
# ==========================================================

def read_feed():
    print("📊 Чтение Excel...", flush=True)

    wb = load_workbook(FILE_PATH, read_only=True, data_only=True)
    ws = wb.active

    headers = {}

    for index, cell in enumerate(ws[1]):
        name = clean(cell.value).lower()

        if name:
            headers[name] = index

    required = [
        "артикул",
        "назва",
        "наявність",
        "кількість",
        "посилання",
        "ціна",
        "валюта",
    ]

    missing = [name for name in required if name not in headers]

    if missing:
        wb.close()
        raise RuntimeError(
            "В Excel отсутствуют обязательные колонки: "
            + ", ".join(missing)
        )

    products_by_url = {}

    for row in ws.iter_rows(min_row=2, values_only=True):
        def get(name):
            index = headers.get(name)
            if index is None or index >= len(row):
                return ""
            return clean(row[index])

        sku = get("артикул")
        title = get("назва")
        availability = get("наявність")
        quantity = get("кількість")
        url = absolute_url(get("посилання"))
        price = parse_price(get("ціна"))
        currency = get("валюта").upper()

        if not url or not title or not price:
            continue

        if currency != "USD":
            raise RuntimeError(
                f"Неожиданная валюта {currency} у товара {sku}."
            )

        if not sku:
            sku = url

        available = availability.lower()

        if available in ("так", "є", "в наявності", "есть", "yes"):
            availability = "Да"
        elif available in ("ні", "немає", "нема", "нет", "no"):
            availability = "Нет"

        product = {
            "sku": sku,
            "title": title,
            "price": price,
            "currency": currency,
            "availability": availability,
            "url": url,
        }

        if url not in products_by_url:
            products_by_url[url] = product

    wb.close()

    products = list(products_by_url.values())

    if not products:
        raise RuntimeError("В Excel не найдено товаров.")

    print(
        f"✅ Найдено товаров: {len(products)}",
        flush=True
    )

    return products


# ==========================================================
# SAVE NORMALIZED EXCEL
# ==========================================================

def save_excel(rows):
    wb = Workbook()

    # Первый лист — информация о парсинге
    info = wb.active
    info.title = "Информация о парсинге"

    now = datetime.now(ZoneInfo("Europe/Kyiv"))

    info.append(["Параметр", "Значение"])
    info.append(["Поставщик", SUPPLIER])
    info.append(["Дата парсинга", now.strftime("%d.%m.%Y")])
    info.append(["Время парсинга", now.strftime("%H:%M:%S")])
    info.append(["Количество товаров", len(rows)])

    info.column_dimensions["A"].width = 25
    info.column_dimensions["B"].width = 30

    for cell in info[1]:
        cell.font = Font(bold=True)

    # Второй лист — товары
    ws = wb.create_sheet("Товары")

    ws.append([
        "Артикул",
        "Название",
        "Цена",
        "Валюта",
        "Наличие",
        "Ссылка",
    ])

    for item in rows:
        ws.append([
            item["sku"],
            item["title"],
            float(item["price"]),
            item["currency"],
            item["availability"],
            item["url"],
        ])

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    widths = {
        "A": 20,
        "B": 65,
        "C": 16,
        "D": 12,
        "E": 20,
        "F": 85,
    }

    for column, width in widths.items():
        ws.column_dimensions[column].width = width

    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(vertical="center")

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top")

    # Сохраняем через временный файл
    tmp = FILE_PATH + ".tmp"

    wb.save(tmp)
    os.replace(tmp, FILE_PATH)

    print("📊 Подготовленный Excel сохранён.", flush=True)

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
        raise RuntimeError("Google Apps Script вернул не JSON.")

    if result.get("status") == "error" or result.get("success") is False:
        raise RuntimeError("Ошибка Google Apps Script: " + str(result))

    return result


def send_to_google(products):
    if not GOOGLE_SCRIPT_URL or not GOOGLE_API_KEY:
        raise RuntimeError(
            "Не заданы GOOGLE_SCRIPT_URL или GOOGLE_API_KEY."
        )

    total = len(products)
    upload_id = str(uuid.uuid4())

    print(f"☁️ Отправка в Google Sheets: {total}", flush=True)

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

        print(
            f"☁️ Отправлено: {min(start + len(batch), total)}/{total}",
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
        file_base64 = base64.b64encode(file.read()).decode("utf-8")

    google_request({
        "action": "upload_excel",
        "supplier": SUPPLIER,
        "filename": os.path.basename(FILE_PATH),
        "products_count": total,
        "file_base64": file_base64,
    })

    print("✅ Excel отправлен в Google Drive", flush=True)


# ==========================================================
# MAIN
# ==========================================================

def main():
    print("🔥 Karaman — запуск мониторинга", flush=True)

    login()
    download_feed()

    products = read_feed()

    save_excel(products)
    send_to_google(products)

    print(
        f"✅ Karaman завершил работу. Товаров: {len(products)}",
        flush=True
    )


if __name__ == "__main__":
    main()

