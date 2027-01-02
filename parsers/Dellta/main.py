
import os
import sys
import re
import json
import time
import uuid
import base64
import requests

from io import BytesIO
from datetime import datetime
from zoneinfo import ZoneInfo
from urllib.parse import urljoin
from decimal import Decimal, InvalidOperation

from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment


# ==========================================================
# НАСТРОЙКИ
# ==========================================================

EMAIL = os.getenv("DELLTA_EMAIL", "")
PASSWORD = os.getenv("DELLTA_PASSWORD", "")

GOOGLE_SCRIPT_URL = os.getenv("GOOGLE_SCRIPT_URL", "")
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY", "")

SUPPLIER = "Dellta"
USER = sys.argv[1] if len(sys.argv) > 1 else "-"

print("🔥 Dellta parser — загрузка готового прайса")

BASE = "https://b2b.delltalife.com"

LOGIN_URL = BASE + "/themes/default/ajax/login.php"
CABINET_URL = BASE + "/cabinet/"
PRICELIST_URL = BASE + "/themes/default/ajax/pricelist.php"

OUTPUT_DIR = os.path.abspath("output/Dellta")
FILE_PATH = os.path.join(OUTPUT_DIR, "Dellta_LIVE.xlsx")
STATUS_PATH = os.path.join(OUTPUT_DIR, "status.json")
LOCK_FILE = os.path.join(OUTPUT_DIR, "lock.txt")

BATCH_SIZE = 200

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "uk-UA,uk;q=0.9,ru;q=0.8"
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

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    if state:
        with open(LOCK_FILE, "w", encoding="utf-8") as f:
            f.write(str(time.time()))
    else:
        if os.path.exists(LOCK_FILE):
            os.remove(LOCK_FILE)


# ==========================================================
# STATUS
# ==========================================================

def save_status(running=False, progress=0, user="", file_path=""):

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    data = {
        "running": running,
        "progress": progress,
        "user": user,
        "time": datetime.now(
            ZoneInfo("Europe/Kyiv")
        ).strftime("%Y-%m-%d %H:%M:%S"),
        "file_path": file_path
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

    return re.sub(r"\s+", " ", str(value)).strip()


def absolute_url(url):

    if not url:
        return ""

    return urljoin(BASE + "/", str(url).strip())


def cell_text(value):

    if value is None:
        return ""

    if isinstance(value, bool):
        return str(value)

    if isinstance(value, int):
        return str(value)

    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))

        return str(value)

    return clean(value)


def price_text(value):

    if value is None:
        return ""

    if isinstance(value, (int, float, Decimal)):
        try:
            return format(Decimal(str(value)), ".2f")
        except (InvalidOperation, ValueError):
            return str(value)

    return clean(value)


def normalize_header(value):

    return clean(value).lower().replace("\u00a0", " ")


# ==========================================================
# GOOGLE SHEETS
# ==========================================================

def send_google_request(payload):

    if not GOOGLE_SCRIPT_URL or not GOOGLE_API_KEY:
        raise RuntimeError(
            "Не заданы GOOGLE_SCRIPT_URL или GOOGLE_API_KEY"
        )

    payload["api_key"] = GOOGLE_API_KEY

    response = requests.post(
        GOOGLE_SCRIPT_URL,
        json=payload,
        timeout=120
    )

    response.raise_for_status()

    try:
        result = response.json()
    except Exception:
        raise RuntimeError(
            "Google Apps Script вернул некорректный ответ: "
            + response.text[:500]
        )

    if not result.get("success"):
        raise RuntimeError(
            "Ошибка Google Apps Script: " + str(result)
        )

    return result


def send_to_google(ws, wb):

    print("\n☁️ Dellta: отправка товаров в Google Sheets")

    now_kyiv = datetime.now(ZoneInfo("Europe/Kyiv"))

    upload_id = (
        f"{SUPPLIER}_"
        f"{now_kyiv.strftime('%Y%m%d_%H%M%S')}_"
        f"{uuid.uuid4().hex[:8]}"
    )

    # Имя Excel на Google Drive — с датой и временем,
    # как у парсера 205_AND.

    drive_filename = (
        f"Dellta_{now_kyiv.strftime('%d-%m-%Y_%H-%M-%S')}.xlsx"
    )

    products = []

    for row_number, row in enumerate(
        ws.iter_rows(min_row=2, values_only=True),
        start=1
    ):

        sku, title, price, currency, status, url = row

        sku = str(sku or "").strip()
        title = str(title or "").strip()
        url = str(url or "").strip()

        # Пустой артикул не является причиной пропуска.
        # Если нет артикула, используем ссылку или название.
        # Если отсутствуют и они, создаём технический ID строки.

        product_sku = (
            sku
            or url
            or title
            or f"DELLTA_ROW_{row_number}"
        )

        products.append({
            "sku": product_sku,
            "title": title,
            "price": str(price or ""),
            "currency": str(currency or "USD"),
            "availability": str(status or "Неизвестно"),
            "url": url
        })

    total = len(products)

    if total == 0:
        raise RuntimeError(
            "Нет товаров для отправки в Google Sheets"
        )

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    tmp = FILE_PATH + ".tmp"

    wb.save(tmp)
    os.replace(tmp, FILE_PATH)

    print(f"📁 Локальный Excel: {FILE_PATH}")
    print(f"📦 Подготовлено товаров: {total}")
    print(f"📄 Файл для Google Drive: {drive_filename}")

    # Начало загрузки

    send_google_request({
        "action": "start_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id
    })

    print("✅ Загрузка начата")

    # Отправка партиями

    for start in range(0, total, BATCH_SIZE):

        batch = products[start:start + BATCH_SIZE]

        send_google_request({
            "action": "upload_batch",
            "supplier": SUPPLIER,
            "upload_id": upload_id,
            "products": batch
        })

        uploaded = min(start + len(batch), total)

        print(f"📤 Отправлено: {uploaded}/{total}")

        time.sleep(0.3)

    # Завершение загрузки

    send_google_request({
        "action": "finish_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id,
        "expected_count": total
    })

    print("✅ Товары переданы в Google Sheets")

    # Отправка Excel на Google Drive

    print("📁 Отправляем Excel на Google Drive")

    with open(FILE_PATH, "rb") as f:
        file_base64 = base64.b64encode(
            f.read()
        ).decode("utf-8")

    send_google_request({
        "action": "upload_excel",
        "supplier": SUPPLIER,
        "filename": drive_filename,
        "products_count": total,
        "file_base64": file_base64
    })

    print("✅ Excel отправлен на Google Drive")


# ==========================================================
# LOGIN
# ==========================================================

def login():

    if not EMAIL or not PASSWORD:
        raise RuntimeError(
            "Не заданы DELLTA_EMAIL или DELLTA_PASSWORD "
            "в GitHub Secrets"
        )

    print("🔐 Dellta: открываем главную страницу")

    home = session.get(BASE, timeout=40)
    home.raise_for_status()

    soup = BeautifulSoup(home.text, "html.parser")

    login_button = soup.select_one('a[href="#modalEnter"]')

    if not login_button:
        raise RuntimeError(
            "Кнопка «Увійти» не найдена. "
            "Возможно, сайт изменил страницу авторизации."
        )

    print("✅ Кнопка «Увійти» найдена")

    form = soup.select_one("#login-form")

    if not form:
        raise RuntimeError(
            "Попап найден, но форма #login-form отсутствует"
        )

    print("✅ Форма авторизации найдена")

    payload = {}

    for inp in form.select("input"):

        name = inp.get("name")

        if name:
            payload[name] = inp.get("value", "")

    payload["email_auth"] = EMAIL
    payload["pass_auth"] = PASSWORD
    payload["remember_me"] = "1"

    action = absolute_url(form.get("action"))

    print("📨 Отправляем данные авторизации")

    response = session.post(
        action,
        data=payload,
        headers={
            "Referer": BASE + "/",
            "X-Requested-With": "XMLHttpRequest"
        },
        timeout=40
    )

    response.raise_for_status()

    print("🔎 Проверяем авторизацию")

    check = session.get(
        BASE + "/aerogrili/",
        timeout=40
    )

    check.raise_for_status()

    check_soup = BeautifulSoup(
        check.text,
        "html.parser"
    )

    price = check_soup.select_one(
        ".dl-pcard .line-1 .dl-prices__val b"
    )

    if not price:
        raise RuntimeError(
            "Дилерская цена не найдена. "
            "Авторизация не подтверждена."
        )

    print("✅ LOGIN OK")


# ==========================================================
# DOWNLOAD PRICELIST
# ==========================================================

def download_pricelist():

    print("\n📥 Dellta: скачиваем готовый прайс")

    response = session.get(
        PRICELIST_URL,
        headers={
            "Referer": CABINET_URL,
            "Accept": (
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet,application/octet-stream,*/*"
            )
        },
        timeout=180,
        allow_redirects=True
    )

    if response.status_code in (403, 429, 503):
        raise RuntimeError(
            f"Dellta вернул HTTP {response.status_code} "
            "при скачивании прайса."
        )

    response.raise_for_status()

    content = response.content

    # XLSX — это ZIP-контейнер, начинается с PK

    if not content.startswith(b"PK"):
        preview = response.text[:300] if content else ""

        raise RuntimeError(
            "Вместо Excel Dellta вернул другую страницу. "
            "Возможно, сессия авторизации истекла или сайт "
            "изменил способ скачивания.\n"
            f"Конечный URL: {response.url}\n"
            f"Ответ сервера: {preview}"
        )

    print(
        f"✅ Прайс скачан: "
        f"{len(content) / 1024 / 1024:.2f} МБ"
    )

    return content


# ==========================================================
# READ PRICELIST
# ==========================================================

def read_pricelist(file_content):

    print("\n📊 Читаем Excel-прайс Dellta")

    try:
        source_wb = load_workbook(
            BytesIO(file_content),
            read_only=False,
            data_only=True
        )
    except Exception as e:
        raise RuntimeError(
            f"Не удалось открыть Excel-прайс Dellta: {e}"
        )

    required_headers = {
        "Код": None,
        "Найменування": None,
        "Наявність": None,
        "Ваша ціна, $": None,
        "Посилання": None
    }

    source_ws = source_wb.active
    header_row = None

    # Ищем строку заголовков в первых 30 строках

    for row_number, row in enumerate(
        source_ws.iter_rows(min_row=1, max_row=30, values_only=True),
        start=1
    ):

        normalized = {
            normalize_header(value): index
            for index, value in enumerate(row)
            if value is not None
        }

        found = {}

        for header in required_headers:
            key = normalize_header(header)

            if key in normalized:
                found[header] = normalized[key]

        if len(found) == len(required_headers):
            required_headers = found
            header_row = row_number
            break

    if header_row is None:
        source_wb.close()

        raise RuntimeError(
            "Не найдены необходимые колонки в прайсе Dellta. "
            "Ожидаются: Код, Найменування, Наявність, "
            "Ваша ціна, $, Посилання."
        )

    print(f"✅ Заголовки найдены в строке {header_row}")

    products = []
    source_rows = 0

    for row in source_ws.iter_rows(
        min_row=header_row + 1,
        values_only=False
    ):

        def get_value(header):

            index = required_headers[header]

            if index >= len(row):
                return ""

            cell = row[index]

            # Если ссылка записана как гиперссылка Excel,
            # используем её адрес.

            if header == "Посилання":
                hyperlink = getattr(cell, "hyperlink", None)

                if hyperlink and hyperlink.target:
                    return hyperlink.target

            return cell.value

        sku = cell_text(get_value("Код"))
        title = cell_text(get_value("Найменування"))
        status = cell_text(get_value("Наявність"))

        # Берём именно персональную цену в долларах.
        price = price_text(get_value("Ваша ціна, $"))

        url = absolute_url(
            cell_text(get_value("Посилання"))
        )

        # Полностью пустые строки Excel пропускаем.
        # Пустой артикул, напротив, не является причиной пропуска.

        if not any((sku, title, price, status, url)):
            continue

        source_rows += 1

        # Никакой дедупликации:
        # каждая непустая товарная строка сохраняется,
        # даже если артикул или ссылка повторяются.

        products.append([
            sku,
            title,
            price,
            "USD",
            status,
            url
        ])

    source_wb.close()

    if not products:
        raise RuntimeError(
            "В прайсе Dellta не найдено ни одного товара."
        )

    print(f"📦 Непустых строк товаров прочитано: {source_rows}")
    print(f"📦 Товаров подготовлено: {len(products)}")

    return products


# ==========================================================
# CREATE OUR EXCEL
# ==========================================================

def create_workbook(products):

    print("\n📁 Формируем Dellta_LIVE.xlsx")

    wb = Workbook()

    info = wb.active
    info.title = "Информация о парсинге"

    ws = wb.create_sheet("Товары")

    ws.append([
        "Артикул",
        "Название",
        "Цена",
        "Валюта",
        "Наличие",
        "Ссылка"
    ])

    for product in products:
        ws.append(product)

    now = datetime.now(ZoneInfo("Europe/Kyiv"))

    info.append(["Параметр", "Значение"])
    info.append(["Поставщик", SUPPLIER])
    info.append(["Дата парсинга", now.strftime("%d.%m.%Y")])
    info.append(["Время парсинга", now.strftime("%H:%M:%S")])
    info.append(["Количество товаров", len(products)])

    # Оформление информации

    info.column_dimensions["A"].width = 25
    info.column_dimensions["B"].width = 30

    for cell in info[1]:
        cell.font = Font(bold=True)

    # Оформление товаров

    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    widths = [18, 65, 15, 12, 25, 75]

    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[
            ws.cell(row=1, column=index).column_letter
        ].width = width

    return wb, ws


# ==========================================================
# MAIN
# ==========================================================

def run_parser():

    if is_locked():
        print("⛔ Парсер уже запущен.")
        return

    set_lock(True)

    try:

        save_status(
            True,
            0,
            USER,
            FILE_PATH
        )

        # Авторизация

        login()

        save_status(
            True,
            20,
            USER,
            FILE_PATH
        )

        # Скачивание прайса

        file_content = download_pricelist()

        save_status(
            True,
            50,
            USER,
            FILE_PATH
        )

        # Чтение товаров

        products = read_pricelist(file_content)

        save_status(
            True,
            70,
            USER,
            FILE_PATH
        )

        # Формирование Excel

        wb, ws = create_workbook(products)

        total_products = len(products)

        # Передача в Google Sheets и Google Drive

        save_status(
            True,
            85,
            USER,
            FILE_PATH
        )

        send_to_google(ws, wb)

        save_status(
            False,
            100,
            USER,
            FILE_PATH
        )

        print("\n" + "=" * 45)
        print("✅ DELLTA: ГОТОВО")
        print(f"📦 Всего товаров: {total_products}")
        print("💵 Валюта: USD")
        print(f"📁 Локальный файл: {FILE_PATH}")
        print("=" * 45)

    except Exception as e:

        print("\n❌ ОШИБКА ПАРСЕРА:")
        print(str(e))

        save_status(
            False,
            0,
            USER,
            FILE_PATH
        )

        raise

    finally:

        set_lock(False)


if __name__ == "__main__":
    run_parser()
