
import os
import re
import uuid
import base64
import requests

from html.parser import HTMLParser
from datetime import datetime
from zoneinfo import ZoneInfo
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment


# ==========================================================
# EUROMAX — SUPPLIER MONITORING
# ==========================================================

SUPPLIER = "EUROMAX"

LOGIN_URL = "https://euromax.od.ua/login/"
PRICE_PAGE_URL = "https://euromax.od.ua/price/"

PRICE_URLS = [
    os.getenv("EUROMAX_PRICE_URL", "").strip(),
    os.getenv("EUROMAX_PRICE_API_URL", "").strip()
]

PRICE_URLS = [url for url in PRICE_URLS if url]

BATCH_SIZE = 200

OUTPUT_DIR = os.path.abspath("output/EUROMAX")
FILE_PATH = os.path.join(OUTPUT_DIR, "EUROMAX_LIVE.xlsx")


HEADERS = {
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
    "Pragma": "no-cache"
}


# ==========================================================
# ПОЛУЧЕНИЕ ПОЛЕЙ ФОРМЫ АВТОРИЗАЦИИ
# ==========================================================

class LoginFormParser(HTMLParser):

    def __init__(self):
        super().__init__()
        self.fields = {}

    def handle_starttag(self, tag, attrs):

        if tag.lower() != "input":
            return

        attrs = dict(attrs)

        name = attrs.get("name")
        input_id = attrs.get("id")
        value = attrs.get("value", "")

        if name:
            self.fields[name] = value

        if input_id == "_wpmem_login_nonce":
            self.fields["_wpmem_login_nonce"] = value


# ==========================================================
# АВТОРИЗАЦИЯ EUROMAX
# ==========================================================

def login_euromax(session):

    login = os.getenv("EUROMAX_LOGIN", "").strip()
    password = os.getenv("EUROMAX_PASSWORD", "")

    if not login or not password:
        raise RuntimeError(
            "Не заданы EUROMAX_LOGIN или EUROMAX_PASSWORD "
            "в GitHub Secrets."
        )

    print("Получаем страницу авторизации EUROMAX...")

    response = session.get(
        LOGIN_URL,
        headers=HEADERS,
        timeout=60
    )

    response.raise_for_status()

    parser = LoginFormParser()
    parser.feed(response.text)

    nonce = parser.fields.get("_wpmem_login_nonce")

    if not nonce:
        raise RuntimeError(
            "Не удалось получить защитный nonce "
            "из формы входа EUROMAX."
        )

    referer = parser.fields.get(
        "_wp_http_referer",
        "/login/"
    )

    if referer.startswith("/"):
        referer = "https://euromax.od.ua" + referer

    payload = {
        "log": login,
        "pwd": password,
        "_wpmem_login_nonce": nonce,
        "_wp_http_referer": referer,
        "a": "login",
        "redirect_to": "https://euromax.od.ua/",
        "rememberme": "forever",
        "Submit": "Увійти"
    }

    login_headers = HEADERS.copy()

    login_headers.update({
        "Referer": LOGIN_URL,
        "Origin": "https://euromax.od.ua",
        "Content-Type": "application/x-www-form-urlencoded"
    })

    print("Отправляем данные авторизации...")

    response = session.post(
        LOGIN_URL,
        data=payload,
        headers=login_headers,
        timeout=60,
        allow_redirects=True
    )

    response.raise_for_status()

    # Проверяем наличие авторизационной WordPress cookie
    logged_in = any(
        cookie.name.startswith("wordpress_logged_in_")
        for cookie in session.cookies
    )

    if not logged_in:
        raise RuntimeError(
            "EUROMAX не подтвердил авторизацию. "
            "Проверь логин, пароль и ответ формы входа."
        )

    print("Авторизация EUROMAX успешна!")

    return session


# ==========================================================
# ПРОВЕРКА И ЗАГРУЗКА JSON
# ==========================================================

def request_price(session, price_url):

    request_params = None

    if "price-api.php" in price_url:

        request_params = {
            "v": int(datetime.now().timestamp() * 1000)
        }

    headers = HEADERS.copy()
    headers["Referer"] = PRICE_PAGE_URL

    response = session.get(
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

    try:
        data = response.json()

    except ValueError as error:

        preview = response.text[:500].replace("\n", " ").strip()

        raise RuntimeError(
            "EUROMAX вернул не JSON.\n"
            f"Начало ответа: {preview}"
        ) from error

    if not isinstance(data, dict):
        raise RuntimeError(
            "Неверная структура прайса EUROMAX."
        )

    if data.get("error"):
        raise RuntimeError(
            "Ошибка API EUROMAX: " + str(data["error"])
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

    return data, products_data


# ==========================================================
# ЗАГРУЗКА И ОБРАБОТКА ТОВАРОВ
# ==========================================================

def get_products():

    print("Загружаем прайс EUROMAX...")

    if not PRICE_URLS:
        raise RuntimeError(
            "Не заданы EUROMAX_PRICE_URL "
            "и EUROMAX_PRICE_API_URL в GitHub Secrets."
        )

    session = requests.Session()

    errors = []

    for index, price_url in enumerate(PRICE_URLS, start=1):

        is_api = "price-api.php" in price_url

        source_name = (
            "резервный price-api.php"
            if is_api
            else "основной price.json"
        )

        print()
        print("=" * 50)
        print("Пробуем источник:", source_name)
        print("=" * 50)

        try:

            # Для API сначала авторизуемся
            if is_api:
                login_euromax(session)

            data, products_data = request_price(
                session,
                price_url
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

            # Удаляем повторы по URL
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
            print("Успешно используем источник:", source_name)

            return products, unique_products

        except Exception as error:

            error_message = str(error)

            errors.append(
                f"{source_name}: {error_message}"
            )

            print("Ошибка источника:", source_name)
            print(error_message)

            if index < len(PRICE_URLS):
                print()
                print("Переключаемся на следующий источник...")

    raise RuntimeError(
        "Не удалось загрузить прайс EUROMAX.\n\n"
        + "\n\n".join(errors)
    )


# ==========================================================
# GOOGLE APPS SCRIPT
# ==========================================================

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


# ==========================================================
# ОТПРАВКА ТОВАРОВ В GOOGLE
# ==========================================================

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


# ==========================================================
# СОЗДАНИЕ И ОТПРАВКА EXCEL
# ==========================================================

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

    # Оформление информации
    for cell in info[1]:
        cell.font = Font(bold=True)

    info.column_dimensions["A"].width = 25
    info.column_dimensions["B"].width = 35

    # Оформление товаров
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

    # Безопасное сохранение LIVE.xlsx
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


# ==========================================================
# MAIN
# ==========================================================

def main():

    print("EUROMAX: запуск парсера")

    all_products, unique_products = get_products()

    try:
        upload_excel(all_products)

    except Exception as error:
        print(
            "Предупреждение: Excel не загружен:",
            error
        )

    send_to_google(unique_products)

    print("EUROMAX: проверка завершена успешно!")


if __name__ == "__main__":
    main()
