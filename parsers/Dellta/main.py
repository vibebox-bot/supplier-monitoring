
import os
import sys
import re
import json
import time
import uuid
import base64
import requests

from datetime import datetime
from zoneinfo import ZoneInfo
from urllib.parse import urljoin, urlparse
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment


# =========================
# НАСТРОЙКИ
# =========================

EMAIL = os.getenv("DELLTA_EMAIL", "")
PASSWORD = os.getenv("DELLTA_PASSWORD", "")

GOOGLE_SCRIPT_URL = os.getenv("GOOGLE_SCRIPT_URL", "")
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY", "")

SUPPLIER = "Dellta"

USER = sys.argv[1] if len(sys.argv) > 1 else "-"

print("🔥 Dellta parser")

BASE = "https://b2b.delltalife.com"

LOGIN_URL = BASE + "/themes/default/ajax/login.php"
CABINET_URL = BASE + "/cabinet/"

CATEGORY_LIMIT = None
# CATEGORY_LIMIT = 1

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


# =========================
# LOCK
# =========================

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


# =========================
# STATUS
# =========================

def save_status(running=False, progress=0, user="", file_path=""):

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    data = {
        "running": running,
        "progress": progress,
        "user": user,
        "time": datetime.now(ZoneInfo("Europe/Kyiv")).strftime("%Y-%m-%d %H:%M:%S"),
        "file_path": file_path
    }

    tmp = STATUS_PATH + ".tmp"

    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    os.replace(tmp, STATUS_PATH)


# =========================
# HELPERS
# =========================

def clean(value):

    if not value:
        return ""

    return re.sub(r"\s+", " ", value).strip()


def absolute_url(url):

    if not url:
        return ""

    return urljoin(BASE + "/", url.strip())


# =========================
# GOOGLE SHEETS
# =========================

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
            "Ошибка Google Apps Script: "
            + str(result)
        )

    return result


def send_to_google(ws, wb):


    
    print("\n☁️ Dellta: отправка товаров в Google Sheets")

    now_kyiv = datetime.now(ZoneInfo("Europe/Kyiv"))
    upload_id = f"{SUPPLIER}_{now_kyiv.strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:8]}"
    
    products = []

    for row in ws.iter_rows(min_row=2, values_only=True):

        sku, title, price, status, url = row

        product_sku = str(sku or url or title or "").strip()

        if not product_sku:
            continue

        products.append({
            "sku": product_sku,
            "title": str(title or ""),
            "price": str(price or ""),
            "currency": "",
            "availability": str(status or "Неизвестно"),
            "url": str(url or "")
        })

    total = len(products)

    if total == 0:
        raise RuntimeError("Нет товаров для отправки в Google Sheets")
        
    # Сохраняем Excel только если товары найдены
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    tmp = FILE_PATH + ".tmp"

    wb.save(tmp)
    os.replace(tmp, FILE_PATH)

    print(f"📁 Excel сохранён: {FILE_PATH}")


    
    print(f"📦 Подготовлено товаров: {total}")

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

        print(
            f"📤 Отправлено: {uploaded}/{total}"
        )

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
        file_base64 = base64.b64encode(f.read()).decode("utf-8")

    send_google_request({
        "action": "upload_excel",
        "supplier": SUPPLIER,
        "filename": "Dellta_LIVE.xlsx",
        "products_count": total,
        "file_base64": file_base64
    })

    print("✅ Excel отправлен на Google Drive")


# =========================
# HTTP
# =========================

def get_soup(url):

    for attempt in range(3):

        try:

            response = session.get(url, timeout=40)

            if response.status_code == 429:
                raise RuntimeError(
                    "Dellta вернул HTTP 429. Остановка парсера."
                )

            if response.status_code in (403, 503):
                raise RuntimeError(
                    f"Dellta вернул HTTP {response.status_code}. "
                    "Возможно, доступ временно ограничен."
                )

            response.raise_for_status()

            return BeautifulSoup(response.text, "html.parser")

        except RuntimeError:
            raise

        except requests.RequestException as e:

            print(
                f"⚠ Ошибка загрузки ({attempt + 1}/3): "
                f"{url} — {e}"
            )

            time.sleep(2)

    raise RuntimeError(f"Не удалось загрузить страницу: {url}")


# =========================
# LOGIN
# =========================

def login():

    if not EMAIL or not PASSWORD:
        raise RuntimeError(
            "Не заданы DELLTA_EMAIL или DELLTA_PASSWORD в GitHub Secrets"
        )

    print("🔐 Dellta: открываем главную страницу")

    home = session.get(BASE, timeout=40)
    home.raise_for_status()

    soup = BeautifulSoup(home.text, "html.parser")

    login_button = soup.select_one('a[href="#modalEnter"]')

    if not login_button:
        raise RuntimeError("Кнопка «Увійти» не найдена")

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

    print("🔎 Проверяем вход")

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
            "Авторизация пока не подтверждена."
        )

    print("✅ LOGIN OK")


# =========================
# CATEGORIES
# =========================

def get_categories():

    print("📂 Получаем категории Dellta...")

    soup = get_soup(BASE)

    menu = soup.select_one("ul.dl-cats.firstUl")

    if not menu:
        raise RuntimeError(
            "Не найдено меню ul.dl-cats.firstUl"
        )

    categories = []
    seen = set()

    for a in menu.select("a[href]"):

        href = a.get("href", "").strip()

        if not href or href.startswith("#"):
            continue

        full_url = absolute_url(href)

        parsed = urlparse(full_url)

        if parsed.netloc != urlparse(BASE).netloc:
            continue

        path = parsed.path.rstrip("/") + "/"

        if not path or path == "/":
            continue

        if any(x in path for x in (
            "/quick-order/",
            "/become-partner/",
            "/catalog/is-sale/",
            "/catalog/is-new/",
            "/catalog/is-action/",
            "/catalog/is-pred/"
        )):
            continue

        full_url = BASE + path

        if full_url in seen:
            continue

        seen.add(full_url)
        categories.append(full_url)

    if not categories:
        raise RuntimeError("Категории Dellta не найдены")

    print(f"📂 Найдено категорий: {len(categories)}")

    return categories


# =========================
# LAST PAGE
# =========================

def get_last_page(soup):

    pages = []

    for a in soup.select("a[href]"):

        href = a.get("href", "")

        match = re.search(r"page=(\d+)", href)

        if match:
            pages.append(int(match.group(1)))

        pn = a.get("pn", "")

        if str(pn).isdigit():
            pages.append(int(pn))

    print(
        f"🔎 Номера страниц в пагинаторе: "
        f"{sorted(set(pages))}"
    )

    return max(pages) if pages else 1


# =========================
# PRODUCT PARSING
# =========================

def parse_product(card):

    sku_el = card.select_one(".dl-pcard__sku")

    sku = ""

    if sku_el:
        sku = clean(sku_el.get_text())

        sku = re.sub(
            r"^Код\s*",
            "",
            sku,
            flags=re.IGNORECASE
        )

    title_el = card.select_one(".dl-pcard__name")

    title = ""
    product_url = ""

    if title_el:
        title = clean(title_el.get_text())
        product_url = absolute_url(
            title_el.get("href", "")
        )

    price = ""

    dealer_row = card.select_one(
        ".dl-prices .line-1"
    )

    if dealer_row:

        price_el = dealer_row.select_one(
            ".dl-prices__val b"
        )

        if price_el:
            price = clean(price_el.get_text())

    status = ""

    buy_area = card.select_one(".dl-pcard__buy")

    if buy_area:

        button = buy_area.select_one(".dl-buy__btn")

        if button:

            txt = button.select_one(".dl-buy__txt")
            pre = button.select_one(".dl-buy__pre")

            if txt and clean(txt.get_text()):
                status = clean(txt.get_text())

            elif pre and clean(pre.get_text()):
                status = clean(pre.get_text())

        else:

            notify = buy_area.select_one("button.notify")

            if notify:
                status = clean(notify.get_text())

    return [
        sku,
        title,
        price,
        status,
        product_url
    ]


# =========================
# PARSE CATEGORY
# =========================

def parse_category(cat_url):

    all_items = []

    first_page = get_soup(cat_url)

    last_page = get_last_page(first_page)

    print(
        f"📄 Страниц: {last_page} | {cat_url}"
    )

    for page in range(1, last_page + 1):

        if page == 1:
            soup = first_page
        else:
            url = cat_url.rstrip("/") + f"/page={page}/"
            soup = get_soup(url)

        cards = soup.select("article.dl-pcard")

        print(
            f"   Страница {page}/{last_page}: "
            f"{len(cards)} товаров"
        )

        if not cards:

            if page == 1:
                print(
                    f"⚠ Пустая категория, пропускаем: {cat_url}"
                )
                return []

            else:
                print(
                    f"⚠ Пустая страница {page}, "
                    f"переходим к следующей категории"
                )
                break

        for card in cards:

            item = parse_product(card)

            sku, title, price, status, product_url = item

            if not title:
                continue

            all_items.append(item)

        time.sleep(0.3)

    return all_items


# =========================
# MAIN
# =========================

def run_parser():

    if is_locked():
        print("⛔ Парсер уже запущен.")
        return

    set_lock(True)

    try:

        save_status(True, 0, USER, FILE_PATH)

        # LOGIN
        login()

        # CATEGORIES
        categories = get_categories()

        if CATEGORY_LIMIT:
            categories = categories[:CATEGORY_LIMIT]

        total = len(categories)

        print(f"🚀 Начинаем обход {total} категорий")

        wb = Workbook()

        info = wb.active
        info.title = "Информация о парсинге"

        ws = wb.create_sheet("Товары")

        ws.append([
            "КОД",
            "НАЗВАНИЕ",
            "ЦЕНА",
            "НАЛИЧИЕ",
            "ССЫЛКА"
        ])


        seen = set()
        total_products = 0

        for i, cat in enumerate(categories, 1):

            print(
                f"\n📦 Категория {i}/{total}: {cat}"
            )

            save_status(
                True,
                int((i - 1) / total * 100),
                USER,
                FILE_PATH
            )

            items = parse_category(cat)

            for sku, title, price, status, url in items:

                # Проверка дубля по ссылке на товар
                key = url.strip().lower()

                if not key:
                    continue

                if key in seen:
                    continue

                seen.add(key)

                ws.append([
                    sku,
                    title,
                    price,
                    status,
                    url
                ])

                total_products += 1

            print(
                f"✅ Собрано уникальных товаров: "
                f"{total_products}"
            )

            time.sleep(0.3)

        if total_products == 0:
            raise RuntimeError(
                "Не найдено ни одного товара. "
                "Excel не будет сохранён."
            )

        # Информация о парсинге в Excel
        now = datetime.now(ZoneInfo("Europe/Kyiv"))

        info.append(["Параметр", "Значение"])
        info.append(["Поставщик", SUPPLIER])
        info.append(["Дата парсинга", now.strftime("%d.%m.%Y")])
        info.append(["Время парсинга", now.strftime("%H:%M:%S")])
        info.append(["Количество товаров", total_products])
        
        # Оформление вкладки с информацией
        info.column_dimensions["A"].width = 25
        info.column_dimensions["B"].width = 30

        for cell in info[1]:
            cell.font = Font(bold=True)

        # Оформление вкладки с товарами
        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center")

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        widths = [18, 50, 15, 20, 70]

        for index, width in enumerate(widths, start=1):
            ws.column_dimensions[
                ws.cell(row=1, column=index).column_letter
            ].width = width
    

        # Передаём данные в Google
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
        print(f"📁 Файл: {FILE_PATH}")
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
