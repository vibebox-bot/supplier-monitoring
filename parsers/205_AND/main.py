import os
import json
import re
import time
import requests
from datetime import datetime
from bs4 import BeautifulSoup
from openpyxl import Workbook
import base64

import sys

USER = sys.argv[1] if len(sys.argv) > 1 else "-"

print("🔥 Харьковская 205 AND")

BASE = "https://andopt2.com.ua"

# =========================
# ⚙️ SWITCH
# =========================
#CATEGORY_LIMIT = 2
CATEGORY_LIMIT = None


EMAIL = os.getenv("AND_EMAIL")
PASSWORD = os.getenv("AND_PASSWORD")

OUTPUT_DIR = os.path.abspath("output/205_AND")
FILE_PATH = os.path.join(OUTPUT_DIR, "205_AND_LIVE.xlsx")
STATUS_PATH = os.path.join(OUTPUT_DIR, "status.json")
LOCK_FILE = os.path.join(OUTPUT_DIR, "lock.txt")

HEADERS = {
    "User-Agent": "Mozilla/5.0"
}

session = requests.Session()
session.headers.update(HEADERS)

def is_locked():

    if not os.path.exists(LOCK_FILE):
        return False

    try:
        age = time.time() - os.path.getmtime(LOCK_FILE)

        if age > 3600:
            os.remove(LOCK_FILE)
            return False

        return True

    except:
        return False


def set_lock(state):

    if state:

        with open(LOCK_FILE, "w", encoding="utf-8") as f:
            f.write(str(time.time()))

    else:

        if os.path.exists(LOCK_FILE):
            os.remove(LOCK_FILE)

# =========================
# LOGIN
# =========================
def login():

    #login_url = BASE + "/login-ru"
    login_url = BASE + "/index.php?route=account/login"

    # Получаем страницу логина (куки + возможные hidden поля)
    r = session.get(login_url)
    soup = BeautifulSoup(r.text, "html.parser")

    payload = {}

    form = soup.select_one("form")

    if form:
        for inp in form.select("input"):
            name = inp.get("name")
            if name:
                payload[name] = inp.get("value", "")

    # Подставляем логин
    payload["email"] = EMAIL
    payload["password"] = PASSWORD

    # Отправляем форму
    session.post(
        login_url,
        data=payload,
        headers={
            "Referer": login_url
        },
        allow_redirects=True
    )

    # Можно проверить успешность авторизации
    account = session.get(BASE)

    if "logout" in account.text.lower() or "выход" in account.text.lower():
        print("✅ LOGIN OK")
    else:
        print("⚠ LOGIN CHECK")
        
# =========================
# STATUS
# =========================
def save_status(running=False, progress=0, user="", file_path=""):
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    data = {
        "running": running,
        "progress": progress,
        "user": user,
        "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "file_path": file_path
    }

    tmp = STATUS_PATH + ".tmp"

    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    os.replace(tmp, STATUS_PATH)


# =========================
# HTTP
# =========================
def get_soup(url):

    for _ in range(3):

        try:

            r = session.get(url, timeout=30)
            
            if r.status_code == 200:
                return BeautifulSoup(r.text, "html.parser")

        except:
            pass

        time.sleep(1)

    return BeautifulSoup("", "html.parser")

def clean(t):
    return re.sub(r"\s+", " ", t).strip() if t else ""


# =========================
# CATEGORIES
# =========================
def get_categories():

    soup = get_soup(BASE)

    categories = []

    menu = soup.select_one("#oct-menu-ul")

    if not menu:
        return categories

    # только первый уровень
    for li in menu.find_all("li", recursive=False):

        a = li.select_one("a.oct-menu-a")

        if not a:
            continue

        href = a.get("href", "").strip()

        if not href:
            continue

        if href.startswith("/"):
            href = BASE + href

        categories.append(href)

    print(f"📂 Categories: {len(categories)}")

    return categories
    
# =========================
# LAST PAGE DETECTION
# =========================
def get_last_page(soup):

    pages = [1]

    for a in soup.select("ul.pagination a"):

        href = a.get("href", "")

        m = re.search(r"[?&]page=(\d+)", href)

        if m:
            pages.append(int(m.group(1)))

    return max(pages)

# =========================
# PARSE CATEGORY
# =========================
def parse_category(cat_url):

    all_items = []

    # первая страница без limit
    first_page = get_soup(cat_url)

    last_page = get_last_page(first_page)

    #print(f"📄 Pages: {last_page}")

    for page in range(1, last_page + 1):

        if page == 1:
            url = cat_url
        else:
            url = f"{cat_url}&page={page}"

        soup = get_soup(url)

        cards = soup.select("div.product-layout")

        #print(f"Page {page}: {len(cards)} products")

        for card in cards:

            title = ""
            sku = ""
            price = ""
            status = ""
            url_product = ""

            # TITLE + URL
            title_el = card.select_one(".us-module-title a")

            if title_el:
                title = clean(title_el.get_text())

                href = title_el.get("href", "").strip()

                if href.startswith("/"):
                    href = BASE + href

                url_product = href
           
            # SKU
            sku = ""
            
            for div in card.select("div"):
                text = clean(div.get_text())
            
                if text.startswith("Артикул"):
                    sku = text.replace("Артикул -", "").replace("Артикул:", "").strip()
                    break

            # PRICE
            price_el = card.select_one(".us-module-price-actual")

            if price_el:
                price = clean(price_el.get_text())

            # STATUS
            status = ""
            
            for span in card.select(".us-module-caption span"):
                text = clean(span.get_text())
                if text:
                    status = text
                    break

            all_items.append([
                sku,
                title,
                price,
                status,
                url_product
            ])

    return all_items

# =========================
# GOOGLE SHEETS
# =========================


def send_to_google(ws):

    import base64
    from datetime import datetime

    google_url = os.getenv("GOOGLE_SCRIPT_URL")
    google_key = os.getenv("GOOGLE_API_KEY")

    if not google_url or not google_key:
        raise Exception("Не заданы настройки Google Sheets")

    # Дата и время парсинга
    now = datetime.now()
    date_text = now.strftime("%d.%m.%Y")
    time_text = now.strftime("%H:%M:%S")

    # Добавляем отдельный лист с информацией о парсинге
    wb = ws.parent

    if "Информация о парсинге" in wb.sheetnames:
        info_ws = wb["Информация о парсинге"]
        info_ws.delete_rows(1, info_ws.max_row)
    else:
        info_ws = wb.create_sheet("Информация о парсинге")

    info_ws.append(["Параметр", "Значение"])
    info_ws.append(["Поставщик", "Харьковская 205 AND"])
    info_ws.append(["Дата парсинга", date_text])
    info_ws.append(["Время парсинга", time_text])

    info_ws.column_dimensions["A"].width = 25
    info_ws.column_dimensions["B"].width = 30

    # Сохраняем Excel с новой информацией
    if not FILE_PATH:
        raise Exception("Не найден путь к Excel-файлу")

    wb.save(FILE_PATH)

    # Собираем товары
    products = []

    for row in ws.iter_rows(min_row=2, values_only=True):

        sku, title, price, status, url = row

        if not title:
            continue

        products.append({
            "sku": str(sku or ""),
            "title": str(title or ""),
            "price": str(price or ""),
            "currency": "",
            "availability": str(status or "Неизвестно"),
            "url": str(url or "")
        })

    if not products:
        raise Exception("Нет товаров для отправки в Google Таблицу")

    # Сначала отправляем товары для сравнения
    payload = {
        "api_key": google_key,
        "supplier": "205_AND",
        "products": products
    }

    print(f"📤 Отправляем в Google Таблицу: {len(products)} товаров")

    response = requests.post(
        google_url,
        json=payload,
        timeout=300
    )

    response.raise_for_status()
    result = response.json()

    if not result.get("success"):
        raise Exception(f"Ошибка Google Sheets: {result}")

    print(f"✅ Товары обновлены: {result}")

    # Подготавливаем Excel для Google Диска
    filename = f"205_AND_{now.strftime('%d-%m-%Y_%H-%M-%S')}.xlsx"

    with open(FILE_PATH, "rb") as file:
        excel_base64 = base64.b64encode(file.read()).decode("utf-8")

    # Отправляем полный Excel на Google Диск
    upload_payload = {
        "api_key": google_key,
        "action": "upload_excel",
        "supplier": "205_AND",
        "filename": filename,
        "products_count": len(products),
        "file_base64": excel_base64
    }

    print("📤 Отправляем полный Excel на Google Диск...")

    upload_response = requests.post(
        google_url,
        json=upload_payload,
        timeout=300
    )

    upload_response.raise_for_status()
    upload_result = upload_response.json()

    if not upload_result.get("success"):
        raise Exception(f"Ошибка загрузки Excel: {upload_result}")

    print(f"✅ Excel сохранён на Google Диске: {filename}")
    print(f"📥 Ссылка: {upload_result.get('download_url')}")



# =========================
# MAIN
# =========================
def run_parser():

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    if is_locked():
        return

    set_lock(True)

    try:

        save_status(True, 0, USER, FILE_PATH)

        login()

        wb = Workbook()
        ws = wb.active
        ws.append(["SKU", "TITLE", "PRICE", "STATUS", "URL"])

        seen = set()

        cats = get_categories()

        if CATEGORY_LIMIT:
            cats = cats[:CATEGORY_LIMIT]

        total = len(cats)

        if total == 0:
            save_status(False, 100, USER, FILE_PATH)
            return

        for i, cat in enumerate(cats, 1):

            save_status(
                True,
                int(i / total * 100),
                USER,
                FILE_PATH
            )

            items = parse_category(cat)

            for sku, title, price, status, url in items:

                #key = sku if sku else url
                key = (title, price)

                if key in seen:
                    continue

                seen.add(key)

                if not title:
                    continue

                ws.append([
                    sku,
                    title,
                    price,
                    status,
                    url
                ])

            time.sleep(0.2)

        os.makedirs(OUTPUT_DIR, exist_ok=True)

        tmp = FILE_PATH + ".tmp"

        wb.save(tmp)

        os.replace(tmp, FILE_PATH)

        print("📊 Excel сохранён")

        send_to_google(ws)

        save_status(False, 100, USER, FILE_PATH)

        print("✅ Готово.Харьковская 205 AND")

    finally:

        set_lock(False)


if __name__ == "__main__":
    run_parser()

