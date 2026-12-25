
import os
import sys
import re
import json
import time
import base64
import logging
import requests

from datetime import datetime
from urllib.parse import urljoin, urlparse, urlunparse, parse_qs, urlencode

from bs4 import BeautifulSoup
from openpyxl import Workbook
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError


USER = sys.argv[1] if len(sys.argv) > 1 else "-"
BASE = "https://www.jmaxtvshop.com.ua"

EMAIL = os.getenv("JMAX_EMAIL", "").strip()
PASSWORD = os.getenv("JMAX_PASSWORD", "").strip()

SUPPLIER = "4421-4422_Jmax"

GOOGLE_SCRIPT_URL = os.getenv("GOOGLE_SCRIPT_URL", "").strip()
GOOGLE_API_KEY = os.getenv("GOOGLE_API_KEY", "").strip()

CATEGORY_LIMIT = 0
MAX_PAGES = 150
PAGE_DELAY = 3.0
PRODUCT_DELAY = 4.0
NAVIGATION_TIMEOUT = 45000
HEADLESS = True

BATCH_SIZE = 200

OUTPUT_DIR = os.path.abspath("output/4421-4422_Jmax")
FILE_PATH = os.path.join(OUTPUT_DIR, "4421-4422_Jmax_LIVE.xlsx")
TEMP_PATH = os.path.join(OUTPUT_DIR, "4421-4422_Jmax_LIVE.tmp.xlsx")
STATUS_PATH = os.path.join(OUTPUT_DIR, "status.json")
LOCK_FILE = os.path.join(OUTPUT_DIR, "lock.txt")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(message)s",
    datefmt="%H:%M:%S"
)


class ParserError(RuntimeError):
    pass


def clean(value):
    return re.sub(r"\s+", " ", value or "").strip()


def set_lock(state):
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    if state:
        with open(LOCK_FILE, "w", encoding="utf-8") as f:
            f.write(str(time.time()))

    elif os.path.exists(LOCK_FILE):
        try:
            os.remove(LOCK_FILE)
        except OSError:
            pass


def is_locked():
    if not os.path.exists(LOCK_FILE):
        return False

    try:
        if time.time() - os.path.getmtime(LOCK_FILE) > 3600:
            os.remove(LOCK_FILE)
            return False
    except OSError:
        pass

    return True


def save_status(running=False, progress=0, user="", error=""):
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    data = {
        "running": running,
        "progress": progress,
        "user": user,
        "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "file_path": FILE_PATH if os.path.exists(FILE_PATH) else "",
        "error": error,
    }

    tmp = STATUS_PATH + ".tmp"

    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    os.replace(tmp, STATUS_PATH)


def normalize_url(url):
    if not url:
        return ""

    absolute = urljoin(BASE + "/", url.strip())
    parsed = urlparse(absolute)

    if (
        parsed.scheme not in ("http", "https")
        or parsed.netloc.lower() != urlparse(BASE).netloc.lower()
    ):
        return ""

    return urlunparse((
        parsed.scheme,
        parsed.netloc,
        parsed.path,
        parsed.params,
        parsed.query,
        ""
    ))


def canonical_url(url):
    url = normalize_url(url)

    if not url:
        return ""

    parsed = urlparse(url)

    return urlunparse((
        parsed.scheme,
        parsed.netloc,
        parsed.path.rstrip("/") or "/",
        "",
        "",
        ""
    ))



def save_workbook(rows, path):
    os.makedirs(os.path.dirname(path), exist_ok=True)

    now = datetime.now()

    wb = Workbook()

    # ---------------------------------------------
    # ИНФОРМАЦИЯ О ПАРСИНГЕ
    # ---------------------------------------------

    info_ws = wb.active
    info_ws.title = "Информация о парсинге"

    info_ws.append(["Параметр", "Значение"])
    info_ws.append(["Поставщик", "Харьковская 4421-4422 Jmax"])
    info_ws.append(["Дата парсинга", now.strftime("%Y-%m-%d")])
    info_ws.append(["Время парсинга", now.strftime("%H:%M:%S")])
    info_ws.append(["Количество товаров", len(rows)])

    info_ws.column_dimensions["A"].width = 25
    info_ws.column_dimensions["B"].width = 35

    # ---------------------------------------------
    # ТОВАРЫ
    # ---------------------------------------------

    ws = wb.create_sheet("Товары")

    ws.append([
        "Артикул",
        "Название",
        "Цена",
        "Валюта",
        "Наличие",
        "Ссылка"
    ])

    for row in rows:
        sku, title, price, status, url = row

        ws.append([
            sku,
            title,
            price,
            "",
            status,
            url
        ])

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for col, width in {
        "A": 18,
        "B": 65,
        "C": 18,
        "D": 12,
        "E": 28,
        "F": 90
    }.items():
        ws.column_dimensions[col].width = width

    wb.save(path)
    wb.close()



def reset_output_or_stop():
    try:
        if os.path.exists(TEMP_PATH):
            os.remove(TEMP_PATH)

        save_workbook([], TEMP_PATH)
        os.replace(TEMP_PATH, FILE_PATH)

    except PermissionError as exc:
        try:
            if os.path.exists(TEMP_PATH):
                os.remove(TEMP_PATH)
        except OSError:
            pass

        raise ParserError(
            "Excel заблокирован или открыт. "
            "Закрой 4421-4422_Jmax_LIVE.xlsx и запусти парсер снова."
        ) from exc


def google_request(payload):
    if not GOOGLE_SCRIPT_URL or not GOOGLE_API_KEY:
        raise ParserError(
            "Не заданы GOOGLE_SCRIPT_URL или GOOGLE_API_KEY."
        )

    payload["api_key"] = GOOGLE_API_KEY

    try:
        response = requests.post(
            GOOGLE_SCRIPT_URL,
            json=payload,
            timeout=180
        )
        response.raise_for_status()

        try:
            result = response.json()
        except ValueError:
            result = {}

        if isinstance(result, dict):
            if result.get("success") is False or result.get("ok") is False:
                raise ParserError(
                    f"Google Apps Script вернул ошибку: {result}"
                )

        return result

    except requests.RequestException as exc:
        raise ParserError(
            f"Ошибка отправки данных в Google Sheets: {exc}"
        ) from exc


def send_to_google(rows):
    upload_id = (
        f"{SUPPLIER}_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
    )

    logging.info("Начинаем загрузку в Google Sheets.")

    google_request({
        "action": "start_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id
    })

    products = []

    for row in rows:
        sku, title, price, status, url = row

        products.append({
            "sku": str(sku or ""),
            "title": str(title or ""),
            "price": str(price or ""),
            "currency": "",
            "availability": str(status or "Неизвестно"),
            "url": str(url or "")
        })

    total = len(products)

    for start in range(0, total, BATCH_SIZE):
        batch = products[start:start + BATCH_SIZE]

        google_request({
            "action": "upload_batch",
            "supplier": SUPPLIER,
            "upload_id": upload_id,
            "products": batch
        })

        logging.info(
            "Google Sheets: отправлено %s/%s",
            min(start + len(batch), total),
            total
        )

    google_request({
        "action": "finish_upload",
        "supplier": SUPPLIER,
        "upload_id": upload_id,
        "expected_count": total
    })

    logging.info("Товары обновлены в Google Sheets.")


def upload_excel_to_google(rows):
    now = datetime.now()
    filename = f"{SUPPLIER}_{now.strftime('%Y-%m-%d_%H-%M-%S')}.xlsx"

    with open(FILE_PATH, "rb") as f:
        file_base64 = base64.b64encode(f.read()).decode("utf-8")

    google_request({
        "action": "upload_excel",
        "supplier": SUPPLIER,
        "filename": filename,
        "products_count": len(rows),
        "file_base64": file_base64
    })

    logging.info(f"Excel отправлен в Google Drive: {filename}")


def goto_html(page, url):
    try:
        response = page.goto(
            url,
            wait_until="domcontentloaded",
            timeout=NAVIGATION_TIMEOUT
        )

    except PlaywrightTimeoutError as exc:
        raise ParserError(
            f"Таймаут открытия страницы: {url}"
        ) from exc

    page.wait_for_timeout(int(PAGE_DELAY * 1000))

    if response is not None:
        if response.status in (429, 508):
            raise ParserError(
                f"Сайт вернул HTTP {response.status}: {url}"
            )

        if response.status >= 400:
            raise ParserError(
                f"HTTP {response.status} при открытии: {url}"
            )

    return page.content()


def soup_for(page, url):
    return BeautifulSoup(goto_html(page, url), "html.parser")


def login(page):
    if not EMAIL or not PASSWORD:
        raise ParserError(
            "Не заданы JMAX_EMAIL и JMAX_PASSWORD в GitHub Secrets."
        )

    login_url = BASE + "/index.php?route=account/login"
    soup = soup_for(page, login_url)

    form = soup.select_one("form.jm-login__form")

    if not form:
        for candidate in soup.select("form"):
            if (
                candidate.select_one('input[name="email"]')
                and candidate.select_one('input[name="password"]')
            ):
                form = candidate
                break

    if not form:
        home = soup_for(page, BASE)

        if home.select_one(
            'a[href*="route=account/logout"], '
            'a[href*="account/logout"]'
        ):
            logging.info("Сессия уже авторизована.")
            return

        raise ParserError("Не найдена форма входа Jmax.")

    page.locator('input[name="email"]').first.fill(EMAIL)
    page.locator('input[name="password"]').first.fill(PASSWORD)

    submit = page.locator(
        'form button[type="submit"], '
        'form input[type="submit"], '
        'form .btn-primary'
    ).first

    if submit.count():
        submit.click()
    else:
        page.locator('input[name="password"]').first.press("Enter")

    try:
        page.wait_for_load_state(
            "domcontentloaded",
            timeout=NAVIGATION_TIMEOUT
        )
    except PlaywrightTimeoutError:
        pass

    page.wait_for_timeout(2000)

    soup_after = BeautifulSoup(page.content(), "html.parser")

    if not soup_after.select_one(
        'a[href*="route=account/logout"], '
        'a[href*="account/logout"]'
    ):
        text = clean(
            soup_after.get_text(" ", strip=True)
        ).lower()

        if not any(marker in text for marker in (
            "выйти",
            "вихід",
            "my account",
            "мой аккаунт",
            "мій обліковий запис"
        )):
            raise ParserError(
                "Не удалось подтвердить вход в Jmax. "
                "Проверь логин и пароль."
            )

    logging.info("Вход выполнен.")


def get_categories(page):
    soup = soup_for(page, BASE)

    categories = []
    seen = set()

    selectors = (
        "a.menu__level-1-a[href]",
        ".menu a[href]",
        "nav a[href]",
        ".navbar a[href]",
        ".category-menu a[href]",
        ".menu__level-1 a[href]",
    )

    excluded = (
        "route=account",
        "route=checkout",
        "route=product",
        "route=information",
        "route=affiliate",
        "route=common",
        "route=extension",
        "route=tool",
        "route=blog",
        "route=search",
        "route=cart",
        "route=manufacturer",
    )

    for selector in selectors:
        for element in soup.select(selector):
            url = canonical_url(element.get("href"))
            title = clean(element.get_text(" ", strip=True))

            if not url or not title or url == canonical_url(BASE):
                continue

            if any(item in url.lower() for item in excluded):
                continue

            path = urlparse(url).path.lower()

            if path in ("/", "/index.php"):
                continue

            if any(word in path for word in (".html", "/product/")):
                continue

            if url not in seen:
                seen.add(url)
                categories.append(url)

    if CATEGORY_LIMIT > 0:
        categories = categories[:CATEGORY_LIMIT]

    logging.info("Категорий для обхода: %s", len(categories))

    if not categories:
        raise ParserError(
            "Не удалось найти категории в меню Jmax."
        )

    return categories


def get_product_links(soup):
    products = {}

    for card in soup.select(
        ".product-thumb, .product-layout, .product-item"
    ):
        anchor = card.select_one(
            "a.product-thumb__name[href], "
            ".product-thumb__name[href], "
            "h4 a[href], .product-item__name a[href]"
        )

        if not anchor:
            continue

        url = canonical_url(anchor.get("href"))
        title = clean(anchor.get_text(" ", strip=True))

        if not url or not title:
            continue

        low_url = url.lower()

        if any(item in low_url for item in (
            "route=account",
            "route=checkout",
            "route=product/category",
            "route=product/search",
            "route=product/manufacturer"
        )):
            continue

        button = card.select_one(
            ".product-thumb__add-to-cart, "
            ".button-cart, [onclick*='cart.add']"
        )

        status = ""

        if button:
            text = clean(
                button.get_text(" ", strip=True)
            ).lower()

            if "в корзину" in text or "купить" in text:
                status = "В наличии"

            elif "закончился" in text or "нет в наличии" in text:
                status = "Нет в наличии"

        products[url] = {
            "title": title,
            "status": status
        }

    return products


def get_last_page(soup):
    text = clean(soup.get_text(" ", strip=True))

    match = re.search(
        r"Страница\s+\d+\s+из\s+(\d+)",
        text,
        re.I
    )

    if match:
        return min(int(match.group(1)), MAX_PAGES)

    pages = [1]

    for anchor in soup.select(
        "ul.pagination a[href], .pagination a[href]"
    ):
        query = parse_qs(urlparse(anchor["href"]).query)

        for value in query.get("page", []):
            if value.isdigit():
                pages.append(int(value))

    return min(max(pages), MAX_PAGES)


def page_url(category_url, page_num):
    parsed = urlparse(category_url)

    query = parse_qs(
        parsed.query,
        keep_blank_values=True
    )

    if page_num == 1:
        query.pop("page", None)
    else:
        query["page"] = [str(page_num)]

    return urlunparse((
        parsed.scheme,
        parsed.netloc,
        parsed.path,
        parsed.params,
        urlencode(query, doseq=True),
        ""
    ))


def parse_category(page, category_url):
    products = {}

    first = soup_for(
        page,
        page_url(category_url, 1)
    )

    products.update(get_product_links(first))

    last_page = get_last_page(first)

    for number in range(2, last_page + 1):
        soup = soup_for(
            page,
            page_url(category_url, number)
        )

        found = get_product_links(soup)

        if not found:
            break

        previous_count = len(products)
        products.update(found)

        if len(products) == previous_count:
            break

    logging.info(
        "В категории найдено товаров: %s",
        len(products)
    )

    return products


def extract_sku(soup):
    tag = soup.select_one(
        ".product-data__item.model"
    )

    if not tag:
        return ""

    text = clean(tag.get_text(" ", strip=True))

    match = re.search(
        r"Код\s*товара\s*:\s*(.*?)\s*$",
        text,
        re.I
    )

    if match:
        return clean(match.group(1))

    match = re.search(
        r"(?:Артикул|SKU|Модель|Model)\s*[:№#-]?\s*"
        r"([A-ZА-ЯЁ0-9._/-]+)",
        text,
        re.I
    )

    return match.group(1).strip() if match else ""


def parse_product(page, url, listing_title="", listing_status=""):
    page.wait_for_timeout(
        int(PRODUCT_DELAY * 1000)
    )

    soup = soup_for(page, url)

    heading = soup.select_one(
        "h1.jm-pp__title, h1"
    )

    title = (
        clean(heading.get_text(" ", strip=True))
        if heading else listing_title
    )

    sku = extract_sku(soup)

    price_tag = soup.select_one(
        ".product-page__price, .jm-pp__price"
    )

    price = ""

    if price_tag:
        price = clean(
            price_tag.get_text(" ", strip=True)
        )

        if not price:
            price = clean(
                price_tag.get("content")
                or price_tag.get("data-price")
                or ""
            )

    stock_tag = soup.select_one(
        ".jm-buy__stock, .product-data__item.stock"
    )

    status = (
        clean(stock_tag.get_text(" ", strip=True))
        if stock_tag else listing_status
    )

    if status:
        status = re.sub(
            r"^Наличие\s*:\s*",
            "",
            status,
            flags=re.I
        ).strip()

    return [
        sku,
        title or listing_title,
        price,
        status,
        canonical_url(url)
    ]


def run_parser():
    if is_locked():
        raise ParserError(
            "Парсер уже запущен. Проверь lock.txt."
        )

    set_lock(True)
    browser = None

    try:
        os.makedirs(OUTPUT_DIR, exist_ok=True)

        reset_output_or_stop()
        save_status(True, 0, USER)

        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(
                headless=HEADLESS
            )

            context = browser.new_context(
                viewport={"width": 1440, "height": 950},
                locale="ru-RU",
                timezone_id="Europe/Kyiv",
                user_agent=(
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/131.0.0.0 Safari/537.36"
                ),
                extra_http_headers={
                    "Accept-Language": "ru-RU,ru;q=0.9,uk;q=0.8,en-US;q=0.7,en;q=0.6"
                }
            )

            page = context.new_page()
            page.set_default_navigation_timeout(
                NAVIGATION_TIMEOUT
            )

            login(page)

            categories = get_categories(page)
            product_map = {}

            for index, category in enumerate(categories, 1):
                logging.info(
                    "Категория %s/%s: %s",
                    index,
                    len(categories),
                    category
                )

                product_map.update(
                    parse_category(page, category)
                )

            if not product_map:
                raise ParserError("Товары не найдены.")

            product_list = list(product_map.items())
            total = len(product_list)

            logging.info(
                "Всего уникальных товаров: %s",
                total
            )

            rows = []

            for index, (url, data) in enumerate(product_list, 1):
                save_status(
                    True,
                    int((index - 1) / max(total, 1) * 100),
                    USER
                )

                row = parse_product(
                    page,
                    url,
                    data.get("title", ""),
                    data.get("status", "")
                )

                if not row[0]:
                    logging.warning(
                        "Не найден код товара: %s",
                        url
                    )

                rows.append(row)

                if index % 10 == 0 or index == total:
                    logging.info(
                        "Обработано карточек: %s/%s",
                        index,
                        total
                    )

            context.close()
            browser.close()
            browser = None

        save_workbook(rows, TEMP_PATH)

        try:
            os.replace(TEMP_PATH, FILE_PATH)
        except PermissionError as exc:
            raise ParserError(
                "Excel заблокирован. Закрой итоговый файл."
            ) from exc

        logging.info("Локальный Excel сохранён: %s", FILE_PATH)

        send_to_google(rows)
        upload_excel_to_google(rows)

        save_status(False, 100, USER)

        print(f"Готово. Обработано товаров: {len(rows)}")
        print(f"Excel: {FILE_PATH}")

    except Exception as exc:
        logging.exception(
            "Парсер завершился с ошибкой: %s",
            exc
        )

        if browser:
            try:
                browser.close()
            except Exception:
                pass

        try:
            if os.path.exists(TEMP_PATH):
                os.remove(TEMP_PATH)
        except OSError:
            pass

        try:
            save_status(
                False,
                0,
                USER,
                error=str(exc)
            )
        except OSError as status_exc:
            logging.error(
                "Не удалось обновить status.json: %s",
                status_exc
            )

        print("ОШИБКА: запуск не завершён.")
        print(f"Причина: {exc}")

        raise

    finally:
        set_lock(False)


if __name__ == "__main__":
    run_parser()
