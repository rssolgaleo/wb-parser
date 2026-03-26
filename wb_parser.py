
import asyncio
import os
import time
from pathlib import Path
from urllib.parse import quote

OUTPUT_DIR = Path(os.getenv("OUTPUT_DIR", "output"))
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from playwright.async_api import async_playwright
from playwright_stealth import Stealth


QUERY = "пальто из натуральной шерсти"
DEST = "-1257786"
MAX_PAGES = 20

COLUMNS = [
    ("Ссылка на товар", "url"),
    ("Артикул", "article"),
    ("Название", "name"),
    ("Цена (руб.)", "price"),
    ("Описание", "description"),
    ("Изображения", "images"),
    ("Характеристики", "characteristics"),
    ("Селлер", "seller_name"),
    ("Ссылка на селлера", "seller_url"),
    ("Размеры", "sizes"),
    ("Остатки", "stock"),
    ("Рейтинг", "rating"),
    ("Кол-во отзывов", "reviews_count"),
]


_BASKET_RANGES = [
    (0,    143,  "01"), (144,  287,  "02"), (288,  431,  "03"),
    (432,  719,  "04"), (720,  1007, "05"), (1008, 1061, "06"),
    (1062, 1115, "07"), (1116, 1169, "08"), (1170, 1313, "09"),
    (1314, 1457, "10"), (1458, 1601, "11"), (1602, 1655, "12"),
    (1656, 1919, "13"), (1920, 2045, "14"), (2046, 2189, "15"),
    (2190, 2405, "16"), (2406, 2621, "17"), (2622, 2837, "18"),
    (2838, 3053, "19"), (3054, 3269, "20"), (3270, 3485, "21"),
    (3486, 3701, "22"), (3702, 3917, "23"), (3918, 4133, "24"),
    (4134, 4349, "25"), (4350, 4565, "26"), (4566, 4781, "27"),
    (4782, 5060, "28"), (5061, 5315, "29"), (5316, 5571, "30"),
    (5572, 5827, "31"), (5828, 6083, "32"), (6084, 6339, "33"),
    (6340, 6595, "34"), (6596, 6851, "35"), (6852, 7107, "36"),
    (7108, 7363, "37"), (7364, 7619, "38"), (7620, 7875, "39"),
    (7876, 8131, "40"), (8132, 8387, "41"), (8388, 8643, "42"),
]


def _basket_host(vol: int) -> str:
    for lo, hi, host in _BASKET_RANGES:
        if lo <= vol <= hi:
            return host
    n = len(_BASKET_RANGES)
    last_hi = _BASKET_RANGES[-1][1]
    extra = (vol - last_hi - 1) // 256 + 1
    return str(n + extra).zfill(2)


def _basket_base(nm_id: int) -> str:
    vol = nm_id // 100000
    part = nm_id // 1000
    return f"https://basket-{_basket_host(vol)}.wbbasket.ru/vol{vol}/part{part}/{nm_id}"


def image_urls(nm_id: int, pics: int) -> list[str]:
    base = _basket_base(nm_id)
    return [f"{base}/images/big/{i}.jpg" for i in range(1, min(pics, 20) + 1)]


def make_session(token: str) -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent": (
            "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        ),
        "Accept": "*/*",
        "Accept-Language": "ru-RU,ru;q=0.9",
        "Referer": "https://www.wildberries.ru/",
        "Origin": "https://www.wildberries.ru",
    })
    s.cookies.set("x_wbaas_token", token, domain=".wildberries.ru")
    return s


def _get(session: requests.Session, url: str, retries: int = 5) -> dict:
    for attempt in range(retries):
        try:
            r = session.get(url, timeout=20)
            if r.status_code == 200:
                return r.json()
            if r.status_code == 429:
                wait = 2 ** attempt * 3
                print(f"    429 - ждём {wait}s (попытка {attempt+1}/{retries})")
                time.sleep(wait)
            else:
                print(f"    HTTP {r.status_code}: {url[:80]}")
                break
        except Exception as e:
            print(f"    ошибка: {e}")
            time.sleep(3)
    return {}


def search_all(session: requests.Session) -> list[dict]:
    q_enc = quote(QUERY)
    base = (
        "https://www.wildberries.ru/__internal/u-search/exactmatch/ru/common/v18/search"
        f"?ab_testing=false&appType=1&curr=rub&dest={DEST}"
        f"&hide_vflags=4294967296&inheritFilters=false&lang=ru"
        f"&query={q_enc}&resultset=catalog&sort=popular&spp=30"
        f"&suppressSpellcheck=false"
    )
    products = []
    for page in range(1, MAX_PAGES + 1):
        url = f"{base}&page={page}"
        data = _get(session, url)
        items = data.get("products", [])
        if not items:
            print(f"  Page {page}: пусто, заканчиваем")
            break
        products.extend(items)
        total = data.get("total", "?")
        print(f"  Page {page}: +{len(items)} (всего {len(products)} / {total})")
        time.sleep(0.5)
    return products


def fetch_card(session: requests.Session, nm_id: int) -> dict:
    url = f"{_basket_base(nm_id)}/info/ru/card.json"
    try:
        r = session.get(url, timeout=12)
        if r.status_code == 200:
            return r.json()
    except Exception:
        pass
    return {}


def _price_from_search(item: dict) -> int:
    for sz in (item.get("sizes") or []):
        p = (sz.get("price") or {})
        val = p.get("product") or p.get("basic")
        if val:
            return val // 100
    return 0


def extract(search_item: dict, detail: dict, card: dict) -> dict:
    nm_id = search_item.get("id", 0)

    price = _price_from_search(search_item)
    if not price and detail:
        raw = detail.get("salePriceU") or detail.get("priceU")
        if raw:
            price = raw // 100

    size_names = []
    for sz in (search_item.get("sizes") or []):
        name = sz.get("origName") or sz.get("name", "")
        if name and name not in size_names:
            size_names.append(name)

    total_stock = search_item.get("totalQuantity", 0)
    if not total_stock and detail:
        for sz in (detail.get("sizes") or []):
            for st in (sz.get("stocks") or []):
                total_stock += st.get("qty", 0)

    seller_name = search_item.get("supplier") or detail.get("supplier", "")
    seller_id = search_item.get("supplierId") or detail.get("supplierId", 0)
    seller_url = f"https://www.wildberries.ru/seller/{seller_id}" if seller_id else ""

    pics_count = search_item.get("pics") or detail.get("pics") or 1
    imgs = image_urls(nm_id, int(pics_count))

    description = card.get("description", "")
    chars = {}
    country = ""

    for opt in (card.get("options") or []):
        k, v = opt.get("name", ""), opt.get("value", "")
        if k:
            chars[k] = v
            if "страна" in k.lower():
                country = v

    for group in (card.get("grouped_options") or []):
        g = group.get("group_name", "")
        for opt in (group.get("options") or []):
            k, v = opt.get("name", ""), opt.get("value", "")
            key = f"{g} / {k}" if g else k
            if key:
                chars[key] = v
                if "страна" in k.lower():
                    country = v

    chars_str = "\n".join(f"{k}: {v}" for k, v in chars.items())

    return {
        "url": f"https://www.wildberries.ru/catalog/{nm_id}/detail.aspx",
        "article": nm_id,
        "name": search_item.get("name") or detail.get("name", ""),
        "price": price,
        "description": description,
        "images": ", ".join(imgs),
        "characteristics": chars_str,
        "seller_name": seller_name,
        "seller_url": seller_url,
        "sizes": ", ".join(size_names),
        "stock": total_stock,
        "rating": search_item.get("reviewRating") or search_item.get("rating") or 0,
        "reviews_count": search_item.get("feedbacks", 0),
        "_country": country,
    }


_HDR_FILL = PatternFill("solid", start_color="1F4E79")
_HDR_FONT = Font(bold=True, color="FFFFFF", name="Arial", size=10)
_CELL_FONT = Font(name="Arial", size=9)
_WRAP = Alignment(wrap_text=True, vertical="top")
_CENTER = Alignment(horizontal="center", vertical="top")
_COL_W = [40, 12, 40, 12, 60, 80, 60, 25, 40, 25, 10, 8, 12]


def write_xlsx(rows: list[dict], path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Каталог"

    for ci, (hdr, _) in enumerate(COLUMNS, 1):
        c = ws.cell(row=1, column=ci, value=hdr)
        c.font, c.fill, c.alignment = _HDR_FONT, _HDR_FILL, _CENTER

    ws.row_dimensions[1].height = 20
    ws.freeze_panes = "A2"

    for ri, row in enumerate(rows, 2):
        for ci, (_, key) in enumerate(COLUMNS, 1):
            c = ws.cell(row=ri, column=ci, value=row.get(key, ""))
            c.font, c.alignment = _CELL_FONT, _WRAP
        ws.row_dimensions[ri].height = 60

    for ci, w in enumerate(_COL_W, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    ws.auto_filter.ref = ws.dimensions
    wb.save(path)
    print(f"  Сохранено: {path} ({len(rows)} строк)")


async def get_wbaas_token() -> str:
    token = ""
    async with async_playwright() as pw:
        browser = await pw.chromium.launch(
            headless=True,
            args=["--no-sandbox", "--disable-blink-features=AutomationControlled"],
        )
        context = await browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            ),
            locale="ru-RU",
            viewport={"width": 1920, "height": 1080},
            extra_http_headers={"Accept-Language": "ru-RU,ru;q=0.9"},
        )
        page = await context.new_page()
        await Stealth().apply_stealth_async(page)

        print("  [browser] открываем WB, ждём антибот-токен...")
        try:
            await page.goto(
                "https://www.wildberries.ru/",
                wait_until="networkidle",
                timeout=45000,
            )
        except Exception:
            pass

        await page.wait_for_timeout(8000)

        cookies = {c["name"]: c["value"] for c in await context.cookies()}
        token = cookies.get("x_wbaas_token", "")
        print(f"  [browser] x_wbaas_token: {'ok' if token else 'не получен'}")

        await browser.close()
    return token


async def main_async():
    print(f"Запрос: {QUERY}\n")

    print("Шаг 1 - получаем антибот-токен...")
    token = await get_wbaas_token()
    if not token:
        print("Не удалось получить токен, выходим")
        return
    print()

    session = make_session(token)

    print("Шаг 2 - собираем результаты поиска...")
    search_items = search_all(session)
    print(f"  Итого: {len(search_items)}\n")

    if not search_items:
        print("Ничего не нашли")
        return

    nm_ids = [item["id"] for item in search_items]

    print("Шаг 3 - загружаем card.json для каждого товара...")
    cards = {}
    for i, nm_id in enumerate(nm_ids, 1):
        if i % 100 == 0:
            print(f"  card.json: {i}/{len(nm_ids)}")
        cards[nm_id] = fetch_card(session, nm_id)
        time.sleep(0.08)
    print(f"  Загружено: {len(cards)}\n")

    print("Шаг 4 - собираем строки...")
    s_map = {item["id"]: item for item in search_items}
    all_rows = [
        extract(s_map[nm_id], {}, cards.get(nm_id, {}))
        for nm_id in nm_ids
    ]
    print(f"  Строк: {len(all_rows)}\n")

    print("Шаг 5 - пишем полный каталог...")
    write_xlsx(all_rows, str(OUTPUT_DIR / "catalog_palto.xlsx"))

    print("Шаг 6 - пишем отфильтрованный каталог (рейтинг>=4.5, цена<=10000, Россия)...")
    filtered = [
        r for r in all_rows
        if r["rating"] >= 4.5
        and 0 < r["price"] <= 10000
        and "росси" in r["_country"].lower()
    ]
    print(f"  Отфильтровано: {len(filtered)}")
    write_xlsx(filtered, str(OUTPUT_DIR / "catalog_filtered.xlsx"))

    print("\nГотово!")


def main():
    asyncio.run(main_async())


if __name__ == "__main__":
    main()
