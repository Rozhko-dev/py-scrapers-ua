import argparse
import html
import json
import os
import random
import re
import time
from urllib.parse import parse_qs, unquote, urljoin, urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

DEFAULT_URL = "https://knigoland.com.ua/nastilni-igri"
ASSET_BASE_URL = "https://admin.knigoland.com.ua/assets/"
OUTPUT_DIR = "output"
XLSX_FILENAME = "knigoland_nastilni_igry.xlsx"
CSV_FILENAME = "knigoland_nastilni_igry.csv"

COLUMNS = [
    "Код / ID",
    "Назва",
    "Ціна (грн)",
    "Стара ціна (грн)",
    "Наявність",
    "Посилання на фото",
    "Посилання на товар",
]

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "uk-UA,uk;q=0.9,en;q=0.8",
}


def clean_text(value):
    if value is None:
        return ""
    text = str(value)
    # Knigoland іноді повертає подвійне HTML-екранування (&amp;quot;) у JSON
    for _ in range(2):
        unescaped = html.unescape(text)
        if unescaped == text:
            break
        text = unescaped
    return re.sub(r"\s+", " ", text).strip()


def parse_price(value):
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        num = float(value)
    else:
        raw = re.sub(r"[^\d.,]", "", str(value)).replace(",", ".")
        if not raw:
            return None
        try:
            num = float(raw)
        except ValueError:
            return None
    if num <= 0:
        return None
    return int(num) if num.is_integer() else round(num, 2)


def normalize_image_url(raw_url, base_url):
    if not raw_url:
        return ""
    url = raw_url.strip()
    if not url or url.startswith("data:") or "placeholder" in url.lower():
        return ""

    # Дістаємо прямий URL зображення з Next.js image proxy
    if "/_next/image" in url:
        parsed = urlparse(url)
        qs = parse_qs(parsed.query)
        if qs.get("url"):
            url = unquote(qs["url"][0])

    return urljoin(base_url, url)


def extract_img_from_tag(img_tag, base_url):
    if not img_tag:
        return ""
    for attr in ("data-src", "data-original", "data-lazy-src"):
        candidate = normalize_image_url(img_tag.get(attr), base_url)
        if candidate:
            return candidate

    srcset = img_tag.get("srcset") or img_tag.get("data-srcset") or ""
    if srcset:
        parts = [p.strip().split()[0] for p in srcset.split(",") if p.strip()]
        for part in reversed(parts):
            candidate = normalize_image_url(part, base_url)
            if candidate:
                return candidate

    return normalize_image_url(img_tag.get("src"), base_url)


def fetch_page(session, url, timeout=20, retries=3):
    last_error = None
    for attempt in range(1, retries + 1):
        try:
            resp = session.get(url, timeout=timeout)
            if resp.status_code in (429, 500, 502, 503, 504):
                raise requests.HTTPError(f"HTTP {resp.status_code}", response=resp)
            resp.raise_for_status()
            resp.encoding = resp.encoding or "utf-8"
            return resp.text
        except requests.RequestException as exc:
            last_error = exc
            if attempt < retries:
                wait = attempt * 1.5
                print(f"[WARN] Помилка запиту ({exc}), повтор через {wait:.1f} с...")
                time.sleep(wait)
    raise RuntimeError(f"Не вдалося завантажити {url}: {last_error}")


def extract_catalog_json_items(soup):
    decoder = json.JSONDecoder()
    for script in soup.find_all("script"):
        text = script.string or ""
        if "queries" not in text or "self.__next_f.push" not in text:
            continue
        match = re.search(r'self\.__next_f\.push\(\[1,"(.*)"\]\)', text, re.S)
        if not match:
            continue
        try:
            decoded_chunk = json.loads(f'"{match.group(1)}"')
        except json.JSONDecodeError:
            continue

        state_idx = decoded_chunk.find('{"state":')
        if state_idx == -1:
            continue
        try:
            payload, _ = decoder.raw_decode(decoded_chunk[state_idx:])
        except json.JSONDecodeError:
            continue

        queries = payload.get("state", {}).get("queries", [])
        for query in queries:
            qkey = query.get("queryKey") or []
            data = query.get("state", {}).get("data")
            if not (isinstance(data, dict) and "pages" in data):
                continue
            if qkey and qkey[0] == "catalog" and qkey[-1] == "items":
                pages = data.get("pages") or []
                if pages and isinstance(pages[0], dict):
                    inner = pages[0].get("data") or {}
                    items = inner.get("items")
                    if isinstance(items, list):
                        return items
    return None


def collect_html_href_map(soup, base_url):
    cards = soup.select("div.p-4.flex.flex-col.gap-2")
    hrefs = []
    for card in cards:
        link = card.find("a", href=True)
        hrefs.append(urljoin(base_url, link["href"]) if link else "")
    return cards, hrefs


def parse_products_from_json(items, html_hrefs, base_url):
    # Мапимо slug -> точний href із HTML, щоб підтримувати будь-які суфікси (-item, -book тощо)
    href_by_slug = {}
    for href in html_hrefs:
        if not href:
            continue
        path = urlparse(href).path.strip("/")
        href_by_slug[path] = href

    products = []
    for idx, item in enumerate(items):
        if not isinstance(item, dict):
            continue

        skus = item.get("skus") or []
        active_skus = [s for s in skus if isinstance(s, dict) and s.get("is_active", True)]
        primary_sku = active_skus[0] if active_skus else (skus[0] if skus else {})

        code = ""
        if isinstance(primary_sku, dict) and primary_sku.get("sku"):
            code = clean_text(primary_sku.get("sku"))
        elif item.get("id") is not None:
            code = str(item.get("id"))

        name = clean_text(item.get("name"))

        price = parse_price(item.get("price"))
        if price is None and isinstance(primary_sku, dict):
            price = parse_price(primary_sku.get("price"))

        old_price = None
        for candidate in (
            item.get("old_price"),
            primary_sku.get("old_price") if isinstance(primary_sku, dict) else None,
        ):
            parsed_old = parse_price(candidate)
            if parsed_old is not None and (price is None or parsed_old > price):
                old_price = parsed_old
                break

        qty = item.get("quantity") or 0
        sku_in_stock = any((s.get("quantity") or 0) > 0 for s in active_skus)
        availability = "+" if (qty > 0 or sku_in_stock) else "-"

        picture = clean_text(item.get("picture"))
        if picture:
            image_url = (
                picture
                if picture.startswith(("http://", "https://"))
                else urljoin(ASSET_BASE_URL, picture.lstrip("/"))
            )
        else:
            image_url = ""

        slug = clean_text(item.get("slug"))
        product_url = ""
        if slug:
            for path, full_href in href_by_slug.items():
                if path == slug or path.startswith(f"{slug}-"):
                    product_url = full_href
                    break
        if not product_url and idx < len(html_hrefs) and html_hrefs[idx]:
            product_url = html_hrefs[idx]
        if not product_url and slug:
            suffix = "-book" if item.get("kind") == "book" else "-item"
            product_url = urljoin(base_url, f"/{slug}{suffix}")

        if not product_url:
            continue

        products.append(
            {
                "Код / ID": code,
                "Назва": name,
                "Ціна (грн)": price,
                "Стара ціна (грн)": old_price,
                "Наявність": availability,
                "Посилання на фото": image_url,
                "Посилання на товар": product_url,
            }
        )
    return products


def parse_products_from_html(cards, base_url):
    products = []
    for card in cards:
        links = card.find_all("a", href=True)
        if not links:
            continue

        product_url = urljoin(base_url, links[0]["href"])
        name = ""
        for link in links:
            text = clean_text(link.get_text(" ", strip=True))
            if text:
                name = text
                break

        img_tag = card.find("img")
        image_url = extract_img_from_tag(img_tag, base_url)
        if not name and img_tag:
            name = clean_text(img_tag.get("alt"))

        code = clean_text(
            card.get("data-id")
            or card.get("data-product-id")
            or card.get("data-sku")
            or ""
        )

        old_price = None
        old_el = card.select_one(".line-through, del, s")
        if old_el:
            old_price = parse_price(old_el.get_text(" ", strip=True))

        card_text = card.get_text(" ", strip=True)
        price = None
        price_matches = re.findall(r"(\d[\d\s]*(?:[.,]\d+)?)\s*грн", card_text)
        if price_matches:
            parsed_prices = [parse_price(m) for m in price_matches]
            parsed_prices = [p for p in parsed_prices if p is not None]
            if parsed_prices:
                price = parsed_prices[0]
                if old_price is None and len(parsed_prices) > 1 and parsed_prices[1] > price:
                    old_price = parsed_prices[1]

        if old_price is not None and price is not None and old_price <= price:
            old_price = None

        buy_btn = card.find("button", attrs={"aria-label": re.compile(r"^buy$", re.I)})
        out_of_stock = "немає в наявності" in card_text.lower()
        availability = "+" if (buy_btn is not None and not buy_btn.has_attr("disabled") and not out_of_stock) else "-"

        products.append(
            {
                "Код / ID": code,
                "Назва": name,
                "Ціна (грн)": price,
                "Стара ціна (грн)": old_price,
                "Наявність": availability,
                "Посилання на фото": image_url,
                "Посилання на товар": product_url,
            }
        )
    return products


def get_page_number_from_url(url):
    qs = parse_qs(urlparse(url).query)
    if qs.get("page"):
        try:
            return int(qs["page"][0])
        except ValueError:
            pass
    return 1


def find_next_page_url(soup, current_url):
    current_page = get_page_number_from_url(current_url)
    target_page = current_page + 1
    current_path = urlparse(current_url).path.rstrip("/")

    rel_next = soup.find("a", attrs={"rel": lambda v: v and "next" in v}, href=True)
    if rel_next:
        return urljoin(current_url, rel_next["href"])

    for link in soup.find_all("a", href=True):
        href = link["href"]
        full_url = urljoin(current_url, href)
        parsed = urlparse(full_url)
        if parsed.path.rstrip("/") != current_path:
            continue
        qs = parse_qs(parsed.query)
        if qs.get("page"):
            try:
                if int(qs["page"][0]) == target_page:
                    return full_url
            except ValueError:
                continue

    return None


def scrape_category(start_url, max_pages):
    session = requests.Session()
    session.headers.update(HEADERS)

    all_products = []
    seen_urls = set()
    current_url = start_url
    pages_processed = 0

    while current_url:
        if max_pages > 0 and pages_processed >= max_pages:
            break

        page_num = pages_processed + 1
        print(f"[INFO] Завантаження сторінки {page_num}: {current_url}")
        try:
            html_text = fetch_page(session, current_url)
        except RuntimeError as exc:
            print(f"[ERROR] {exc}")
            break

        soup = BeautifulSoup(html_text, "html.parser")
        cards, html_hrefs = collect_html_href_map(soup, current_url)
        json_items = extract_catalog_json_items(soup)

        if json_items is not None:
            page_products = parse_products_from_json(json_items, html_hrefs, current_url)
        else:
            page_products = parse_products_from_html(cards, current_url)

        new_count = 0
        for product in page_products:
            url = product["Посилання на товар"]
            if url and url not in seen_urls:
                seen_urls.add(url)
                all_products.append(product)
                new_count += 1

        pages_processed += 1
        print(
            f"[INFO] Сторінка {page_num}: знайдено {len(page_products)}, "
            f"нових унікальних: {new_count} (всього: {len(all_products)})"
        )

        if new_count == 0:
            print("[INFO] Нових унікальних товарів немає, зупинка.")
            break

        if max_pages > 0 and pages_processed >= max_pages:
            break

        next_url = find_next_page_url(soup, current_url)
        if not next_url or next_url == current_url:
            print("[INFO] Наступної сторінки немає, завершення.")
            break

        current_url = next_url
        time.sleep(random.uniform(0.6, 1.2))

    return all_products, pages_processed


def save_excel(products, filepath):
    wb = Workbook()
    ws = wb.active
    ws.title = "Каталог"

    header_font = Font(bold=True, color="1F2937")
    header_fill = PatternFill(start_color="E5EDF7", end_color="E5EDF7", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center")

    ws.append(COLUMNS)
    for col_idx in range(1, len(COLUMNS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    for row_idx, item in enumerate(products, start=2):
        ws.append([item.get(col) for col in COLUMNS])
        ws.cell(row=row_idx, column=5).alignment = Alignment(horizontal="center")
        for price_col in (3, 4):
            val = ws.cell(row=row_idx, column=price_col).value
            if isinstance(val, int):
                ws.cell(row=row_idx, column=price_col).number_format = "#,##0"
            elif isinstance(val, float):
                ws.cell(row=row_idx, column=price_col).number_format = "#,##0.00"

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    col_widths = {
        "A": 14,
        "B": 50,
        "C": 14,
        "D": 18,
        "E": 12,
        "F": 42,
        "G": 42,
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    wb.save(filepath)


def format_csv_number(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    if isinstance(val, float) and val.is_integer():
        return int(val)
    return val


def save_csv(products, filepath):
    rows = []
    for item in products:
        row = dict(item)
        row["Ціна (грн)"] = format_csv_number(row.get("Ціна (грн)"))
        row["Стара ціна (грн)"] = format_csv_number(row.get("Стара ціна (грн)"))
        rows.append(row)
    df = pd.DataFrame(rows, columns=COLUMNS)
    df.to_csv(filepath, index=False, encoding="utf-8-sig")


def parse_args():
    parser = argparse.ArgumentParser(
        description="Парсер каталогу товарів з knigoland.com.ua в Excel та CSV."
    )
    parser.add_argument(
        "--max-pages",
        type=int,
        default=5,
        help="Максимум сторінок для парсингу (0 — парсити всі сторінки до кінця).",
    )
    parser.add_argument(
        "--url",
        type=str,
        default=DEFAULT_URL,
        help="Стартовий URL категорії на knigoland.com.ua.",
    )
    args = parser.parse_args()
    if args.max_pages < 0:
        parser.error("--max-pages має бути >= 0")
    return args


def main():
    args = parse_args()
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    products, pages_processed = scrape_category(args.url, args.max_pages)

    xlsx_path = os.path.join(OUTPUT_DIR, XLSX_FILENAME)
    csv_path = os.path.join(OUTPUT_DIR, CSV_FILENAME)
    save_excel(products, xlsx_path)
    save_csv(products, csv_path)

    in_stock = sum(1 for p in products if p["Наявність"] == "+")
    with_photo = sum(1 for p in products if p["Посилання на фото"])
    with_old_price = sum(1 for p in products if p["Стара ціна (грн)"] is not None)

    print("\n--- Зведення ---")
    print(f"Пройдено сторінок: {pages_processed}")
    print(f"Зібрано унікальних товарів: {len(products)}")
    print(f"В наявності (+): {in_stock}")
    print(f"Із фото: {with_photo}")
    print(f"Із старою ціною: {with_old_price}")
    print(f"Excel: {xlsx_path}")
    print(f"CSV: {csv_path}")


if __name__ == "__main__":
    main()
