#!/usr/bin/env python3
"""Scrape product data from Unilever Food Solutions country catalogs."""

from __future__ import annotations

import argparse
import concurrent.futures
import csv
import json
import logging
import re
import unicodedata
from collections import deque
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Optional
from urllib.parse import parse_qsl, urlencode, urljoin, urlparse, urlunparse

from openpyxl import Workbook
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright


LOGGER = logging.getLogger("ufs_scraper")
BLOCKED_RESOURCE_TYPES = {"image", "media", "font"}

SIZE_TOKEN_REGEX = re.compile(
    r"\b\d+(?:[.,]\d+)?\s*(?:kg|g|mg|ml|cl|l|oz|lb|lbs|gal|pc|pcs|stk|st)\b",
    re.IGNORECASE,
)
CASE_FORMAT_REGEX = re.compile(
    r"\b(\d+)\s*[xX*]\s*(\d+(?:[.,]\d+)?)\s*(kg|g|mg|ml|cl|l|oz|lb|lbs|gal|pc|pcs|stk|st)\b",
    re.IGNORECASE,
)
QUANTITY_LABEL_REGEX = re.compile(
    r"(?:\bquantity\b|\bcantidad\b|\bquantidade\b|\bmenge\b|\banzahl\b|(?:\u6570\u91cf)|(?:\u5305\u88c5))\s*[:\uff1a]?\s*(\d+)",
    re.IGNORECASE,
)
CN_SIZE_TOKEN_REGEX = re.compile(r"\d+(?:[.,]\d+)?\s*(?:\u514b|\u5343\u514b|\u6beb\u5347|\u5347)")

NUTRITION_HINTS = (
    "por 100",
    "per 100",
    "valores normales",
    "informacion nutricional",
    "informacao nutricional",
    "nutrition",
    "energia",
    "energia kcal",
    "energy kcal",
    "hidratos",
    "proteinas",
    "proteins",
    "grasas",
    "fat",
    "de los cuales",
    "of which",
    "sal",
)

PACK_KEYWORDS = (
    "pack",
    "packaging",
    "case",
    "container",
    "format",
    "size",
    "quantity",
    "unidad",
    "caja",
    "empaque",
    "contenedor",
    "cantidad",
    "caixa",
    "embalagem",
    "quantidade",
    "unidade",
    "menge",
    "packung",
    "karton",
    "groesse",
    "grosse",
    "gross",
    "inhalt",
    "type of packaging",
    "tipo de empaque",
    "tipo de embalagem",
    "formato",
    "formato de caixa",
    "\u5305\u88c5",
    "\u89c4\u683c",
    "\u51c0\u542b\u91cf",
    "\u7bb1\u89c4",
)

COOKIE_ACCEPT_TERMS = (
    "accept",
    "accept all",
    "agree",
    "allow all",
    "ok",
    "got it",
    "aceptar",
    "aceptar todo",
    "aceitar",
    "aceitar tudo",
    "concordar",
    "zustimmen",
    "alle akzeptieren",
    "ich stimme zu",
    "\u540c\u610f",
    "\u63a5\u53d7",
    "\u5168\u90e8\u63a5\u53d7",
    "\u786e\u8ba4",
)
COOKIE_BUTTON_SELECTORS = (
    "#onetrust-accept-btn-handler",
    "button#onetrust-accept-btn-handler",
    "button[id*='accept']",
    "button[class*='accept']",
    "[aria-label*='accept']",
    "button[class*='cookie']",
)

QUERY_PARAMS_TO_KEEP = {"page"}
CHINA_FRAGMENT_PATTERNS = (
    "brands-products/details/",
    "brands-products/product-list/",
    "brands-products",
)
GENERIC_DETAIL_HINTS = (
    "/product/",
    "/producto/",
    "/produto/",
    "/informacion-producto/",
    "/products/",
    "/produkt/",
)


@dataclass(frozen=True)
class CountryConfig:
    country: str
    catalog_url: str
    domain: str
    detail_path_hints: tuple[str, ...]
    catalog_path_hints: tuple[str, ...]
    load_more_terms: tuple[str, ...]
    use_china_index_api: bool = False


COUNTRIES: tuple[CountryConfig, ...] = (
    CountryConfig(
        country="Spain",
        catalog_url="https://www.unileverfoodsolutions.es/productos.html",
        domain="unileverfoodsolutions.es",
        detail_path_hints=("/informacion-producto/",),
        catalog_path_hints=("/productos",),
        load_more_terms=("cargar m\u00e1s", "cargar mas", "ver m\u00e1s", "ver mas", "mostrar m\u00e1s productos"),
    ),
    CountryConfig(
        country="Brazil",
        catalog_url="https://www.unileverfoodsolutions.com.br/catalogo-de-produtos.html",
        domain="unileverfoodsolutions.com.br",
        detail_path_hints=("/produto/",),
        catalog_path_hints=("/catalogo-de-produtos",),
        load_more_terms=("carregar mais produtos", "carregar mais", "ver mais", "mostrar mais"),
    ),
    CountryConfig(
        country="Germany",
        catalog_url="https://www.unileverfoodsolutions.de/produktuebersicht.html",
        domain="unileverfoodsolutions.de",
        detail_path_hints=("/product/",),
        catalog_path_hints=("/produktuebersicht", "/produkte"),
        load_more_terms=("mehr produkte laden", "mehr laden", "mehr anzeigen"),
    ),
    CountryConfig(
        country="Mexico",
        catalog_url="https://www.unileverfoodsolutions.com.mx/productos.html",
        domain="unileverfoodsolutions.com.mx",
        detail_path_hints=("/producto/",),
        catalog_path_hints=("/productos",),
        load_more_terms=("mostrar m\u00e1s productos", "mostrar mas productos", "cargar m\u00e1s", "cargar mas", "ver m\u00e1s"),
    ),
    CountryConfig(
        country="China",
        catalog_url="https://www.unileverfoodsolutions.com.cn/ufsPc/#/brands-products",
        domain="unileverfoodsolutions.com.cn",
        detail_path_hints=("/brands-products/details/",),
        catalog_path_hints=("/brands-products", "/ufsPc/#/brands-products"),
        load_more_terms=("\u52a0\u8f7d\u66f4\u591a", "\u67e5\u770b\u66f4\u591a", "\u66f4\u591a\u4ea7\u54c1", "\u663e\u793a\u66f4\u591a"),
        use_china_index_api=True,
    ),
    CountryConfig(
        country="USA",
        catalog_url="https://www.unileverfoodsolutions.us/product-catalog.html",
        domain="unileverfoodsolutions.us",
        detail_path_hints=("/product/",),
        catalog_path_hints=("/product-catalog",),
        load_more_terms=("load more products", "load more", "show more"),
    ),
)


def setup_logging(verbose: bool) -> None:
    logging.basicConfig(
        level=logging.DEBUG if verbose else logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
    )


def normalize_text(value: str) -> str:
    if not value:
        return ""
    value = unicodedata.normalize("NFKD", value)
    value = "".join(ch for ch in value if not unicodedata.combining(ch))
    return " ".join(value.strip().lower().split())


def unique_keep_order(values: Iterable[str]) -> list[str]:
    seen: set[str] = set()
    output: list[str] = []
    for value in values:
        if not value or value in seen:
            continue
        seen.add(value)
        output.append(value)
    return output


def safe_text(locator) -> str:
    try:
        return locator.inner_text(timeout=1800).strip()
    except Exception:
        return ""


def is_same_domain(url: str, domain_hint: str) -> bool:
    try:
        netloc = urlparse(url).netloc.lower()
    except Exception:
        return False
    return netloc.endswith(domain_hint.lower())


def canonicalize_url(raw_url: str, page_url: str, country: CountryConfig) -> str:
    if not raw_url:
        return ""
    raw = raw_url.strip()
    if raw.startswith(("javascript:", "mailto:", "tel:")):
        return ""

    absolute = urljoin(page_url, raw)
    parsed = urlparse(absolute)
    if parsed.scheme not in {"http", "https"}:
        return ""
    if not is_same_domain(absolute, country.domain):
        return ""

    keep_fragment = any(token in parsed.fragment.lower() for token in CHINA_FRAGMENT_PATTERNS)
    query_pairs = parse_qsl(parsed.query, keep_blank_values=False)
    kept_pairs = [(key, value) for key, value in query_pairs if key.lower() in QUERY_PARAMS_TO_KEEP]
    rebuilt = urlunparse(
        (
            parsed.scheme,
            parsed.netloc.lower(),
            parsed.path,
            "",
            urlencode(kept_pairs, doseq=True),
            parsed.fragment if keep_fragment else "",
        )
    )
    if rebuilt.endswith("/") and parsed.path not in {"", "/"}:
        rebuilt = rebuilt.rstrip("/")
    return rebuilt


def is_probable_product_url(url: str, country: CountryConfig) -> bool:
    parsed = urlparse(url)
    path_and_fragment = f"{parsed.path}#{parsed.fragment}".lower()
    path = parsed.path.lower()
    if any(hint.lower() in path_and_fragment for hint in country.detail_path_hints):
        return True
    return any(hint in path for hint in GENERIC_DETAIL_HINTS)


def is_catalog_url(url: str, country: CountryConfig) -> bool:
    if is_probable_product_url(url, country):
        return False
    parsed = urlparse(url)
    path_and_fragment = f"{parsed.path}#{parsed.fragment}".lower()
    return any(hint.lower() in path_and_fragment for hint in country.catalog_path_hints)


def accept_cookies_if_present(page) -> bool:
    for selector in COOKIE_BUTTON_SELECTORS:
        try:
            button = page.locator(selector).first
            if button.count() > 0 and button.is_visible():
                button.click(timeout=2000)
                page.wait_for_timeout(500)
                return True
        except Exception:
            continue

    normalized_terms = [normalize_text(term) for term in COOKIE_ACCEPT_TERMS]
    clickable = page.locator("button, [role='button'], a")
    try:
        max_items = min(clickable.count(), 400)
    except Exception:
        return False

    for idx in range(max_items):
        element = clickable.nth(idx)
        try:
            if not element.is_visible():
                continue
            text = normalize_text(safe_text(element))
            aria = normalize_text(element.get_attribute("aria-label") or "")
            title = normalize_text(element.get_attribute("title") or "")
            combined = " ".join(part for part in (text, aria, title) if part).strip()
            if combined and any(term == combined or term in combined for term in normalized_terms):
                element.click(timeout=2000)
                page.wait_for_timeout(500)
                return True
        except Exception:
            continue
    return False


def collect_page_urls(page, country: CountryConfig) -> tuple[list[str], list[str]]:
    raw_values: list[str] = []
    js_collectors = (
        "els => els.map(e => e.getAttribute('href'))",
        "els => els.map(e => e.getAttribute('data-url') || e.getAttribute('data-href'))",
        "els => els.map(e => e.getAttribute('data-path'))",
        "els => els.map(e => e.getAttribute('to'))",
    )
    selectors = ("a[href]", "[data-url], [data-href]", "[data-path]", "[to]")

    for selector, collector in zip(selectors, js_collectors):
        try:
            values = page.eval_on_selector_all(selector, collector) or []
            raw_values.extend(values)
        except Exception:
            continue

    product_urls: list[str] = []
    catalog_urls: list[str] = []
    for raw in raw_values:
        absolute = canonicalize_url(str(raw or ""), page.url, country)
        if not absolute:
            continue
        if is_probable_product_url(absolute, country):
            product_urls.append(absolute)
        elif is_catalog_url(absolute, country):
            catalog_urls.append(absolute)

    return unique_keep_order(product_urls), unique_keep_order(catalog_urls)


def find_load_more_element(page, country: CountryConfig):
    base = page.locator("button, a, [role='button']")
    terms = unique_keep_order(country.load_more_terms)
    for term in terms:
        candidates = base.filter(has_text=term)
        try:
            count = min(candidates.count(), 20)
        except Exception:
            continue
        for idx in range(count):
            element = candidates.nth(idx)
            try:
                if element.is_visible() and element.is_enabled():
                    return element
            except Exception:
                continue
    fallback = page.locator("[class*='load-more'], [class*='loadmore'], [data-testid*='load-more']")
    try:
        count = min(fallback.count(), 20)
    except Exception:
        count = 0
    for idx in range(count):
        element = fallback.nth(idx)
        try:
            if element.is_visible() and element.is_enabled():
                return element
        except Exception:
            continue
    return None


def expand_catalog_with_load_more(page, country: CountryConfig, max_clicks: int) -> tuple[list[str], list[str], int]:
    product_urls, catalog_urls = collect_page_urls(page, country)
    clicks = 0
    stagnant = 0
    while True:
        if max_clicks > 0 and clicks >= max_clicks:
            break
        before = len(product_urls)
        button = find_load_more_element(page, country)
        if not button:
            try:
                page.mouse.wheel(0, 4000)
                page.wait_for_timeout(500)
                button = find_load_more_element(page, country)
            except Exception:
                button = None
        if not button:
            break
        try:
            button.scroll_into_view_if_needed(timeout=3500)
            button.click(timeout=4000)
            clicks += 1
            page.wait_for_timeout(1000)
        except Exception:
            break

        growth_detected = False
        for _ in range(4):
            page.wait_for_timeout(900)
            new_product_urls, new_catalog_urls = collect_page_urls(page, country)
            previous_catalog_count = len(catalog_urls)
            product_urls = unique_keep_order(product_urls + new_product_urls)
            catalog_urls = unique_keep_order(catalog_urls + new_catalog_urls)
            if len(product_urls) > before or len(catalog_urls) > previous_catalog_count:
                growth_detected = True
                break

        if not growth_detected:
            stagnant += 1
            if stagnant >= 5:
                break
        else:
            stagnant = 0
    return product_urls, catalog_urls, clicks


def extract_jsonp_payload(text: str) -> dict:
    if not text:
        return {}
    start = text.find("(")
    end = text.rfind(")")
    if start == -1 or end == -1 or end <= start:
        return {}
    payload = text[start + 1 : end].strip()
    if not payload:
        return {}
    try:
        parsed = json.loads(payload)
    except Exception:
        return {}
    return parsed if isinstance(parsed, dict) else {}


def extract_paths_from_obj(obj, out: set[str]) -> None:
    if isinstance(obj, dict):
        for key, value in obj.items():
            if key == "path" and isinstance(value, str) and value.strip():
                out.add(value.strip())
            else:
                extract_paths_from_obj(value, out)
    elif isinstance(obj, list):
        for item in obj:
            extract_paths_from_obj(item, out)


def collect_china_product_urls_from_service(page, country: CountryConfig) -> list[str]:
    path_codes: set[str] = set()

    def on_response(response) -> None:
        try:
            if "getProductIndexList" not in response.url:
                return
            text = response.text()
            data = extract_jsonp_payload(text)
            extract_paths_from_obj(data, path_codes)
        except Exception:
            return

    page.on("response", on_response)
    try:
        page.goto(country.catalog_url, wait_until="networkidle", timeout=90000)
        page.wait_for_timeout(2500)
    finally:
        try:
            page.remove_listener("response", on_response)
        except Exception:
            pass

    urls: list[str] = []
    for path_code in sorted(path_codes):
        if not path_code:
            continue
        detail_url = f"https://www.unileverfoodsolutions.com.cn/ufsPc/#/brands-products/details/{path_code}"
        urls.append(detail_url)
    LOGGER.info("[China] Product paths discovered via service API: %s", len(urls))
    return unique_keep_order(urls)


def get_page_text_lines(page) -> list[str]:
    try:
        body_text = page.inner_text("body", timeout=6000)
    except Exception:
        return []
    lines = [" ".join(line.split()) for line in body_text.splitlines()]
    return [line for line in lines if line]


def extract_jsonld_product(page) -> dict:
    try:
        payloads = page.eval_on_selector_all(
            "script[type='application/ld+json']",
            "els => els.map(e => e.textContent || '')",
        )
    except Exception:
        payloads = []

    objects: list[dict] = []
    for payload in payloads:
        text = (payload or "").strip()
        if not text:
            continue
        try:
            parsed = json.loads(text)
        except Exception:
            continue
        if isinstance(parsed, list):
            objects.extend(obj for obj in parsed if isinstance(obj, dict))
        elif isinstance(parsed, dict):
            objects.append(parsed)

    for obj in objects:
        type_value = str(obj.get("@type", "")).lower()
        if "product" in type_value:
            return obj
        graph = obj.get("@graph")
        if isinstance(graph, list):
            for node in graph:
                if isinstance(node, dict) and "product" in str(node.get("@type", "")).lower():
                    return node
    return {}


def first_non_empty(values: Iterable[Optional[str]]) -> str:
    for value in values:
        if value and value.strip():
            return value.strip()
    return ""


def extract_name_from_page(page, jsonld: dict) -> str:
    jsonld_name = jsonld.get("name") if isinstance(jsonld, dict) else ""
    if isinstance(jsonld_name, str) and jsonld_name.strip():
        return jsonld_name.strip()

    selectors = (
        "h1",
        "[itemprop='name']",
        "h2",
        "[class*='product-name']",
        "[class*='productName']",
        "[class*='title']",
    )
    candidates: list[str] = []
    for selector in selectors:
        try:
            text = safe_text(page.locator(selector).first)
        except Exception:
            text = ""
        if text:
            candidates.append(text)
    return first_non_empty(candidates)


def extract_brand_from_page(page, jsonld: dict, lines: list[str]) -> str:
    brand = ""
    if isinstance(jsonld, dict):
        brand_obj = jsonld.get("brand")
        if isinstance(brand_obj, dict):
            brand = str(brand_obj.get("name", "")).strip()
        elif isinstance(brand_obj, str):
            brand = brand_obj.strip()
    if brand:
        return brand

    label_pattern = re.compile(
        r"^(?:brand|marca|marque|marke|marca comercial|marca registrada|(?:\u54c1\u724c))\s*[:\uff1a]\s*(.+)$",
        re.IGNORECASE,
    )
    for line in lines:
        match = label_pattern.search(line)
        if match:
            return match.group(1).strip()
    return ""


def compact_size_token(token: str) -> str:
    return re.sub(r"\s+", "", token or "").strip()


def extract_size_tokens_from_text(text: str) -> list[str]:
    if not text:
        return []
    tokens: list[str] = []
    for match in CASE_FORMAT_REGEX.finditer(text):
        tokens.append(compact_size_token(match.group(0)))
    for match in SIZE_TOKEN_REGEX.finditer(text):
        tokens.append(compact_size_token(match.group(0)))
    for match in CN_SIZE_TOKEN_REGEX.finditer(text):
        tokens.append(compact_size_token(match.group(0)))
    return unique_keep_order(tokens)


def extract_case_quantity_and_token(text: str) -> tuple[str, str]:
    if not text:
        return "", ""
    match = CASE_FORMAT_REGEX.search(text)
    if not match:
        return "", ""
    return match.group(1).strip(), compact_size_token(match.group(0))


def is_probably_nutrition_line(line: str) -> bool:
    normalized = normalize_text(line)
    if not normalized:
        return False
    return any(hint in normalized for hint in NUTRITION_HINTS)


def extract_pack_fields(product_name: str, jsonld: dict, url: str, lines: list[str]) -> tuple[str, str, str]:
    # Highest-confidence signal: the current product title/slug.
    seed_texts: list[str] = []
    if product_name:
        seed_texts.append(product_name)
    jsonld_name = str(jsonld.get("name", "")).strip() if isinstance(jsonld, dict) else ""
    if jsonld_name:
        seed_texts.append(jsonld_name)
    slug = Path(urlparse(url).path).name.replace(".html", "").replace("-", " ").strip()
    if slug:
        seed_texts.append(slug)

    for text in seed_texts:
        quantity, case_token = extract_case_quantity_and_token(text)
        if case_token:
            return case_token, quantity, case_token
        tokens = extract_size_tokens_from_text(text)
        if tokens:
            return tokens[0], "", tokens[0]

    # Fallback: scan page text while skipping nutrition-heavy lines.
    normalized_lines = [normalize_text(line) for line in lines]
    pack_lines: list[str] = []
    for original, normalized in zip(lines, normalized_lines):
        if is_probably_nutrition_line(original):
            continue
        has_keyword = any(keyword in normalized for keyword in PACK_KEYWORDS)
        has_size = bool(SIZE_TOKEN_REGEX.search(original)) or bool(
            CN_SIZE_TOKEN_REGEX.search(original)
        )
        if has_keyword or has_size:
            pack_lines.append(original)

    pack_lines = unique_keep_order(pack_lines)
    pack_size = ""
    quantity = ""
    visible_size_unit = ""

    for line in pack_lines:
        case_quantity, case_token = extract_case_quantity_and_token(line)
        if case_token:
            pack_size = case_token
            quantity = case_quantity
            visible_size_unit = case_token
            break

    if not visible_size_unit:
        for line in pack_lines[:20]:
            tokens = extract_size_tokens_from_text(line)
            if tokens:
                visible_size_unit = tokens[0]
                if not pack_size:
                    pack_size = visible_size_unit
                break

    if not quantity:
        for line in pack_lines:
            quantity_match = QUANTITY_LABEL_REGEX.search(line)
            if quantity_match:
                quantity = quantity_match.group(1).strip()
                break

    if not pack_size and visible_size_unit:
        pack_size = visible_size_unit

    return pack_size, quantity, visible_size_unit


def parse_product_page(page, country: CountryConfig, url: str) -> dict:
    page.goto(url, wait_until="domcontentloaded", timeout=60000)
    try:
        page.wait_for_selector("h1, h2", timeout=15000)
    except PlaywrightTimeoutError:
        page.wait_for_timeout(1500)

    jsonld = extract_jsonld_product(page)
    lines = get_page_text_lines(page)

    product_name = extract_name_from_page(page, jsonld)
    brand = extract_brand_from_page(page, jsonld, lines)
    pack_size, quantity, visible_size_unit = extract_pack_fields(product_name, jsonld, url, lines)

    return {
        "country": country.country,
        "product_name": product_name,
        "brand": brand,
        "pack_size": pack_size,
        "quantity": quantity,
        "visible_size_unit": visible_size_unit,
        "product_url": page.url,
    }


def write_csv(rows: list[dict], csv_path: Path) -> None:
    csv_path.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = [
        "country",
        "product_name",
        "brand",
        "pack_size",
        "quantity",
        "visible_size_unit",
        "product_url",
    ]
    with csv_path.open("w", newline="", encoding="utf-8-sig") as fp:
        writer = csv.DictWriter(fp, fieldnames=fieldnames)
        writer.writeheader()
        for row in rows:
            writer.writerow({key: row.get(key, "") for key in fieldnames})


def write_clean_xlsx(rows: list[dict], xlsx_path: Path) -> None:
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "ufs_products"
    headers = [
        "country",
        "product_name",
        "brand",
        "pack_size",
        "quantity",
        "visible_size_unit",
        "product_url",
    ]
    sheet.append(headers)
    for row in rows:
        cleaned = [str(row.get(header, "") or "").strip() for header in headers]
        sheet.append(cleaned)
    workbook.save(xlsx_path)


def enable_speed_routes(context) -> None:
    def _route_handler(route) -> None:
        try:
            if route.request.resource_type in BLOCKED_RESOURCE_TYPES:
                route.abort()
            else:
                route.continue_()
        except Exception:
            try:
                route.continue_()
            except Exception:
                pass

    context.route("**/*", _route_handler)


def parse_urls_with_retries(
    page,
    country: CountryConfig,
    urls: list[str],
    max_attempts_per_url: int,
) -> tuple[list[dict], list[str]]:
    records: list[dict] = []
    failed_urls: list[str] = []
    attempts = max(1, max_attempts_per_url)
    for idx, url in enumerate(urls, start=1):
        success = False
        last_error: Exception | None = None
        for _ in range(attempts):
            try:
                record = parse_product_page(page, country, url)
                records.append(record)
                LOGGER.debug("[%s] Parsed %s/%s: %s", country.country, idx, len(urls), record["product_name"])
                success = True
                break
            except Exception as exc:
                last_error = exc
        if not success:
            LOGGER.warning("[%s] Failed to parse detail page: %s | %s", country.country, url, last_error)
            failed_urls.append(url)
    return records, failed_urls


def parse_detail_chunk_worker(
    country: CountryConfig,
    urls: list[str],
    headful: bool,
    block_heavy_resources: bool,
    max_attempts_per_url: int,
) -> tuple[list[dict], list[str]]:
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=not headful)
        context = browser.new_context(ignore_https_errors=True, locale="en-US", java_script_enabled=True)
        if block_heavy_resources:
            enable_speed_routes(context)
        page = context.new_page()
        page.set_default_timeout(35000)
        records, failures = parse_urls_with_retries(
            page=page,
            country=country,
            urls=urls,
            max_attempts_per_url=max_attempts_per_url,
        )
        context.close()
        browser.close()
        return records, failures


def chunk_even(items: list[str], chunks: int) -> list[list[str]]:
    if chunks <= 1 or len(items) <= 1:
        return [items]
    chunk_count = min(chunks, len(items))
    output: list[list[str]] = []
    for i in range(chunk_count):
        output.append(items[i::chunk_count])
    return [chunk for chunk in output if chunk]


def scrape_country(
    page,
    country: CountryConfig,
    max_clicks: int,
    max_catalog_pages: int,
    max_products_per_country: int = 0,
    detail_workers: int = 1,
    headful: bool = False,
    block_heavy_resources: bool = True,
    max_attempts_per_url: int = 2,
) -> tuple[list[str], list[dict], list[str]]:
    LOGGER.info("[%s] Opening catalog: %s", country.country, country.catalog_url)
    start_product_urls: list[str] = []

    if country.use_china_index_api:
        try:
            start_product_urls.extend(collect_china_product_urls_from_service(page, country))
        except Exception as exc:
            LOGGER.warning("[China] Service discovery failed: %s", exc)

    queue = deque([country.catalog_url])
    queued = {country.catalog_url}
    visited_catalog_pages: set[str] = set()
    discovered_product_urls: list[str] = list(start_product_urls)
    total_load_more_clicks = 0

    while queue and len(visited_catalog_pages) < max_catalog_pages:
        catalog_page_url = queue.popleft()
        if catalog_page_url in visited_catalog_pages:
            continue

        LOGGER.debug("[%s] Visiting catalog page: %s", country.country, catalog_page_url)
        try:
            page.goto(catalog_page_url, wait_until="domcontentloaded", timeout=90000)
            page.wait_for_timeout(1200)
            accept_cookies_if_present(page)
            page.wait_for_timeout(900)
        except Exception as exc:
            LOGGER.warning("[%s] Failed opening catalog page %s | %s", country.country, catalog_page_url, exc)
            visited_catalog_pages.add(catalog_page_url)
            continue

        page_product_urls, page_catalog_urls, page_clicks = expand_catalog_with_load_more(page, country, max_clicks=max_clicks)
        total_load_more_clicks += page_clicks
        discovered_product_urls = unique_keep_order(discovered_product_urls + page_product_urls)
        visited_catalog_pages.add(catalog_page_url)

        for next_catalog_url in page_catalog_urls:
            if next_catalog_url not in visited_catalog_pages and next_catalog_url not in queued:
                queue.append(next_catalog_url)
                queued.add(next_catalog_url)

    product_urls = unique_keep_order(discovered_product_urls)
    if max_products_per_country > 0:
        product_urls = product_urls[:max_products_per_country]
    LOGGER.info("[%s] Catalog pages visited: %s", country.country, len(visited_catalog_pages))
    LOGGER.info("[%s] Load-more clicks performed: %s", country.country, total_load_more_clicks)
    LOGGER.info("[%s] Product card URLs found: %s", country.country, len(product_urls))

    if detail_workers <= 1 or len(product_urls) < 2:
        records, failed_urls = parse_urls_with_retries(
            page=page,
            country=country,
            urls=product_urls,
            max_attempts_per_url=max_attempts_per_url,
        )
    else:
        records = []
        failed_urls = []
        chunks = chunk_even(product_urls, detail_workers)
        LOGGER.info(
            "[%s] Parsing details in parallel with %s workers across %s chunks.",
            country.country,
            detail_workers,
            len(chunks),
        )
        with concurrent.futures.ProcessPoolExecutor(max_workers=detail_workers) as executor:
            futures = [
                executor.submit(
                    parse_detail_chunk_worker,
                    country,
                    chunk,
                    headful,
                    block_heavy_resources,
                    max_attempts_per_url,
                )
                for chunk in chunks
            ]
            for future in concurrent.futures.as_completed(futures):
                chunk_records, chunk_failures = future.result()
                records.extend(chunk_records)
                failed_urls.extend(chunk_failures)

    LOGGER.info(
        "[%s] Detail pages parsed successfully: %s | Failed: %s",
        country.country,
        len(records),
        len(failed_urls),
    )
    return product_urls, records, failed_urls


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Scrape UFS product catalogs with Playwright.")
    parser.add_argument("--headful", action="store_true", help="Run Chromium in headed mode (default: headless).")
    parser.add_argument(
        "--max-load-more-clicks",
        type=int,
        default=0,
        help="Maximum number of load-more clicks per catalog page (0 = no hard cap, default).",
    )
    parser.add_argument(
        "--max-catalog-pages",
        type=int,
        default=250,
        help="Maximum number of catalog/category pages to crawl per country (default: 250).",
    )
    parser.add_argument(
        "--countries",
        default="all",
        help="Comma-separated countries to run (e.g. Spain,Brazil,USA). Default: all.",
    )
    parser.add_argument(
        "--max-products-per-country",
        type=int,
        default=0,
        help="Maximum number of product detail pages to parse per country (0 = no limit).",
    )
    parser.add_argument(
        "--detail-workers",
        type=int,
        default=1,
        help="Number of parallel processes for detail page parsing per country (default: 1).",
    )
    parser.add_argument(
        "--max-attempts-per-url",
        type=int,
        default=2,
        help="How many attempts to parse each detail URL before failing it (default: 2).",
    )
    parser.add_argument(
        "--block-heavy-resources",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="Block image/media/font requests to speed up scraping (default: on).",
    )
    parser.add_argument("--raw-csv", default="ufs_products_raw.csv", help="Path to the raw CSV output file.")
    parser.add_argument("--clean-xlsx", default="ufs_products_clean.xlsx", help="Path to the clean XLSX output file.")
    parser.add_argument("--verbose", action="store_true", help="Enable debug logging.")
    return parser


def main() -> int:
    args = build_arg_parser().parse_args()
    setup_logging(verbose=args.verbose)

    raw_csv_path = Path(args.raw_csv).resolve()
    clean_xlsx_path = Path(args.clean_xlsx).resolve()

    all_rows: list[dict] = []
    all_failures: list[str] = []

    selected_countries: tuple[CountryConfig, ...]
    if args.countries.strip().lower() == "all":
        selected_countries = COUNTRIES
    else:
        wanted = {name.strip().lower() for name in args.countries.split(",") if name.strip()}
        selected_countries = tuple(country for country in COUNTRIES if country.country.lower() in wanted)
        unknown = sorted(wanted - {country.country.lower() for country in COUNTRIES})
        if unknown:
            LOGGER.warning("Unknown countries ignored: %s", ", ".join(unknown))
        if not selected_countries:
            LOGGER.error("No valid countries selected. Available: %s", ", ".join(country.country for country in COUNTRIES))
            return 2

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=not args.headful)
        context = browser.new_context(ignore_https_errors=True, locale="en-US", java_script_enabled=True)
        if args.block_heavy_resources:
            enable_speed_routes(context)
        page = context.new_page()
        page.set_default_timeout(35000)

        for country in selected_countries:
            try:
                _, rows, failures = scrape_country(
                    page,
                    country,
                    max_clicks=args.max_load_more_clicks,
                    max_catalog_pages=args.max_catalog_pages,
                    max_products_per_country=args.max_products_per_country,
                    detail_workers=args.detail_workers,
                    headful=args.headful,
                    block_heavy_resources=args.block_heavy_resources,
                    max_attempts_per_url=args.max_attempts_per_url,
                )
                all_rows.extend(rows)
                all_failures.extend(failures)
            except Exception as exc:
                LOGGER.exception("[%s] Country scrape failed: %s", country.country, exc)

        context.close()
        browser.close()

    deduped_rows: list[dict] = []
    seen_urls: set[str] = set()
    for row in all_rows:
        url = row.get("product_url", "").strip()
        if not url or url in seen_urls:
            continue
        seen_urls.add(url)
        deduped_rows.append(row)

    write_csv(deduped_rows, raw_csv_path)
    write_clean_xlsx(deduped_rows, clean_xlsx_path)

    LOGGER.info("Total unique products saved: %s", len(deduped_rows))
    LOGGER.info("Raw CSV written to: %s", raw_csv_path)
    LOGGER.info("Clean XLSX written to: %s", clean_xlsx_path)
    LOGGER.info("Total failed detail pages: %s", len(all_failures))
    if all_failures:
        for failed in all_failures:
            LOGGER.warning("Failed URL: %s", failed)

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
