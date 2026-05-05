#!/usr/bin/env python3
"""
Скачивает Excel-отчёты «Сведения об основных показателях коммерческих банков»
с сайта Центрального банка Республики Узбекистан (cbu.uz).

Использование:
    python download_data.py --year 2025                    # весь год
    python download_data.py --year 2025 --months 1 2 3    # отдельные месяцы
    python download_data.py --year 2025 --year 2026 --months 1  # янв обоих годов
    python download_data.py --output-dir ./data           # папка назначения
"""

import argparse
import re
import sys
import time
from pathlib import Path

try:
    import requests
    from bs4 import BeautifulSoup
    USE_REQUESTS = True
except ImportError:
    USE_REQUESTS = False

import subprocess


def build_listing_url(year: int, month: int) -> str:
    """Формирует URL страницы со списком статей за заданный месяц."""
    m  = f"{month:02d}"
    y2, m2 = (year, f"{month+1:02d}") if month < 12 else (year + 1, "01")
    return (
        f"https://cbu.uz/ru/statistics/bankstats/"
        f"?year={year}&month={m}"
        f"&arFilter_DATE_ACTIVE_FROM_1=01.{m}.{year}"
        f"&arFilter_DATE_ACTIVE_FROM_2=01.{m2}.{y2}"
        f"&arFilter_ff%5BSECTION_ID%5D=3490&set_filter=Y"
    )


HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "ru-RU,ru;q=0.9,en;q=0.8",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
}

TARGET_TITLE = "Сведения об основных показателях коммерческих банков"


def fetch_html_requests(url: str) -> str:
    r = requests.get(url, headers=HEADERS, timeout=30)
    r.raise_for_status()
    return r.text


def fetch_html_curl(url: str) -> str:
    result = subprocess.run(
        ["curl", "-s", "-L", "-A",
         "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
         "-H", "Accept-Language: ru-RU,ru;q=0.9",
         url],
        capture_output=True, text=True, timeout=30
    )
    if result.returncode != 0:
        raise RuntimeError(f"curl failed: {result.stderr}")
    return result.stdout


def fetch_html(url: str) -> str:
    if USE_REQUESTS:
        return fetch_html_requests(url)
    return fetch_html_curl(url)


def find_article_url(html: str) -> str | None:
    """Ищет ссылку на статью с основными показателями банков."""
    soup = BeautifulSoup(html, "html.parser") if USE_REQUESTS else None

    if soup:
        for a in soup.find_all("a", href=True):
            if (re.search(r"/bankstats/\d+/", a["href"])
                    and TARGET_TITLE in (a.get_text() or "")):
                href = a["href"]
                return "https://cbu.uz" + href if href.startswith("/") else href
    else:
        # Простой regex-поиск без bs4
        pattern = r'href="(/ru/statistics/bankstats/(\d+)/)"[^>]*>([^<]*' + re.escape(TARGET_TITLE) + r'[^<]*)<'
        m = re.search(pattern, html, re.DOTALL)
        if m:
            return "https://cbu.uz" + m.group(1)
    return None


def find_xlsx_url(html: str) -> str | None:
    """Ищет прямую ссылку на XLSX-файл внутри страницы статьи."""
    m = re.search(r'href="([^"]+\.xlsx)"', html)
    if m:
        url = m.group(1)
        return "https://cbu.uz" + url if url.startswith("/") else url
    return None


def download_file_requests(url: str, dest: Path) -> None:
    r = requests.get(url, headers=HEADERS, timeout=60, stream=True)
    r.raise_for_status()
    with open(dest, "wb") as f:
        for chunk in r.iter_content(65536):
            f.write(chunk)


def download_file_curl(url: str, dest: Path) -> None:
    result = subprocess.run(
        ["curl", "-s", "-L", "-o", str(dest),
         "-A", "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
         url],
        timeout=60
    )
    if result.returncode != 0:
        raise RuntimeError(f"curl download failed for {url}")


def download_file(url: str, dest: Path) -> None:
    if USE_REQUESTS:
        download_file_requests(url, dest)
    else:
        download_file_curl(url, dest)


def download_month(year: int, month: int, output_dir: Path) -> bool:
    """
    Скачивает XLSX для указанного месяца.
    Возвращает True при успехе, False если данные не найдены.
    """
    filename = output_dir / f"bankstats_{year}_{month:02d}.xlsx"
    if filename.exists():
        print(f"  [пропуск] {filename.name} уже есть")
        return True

    listing_url = build_listing_url(year, month)
    month_names = ["","янв","фев","мар","апр","май","июн","июл","авг","сен","окт","ноя","дек"]
    print(f"  → {month_names[month]} {year}: получаю список статей...")

    try:
        html = fetch_html(listing_url)
    except Exception as e:
        print(f"  ✗ Ошибка загрузки страницы: {e}")
        return False

    article_url = find_article_url(html)
    if not article_url:
        print(f"  — Статья не найдена (данные ещё не опубликованы?)")
        return False

    try:
        article_html = fetch_html(article_url)
    except Exception as e:
        print(f"  ✗ Ошибка загрузки статьи: {e}")
        return False

    xlsx_url = find_xlsx_url(article_html)
    if not xlsx_url:
        print(f"  ✗ XLSX-ссылка не найдена на странице {article_url}")
        return False

    print(f"  ↓ Скачиваю {xlsx_url.split('/')[-1]}...")
    try:
        download_file(xlsx_url, filename)
        size_kb = filename.stat().st_size // 1024
        print(f"  ✓ Сохранён: {filename.name} ({size_kb} КБ)")
        return True
    except Exception as e:
        print(f"  ✗ Ошибка скачивания: {e}")
        if filename.exists():
            filename.unlink()
        return False


def main():
    parser = argparse.ArgumentParser(description="Скачать bankstats с cbu.uz")
    parser.add_argument("--year", type=int, nargs="+", required=True,
                        help="Год(ы), например: --year 2025 или --year 2025 2026")
    parser.add_argument("--months", type=int, nargs="+", default=list(range(1, 13)),
                        help="Месяцы (1–12), по умолчанию все")
    parser.add_argument("--output-dir", type=Path, default=Path("."),
                        help="Папка для сохранения XLSX (по умолчанию: текущая)")
    parser.add_argument("--delay", type=float, default=1.0,
                        help="Пауза между запросами в секундах (по умолчанию: 1.0)")
    args = parser.parse_args()

    args.output_dir.mkdir(parents=True, exist_ok=True)

    ok, skip, fail = 0, 0, 0
    for year in args.year:
        print(f"\n📅 Год {year}")
        for month in args.months:
            if month < 1 or month > 12:
                continue
            result = download_month(year, month, args.output_dir)
            if result:
                ok += 1
            else:
                fail += 1
            time.sleep(args.delay)

    print(f"\n{'─'*40}")
    print(f"✅ Скачано: {ok}  ✗ Не найдено/ошибка: {fail}")
    if fail > 0:
        sys.exit(1)


if __name__ == "__main__":
    main()
