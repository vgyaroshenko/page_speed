import requests
import json
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

API_KEY = "AIzaSyB394UrDMRzqusDkdBixJXayI8sW0pdexE"  # <-- встав свій API key
API_URL = "https://www.googleapis.com/pagespeedonline/v5/runPagespeed"


def get_pagespeed_data(url: str, strategy: str = "mobile"):
    """
    Отримати дані PageSpeed Insights для заданого URL і стратегії (mobile/desktop)
    """
    params = {
        "url": url,
        "key": API_KEY,
        "strategy": strategy,
        "category": "performance",
    }

    resp = requests.get(API_URL, params=params, timeout=100)
    resp.raise_for_status()
    data = resp.json()

    # Performance score (Lighthouse)
    try:
        perf_score = (
            data["lighthouseResult"]["categories"]["performance"]["score"] * 100
        )
    except KeyError:
        perf_score = None

    # Largest Contentful Paint (LCP) – у мілісекундах
    # Основний шлях: audits["largest-contentful-paint"]["numericValue"]
    try:
        lcp_ms = data["lighthouseResult"]["audits"]["largest-contentful-paint"][
            "numericValue"
        ]
    except KeyError:
        lcp_ms = None

    return perf_score, lcp_ms


def read_urls_from_file(path: str):
    urls = []
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            url = line.strip()
            if url:
                urls.append(url)
    return urls


def write_to_xlsx(results, output_path: str):
    """
    results – список словників:
    {
        "url": ...,
        "mobile_perf": ...,
        "mobile_lcp_s": ...,
        "desktop_perf": ...,
        "desktop_lcp_s": ...
    }
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "PageSpeed"

    headers = [
        "URL",
        "Mobile Performance (0-100)",
        "Mobile LCP (s)",
        "Desktop Performance (0-100)",
        "Desktop LCP (s)",
    ]
    ws.append(headers)

    for row in results:
        ws.append(
            [
                row["url"],
                row["mobile_perf"],
                row["mobile_lcp_s"],
                row["desktop_perf"],
                row["desktop_lcp_s"],
            ]
        )

    # Трохи розширимо колонки
    for col in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 25

    wb.save(output_path)


def main(input_file: str, output_file: str):
    urls = read_urls_from_file(input_file)
    results = []

    for url in urls:
        print(f"Обробляю: {url}")

        # MOBILE
        try:
            mobile_perf, mobile_lcp_ms = get_pagespeed_data(url, strategy="mobile")
        except Exception as e:
            print(f"Помилка при mobile для {url}: {e}")
            mobile_perf, mobile_lcp_ms = None, None

        # DESKTOP
        try:
            desktop_perf, desktop_lcp_ms = get_pagespeed_data(
                url, strategy="desktop"
            )
        except Exception as e:
            print(f"Помилка при desktop для {url}: {e}")
            desktop_perf, desktop_lcp_ms = None, None

        # Переводимо LCP у секунди
        mobile_lcp_s = mobile_lcp_ms / 1000 if mobile_lcp_ms is not None else None
        desktop_lcp_s = desktop_lcp_ms / 1000 if desktop_lcp_ms is not None else None

        results.append(
            {
                "url": url,
                "mobile_perf": mobile_perf,
                "mobile_lcp_s": round(mobile_lcp_s, 2) if mobile_lcp_s else None,
                "desktop_perf": desktop_perf,
                "desktop_lcp_s": round(desktop_lcp_s, 2) if desktop_lcp_s else None,
            }
        )

    write_to_xlsx(results, output_file)
    print(f"Готово! Дані записано в {output_file}")


if __name__ == "__main__":
    import sys

    if len(sys.argv) != 3:
        print("Використання: python3 pagespeed_to_xlsx.py urls.txt result.xlsx")
        sys.exit(1)

    input_file = sys.argv[1]
    output_file = sys.argv[2]
    main(input_file, output_file)