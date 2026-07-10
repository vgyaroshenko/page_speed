import os
import requests
from urllib.parse import urlparse
from datetime import datetime
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

load_dotenv()

API_KEY = os.environ.get("PAGESPEED_API_KEY")
API_URL = "https://www.googleapis.com/pagespeedonline/v5/runPagespeed"


def get_pagespeed_data(url: str, strategy: str = "mobile"):
    """
    Отримати дані PageSpeed Insights для заданого URL і стратегії (mobile/desktop).
    Повертає словник з основними метриками.
    """
    params = {
        "url": url,
        "key": API_KEY,
        "strategy": strategy,
        "category": "performance",
    }

    resp = requests.get(API_URL, params=params, timeout=60)

    if resp.status_code != 200:
        # Лог помилки від PageSpeed, щоб було зрозуміло, що не так з URL
        print(f"PageSpeed error for {url} [{strategy}]: {resp.status_code}")
        try:
            print(resp.json())
        except Exception:
            print(resp.text)
        resp.raise_for_status()

    data = resp.json()
    lighthouse = data.get("lighthouseResult", {})
    categories = lighthouse.get("categories", {})
    audits = lighthouse.get("audits", {})

    def get_audit_numeric(audit_id):
        try:
            return audits[audit_id]["numericValue"]
        except KeyError:
            return None

    # Performance score (Lighthouse 0–100)
    try:
        perf_score = categories["performance"]["score"] * 100
        # округлюємо до цілого, щоб не було хвоста
        perf_score = int(round(perf_score))
    except KeyError:
        perf_score = None

    metrics = {
        "perf": perf_score,
        "lcp_ms": get_audit_numeric("largest-contentful-paint"),
        "cls": get_audit_numeric("cumulative-layout-shift"),
        "inp_ms": get_audit_numeric("interaction-to-next-paint"),
        "fcp_ms": get_audit_numeric("first-contentful-paint"),
        "speed_index_ms": get_audit_numeric("speed-index"),
        "tbt_ms": get_audit_numeric("total-blocking-time"),
    }

    return metrics


def read_urls_from_file(path: str):
    urls = []
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            url = line.strip()
            if url:
                urls.append(url)
    return urls


def get_domain_from_url(url: str) -> str:
    """
    Повертає домен з URL (без схеми і шляху), наприклад:
    https://stage.gost.myapp.com.ua/category -> stage.gost.myapp.com.ua
    """
    parsed = urlparse(url)
    return parsed.netloc or parsed.path  # на випадок, якщо схеми немає


def build_output_filename(urls):
    """
    Формує ім'я файлу результатів у форматі:
    <домен>_<YYYYMMDD>.xlsx
    Домен беремо з першого URL у списку.
    """
    if not urls:
        raise ValueError("Список URL порожній, нема з чого формувати ім'я файлу.")

    domain = get_domain_from_url(urls[0])
    date_str = datetime.now().strftime("%Y%m%d")
    filename = f"{domain}_{date_str}.xlsx"
    return filename


def build_improvement_summary(
    mobile_perf,
    desktop_perf,
    mobile_lcp_s,
    desktop_lcp_s,
    mobile_cls,
    desktop_cls,
    mobile_inp_ms,
    desktop_inp_ms,
    mobile_fcp_s,
    desktop_fcp_s,
    mobile_speed_index_s,
    desktop_speed_index_s,
    mobile_tbt_ms,
    desktop_tbt_ms,
):
    """
    Формує структуроване резюме по всім відстежуваним полям:
    - фактичне значення
    - текст (чи треба покращення)
    - очікуване значення
    """
    metrics_exist = any(
        v is not None
        for v in [
            mobile_perf,
            desktop_perf,
            mobile_lcp_s,
            desktop_lcp_s,
            mobile_cls,
            desktop_cls,
            mobile_inp_ms,
            desktop_inp_ms,
            mobile_fcp_s,
            desktop_fcp_s,
            mobile_speed_index_s,
            desktop_speed_index_s,
            mobile_tbt_ms,
            desktop_tbt_ms,
        ]
    )
    if not metrics_exist:
        return "No PageSpeed data. Unable to evaluate metrics."

    lines = []

    # Класифікація метрик (OK / needs improvement / poor)
    def classify_perf(score):
        if score is None:
            return "no data", "expected ≥ 90"
        if score >= 90:
            return "OK, no improvement needed", "expected ≥ 90"
        if score >= 50:
            return "needs improvement", "expected ≥ 90"
        return "poor, improvement required", "expected ≥ 90"

    def classify_lcp(val):
        if val is None:
            return "no data", "expected ≤ 2.5 s"
        if val <= 2.5:
            return "OK, no improvement needed", "expected ≤ 2.5 s"
        if val <= 4.0:
            return "needs improvement", "expected ≤ 2.5 s"
        return "poor, improvement required", "expected ≤ 2.5 s"

    def classify_cls(val):
        if val is None:
            return "no data", "expected ≤ 0.1"
        if val <= 0.1:
            return "OK, no improvement needed", "expected ≤ 0.1"
        if val <= 0.25:
            return "needs improvement", "expected ≤ 0.1"
        return "poor, improvement required", "expected ≤ 0.1"

    def classify_inp(val):
        if val is None:
            return "no data", "expected ≤ 200 ms"
        if val <= 200:
            return "OK, no improvement needed", "expected ≤ 200 ms"
        if val <= 500:
            return "needs improvement", "expected ≤ 200 ms"
        return "poor, improvement required", "expected ≤ 200 ms"

    def classify_fcp(val):
        # на базі Lighthouse: good ≤ 1.8s, NI ≤ 3.0s
        if val is None:
            return "no data", "expected ≤ 1.8 s"
        if val <= 1.8:
            return "OK, no improvement needed", "expected ≤ 1.8 s"
        if val <= 3.0:
            return "needs improvement", "expected ≤ 1.8 s"
        return "poor, improvement required", "expected ≤ 1.8 s"

    def classify_speed_index(val):
        # good ≤ 3.4s, NI ≤ 5.8s
        if val is None:
            return "no data", "expected ≤ 3.4 s"
        if val <= 3.4:
            return "OK, no improvement needed", "expected ≤ 3.4 s"
        if val <= 5.8:
            return "needs improvement", "expected ≤ 3.4 s"
        return "poor, improvement required", "expected ≤ 3.4 s"

    def classify_tbt(val):
        if val is None:
            return "no data", "expected ≤ 200 ms"
        if val <= 200:
            return "OK, no improvement needed", "expected ≤ 200 ms"
        if val <= 600:
            return "needs improvement", "expected ≤ 200 ms"
        return "poor, improvement required", "expected ≤ 200 ms"

    # Форматування значень (макс 3 знаки після коми)
    def fmt(val, unit=""):
        if val is None:
            return "n/a"
        if isinstance(val, float):
            val = round(val, 3)
        if unit == "s":
            return f"{val:.3f} s"
        if unit == "ms":
            # для ms залишимо без десяткових, бо там і так великі числа
            return f"{int(round(val))} ms"
        if isinstance(val, float):
            return f"{val:.3f}"
        return f"{val}"

    # --- Performance ---
    status, expected = classify_perf(mobile_perf)
    lines.append(
        f"Mobile Performance: {fmt(mobile_perf)} – {status} ({expected})"
    )

    status, expected = classify_perf(desktop_perf)
    lines.append(
        f"Desktop Performance: {fmt(desktop_perf)} – {status} ({expected})"
    )

    # --- LCP ---
    status, expected = classify_lcp(mobile_lcp_s)
    lines.append(
        f"Mobile LCP: {fmt(mobile_lcp_s, 's')} – {status} ({expected})"
    )

    status, expected = classify_lcp(desktop_lcp_s)
    lines.append(
        f"Desktop LCP: {fmt(desktop_lcp_s, 's')} – {status} ({expected})"
    )

    # --- CLS ---
    status, expected = classify_cls(mobile_cls)
    lines.append(
        f"Mobile CLS: {fmt(mobile_cls)} – {status} ({expected})"
    )

    status, expected = classify_cls(desktop_cls)
    lines.append(
        f"Desktop CLS: {fmt(desktop_cls)} – {status} ({expected})"
    )

    # --- INP ---
    status, expected = classify_inp(mobile_inp_ms)
    lines.append(
        f"Mobile INP: {fmt(mobile_inp_ms, 'ms')} – {status} ({expected})"
    )

    status, expected = classify_inp(desktop_inp_ms)
    lines.append(
        f"Desktop INP: {fmt(desktop_inp_ms, 'ms')} – {status} ({expected})"
    )

    # --- FCP ---
    status, expected = classify_fcp(mobile_fcp_s)
    lines.append(
        f"Mobile FCP: {fmt(mobile_fcp_s, 's')} – {status} ({expected})"
    )

    status, expected = classify_fcp(desktop_fcp_s)
    lines.append(
        f"Desktop FCP: {fmt(desktop_fcp_s, 's')} – {status} ({expected})"
    )

    # --- Speed Index ---
    status, expected = classify_speed_index(mobile_speed_index_s)
    lines.append(
        f"Mobile Speed Index: {fmt(mobile_speed_index_s, 's')} – {status} ({expected})"
    )

    status, expected = classify_speed_index(desktop_speed_index_s)
    lines.append(
        f"Desktop Speed Index: {fmt(desktop_speed_index_s, 's')} – {status} ({expected})"
    )

    # --- TBT ---
    status, expected = classify_tbt(mobile_tbt_ms)
    lines.append(
        f"Mobile TBT: {fmt(mobile_tbt_ms, 'ms')} – {status} ({expected})"
    )

    status, expected = classify_tbt(desktop_tbt_ms)
    lines.append(
        f"Desktop TBT: {fmt(desktop_tbt_ms, 'ms')} – {status} ({expected})"
    )

    # Розділяємо рядки переносом — Excel покаже їх як multi-line cell
    return "\n".join(lines)


def write_to_xlsx(results, output_path: str):
    """
    results – список словників:
    {
        "url": ...,
        "mobile_perf": ...,
        "mobile_lcp_s": ...,
        "mobile_cls": ...,
        "mobile_inp_ms": ...,
        "mobile_fcp_s": ...,
        "mobile_speed_index_s": ...,
        "mobile_tbt_ms": ...,
        "desktop_perf": ...,
        "desktop_lcp_s": ...,
        "desktop_cls": ...,
        "desktop_inp_ms": ...,
        "desktop_fcp_s": ...,
        "desktop_speed_index_s": ...,
        "desktop_tbt_ms": ...,
        "summary": ...,
    }
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "PageSpeed"

    headers = [
        "URL",
        "Mobile Performance (0-100)",
        "Mobile LCP (s)",
        "Mobile CLS",
        "Mobile INP (ms)",
        "Mobile FCP (s)",
        "Mobile Speed Index (s)",
        "Mobile TBT (ms)",
        "Desktop Performance (0-100)",
        "Desktop LCP (s)",
        "Desktop CLS",
        "Desktop INP (ms)",
        "Desktop FCP (s)",
        "Desktop Speed Index (s)",
        "Desktop TBT (ms)",
        "Improvement Summary",
    ]
    ws.append(headers)

    for row in results:
        ws.append(
            [
                row["url"],
                row["mobile_perf"],
                row["mobile_lcp_s"],
                row["mobile_cls"],
                row["mobile_inp_ms"],
                row["mobile_fcp_s"],
                row["mobile_speed_index_s"],
                row["mobile_tbt_ms"],
                row["desktop_perf"],
                row["desktop_lcp_s"],
                row["desktop_cls"],
                row["desktop_inp_ms"],
                row["desktop_fcp_s"],
                row["desktop_speed_index_s"],
                row["desktop_tbt_ms"],
                row["summary"],
            ]
        )

    # Розширимо колонки
    for col in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 30

    wb.save(output_path)


def main(input_file: str):
    urls = read_urls_from_file(input_file)
    if not urls:
        print("Файл з URL порожній, нема що обробляти.")
        return

    output_file = build_output_filename(urls)
    print(f"Результати будуть збережені у файл: {output_file}")

    results = []

    for url in urls:
        print(f"Обробляю: {url}")

        # MOBILE
        try:
            mobile = get_pagespeed_data(url, strategy="mobile")
        except Exception as e:
            print(f"Помилка при mobile для {url}: {e}")
            mobile = {
                "perf": None,
                "lcp_ms": None,
                "cls": None,
                "inp_ms": None,
                "fcp_ms": None,
                "speed_index_ms": None,
                "tbt_ms": None,
            }

        # DESKTOP
        try:
            desktop = get_pagespeed_data(url, strategy="desktop")
        except Exception as e:
            print(f"Помилка при desktop для {url}: {e}")
            desktop = {
                "perf": None,
                "lcp_ms": None,
                "cls": None,
                "inp_ms": None,
                "fcp_ms": None,
                "speed_index_ms": None,
                "tbt_ms": None,
            }

        # Переводимо необхідні значення в секунди / округлюємо
        def ms_to_s(val):
            return val / 1000.0 if val is not None else None

        def round3(val):
            if val is None:
                return None
            return round(val, 3)

        mobile_perf = mobile.get("perf")
        desktop_perf = desktop.get("perf")

        mobile_lcp_s = round3(ms_to_s(mobile.get("lcp_ms")))
        desktop_lcp_s = round3(ms_to_s(desktop.get("lcp_ms")))

        mobile_cls = round3(mobile.get("cls"))
        desktop_cls = round3(desktop.get("cls"))

        mobile_inp_ms = mobile.get("inp_ms")
        desktop_inp_ms = desktop.get("inp_ms")

        mobile_fcp_s = round3(ms_to_s(mobile.get("fcp_ms")))
        desktop_fcp_s = round3(ms_to_s(desktop.get("fcp_ms")))

        mobile_speed_index_s = round3(ms_to_s(mobile.get("speed_index_ms")))
        desktop_speed_index_s = round3(ms_to_s(desktop.get("speed_index_ms")))

        mobile_tbt_ms = mobile.get("tbt_ms")
        desktop_tbt_ms = desktop.get("tbt_ms")

        # округлюємо ms до цілих, щоб не було дробової "каші"
        if mobile_inp_ms is not None:
            mobile_inp_ms = int(round(mobile_inp_ms))
        if desktop_inp_ms is not None:
            desktop_inp_ms = int(round(desktop_inp_ms))

        if mobile_tbt_ms is not None:
            mobile_tbt_ms = int(round(mobile_tbt_ms))
        if desktop_tbt_ms is not None:
            desktop_tbt_ms = int(round(desktop_tbt_ms))

        summary = build_improvement_summary(
            mobile_perf,
            desktop_perf,
            mobile_lcp_s,
            desktop_lcp_s,
            mobile_cls,
            desktop_cls,
            mobile_inp_ms,
            desktop_inp_ms,
            mobile_fcp_s,
            desktop_fcp_s,
            mobile_speed_index_s,
            desktop_speed_index_s,
            mobile_tbt_ms,
            desktop_tbt_ms,
        )

        results.append(
            {
                "url": url,
                "mobile_perf": mobile_perf,
                "mobile_lcp_s": mobile_lcp_s,
                "mobile_cls": mobile_cls,
                "mobile_inp_ms": mobile_inp_ms,
                "mobile_fcp_s": mobile_fcp_s,
                "mobile_speed_index_s": mobile_speed_index_s,
                "mobile_tbt_ms": mobile_tbt_ms,
                "desktop_perf": desktop_perf,
                "desktop_lcp_s": desktop_lcp_s,
                "desktop_cls": desktop_cls,
                "desktop_inp_ms": desktop_inp_ms,
                "desktop_fcp_s": desktop_fcp_s,
                "desktop_speed_index_s": desktop_speed_index_s,
                "desktop_tbt_ms": desktop_tbt_ms,
                "summary": summary,
            }
        )

    write_to_xlsx(results, output_file)
    print(f"Готово! Дані записано в {output_file}")


if __name__ == "__main__":
    import sys

    if len(sys.argv) != 2:
        print("Використання: python3 pagespeed_to_xlsx.py urls.txt")
        sys.exit(1)

    if not API_KEY:
        print("Помилка: не задано змінну середовища PAGESPEED_API_KEY.")
        print("Встанови її перед запуском, наприклад: export PAGESPEED_API_KEY=твій_ключ")
        sys.exit(1)

    input_file = sys.argv[1]
    main(input_file)