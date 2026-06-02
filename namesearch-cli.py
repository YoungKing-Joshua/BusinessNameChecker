#!/usr/bin/env python3
"""
RGD Business Name Scraper
Usage:
    python rgd_search.py "HIVE" --type cn
    python rgd_search.py "DIAMOND" --type sw --export csv
    python rgd_search.py "VIL HIVE LTD" --type eq --export excel

Search types:
    eq  = Exact Match
    sw  = Starts With
    ew  = Ends With
    cn  = Contains  (most results)
"""

import sys
import argparse
import requests
from bs4 import BeautifulSoup

try:
    import csv
    CSV_OK = True
except ImportError:
    CSV_OK = False

try:
    import openpyxl
    EXCEL_OK = True
except ImportError:
    EXCEL_OK = False

# ── Config ────────────────────────────────────────────────────────────────────
BASE_URL    = "https://rgdonline.gegov.gov.gh/orc-app"
SEARCH_PAGE = f"{BASE_URL}/"
SEARCH_POST = f"{BASE_URL}/search-for-name"

BROWSER_HEADERS = {
    "User-Agent":      "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/148.0.0.0 Safari/537.36",
    "Accept":          "*/*",
    "Accept-Language": "en-US,en;q=0.9",
    "Accept-Encoding": "gzip, deflate, br",
    "Connection":      "keep-alive",
    "Origin":          "https://rgdonline.gegov.gov.gh",
    "Referer":         SEARCH_PAGE,
    "Sec-Fetch-Dest":  "empty",
    "Sec-Fetch-Mode":  "cors",
    "Sec-Fetch-Site":  "same-origin",
    "sec-ch-ua":       '"Chromium";v="148", "Google Chrome";v="148", "Not/A)Brand";v="99"',
    "sec-ch-ua-mobile":   "?0",
    "sec-ch-ua-platform": '"Windows"',
}

# ── Core functions ────────────────────────────────────────────────────────────

def get_csrf_token(session: requests.Session) -> str:
    print("  [1/3] Fetching search page for CSRF token...")
    resp = session.get(SEARCH_PAGE, timeout=15)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")
    token_input = soup.find("input", {"class": "lookup-csrf-token"})
    if not token_input:
        raise RuntimeError("CSRF token not found. The site may have changed.")
    return token_input["value"]


def search(session: requests.Session, biz_name: str, search_type: str) -> list[dict]:
    token = get_csrf_token(session)

    payload = {
        "bizName":    biz_name,
        "searchType": search_type,
        "_csrf":      token,
    }

    post_headers = {
        **BROWSER_HEADERS,
        "Content-Type":   "application/x-www-form-urlencoded",
        "HX-Request":     "true",
        "HX-Target":      "search-results",
        "HX-Current-URL": SEARCH_PAGE,
        "HX-Trigger":     "saveRequest",
        "HX-Trigger-Name":"saveRequest",
        "HX-Boosted":     "true",
    }

    print(f"  [2/3] Searching for '{biz_name}' (type={search_type})...")
    resp = session.post(SEARCH_POST, data=payload, headers=post_headers, timeout=30)
    resp.raise_for_status()

    print("  [3/3] Parsing results...")
    return parse_results(resp.text)


def parse_results(html: str) -> list[dict]:
    soup = BeautifulSoup(html, "html.parser")

    no_data = soup.find(id="no-search-results")
    if no_data:
        return []

    table = soup.find("table", id="search-results-tbl") or soup.find("table")
    if not table:
        print("\n⚠  Could not find results table. Raw snippet:")
        print(html[:600])
        return []

    # Column headers from thead
    headers = [th.get_text(strip=True) for th in table.select("thead th")]

    # Every row in tbody — all results are in the DOM at once
    rows = []
    for tr in table.select("tbody tr"):
        cells = [td.get_text(strip=True) for td in tr.find_all("td")]
        if cells:
            row = dict(zip(headers, cells)) if headers else {"data": cells}
            # Also grab the biz code from the data attribute if present
            bizcode = tr.get("data-bizcode", "")
            if bizcode:
                row["Code"] = bizcode
            rows.append(row)

    return rows


# ── Display ───────────────────────────────────────────────────────────────────

def print_table(rows: list[dict]):
    if not rows:
        print("\n  No results found.")
        return

    all_keys = list(rows[0].keys())
    col_widths = {
        k: max(len(k), max(len(str(r.get(k, ""))) for r in rows))
        for k in all_keys
    }
    # Cap width at 60 chars for readability
    col_widths = {k: min(v, 60) for k, v in col_widths.items()}

    sep  = "+-" + "-+-".join("-" * col_widths[k] for k in all_keys) + "-+"
    head = "| " + " | ".join(k.ljust(col_widths[k]) for k in all_keys) + " |"

    print(f"\n  ✓ Found {len(rows)} result(s)\n")
    print(sep)
    print(head)
    print(sep)
    for row in rows:
        line = "| " + " | ".join(str(row.get(k, ""))[:col_widths[k]].ljust(col_widths[k]) for k in all_keys) + " |"
        print(line)
    print(sep)


def export_csv(rows: list[dict], filename: str):
    if not rows:
        print("  Nothing to export.")
        return
    import csv
    with open(filename, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=rows[0].keys())
        writer.writeheader()
        writer.writerows(rows)
    print(f"\n  ✓ Exported {len(rows)} rows → {filename}")


def export_excel(rows: list[dict], filename: str):
    if not EXCEL_OK:
        print("  openpyxl not installed. Run: pip install openpyxl")
        return
    if not rows:
        print("  Nothing to export.")
        return

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "RGD Results"

    headers = list(rows[0].keys())
    ws.append(headers)

    # Bold header row
    from openpyxl.styles import Font, PatternFill, Alignment
    for cell in ws[1]:
        cell.font      = Font(bold=True, color="FFFFFF")
        cell.fill      = PatternFill("solid", fgColor="8B0000")
        cell.alignment = Alignment(horizontal="center")

    for row in rows:
        ws.append([row.get(h, "") for h in headers])

    # Auto-width
    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 60)

    wb.save(filename)
    print(f"\n  ✓ Exported {len(rows)} rows → {filename}")


# ── CLI ───────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Search the RGD ORC Portal for business names from the terminal."
    )
    parser.add_argument("name", help="Business name to search for")
    parser.add_argument(
        "--type", dest="search_type", default="cn",
        choices=["eq", "sw", "ew", "cn"],
        help="eq=Exact  sw=StartsWith  ew=EndsWith  cn=Contains (default: cn)"
    )
    parser.add_argument(
        "--export", choices=["csv", "excel"],
        help="Export results to a file"
    )
    parser.add_argument(
        "--out", default=None,
        help="Output filename (default: rgd_results_<name>.csv / .xlsx)"
    )
    args = parser.parse_args()

    print(f"\n🔍 RGD Business Name Search")
    print(f"   Query : {args.name}")
    print(f"   Type  : {args.search_type}\n")

    session = requests.Session()
    session.headers.update(BROWSER_HEADERS)

    try:
        rows = search(session, args.name, args.search_type)
    except requests.exceptions.ConnectionError:
        print("\n❌ Connection failed. Check your internet / VPN.")
        sys.exit(1)
    except requests.exceptions.HTTPError as e:
        print(f"\n❌ HTTP error: {e}")
        sys.exit(1)
    except RuntimeError as e:
        print(f"\n❌ {e}")
        sys.exit(1)

    print_table(rows)

    safe_name = args.name.replace(" ", "_").replace("/", "-")

    if args.export == "csv":
        out = args.out or f"rgd_results_{safe_name}.csv"
        export_csv(rows, out)
    elif args.export == "excel":
        out = args.out or f"rgd_results_{safe_name}.xlsx"
        export_excel(rows, out)


if __name__ == "__main__":
    main()
