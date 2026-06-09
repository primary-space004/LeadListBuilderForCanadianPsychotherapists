"""
Scrape Registered Psychotherapists from the CRPO public register.

Usage:
    python scraper.py                  # scrape all target cities
    python scraper.py --city Ottawa    # scrape one city (for testing)
    python scraper.py --resume         # resume from checkpoint
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import time
from pathlib import Path
from urllib.parse import urljoin

import pandas as pd
from bs4 import BeautifulSoup
from playwright.sync_api import Page, TimeoutError as PlaywrightTimeoutError, sync_playwright

BASE_URL = "https://my.crpo.ca"
REGISTER_URL = f"{BASE_URL}/publicregister"

CITY_INPUT = "#ctl01_TemplateBody_WebPartManager1_gwpciQMSearchResults_ciQMSearchResults_ResultsGrid_Sheet0_Input3_TextBox1"
FIND_BUTTON = "#ctl01_TemplateBody_WebPartManager1_gwpciQMSearchResults_ciQMSearchResults_ResultsGrid_Sheet0_SubmitButton"
RESULTS_GRID = "#ctl01_TemplateBody_WebPartManager1_gwpciQMSearchResults_ciQMSearchResults_ResultsGrid_Grid1_ctl00"
PAGE_SIZE_INPUT = "#ctl01_TemplateBody_WebPartManager1_gwpciQMSearchResults_ciQMSearchResults_ResultsGrid_Grid1_ctl00_ctl03_ctl01_PageSizeComboBox_Input"

TARGET_CITIES = [
    "Ottawa",
    "Kanata",
    "Gloucester",
    "Nepean",
    "Orleans",
    "Barrhaven",
    "Manotick",
    "Rockland",
    "Embrun",
    "Casselman",
    "Kemptville",
    "Carleton Place",
    "Arnprior",
    "Perth",
    "Brockville",
    "Pembroke",
]

OUTPUT_COLUMNS = [
    "First Name",
    "Last Name",
    "Registration Number",
    "Registration Category",
    "Status",
    "Date of Initial Registration",
    "Employer Name",
    "Address",
    "City",
    "Province",
    "Postal Code",
    "Country",
    "Phone Number",
    "Email Address",
    "Search City",
    "Profile URL",
]

CHECKPOINT_FILE = Path("checkpoint.json")
CSV_OUTPUT = Path("eastern_ontario_psychotherapists.csv")
XLSX_OUTPUT = Path("eastern_ontario_psychotherapists.xlsx")


def log(message: str) -> None:
    print(message, flush=True)


def clean_text(value: str | None) -> str:
    if not value:
        return ""
    return re.sub(r"\s+", " ", value).strip()


def split_full_name(full_name: str) -> tuple[str, str]:
    parts = [part for part in full_name.split() if part]
    if not parts:
        return "", ""
    if len(parts) == 1:
        return parts[0], ""
    return " ".join(parts[:-1]), parts[-1]


def parse_profile_html(
    html: str,
    search_city: str,
    profile_url: str,
    fallback: dict[str, str] | None = None,
) -> dict[str, str]:
    soup = BeautifulSoup(html, "lxml")
    record: dict[str, str] = {col: "" for col in OUTPUT_COLUMNS}
    record["Search City"] = search_city
    record["Profile URL"] = profile_url

    if fallback:
        record["First Name"] = fallback.get("First Name", "")
        record["Last Name"] = fallback.get("Last Name", "")
        if fallback.get("Registration Number"):
            record["Registration Number"] = fallback["Registration Number"]

    for span in soup.select("span[data-propname]"):
        label = span.get("data-propname", "")
        text = clean_text(span.get_text(" ", strip=True))
        if label == "Common First Name" and text:
            record["First Name"] = text
        elif label == "Common Last Name" and text:
            record["Last Name"] = text
        elif label == "Registration Number":
            record["Registration Number"] = text
        elif label == "Registration Category":
            record["Registration Category"] = text
        elif label == "Status":
            record["Status"] = text
        elif label == "Date of Initial Registration":
            record["Date of Initial Registration"] = text
        elif label == "Email Address":
            link = span.find("a", href=True)
            record["Email Address"] = clean_text(link.get_text() if link else text)

    if not record["First Name"] and not record["Last Name"]:
        header = soup.select_one("#ctl01_TemplateBody_WebPartManager1_gwpciSDName_ciSDName_Name h3")
        if header:
            first, last = split_full_name(clean_text(header.get_text(" ", strip=True)))
            record["First Name"] = first
            record["Last Name"] = last

    business_table = soup.select_one(
        "#ctl01_TemplateBody_WebPartManager1_gwpciQMBusAddress_ciQMBusAddress_ResultsGrid_Grid1_ctl00"
    )
    if business_table:
        rows = business_table.select("tbody tr.rgRow, tbody tr.rgAltRow")
        chosen = None
        for row in rows:
            cells = [clean_text(td.get_text(" ", strip=True)) for td in row.find_all("td")]
            if len(cells) >= 8:
                if cells[2].lower() == search_city.lower():
                    chosen = cells
                    break
                if chosen is None:
                    chosen = cells
        if chosen:
            record["Employer Name"] = chosen[0]
            record["Address"] = chosen[1]
            record["City"] = chosen[2]
            record["Province"] = chosen[3]
            record["Postal Code"] = chosen[4]
            record["Country"] = chosen[5]
            record["Phone Number"] = chosen[6]
            if not record["Email Address"] and len(chosen) > 7:
                record["Email Address"] = chosen[7]

    return record


def wait_for_results(page: Page) -> None:
    page.wait_for_selector(RESULTS_GRID, timeout=60000)
    page.wait_for_timeout(1500)


def set_page_size(page: Page, size: str = "100") -> None:
    try:
        page.locator(PAGE_SIZE_INPUT).click()
        page.wait_for_timeout(500)
        option = page.locator(f".rcbList li:has-text('{size}')").first
        if option.count():
            option.click()
            page.wait_for_load_state("networkidle", timeout=60000)
            page.wait_for_timeout(1500)
            log(f"  Page size set to {size}")
    except PlaywrightTimeoutError:
        log("  Could not change page size; continuing with default.")


def get_page_numbers(page: Page) -> list[int]:
    pager_links = page.locator(".rgNumPart a").all()
    pages = []
    for link in pager_links:
        text = clean_text(link.inner_text())
        if text.isdigit():
            pages.append(int(text))
    return pages or [1]


def get_current_page(page: Page) -> int:
    current = page.locator(".rgNumPart a.rgCurrentPage span").first
    if current.count():
        text = clean_text(current.inner_text())
        if text.isdigit():
            return int(text)
    return 1


def go_to_page(page: Page, page_number: int) -> None:
    current = get_current_page(page)
    if current == page_number:
        return
    link = page.locator(f".rgNumPart a[title='Go to Page {page_number}']").first
    if link.count():
        link.click()
        page.wait_for_load_state("networkidle", timeout=60000)
        page.wait_for_timeout(1500)
        return
    while get_current_page(page) < page_number:
        nxt = page.locator("input.rgPageNext").first
        if not nxt.count() or nxt.is_disabled():
            break
        nxt.click()
        page.wait_for_load_state("networkidle", timeout=60000)
        page.wait_for_timeout(1500)


def extract_profile_entries(page: Page) -> list[dict[str, str]]:
    rows = page.locator(f"{RESULTS_GRID} tbody tr.rgRow, {RESULTS_GRID} tbody tr.rgAltRow").all()
    entries: list[dict[str, str]] = []
    for row in rows:
        cells = row.locator("td").all()
        if len(cells) < 6:
            continue
        values = [clean_text(cell.inner_text()) for cell in cells[:5]]
        link = row.locator("a[href*='Public-Register-Profile.aspx']").first
        href = link.get_attribute("href") if link.count() else None
        if not href:
            continue
        entries.append(
            {
                "Registration Number": values[0],
                "First Name": values[1],
                "Last Name": values[2],
                "Profile URL": urljoin(BASE_URL, href),
            }
        )
    return entries


def search_city(page: Page, city: str) -> None:
    page.goto(REGISTER_URL, wait_until="networkidle", timeout=60000)
    page.fill(CITY_INPUT, "")
    page.fill(CITY_INPUT, city)
    page.click(FIND_BUTTON)
    wait_for_results(page)


def collect_city_profile_urls(page: Page, city: str) -> list[dict[str, str]]:
    log(f"Searching city: {city}")
    search_city(page, city)
    set_page_size(page, "100")

    info_text = ""
    info = page.locator(".rgInfoPart").first
    if info.count():
        info_text = clean_text(info.inner_text())
    log(f"  Results: {info_text or 'unknown count'}")

    all_entries: list[dict[str, str]] = []
    seen_pages: set[int] = set()
    max_loops = 500

    for _ in range(max_loops):
        page_num = get_current_page(page)
        if page_num in seen_pages:
            break
        seen_pages.add(page_num)

        entries = extract_profile_entries(page)
        all_entries.extend(entries)
        log(f"  Page {page_num}: collected {len(entries)} profile links")

        page_numbers = get_page_numbers(page)
        next_page = None
        for candidate in sorted(page_numbers):
            if candidate > page_num:
                next_page = candidate
                break

        if next_page is None:
            nxt = page.locator("input.rgPageNext").first
            if nxt.count() and not nxt.is_disabled():
                nxt.click()
                page.wait_for_load_state("networkidle", timeout=60000)
                page.wait_for_timeout(1500)
                continue
            break

        go_to_page(page, next_page)

    unique_entries: list[dict[str, str]] = []
    seen_urls: set[str] = set()
    for entry in all_entries:
        url = entry["Profile URL"]
        if url in seen_urls:
            continue
        seen_urls.add(url)
        unique_entries.append(entry)

    log(f"  Total unique profile links for {city}: {len(unique_entries)}")
    return unique_entries


def fetch_profile(
    page: Page,
    profile_url: str,
    search_city: str,
    fallback: dict[str, str] | None = None,
) -> dict[str, str]:
    page.goto(profile_url, wait_until="networkidle", timeout=60000)
    try:
        page.wait_for_selector(
            "#ctl01_TemplateBody_WebPartManager1_gwpciQMBusAddress_ciQMBusAddress_ResultsGrid_Grid1_ctl00",
            timeout=20000,
        )
        page.wait_for_timeout(1000)
    except PlaywrightTimeoutError:
        pass
    return parse_profile_html(page.content(), search_city, profile_url, fallback=fallback)


def load_checkpoint() -> dict:
    if CHECKPOINT_FILE.exists():
        return json.loads(CHECKPOINT_FILE.read_text(encoding="utf-8"))
    return {"records": {}, "city_urls": {}}


def save_checkpoint(data: dict) -> None:
    CHECKPOINT_FILE.write_text(json.dumps(data, indent=2), encoding="utf-8")


def save_outputs(records: dict[str, dict[str, str]]) -> None:
    rows = list(records.values())
    rows.sort(key=lambda r: (r.get("Last Name", ""), r.get("First Name", "")))
    df = pd.DataFrame(rows, columns=OUTPUT_COLUMNS)
    df.to_csv(CSV_OUTPUT, index=False, encoding="utf-8-sig")
    df.to_excel(XLSX_OUTPUT, index=False)
    log(f"Saved {len(df)} records to {CSV_OUTPUT} and {XLSX_OUTPUT}")


def run(cities: list[str], resume: bool) -> None:
    checkpoint = load_checkpoint() if resume else {"records": {}, "city_urls": {}}
    records: dict[str, dict[str, str]] = checkpoint.get("records", {})
    city_urls: dict[str, list[str]] = checkpoint.get("city_urls", {})

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=True)
        page = browser.new_page()

        for city in cities:
            if city not in city_urls:
                city_urls[city] = collect_city_profile_urls(page, city)
                checkpoint["city_urls"] = city_urls
                save_checkpoint(checkpoint)

            for entry in city_urls[city]:
                profile_url = entry["Profile URL"]
                existing = next(
                    (r for r in records.values() if r.get("Profile URL") == profile_url),
                    None,
                )
                if existing:
                    if not existing.get("Search City"):
                        existing["Search City"] = city
                    continue

                try:
                    record = fetch_profile(page, profile_url, city, fallback=entry)
                    reg_num = record.get("Registration Number") or profile_url
                    if reg_num in records:
                        prior = records[reg_num]
                        prior_cities = {
                            c.strip()
                            for c in prior.get("Search City", "").split(";")
                            if c.strip()
                        }
                        prior_cities.add(city)
                        prior["Search City"] = "; ".join(sorted(prior_cities))
                    else:
                        records[reg_num] = record
                    log(
                        f"  Scraped {record.get('First Name', '')} {record.get('Last Name', '')} "
                        f"({record.get('Registration Number', 'unknown')})"
                    )
                except Exception as exc:
                    log(f"  ERROR scraping {profile_url}: {exc}")

                checkpoint["records"] = records
                save_checkpoint(checkpoint)
                time.sleep(0.5)

        browser.close()

    save_outputs(records)


def main() -> int:
    parser = argparse.ArgumentParser(description="Scrape CRPO public register.")
    parser.add_argument("--city", action="append", help="Limit scraping to one or more cities.")
    parser.add_argument("--resume", action="store_true", help="Resume from checkpoint.json.")
    args = parser.parse_args()

    cities = args.city if args.city else TARGET_CITIES
    unknown = [city for city in cities if city not in TARGET_CITIES]
    if unknown:
        log(f"Warning: cities not in default list: {', '.join(unknown)}")

    run(cities, resume=args.resume)
    return 0


if __name__ == "__main__":
    sys.exit(main())
