"""Scrape Booking.com room prices for a set of properties into an Excel file.

Property URLs are read from property_urls.json (next to this script). Each URL
should contain {monday} and {friday} placeholders for the check-in/out dates.

Optional settings in property_urls.json:
    "debug_mode_on": true   -> show the browser windows
    "workers": 3            -> how many browsers to run in parallel
"""
import json
import random
import re
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd
from selenium import webdriver
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

# Folder holding the .exe when built with PyInstaller, otherwise the script's folder.
# (In a --onefile build __file__ points to a temporary unpack folder.)
if getattr(sys, "frozen", False):
    SCRIPT_DIR = Path(sys.executable).resolve().parent
else:
    SCRIPT_DIR = Path(__file__).resolve().parent
CONFIG_FILE = SCRIPT_DIR / "property_urls.json"
DATE_FMT = "%Y-%m-%d"
PAGE_TIMEOUT = 15             # seconds to wait for the room table
PAGE_LOAD_LIMIT = 30          # hard cap on a page load, so one slow page can't hang a worker
DEFAULT_WORKERS = 3           # parallel browsers; raise with care (more = more likely to be blocked)
DELAY_BETWEEN_PAGES = (1, 2)  # random pause per worker, to avoid hammering the site

# Reads the table in one browser call instead of 2-3 WebDriver calls per row.
# The room-type cell spans several rows (one per rate option) and only the first
# row of each room has it. Only those first rows are kept: one price per room type.
EXTRACT_ROWS_JS = """
const rows = arguments[0].querySelectorAll('.e2e-hprt-table-row');
const result = [];
for (const tr of rows) {
    const link = tr.querySelector('.hprt-roomtype-icon-link');
    if (!link) continue;  // extra rate option for the room above - skip
    const roomType = link.textContent.replace(/\\s+/g, ' ').trim();
    result.push([roomType, tr.getAttribute('data-hotel-rounded-price')]);
}
return result;
"""


# ---------------------------------------------------------------- dates
def upcoming_monday() -> date:
    """Next Monday (today, if today is a Monday)."""
    today = date.today()
    return today + timedelta(days=(7 - today.weekday()) % 7)


def ask_date(prompt: str, default: date) -> date:
    """Prompt for a date, returning the default if Enter is pressed."""
    while True:
        raw = input(f"{prompt} [{default:%Y-%m-%d}]: ").strip()
        if not raw:
            return default
        try:
            return datetime.strptime(raw, DATE_FMT).date()
        except ValueError:
            print("  Invalid date - please use YYYY-MM-DD.")


def get_dates() -> tuple[date, date]:
    while True:
        start = ask_date("Check-in date (Monday)", upcoming_monday())
        # Default check-out follows whatever check-in was chosen
        end = ask_date("Check-out date (Friday)", start + timedelta(days=4))
        if end <= start:
            print("  Check-out must be after check-in. Try again.\n")
            continue
        if start.weekday() != 0 or end.weekday() != 4:
            print(f"  Note: {start:%A} to {end:%A}, not Monday to Friday.")
        return start, end


# ---------------------------------------------------------------- scraping
def to_number(value):
    """Turn a price string like '1,234' or '£450' into a float (None if blank)."""
    if not value:
        return None
    cleaned = re.sub(r"[^\d.]", "", value)
    return float(cleaned) if cleaned else None


def make_row(title, url, room_type="", price=None, status="OK"):
    return {
        "Property Title": title,
        "Room Type": room_type,
        "Price": price,
        "Status": status,
        "Link": url,
    }


def extract_room_details(driver, title, url):
    """Return one row per rate option on a Booking.com property page."""
    try:
        driver.get(url)
        table = WebDriverWait(driver, PAGE_TIMEOUT).until(
            EC.presence_of_element_located((By.ID, "hprt-table"))
        )
        raw_rows = driver.execute_script(EXTRACT_ROWS_JS, table)
    except TimeoutException:
        return [make_row(title, url, status="No availability")]
    except WebDriverException as e:
        return [make_row(title, url, status=f"Page error: {type(e).__name__}")]

    rows = [make_row(title, url, room_type, to_number(price)) for room_type, price in raw_rows]
    if not rows:
        rows.append(make_row(title, url, status="Room table found but no rows read - page layout may have changed"))
    return rows


def build_driver(debug: bool):
    options = webdriver.FirefoxOptions()
    if not debug:
        options.add_argument("--headless")
    # Don't wait for images, ads and trackers: return once the HTML is parsed.
    # The WebDriverWait for the room table covers the rest.
    options.page_load_strategy = "eager"
    options.set_preference("permissions.default.image", 2)          # no images
    options.set_preference("media.autoplay.default", 5)             # no video/audio
    options.set_preference("browser.cache.disk.enable", True)
    driver = webdriver.Firefox(options=options)
    driver.set_page_load_timeout(PAGE_LOAD_LIMIT)
    return driver


def save_excel(rows, output_file: Path):
    df = pd.DataFrame(rows, columns=["Property Title", "Room Type", "Price", "Status", "Link"])
    try:
        df.to_excel(output_file, index=False)
    except PermissionError:
        # Usually means the file is open in Excel
        output_file = output_file.with_name(f"{output_file.stem}_{datetime.now():%H%M%S}.xlsx")
        df.to_excel(output_file, index=False)
    print(f"Wrote {len(df)} rows to {output_file}")


def run_worker(jobs, debug, stop, total, counter, lock):
    """Process a share of the properties in one browser. Returns {index: rows}."""
    results = {}
    driver = build_driver(debug)
    try:
        for index, title, url in jobs:
            if stop.is_set():
                break
            with lock:
                counter[0] += 1
                print(f"[{counter[0]}/{total}] {title}")
            results[index] = extract_room_details(driver, title, url)
            time.sleep(random.uniform(*DELAY_BETWEEN_PAGES))
    except Exception as e:  # keep whatever this worker collected
        print(f"Worker stopped early: {type(e).__name__}: {e}")
    finally:
        driver.quit()
    return results


def scrape_to_excel(config, output_file: Path, start: date, end: date):
    properties = list(config.get("property_urls", {}).items())
    debug = config.get("debug_mode_on", False)

    results = {}  # index -> rows, so the output keeps the JSON order
    jobs = []
    for i, (title, url) in enumerate(properties):
        if not url:
            results[i] = [make_row(title, "", status="PROPERTY NO LONGER AVAILABLE / VALID")]
        else:
            jobs.append((i, title, url.format(monday=start.isoformat(), friday=end.isoformat())))

    workers = max(1, min(int(config.get("workers", DEFAULT_WORKERS)), len(jobs) or 1))
    # Deal the jobs out round-robin so each browser gets a similar share
    shares = [jobs[w::workers] for w in range(workers)]

    stop = threading.Event()
    lock = threading.Lock()
    counter = [0]
    print(f"Checking {len(jobs)} properties with {workers} browser(s)...\n")

    with ThreadPoolExecutor(max_workers=workers) as pool:
        futures = [pool.submit(run_worker, share, debug, stop, len(jobs), counter, lock)
                   for share in shares]
        try:
            for f in futures:
                while not f.done():          # short waits keep Ctrl+C responsive
                    time.sleep(0.2)
                results.update(f.result())
        except KeyboardInterrupt:
            print("\nInterrupted - finishing current pages and saving what was collected...")
            stop.set()
            for f in futures:
                results.update(f.result())

    all_rows = [row for i in sorted(results) for row in results[i]]
    if all_rows:
        save_excel(all_rows, output_file)


def main():
    if not CONFIG_FILE.exists():
        print(f"Can't find {CONFIG_FILE.name} - put it in the same folder as this program:\n  {SCRIPT_DIR}")
        return
    with open(CONFIG_FILE, encoding="utf-8") as f:
        config = json.load(f)

    start, end = get_dates()
    print(f"Searching {start} to {end}\n")

    output_file = SCRIPT_DIR / f"booking_data_{start}_{end}.xlsx"
    t0 = time.perf_counter()
    scrape_to_excel(config, output_file, start, end)
    print(f"Done in {time.perf_counter() - t0:.0f}s")


def self_test():
    """Touch every lazily-loaded dependency, so a bad build fails in CI, not for the user."""
    import io
    webdriver.FirefoxOptions()
    _ = webdriver.Firefox
    pd.DataFrame({"a": [1]}).to_excel(io.BytesIO(), index=False)
    print("Self-test passed")


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        self_test()
        sys.exit(0)
    try:
        main()
    except Exception as e:
        print(f"\nError: {type(e).__name__}: {e}")
    finally:
        # Keep the console open when the .exe is double-clicked
        if getattr(sys, "frozen", False):
            input("\nPress Enter to close...")
