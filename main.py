"""Scrape Booking.com room prices for a set of properties into an Excel file.

Property URLs are read from property_urls.json (next to this script). Each URL
should contain {monday} and {friday} placeholders for the check-in/out dates.

Optional settings in property_urls.json:
    "debug_mode_on": true   -> show the browser windows
    "workers": 3            -> how many browsers to run in parallel
"""
import json
import random
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from selenium import webdriver
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

import rate_competitor

# Folder holding the .exe when built with PyInstaller, otherwise the script's folder.
# (In a --onefile build __file__ points to a temporary unpack folder.)
if getattr(sys, "frozen", False):
    SCRIPT_DIR = Path(sys.executable).resolve().parent
else:
    SCRIPT_DIR = Path(__file__).resolve().parent
CONFIG_FILE = SCRIPT_DIR / "property_urls.json"
LAYOUT_FILE = SCRIPT_DIR / "rate_competitor.json"  # optional: Edd's Rate Competitor tab
DATE_FMT = "%Y-%m-%d"
PAGE_TIMEOUT = 15             # seconds to wait for the room table
PAGE_LOAD_LIMIT = 30          # hard cap on a page load, so one slow page can't hang a worker
DEFAULT_WORKERS = 3           # parallel browsers; raise with care (more = more likely to be blocked)
DELAY_BETWEEN_PAGES = (1, 2)  # random pause per worker, to avoid hammering the site

# Reads the room table in one browser call (instead of several WebDriver calls per row).
# Takes the Genius members-only discount back off each price, and returns the
# highest-priced rate (flexible or non-refundable) for each room type.
# Tested against House of Fisher properties and nearby hotels in December 2026.
EXTRACT_ROWS_JS = r"""
const table = arguments[0];
const money = s => {
    const m = (s || '').replace(/,/g, '').match(/\d+(?:\.\d+)?/);
    return m ? parseFloat(m[0]) : null;
};
const clean = s => (s || '').replace(/\s+/g, ' ').trim();
const flagsOf = tr => {
    try { return JSON.parse(tr.getAttribute('data-fltrs') || '{}'); } catch (e) { return {}; }
};

// Flexible = free cancellation. Booking tags each rate row, e.g. {"free_cancellation": 1}
function isFlexible(tr, flags) {
    if ('free_cancellation' in flags || 'non_refundable' in flags) return flags.free_cancellation == 1;
    const cond = clean((tr.querySelector('.hprt-table-cell-conditions') || {}).innerText);
    return /free cancellation|fully refundable/i.test(cond) && !/non-refundable/i.test(cond);
}

// Total price with any Genius (members-only) discount taken back off.
function publicPrice(tr) {
    const shown = money(tr.getAttribute('data-hotel-rounded-price'));
    const lines = Array.from(tr.querySelectorAll('.prco-price-area-popover .bui-grid')).map(g => {
        const cols = g.querySelectorAll('[class*="bui-grid__column"]');
        if (cols.length < 2) return null;
        const amountText = clean(cols[cols.length - 1].textContent);
        return { label: clean(cols[0].textContent), amount: money(amountText),
                 discount: /^[-−–]/.test(amountText) };
    }).filter(l => l && l.amount !== null);
    const genius = lines.filter(l => l.discount && /genius/i.test(l.label))
                        .reduce((sum, l) => sum + l.amount, 0);
    if (!genius || shown === null) return shown;
    const base = lines.find(l => !l.discount);
    const discounts = lines.filter(l => l.discount).reduce((sum, l) => sum + l.amount, 0);
    // Use the exact breakdown when it adds up to the shown price
    const exact = base && Math.abs(base.amount - discounts - shown) <= 1;
    const price = exact ? base.amount - (discounts - genius) : shown + genius;
    return Math.round(price * 100) / 100;
}

// Room name for a Booking room id: the room link (id="room_type_id_<id>") carries it
function roomName(roomId) {
    const a = roomId && document.getElementById('room_type_id_' + roomId);
    return a ? clean(a.getAttribute('data-room-name') || a.textContent) : '';
}

// Highest-priced rate for each room type, in page order.
// Rows are grouped by room id (start of data-block-id), so a rate row is never
// filed under the wrong room even when a row has no room name of its own.
const best = new Map();
const names = new Map();
let lastKey = '';
for (const tr of table.querySelectorAll('.e2e-hprt-table-row')) {
    const roomId = (tr.getAttribute('data-block-id') || '').split('_')[0];
    const link = tr.querySelector('.hprt-roomtype-icon-link');
    const linkName = link ? clean(link.textContent) : '';
    const key = roomId || linkName || lastKey;
    lastKey = key;
    if (!names.get(key)) names.set(key, roomName(roomId) || linkName);
    const flags = flagsOf(tr);
    const rate = isFlexible(tr, flags) ? 'Flexible' : 'Non-refundable';
    const price = publicPrice(tr);
    const breakfast = flags.breakfast_included == 1 ? 'Included' : 'Not included';
    const current = best.get(key);
    if (!current || (price !== null && (current[0] === null || price > current[0]))) {
        best.set(key, [price, rate, breakfast]);
    }
}
return { total_rows: table.querySelectorAll('.e2e-hprt-table-row').length,
         rooms: Array.from(best, ([key, v]) => [names.get(key) || ('Unnamed room ' + key), ...v]) };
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
COLUMNS = ["Property Title", "Room Type", "Price", "Rate", "Breakfast", "Status", "Link"]


def make_row(title, url, room_type="", price=None, status="OK", rate="", breakfast=""):
    return {
        "Property Title": title,
        "Room Type": room_type,
        "Price": price,
        "Rate": rate,
        "Breakfast": breakfast,
        "Status": status,
        "Link": url,
    }


def extract_room_details(driver, title, url):
    """Return the highest-priced (non-Genius) rate for each room type on a property page."""
    try:
        # Remember the current page so we can tell when the new one has replaced it.
        # Without this, a fast check can read the previous property's room table.
        try:
            old_page = driver.find_element(By.TAG_NAME, "html")
        except WebDriverException:
            old_page = None
        driver.get(url)
        if old_page is not None:
            try:
                WebDriverWait(driver, PAGE_LOAD_LIMIT).until(EC.staleness_of(old_page))
            except TimeoutException:
                return [make_row(title, url, status="Page did not load")]
        table = WebDriverWait(driver, PAGE_TIMEOUT).until(
            EC.presence_of_element_located((By.ID, "hprt-table"))
        )
        raw = driver.execute_script(EXTRACT_ROWS_JS, table)
    except TimeoutException:
        return [make_row(title, url, status="No availability")]
    except WebDriverException as e:
        return [make_row(title, url, status=f"Page error: {type(e).__name__}")]

    if not raw["total_rows"]:
        return [make_row(title, url, status="Room table found but no rows read - page layout may have changed")]
    return [make_row(title, url, room_type, price, rate=rate, breakfast=breakfast)
            for room_type, price, rate, breakfast in raw["rooms"]]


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


def build_workbook(rows, start: date, end: date, layout=None):
    """Workbook with the raw scrape on 'Data' and, if a layout is given, Edd's 'Rate Competitor' tab."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    for line in dataframe_to_rows(pd.DataFrame(rows, columns=COLUMNS), index=False, header=True):
        ws.append(line)
    ws.freeze_panes = "A2"
    for col, width in zip("ABCDEFG", (40, 45, 11, 15, 13, 30, 20)):
        ws.column_dimensions[col].width = width

    if layout is not None:
        warnings = rate_competitor.add_rate_competitor_sheet(wb, rows, layout, start, end)
        if warnings:
            print(f"Rate Competitor: {len(warnings)} price(s) not found (shown as grey cells):")
            for w in warnings:
                print(f"  - {w}")
    return wb


def save_excel(rows, output_file: Path, start: date, end: date):
    layout = rate_competitor.load_layout(LAYOUT_FILE)
    if layout is None:
        print(f"({LAYOUT_FILE.name} not found - skipping the Rate Competitor tab)")
    wb = build_workbook(rows, start, end, layout)
    try:
        wb.save(output_file)
    except PermissionError:
        # Usually means the file is open in Excel
        output_file = output_file.with_name(f"{output_file.stem}_{datetime.now():%H%M%S}.xlsx")
        wb.save(output_file)
    print(f"Wrote {len(rows)} rows to {output_file}")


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
        save_excel(all_rows, output_file, start, end)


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
    layout = {"areas": [{"name": "Test", "hof": [{"label": "H", "short": "H", "property": "H", "rooms": {"Studio": ["Studio"]}}],
                         "groups": [{"room": "Studio", "competitors": [
                             {"label": "C", "room_label": "Studio", "property": "C", "rooms": ["Studio"]},
                             {"label": "Missing", "room_label": "Studio", "property": None, "rooms": ["Studio"]}]}]}]}
    rows = [make_row("H", "u", "Studio", 400.0), make_row("C", "u", "Studio", 380.0)]
    build_workbook(rows, date.today(), date.today(), layout).save(io.BytesIO())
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
