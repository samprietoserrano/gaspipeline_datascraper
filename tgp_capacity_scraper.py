"""
Tennessee Gas Pipeline Capacity Scraper
===================================
Scrapes Point Capacity and Segment Capacity for the past N days
using "BEST AVAILABLE" cycle, storing results in a local SQLite DB.

Requirements:
    pip install selenium webdriver-manager pandas openpyxl

Usage:
    python tgp_capacity_scraper.py
"""

import os
import sqlite3
import time
import logging
import pandas as pd
from datetime import date, timedelta

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from webdriver_manager.chrome import ChromeDriverManager

# ── Configuration ─────────────────────────────────────────────────────────────

DB_PATH      = "best_available_capacity.db"
DAYS_BACK    = 7  # how many past days to scrape, including today
DOWNLOAD_DIR = "downloads_landing_dir"
os.makedirs(DOWNLOAD_DIR, exist_ok=True)

URLS = {
    "point":   "https://pipeline2.kindermorgan.com/Capacity/OpAvailPoint.aspx?code=TGP",
    "segment": "https://pipeline2.kindermorgan.com/Capacity/OpAvailSegment.aspx?code=TGP",
}

# Exact column names from the Excel files (row 3, 0-indexed)
POINT_COLS = [
    "Loc", "Loc Name", "Loc Zn", "Loc (Segment)",
    "Design Capacity", "Operating Capacity", "Total Scheduled Quantity",
    "Operationally Available Capacity", "IT", "Flow Ind", "All Qty Avail", "Qty Reason"
]
SEGMENT_COLS = [
    "Loc (Segment)", "Loc Name (Segment)", "Loc Zn",
    "Design Capacity", "Operating Capacity", "Total Scheduled Quantity",
    "Operationally Available Capacity", "IT", "Flow Ind", "All Qty Avail", "Qty Reason"
]
META_COLS = [
    "TSP", "TSP Name", "Eff Gas Day/Eff Time", "CycleDesc",
    "Loc Purp Desc", "Meas Basis Desc", "Post Date/Post Time", "Loc/QTI Desc"
]

# Sanitized versions for SQLite (must match order above)
POINT_COLS_DB = [
    "Loc", "Loc_Name", "Loc_Zn", "Loc_Segment",
    "Design_Capacity", "Operating_Capacity", "Total_Scheduled_Quantity",
    "Operationally_Available_Capacity", "IT", "Flow_Ind", "All_Qty_Avail", "Qty_Reason"
]
SEGMENT_COLS_DB = [
    "Loc_Segment", "Loc_Name_Segment", "Loc_Zn",
    "Design_Capacity", "Operating_Capacity", "Total_Scheduled_Quantity",
    "Operationally_Available_Capacity", "IT", "Flow_Ind", "All_Qty_Avail", "Qty_Reason"
]
META_COLS_DB = [
    "TSP", "TSP_Name", "Eff_Gas_Day_Eff_Time", "CycleDesc",
    "Loc_Purp_Desc", "Meas_Basis_Desc", "Post_Date_Post_Time", "Loc_QTI_Desc"
]

DATE_VISIBLE_INPUT_XPATH = "//input[contains(@class,'igte_NautilusEditInContainer')]"
CYCLE_DISPLAY_XPATH      = "//input[@mkr='Input' and contains(@class,'igdd_NautilusValueDisplay')]"
CYCLE_BTN_XPATH          = "//td[@mkr='Button' and contains(@class,'igdd_NautilusDropDownButton')]"
RETRIEVE_BTN_ID          = "WebSplitter1_tmpl1_ContentPlaceHolder1_HeaderBTN1_btnRetrieve"
DOWNLOAD_BTN_ID          = "WebSplitter1_tmpl1_ContentPlaceHolder1_HeaderBTN1_btnDownload"

PAGE_WAIT  = 15
SHORT_WAIT = 2

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)


# ── Database ───────────────────────────────────────────────────────────────────

def get_connection():
    return sqlite3.connect(DB_PATH)


def create_tables(conn):
    # All data from both point and segment across all dates in one table.
    # The data itself has Loc_QTI_Desc to differentiate point vs segment.
    conn.execute("""
        CREATE TABLE IF NOT EXISTS capacities (
            id       INTEGER PRIMARY KEY AUTOINCREMENT,
            scrape_log_id   INTEGER,
            scrape_date     TEXT NOT NULL,
            eff_gas_day     TEXT NOT NULL,
            -- metadata cols (8) --
            TSP                     INTEGER,
            TSP_Name                TEXT,
            Eff_Gas_Day_Eff_Time    TEXT,
            CycleDesc               TEXT,
            Loc_Purp_Desc           TEXT,
            Meas_Basis_Desc         TEXT,
            Post_Date_Post_Time     TEXT,
            Loc_QTI_Desc            TEXT,
            -- point-only cols (2) --
            Loc                     TEXT,
            Loc_Name                TEXT,
            -- segment-only cols (1) --
            Loc_Name_Segment        TEXT,
            -- shared data cols (10) --
            Loc_Segment             INTEGER,
            Loc_Zn                  INTEGER,
            Design_Capacity         INTEGER,
            Operating_Capacity      INTEGER,
            Total_Scheduled_Quantity        INTEGER,
            Operationally_Available_Capacity INTEGER,
            IT                      TEXT,
            Flow_Ind                TEXT,
            All_Qty_Avail           TEXT,
            Qty_Reason              TEXT
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS scrape_log (
            scrape_log_id     INTEGER PRIMARY KEY AUTOINCREMENT,
            capacity_type TEXT,
            eff_gas_day   TEXT,
            rows_saved    INTEGER,
            status        TEXT,
            scraped_at    TEXT DEFAULT (datetime('now'))
        )
    """)
    conn.commit()


def save_dataframe(conn, df: pd.DataFrame, gas_day: str, scrape_log_id: int):
    """Insert df rows into the capacities table, deleting any prior rows for
    the same eff_gas_day + scrape_date + capacity_type combination to allow re-runs."""
    if df.empty:
        return 0

    scrape_date = df["scrape_date"].iloc[0] if "scrape_date" in df.columns else ""
    capacity_type = df["Loc_QTI_Desc"].iloc[0] if "Loc_QTI_Desc" in df.columns else ""
    conn.execute(
        'DELETE FROM capacities WHERE eff_gas_day = ? AND scrape_date = ? AND Loc_QTI_Desc = ?',
        (gas_day, scrape_date, capacity_type)
    )

    # Get the actual columns in the capacities table
    table_cols = [
        row[1] for row in conn.execute("PRAGMA table_info(capacities)").fetchall()
    ]
    # Only keep df columns that exist in the table; add missing ones as None
    for col in table_cols:
        if col not in df.columns and col not in ("id",):
            df[col] = None
    df = df[[c for c in table_cols if c != "id" and c in df.columns]]
    df["scrape_log_id"] = scrape_log_id

    df.to_sql("capacities", conn, if_exists="append", index=False)
    conn.commit()
    return len(df)


# ── Excel Parsing ──────────────────────────────────────────────────────────────

def parse_excel(filepath: str, capacity_type: str, gas_day: str, scrape_date: str) -> pd.DataFrame:
    """
    Parse the downloaded Excel file.
    Rows 0-1: metadata (8 values across columns A-H)
    Row 2:    blank
    Row 3:    column headers
    Row 4+:   data
    """
    raw = pd.read_excel(filepath, header=None)

    # Extract metadata from rows 0 and 1, columns 0-7
    meta = {}
    for i, col_db in enumerate(META_COLS_DB):
        row, col_idx = 1, i
        try:
            meta[col_db] = str(raw.iloc[row, col_idx])
        except Exception:
            meta[col_db] = ""

    # log.info("  Metadata: TSP=%s | TSP_Name=%s | Cycle=%s | Purp=%s | GasDay=%s",
    #          meta["TSP"], meta["TSP_Name"], meta["CycleDesc"], meta["Loc_Purp_Desc"], meta["Eff_Gas_Day_Eff_Time"])

    # Read data with row 3 as header
    df = pd.read_excel(filepath, header=3)
    df = df.dropna(how="all") #.dropna(axis=1, how="all")

    # Rename columns to DB-safe names using known column lists
    expected  = POINT_COLS   if capacity_type == "point" else SEGMENT_COLS
    db_names  = POINT_COLS_DB if capacity_type == "point" else SEGMENT_COLS_DB
    rename_map = {orig: db for orig, db in zip(expected, db_names) if orig in df.columns}
    df = df.rename(columns=rename_map)

    # Attach metadata and bookkeeping columns to every row
    df["scrape_date"] = scrape_date
    df["eff_gas_day"] = gas_day
    for k, v in meta.items():
        df[k] = v

    log.info("  Parsed %d rows, %d cols for [%s]", len(df), len(df.columns), capacity_type)
    return df


# ── Browser ────────────────────────────────────────────────────────────────────

def build_driver() -> webdriver.Chrome:
    options = Options()
    options.add_argument("--headless=old")  # uncomment to skip opening a visible browser window
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1400,900")
    options.add_argument("--disable-gpu")
    # options.add_argument(
    #     "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    #     "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    # )

    # Anti-detection tweaks
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)

    # Network stability
    options.add_argument("--disable-background-networking")
    options.page_load_strategy = "eager"

    options.add_experimental_option("prefs", {
        "download.default_directory": DOWNLOAD_DIR,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True,
    })
    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=options)
    driver.execute_cdp_cmd("Page.setDownloadBehavior", {
        "behavior": "allow",
        "downloadPath": DOWNLOAD_DIR,
    })
    return driver


def set_date(driver, target_date: date):
    date_input = WebDriverWait(driver, 15).until(
        EC.element_to_be_clickable((By.XPATH, DATE_VISIBLE_INPUT_XPATH))
    )
    date_input.click()
    time.sleep(0.3)
    date_input.send_keys(Keys.CONTROL + "a")
    time.sleep(0.2)
    date_input.send_keys(Keys.DELETE)
    time.sleep(0.3)
    date_input.send_keys(Keys.HOME)
    time.sleep(0.2)
    date_input.send_keys(f"{target_date.month:02d}")
    time.sleep(0.2)
    date_input.send_keys(f"{target_date.day:02d}")
    time.sleep(0.2)
    date_input.send_keys(str(target_date.year))
    date_input.send_keys(Keys.TAB)
    time.sleep(SHORT_WAIT)
    log.info("  Date set to: %02d/%02d/%s", target_date.month, target_date.day, target_date.year)


def ensure_best_available(driver):
    """Force BEST AVAILABLE by clicking the dropdown and selecting the first item."""
    # Click the dropdown arrow button to open the list
    btn = WebDriverWait(driver, 15).until(
        EC.element_to_be_clickable((By.XPATH, CYCLE_BTN_XPATH))
    )
    btn.click()
    time.sleep(0.5)

    # Wait for list to appear and click BEST AVAILABLE (first item, adr:0)
    ba = WebDriverWait(driver, 10).until(
        EC.element_to_be_clickable((
            By.XPATH,
            "//li[@data-ig and contains(@data-ig,':adr:0')]//a"
        ))
    )
    ba.click()
    time.sleep(SHORT_WAIT)

    # Verify
    display = driver.find_element(By.XPATH, CYCLE_DISPLAY_XPATH)
    log.info("  Cycle set to: %s", display.get_attribute("value"))


def click_retrieve(driver):
    btn = WebDriverWait(driver, 15).until(
        EC.element_to_be_clickable((By.ID, RETRIEVE_BTN_ID))
    )
    btn.click()
    log.info("  Retrieve clicked — waiting for data to load...")
    time.sleep(PAGE_WAIT)


def download_file(driver) -> str:
    """Click download, wait for file, return its local path."""
    # Clear stale partial downloads only
    for f in os.listdir(DOWNLOAD_DIR):
        if f.endswith(".crdownload"):
            os.remove(os.path.join(DOWNLOAD_DIR, f))

    WebDriverWait(driver, 45).until(
        EC.invisibility_of_element_located((By.ID, "spinnerOverlayFull"))
    )

    btn = WebDriverWait(driver, 20).until(
        EC.element_to_be_clickable((By.ID, DOWNLOAD_BTN_ID))
    )
    driver.execute_script("arguments[0].scrollIntoView(true);", btn)
    driver.execute_script("arguments[0].click();", btn)
    log.info("  Download clicked — waiting for file...")
    time.sleep(3)

    for _ in range(60):
        time.sleep(0.5)
        files = [f for f in os.listdir(DOWNLOAD_DIR)
                 if f.endswith(".xlsx") or f.endswith(".csv")]
        still_dl = any(f.endswith(".crdownload") for f in os.listdir(DOWNLOAD_DIR))
        if files and not still_dl:
            path = os.path.join(DOWNLOAD_DIR, files[0])
            log.info("  File downloaded: %s", files[0])
            return path

    raise RuntimeError(f"No file downloaded to {DOWNLOAD_DIR} within 30 seconds.")


# ── Scraping ───────────────────────────────────────────────────────────────────

def scrape_url(driver, conn, capacity_type: str, url: str, target_date: date):
    gas_day     = target_date.strftime("%Y-%m-%d")
    scrape_date = date.today().strftime("%Y-%m-%d")
    log.info("Scraping [%s] for %s", capacity_type, gas_day)

    try:
        driver.get(url)
        WebDriverWait(driver, 40).until(
            EC.presence_of_element_located((By.XPATH, DATE_VISIBLE_INPUT_XPATH))
        )
        time.sleep(SHORT_WAIT)

        set_date(driver, target_date)
        ensure_best_available(driver)
        click_retrieve(driver)

        # Insert log row FIRST, capture its id
        cursor = conn.execute(
            "INSERT INTO scrape_log (capacity_type, eff_gas_day, rows_saved, status) VALUES (?,?,?,?)",
            (capacity_type, gas_day, 0, "IN_PROGRESS"),
        )
        scrape_log_id = cursor.lastrowid
        conn.commit()

        filepath = download_file(driver)
        df = parse_excel(filepath, capacity_type, gas_day, scrape_date)
        os.remove(filepath)

        rows_saved = save_dataframe(conn, df, gas_day, scrape_log_id)
        log.info("  Saved %d rows to [capacities]", rows_saved)

        # Update log row with final count
        conn.execute(
            "UPDATE scrape_log SET rows_saved = ?, status = ? WHERE scrape_log_id = ?",
            (rows_saved, "OK", scrape_log_id),
        )
        conn.commit()

    except Exception as exc:
        # If log row was already created, update it; otherwise insert fresh
        try:
            conn.execute(
                "UPDATE scrape_log SET status = ? WHERE scrape_log_id = ?",
                (f"ERROR: {exc}", scrape_log_id),
            )
        except UnboundLocalError:
            conn.execute(
                "INSERT INTO scrape_log (capacity_type, eff_gas_day, rows_saved, status) VALUES (?,?,?,?)",
                (capacity_type, gas_day, 0, f"ERROR: {exc}"),
            )
        conn.commit()


# ── Main ───────────────────────────────────────────────────────────────────────

def main():
    
    today = date.today()
    dates = sorted([today - timedelta(days=i) for i in range(DAYS_BACK)])

    log.info("=== Tennessee Gas Pipeline Capacity Scraper ===")
    log.info("Date range: %s -> %s", dates[0], dates[-1])
    log.info("Database:   %s", DB_PATH)
    log.info("Downloads:  %s", DOWNLOAD_DIR)

    conn = get_connection()
    create_tables(conn)

    driver = build_driver()
    log.info("=== driver initialized ===")
    
    try:
        for cap_type, url in URLS.items():
            for target_date in dates:
                scrape_url(driver, conn, cap_type, url, target_date)
                time.sleep(1)
    finally:
        driver.quit()
        conn.close()

    log.info("=== Scraping complete. Results saved to %s ===", DB_PATH)
    print_scrape_summary()


def print_scrape_summary():
    conn = get_connection()
    print("\n── Scrape Summary ─────────────────────────────────")
    try:
        rows = conn.execute(
            'SELECT eff_gas_day, Loc_QTI_Desc, COUNT(*) FROM capacities '
            'GROUP BY eff_gas_day, Loc_QTI_Desc ORDER BY eff_gas_day'
        ).fetchall()
        print("\n  [capacities]")
        if rows:
            for gas_day, cap_type, cnt in rows:
                print(f"    gas day= {gas_day} | type= {cap_type:30s} | {cnt} rows")
        else:
            print("    (empty)")
    except sqlite3.OperationalError as e:
        print(f"    Error reading capacities: {e}")

    print("\n  [recent scrape_log]")
    log_rows = conn.execute(
        "SELECT scrape_log_id, capacity_type, eff_gas_day, rows_saved, status "
        "FROM scrape_log ORDER BY scrape_log_id DESC LIMIT 14"
    ).fetchall()
    for r in log_rows:
        print(f"    scrape_log_id= {r[0]:<2d} | {r[1]:<10s} | eff gas day= {r[2]:8s} | rows={r[3]:4d} | {r[4]}")
    print("────────────────────────────────────────────────────\n")
    conn.close()


# ── Query Helper ───────────────────────────────────────────────────────────────

def query_data_into_df(gas_day: str = None, capacity_type: str = None) -> pd.DataFrame:
    """
    Read saved data back into a DataFrame.
    Examples:
        query_data()                                   # all data
        query_data("2026-04-04")                       # one gas day
        query_data(capacity_type="point")              # point only
    """
    conn = get_connection()
    query = "SELECT * FROM capacities WHERE 1=1"
    params = []
    if gas_day:
        query += " AND eff_gas_day = ?"
        params.append(gas_day)
    if capacity_type:
        capacity_type = "Delivery points(s) quantity" if "point" in capacity_type.lower() else "Segment(s) quantity"
        query += " AND Loc_QTI_Desc = ?"
        params.append(capacity_type)
    query += " ORDER BY eff_gas_day"
    df = pd.read_sql(query, conn, params=params)
    conn.close()
    return df


if __name__ == "__main__":
    main()