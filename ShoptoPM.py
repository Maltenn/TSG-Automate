import os
import sys
import glob
import time
import re
import pandas as pd
from datetime import datetime

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, StaleElementReferenceException
from openpyxl import load_workbook
from openpyxl.styles import Font

# UTF-8 console: a print() with an emoji killed standalone/redirected runs.
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)
    sys.stderr.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)
except Exception:
    pass

# From tsg_common, when it is there: printing that can never fail (the app was
# closed while this step was running), and "one copy of this step per workspace".
try:
    import tsg_common as _tc
    _tc.setup_console()
except Exception:                   # noqa: BLE001 — tsg_common.py missing: run as before
    _tc = None

# --------------------------------------------------------------------
# Environment-driven settings (provided by the controller app)
# --------------------------------------------------------------------
INITIALS        = os.getenv("ORDER_USER_INITIALS", "MY")
# Credentials come from the tsg_automate_app profile (env vars).  NEVER put a
# real value here: this repo is PUBLIC and anything committed stays in history.
ADMIN_EMAIL     = os.getenv("BROBERRY_ADMIN_EMAIL", "")
ADMIN_PASSWORD  = os.getenv("BROBERRY_ADMIN_PASSWORD", "")


def require_credentials():
    """Fail with an actionable message instead of driving a login form blank.

    Credentials are deliberately NOT stored in this file: the repo this script
    ships from is public, and anything committed to it stays in git history.
    They come from the tsg_automate_app profile, which injects them as env vars.
    """
    if ADMIN_EMAIL and ADMIN_PASSWORD:
        return
    raise SystemExit(
        "[ACTION REQUIRED] No Broberry admin credentials available.\n"
        "  Open the TSG Automate app, select your profile, fill in the\n"
        "  admin email + password fields, and launch this script from the app.\n"
        "  (Equivalently, set BROBERRY_ADMIN_EMAIL / BROBERRY_ADMIN_PASSWORD in the environment.)"
    )

# Workspace and folders
APP_DIR         = os.path.dirname(os.path.abspath(__file__))
WORKSPACE_DIR   = os.getenv("TSG_WORKSPACE_DIR", APP_DIR)

CSV_FOLDER      = os.path.join(WORKSPACE_DIR, "pdfs")  # <— where CSVs live (per your request)
DOWNLOAD_FOLDER = os.getenv("TSG_DOWNLOAD_DIR", os.path.join(os.path.expanduser("~"), "Downloads"))

TEMPLATE_XLSX   = os.path.join(WORKSPACE_DIR, "Example.xlsx")
OUTPUT_XLSX     = os.path.join(WORKSPACE_DIR, "Processed_orders.xlsx")

ADMIN_LOGIN_URL      = "https://admin.broberry.com/login"
ORDERS_URL           = "https://admin.broberry.com/orders"

# Written by BroberryShop.py when an order is skipped (back order / unresolvable)
SKIPPED_ORDERS_PATH  = os.path.join(WORKSPACE_DIR, "skipped_orders.xlsx")

# --------------------------------------------------------------------
# Vendor detection from SKU (so we can click the right XLS export buttons)
# --------------------------------------------------------------------
WRANGLER_SKU_PREFIXES = ("3W0", "10FR")
PROPPER_SKU_PREFIXES  = ("F52944X", "F52594X")
ARIAT_EXACT_SKUS      = {"10030232"}

def detect_vendor_from_sku(sku: str):
    if not sku:
        return None
    s = str(sku).strip().upper()
    if any(s.startswith(p) for p in WRANGLER_SKU_PREFIXES):
        return "wrangler"
    if any(s.startswith(p) for p in PROPPER_SKU_PREFIXES):
        return "propper"
    if s in ARIAT_EXACT_SKUS:
        return "ariat"
    return None

def detect_vendors_from_df(df: pd.DataFrame):
    # Try to find a SKU/product column in a tolerant way
    col_map = {c.lower().strip(): c for c in df.columns}
    for key in ("productid", "product_id", "sku", "product"):
        if key in col_map:
            sku_col = col_map[key]
            break
    else:
        return []

    vendors = set()
    for raw in df[sku_col].dropna().astype(str).tolist():
        v = detect_vendor_from_sku(raw)
        if v:
            vendors.add(v)
    return sorted(vendors)

# --------------------------------------------------------------------
# Skipped-orders loader (produced by BroberryShop.py)
# --------------------------------------------------------------------
def load_skipped_pos(path: str) -> set:
    """
    Returns a set of PO strings that BroberryShop.py logged as skipped.
    If the file doesn't exist (no orders were skipped) returns an empty set.
    """
    if not os.path.exists(path):
        return set()
    try:
        df = pd.read_excel(path, dtype=str)
        if "PO" not in df.columns:
            print(f"⚠️  skipped_orders.xlsx found but has no 'PO' column — ignoring.")
            return set()
        skipped = set(df["PO"].dropna().str.strip().tolist())
        print(f"\n=== Skipped Orders ===")
        print(f"Found {len(skipped)} skipped PO(s) in skipped_orders.xlsx: {', '.join(sorted(skipped))}")
        return skipped
    except Exception as e:
        print(f"⚠️  Could not read skipped_orders.xlsx: {e} — proceeding without skip list.")
        return set()


# --------------------------------------------------------------------

def get_records(csv_folder: str):
    """
    Reads first row from each CSV in csv_folder and returns a list of dicts.
    FIXED: Now handles both old and new column name formats (case-insensitive)
    """
    records = []
    csv_files = sorted(glob.glob(os.path.join(csv_folder, "*.csv")))
    
    print(f"\n=== CSV Discovery ===")
    print(f"Looking in folder: {csv_folder}")
    print(f"Found {len(csv_files)} CSV file(s)")
    
    def unusable(path, why):
        """A CSV that cannot become a row is REPORTED (it used to be passed over
        without a word — the order then simply was not in the sheet)."""
        name = os.path.basename(path)
        records.append({"email": "", "PO": os.path.splitext(name)[0], "Order-Cost": "", "vendors": [],
                        "error": f"{name} {why} — run 'Extract From PDF' again"})

    for path in csv_files:
        print(f"\n--- Processing: {os.path.basename(path)} ---")
        try:
            df = pd.read_csv(path, dtype=str)
        except Exception as e:
            print(f"  ⚠️  Error reading with default encoding: {e}")
            try:
                df = pd.read_csv(path, dtype=str, encoding="latin-1")
                print(f"  ✓ Successfully read with latin-1 encoding")
            except Exception as e2:
                print(f"  ✖ Failed with latin-1 too: {e2}")
                unusable(path, "cannot be read")
                continue

        if df.empty:
            print(f"  ⚠️  CSV is empty")
            unusable(path, "holds no order lines")
            continue

        # Create case-insensitive column lookup
        col_map = {col.lower(): col for col in df.columns}
        print(f"  Columns found: {list(df.columns)}")
        
        row = df.iloc[0]
        
        # Look for email column (case-insensitive)
        email = ""
        for col_key in ["email", "account", "acct"]:
            if col_key in col_map:
                actual_col = col_map[col_key]
                email = (row.get(actual_col) or "").strip()
                print(f"  ✓ Found email in column '{actual_col}': {email}")
                break
        
        if not email:
            print(f"  ⚠️  No email column found, using first column")
            email = str(row.iloc[0]).strip()
        
        # Look for PO column (case-insensitive) - THIS IS THE FIX
        po = ""
        for col_key in ["po", "p.o.", "purchase order", "purchaseorder"]:
            if col_key in col_map:
                actual_col = col_map[col_key]
                po = (row.get(actual_col) or "").strip()
                print(f"  ✓ Found PO in column '{actual_col}': {po}")
                break
        
        if not po:
            print(f"  ✖ No PO number found (columns: {list(df.columns)})")
            unusable(path, "has no PO number")
            continue

        # Look for Order-Cost column (case-insensitive)
        order_cost = ""
        for col_key in ["order-cost", "order cost", "ordercost", "cost", "total"]:
            if col_key in col_map:
                actual_col = col_map[col_key]
                order_cost = (row.get(actual_col) or "").strip()
                print(f"  ✓ Found cost in column '{actual_col}': {order_cost}")
                break
        
        if not order_cost:
            print(f"  ⚠️  No Order-Cost column found")
        
        record = {
            "email": email,
            "PO": po,
            "Order-Cost": order_cost,
            "vendors": detect_vendors_from_df(df),
        }
        
        records.append(record)
        print(f"  ✓ Added record - Email: {email}, PO: {po}, Cost: {order_cost}")
    
    print(f"\n=== Summary ===")
    print(f"Total records extracted: {len(records)}")
    for i, rec in enumerate(records, 1):
        print(f"  {i}. Email: {rec['email']}, PO: {rec['PO']}, Cost: {rec['Order-Cost']}, Vendors: {','.join(rec.get('vendors', []))}")
    
    return records

# --------------------------------------------------------------------
# Selenium helpers
# --------------------------------------------------------------------
def _browser_mode() -> str:
    m = os.getenv("TSG_BROWSER_MODE", "visible").strip().lower()
    return m if m in ("visible", "background", "headless") else "visible"


def setup_driver(download_folder: str):
    """Launch Chrome set up for unattended downloads.  TSG_BROWSER_MODE=headless
    runs with no window; 'background' parks the window off-screen."""
    os.makedirs(download_folder, exist_ok=True)
    mode = _browser_mode()

    opts = Options()
    if mode == "headless":
        opts.add_argument("--headless=new")
        opts.add_argument("--window-size=1920,1200")
    opts.add_argument("--disable-backgrounding-occluded-windows")
    opts.add_argument("--disable-renderer-backgrounding")
    opts.add_argument("--disable-background-timer-throttling")

    # Safer default prefs for downloading
    prefs = {
        "download.default_directory": download_folder,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "profile.default_content_settings.popups": 0,
        "profile.default_content_setting_values.automatic_downloads": 1,
        "safebrowsing.enabled": True,
        "safebrowsing.disable_download_protection": True,
        "credentials_enable_service": False,
        "profile.password_manager_enabled": False,
        "profile.password_manager_leak_detection": False,
    }
    opts.add_experimental_option("prefs", prefs)
    opts.add_argument("--safebrowsing-disable-download-protection")

    # Let Selenium Manager resolve the driver (Selenium 4.10+)
    driver = webdriver.Chrome(options=opts)
    # Headless Chrome ignores the download prefs unless told explicitly.
    try:
        driver.execute_cdp_cmd("Browser.setDownloadBehavior",
                               {"behavior": "allow", "downloadPath": download_folder})
    except Exception as e:
        print(f"⚠️  Could not set the download folder via DevTools: {str(e).splitlines()[0][:120]}")
    # (Headless runs as what it is: the browser's own identification is not
    # altered — the admin site takes a headless browser as it comes.)
    if mode != "headless":
        driver.maximize_window()
        if mode == "background":
            try:
                driver.set_window_position(-6000, 0)
            except Exception:
                pass
    try:
        driver.set_page_load_timeout(90)
    except Exception:
        pass
    return driver

def login(driver, login_url, user, pwd):
    driver.get(login_url)
    WebDriverWait(driver, 15).until(EC.presence_of_element_located((By.NAME, "email")))
    driver.find_element(By.NAME, "email").clear()
    driver.find_element(By.NAME, "email").send_keys(user)
    driver.find_element(By.NAME, "password").clear()
    driver.find_element(By.NAME, "password").send_keys(pwd)
    driver.find_element(By.XPATH, "//button[@type='submit']").click()
    WebDriverWait(driver, 20).until(EC.invisibility_of_element_located((By.NAME, "email")))

# What each admin download link saves, so a click can be PROVEN to have
# produced its file ({n} = the shop order number).
DOWNLOAD_FILE_PATTERNS = {
    "Download XML": "Broberry_{n}*.xml",
    "Download Wrangler": "Order_No_{n}_wrangler*.*",
    "Download Propper": "Order_No_{n}_propper*.*",
    "Download Ariat/Carhartt": "Order_No_{n}_ariat_carhartt*.*",
}


def _short(e) -> str:
    if _tc is not None and hasattr(_tc, "short_err"):
        return _tc.short_err(e)[:300]       # (says a lost internet connection in plain words)
    s = str(e).strip()
    first = s.splitlines()[0] if s else ""
    if first.lower().startswith("message:"):
        first = first[8:].strip()
    return (first or type(e).__name__)[:300]


class AdminPageError(RuntimeError):
    """The admin's order list did not come up as the order list (signed out,
    an error page, a page that did not finish loading)."""


_ORDER_LIST_JS = """
    var box = document.querySelector("input[name='search']");
    return {
        path: location.pathname,
        search: box ? box.value : null,
        login: !!document.querySelector("input[type='password']"),
        heads: [...document.querySelectorAll('table thead th')].map(function(e){
            return (e.innerText || '').trim().toUpperCase(); }),
        rows: [...document.querySelectorAll('table tbody tr')].map(function(r){
            return [...r.querySelectorAll('td')].map(function(c){ return (c.innerText || '').trim(); }); })
    };
"""


def admin_orders_for_po(driver, orders_url: str, po: str) -> list:
    """Every admin order whose CUSTOMER PO is exactly `po`:
    [{'order': '24544', 'broberry_po': '171774', 'status': 'pending'}, ...].

    Raises AdminPageError unless the page PROVES it is the order list filtered
    for this PO: the list's own search box shows the PO and the table has its
    CUSTOMER PO column.  A signed-out session or an error page has no order
    rows either — without that proof it looked exactly like "no such order"."""
    po = str(po).strip()
    driver.get(f"{orders_url}?search={po}")
    try:
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, "table")))
    except TimeoutException:
        pass
    time.sleep(0.5)
    data = driver.execute_script(_ORDER_LIST_JS) or {}
    heads = list(data.get("heads") or [])
    if data.get("login"):
        raise AdminPageError("the Broberry admin is showing its sign-in page (the session ended)")
    if "CUSTOMER PO" not in heads:
        raise AdminPageError(f"the admin's order list did not load (page {data.get('path') or '?'})")
    if str(data.get("search") or "").strip() != po:
        raise AdminPageError("the admin's order list is not showing the search for this PO")
    c_po = heads.index("CUSTOMER PO")
    c_no = heads.index("ORDER NO.") if "ORDER NO." in heads else 0
    c_pm = heads.index("BROBERRY PO") if "BROBERRY PO" in heads else None
    c_st = heads.index("STATUS") if "STATUS" in heads else None
    out = []
    for cells in data.get("rows") or []:
        if len(cells) <= max(c_po, c_no) or cells[c_po] != po or not cells[c_no].isdigit():
            continue
        out.append({"order": cells[c_no],
                    "broberry_po": cells[c_pm] if c_pm is not None and c_pm < len(cells) else "",
                    "status": cells[c_st] if c_st is not None and c_st < len(cells) else ""})
    return out


def _is_cancelled(status: str) -> bool:
    s = str(status or "").lower()
    return any(w in s for w in ("cancel", "void", "delete"))


def pick_order(found: list, po: str) -> dict:
    """The one order to use out of admin_orders_for_po()'s result ({} if none).

    Two live orders with the same Customer PO mean the PO was placed in the
    shop twice: neither is picked — a person has to cancel the extra one.
    (The old code silently took whichever came first.)"""
    live = [o for o in found if not _is_cancelled(o.get("status"))] or list(found)
    if len(live) > 1:
        raise RuntimeError(
            f"{len(live)} orders with this Customer PO exist in the Broberry admin "
            f"({', '.join('#' + o['order'] for o in live)}) — the PO was placed in the shop more than once. "
            "Cancel the extra order in the admin, then run this step again.")
    return live[0] if live else {}


def find_order_number(driver, orders_url: str, po: str, tries: int = 4) -> str:
    """Order # of the admin order whose CUSTOMER PO is exactly `po` ('' if none).

    The old code took whatever row came FIRST after searching.  When a PO had
    no order yet, or the list had not finished filtering, that was some other
    customer's order — and its files were downloaded and placed under this PO.

    Raises AdminPageError when the order list could not be read at all, and
    RuntimeError when the PO is in the admin more than once."""
    po = str(po).strip()
    page_error = None
    for attempt in range(1, tries + 1):
        try:
            found = admin_orders_for_po(driver, orders_url, po)
            page_error = None
        except AdminPageError as e:
            found, page_error = [], e
            if "sign-in page" in str(e):
                break                       # retrying the same page will not sign us in
        order = pick_order(found, po)
        if order:
            return order["order"]
        if attempt < tries:
            time.sleep(1.5 * attempt)
    if page_error is not None:
        raise page_error
    return ""


def _matching_files(download_folder: str, pattern: str, since: float) -> list:
    out = []
    for p in glob.glob(os.path.join(download_folder, pattern)):
        low = p.lower()
        if low.endswith((".crdownload", ".tmp", ".part")):
            continue
        try:
            if os.path.getmtime(p) >= since - 2 and os.path.getsize(p) > 0:
                out.append(p)
        except OSError:
            continue
    return out


def download_one(driver, order_num: str, title: str, download_folder: str) -> str:
    """Click one download link in the order's row and wait for its file.
    Returns the file path; raises RuntimeError if it never arrives."""
    pattern = DOWNLOAD_FILE_PATTERNS.get(title, "*{n}*").format(n=order_num)
    last = ""
    for attempt in range(1, 4):
        started = time.time()
        try:
            row = driver.find_element(
                By.XPATH, f"//tr[td[1][normalize-space()='{order_num}']]")
            link = row.find_element(By.XPATH, f".//a[@title='{title}']")
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", link)
            driver.execute_script("arguments[0].click();", link)
        except Exception as e:
            last = _short(e)
            time.sleep(1.0)
            continue
        end = time.time() + 25
        while time.time() < end:
            got = _matching_files(download_folder, pattern, started)
            if got:
                got.sort(key=os.path.getmtime, reverse=True)
                return got[0]
            time.sleep(0.4)
        last = f"no file matching {pattern} appeared within 25s"
        print(f"   ↻ '{title}' for order {order_num}: {last} (attempt {attempt}/3)")
    raise RuntimeError(f"'{title}' for order {order_num} failed: {last}")


def pm_numbers_in_sheet(carry: dict) -> dict:
    """{client PO: PM number} for the orders the current sheet already has a PM
    number for (carry = read_existing_rows()).  Only a column G that really is
    '<PM number>-<this client PO>' counts."""
    out = {}
    for po, entries in (carry or {}).items():
        tail = "-" + str(po).strip()
        for e in entries:
            g = str(e.get("G") or "").strip()
            if g.endswith(tail) and len(g) > len(tail):
                out[str(po).strip()] = g[:-len(tail)]
                break
    return out


def process_orders(driver, records, orders_url, skipped_pos: set = None,
                   download_folder: str = None, in_pm: dict = None):
    """For every PO: find ITS order in the admin (exact Customer PO match) and
    download its files, proving each file arrived.  A PO that cannot be found
    or downloaded is marked rec['error'] and the run moves on — one bad order
    no longer aborts the batch (and leaves the workbook unwritten).

    in_pm ({client PO: PM number}, see pm_numbers_in_sheet): orders that are
    in PM already.  Their XML — the file that is entered into PM — is NOT
    downloaded a second time: a second copy in the download folder is how an
    order that was held over from the last batch gets entered into PM twice.
    Their vendor files are downloaded as usual."""
    skipped_pos = skipped_pos or set()
    in_pm = in_pm or {}
    download_folder = download_folder or DOWNLOAD_FOLDER
    total = len(records)

    for i, rec in enumerate(records, 1):
        po = rec["PO"]

        if rec.get("error"):            # its CSV could not be used (see get_records)
            print(f"✖ [{i}/{total}] PO {po}: {rec['error']}")
            continue

        # Skip any PO that BroberryShop.py flagged as unresolvable
        if po in skipped_pos:
            print(f"⏭️  [{i}/{total}] Skipping PO {po} — logged as skipped by BroberryShop.")
            rec["skipped"] = True
            continue

        try:
            try:
                order_num = find_order_number(driver, orders_url, po)
            except AdminPageError as e:
                # Signed out / the list did not load: sign in again and try
                # this PO once more, instead of failing every PO after it.
                print(f"   ↻ PO {po}: {e} — signing in to the admin again and trying once more.")
                login(driver, ADMIN_LOGIN_URL, ADMIN_EMAIL, ADMIN_PASSWORD)
                order_num = find_order_number(driver, orders_url, po)
            if not order_num:
                raise RuntimeError("no order with this Customer PO exists in the Broberry admin "
                                   "(was it placed in the shop?)")
            rec["order_num"] = order_num

            # Which files this order needs (vendors come from the PO's SKUs)
            pm_number = in_pm.get(str(po).strip(), "")
            titles = [] if pm_number else ["Download XML"]
            vendors = set((rec.get("vendors") or []))
            if 'propper' in vendors and 'ariat' in vendors:
                print(f"⚠️  PO {po}: vendors include both Propper and Ariat. Skipping vendor XLS downloads to avoid wrong export.")
                vendors.discard('propper')
                vendors.discard('ariat')
            if "wrangler" in vendors:
                titles.append("Download Wrangler")
            if "propper" in vendors:
                titles.append("Download Propper")
            if "ariat" in vendors:
                titles.append("Download Ariat/Carhartt")

            files = []
            for title in titles:
                files.append(os.path.basename(download_one(driver, order_num, title, download_folder)))
            rec["files"] = files
            if pm_number:
                rec["in_pm"] = pm_number
                print(f"✓ [{i}/{total}] PO {po} → order {order_num}: {', '.join(files) or 'no vendor file to fetch'}"
                      f"   (already in PM as {pm_number} — its XML was NOT downloaded again)")
            else:
                print(f"✓ [{i}/{total}] PO {po} → order {order_num}: {', '.join(files)}")
        except Exception as e:
            rec["error"] = _short(e)
            print(f"✖ [{i}/{total}] PO {po}: {rec['error']}")

# --------------------------------------------------------------------
# Excel writer (unchanged layout; paths now under workspace)
# --------------------------------------------------------------------
def _cell_text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def read_existing_rows(path: str, full: bool = False) -> dict:
    """What the workbook that is about to be rebuilt already knows per client
    PO: {client_po: [{'G': '<PM>-<PO>', 'M': 'vendor order number(s)'}, ...]}.
    full=True adds 'row': every cell of that row as it stands.

    This step writes the workbook from scratch.  Run again on a batch that is
    under way, that used to wipe the PM numbers (column G) and the vendor order
    numbers (column M) — and column G is the name the placed orders are
    recorded under."""
    out = {}
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        for row in wb.active.iter_rows(min_row=2, max_col=None if full else 13, values_only=True):
            cells = list(row) + [None] * 13
            po = _cell_text(cells[3])
            if not po:
                continue
            g, m = _cell_text(cells[6]), _cell_text(cells[12])
            if g or m:
                entry = {"G": g, "M": m}
                if full:
                    entry["row"] = list(row)
                out.setdefault(po, []).append(entry)
    finally:
        wb.close()
    return out


def protect_existing_workbook(output_path: str, workspace: str):
    """Before anything is downloaded: make sure the current workbook can be
    replaced safely.  Returns (ok, carry) — carry is read_existing_rows().

    Not ok when the workbook is open elsewhere (the save at the very end would
    fail after every download had been made), or when it holds PM numbers /
    vendor order numbers and no backup copy could be made."""
    if not os.path.isfile(output_path):
        return True, {}
    try:
        with open(output_path, "r+b"):
            pass
    except PermissionError:
        print("✖ Processed_orders.xlsx is open in another program (Excel?). Close it and run this step again.")
        return False, {}
    except OSError as e:
        print(f"✖ Processed_orders.xlsx cannot be opened for writing: {e}")
        return False, {}
    try:
        carry = read_existing_rows(output_path)
        empty = not carry and _order_row_count(output_path) == 0
    except Exception as e:
        print(f"⚠️  The current Processed_orders.xlsx cannot be read ({_short(e)}); "
              "it is backed up and rebuilt without carrying anything over.")
        carry, empty = None, False
    if empty:
        return True, {}             # freshly reset workbook: nothing to protect
    snap = ""
    try:
        import tsg_runlog
        snap = tsg_runlog.snapshot_workbook(workspace, print, label="before_download_rebuild")
    except Exception as e:
        print(f"⚠️  Could not back up the current workbook: {_short(e)}")
    if snap:
        print(f"🗄 Current Processed_orders.xlsx backed up to: {snap}")
    elif carry or carry is None:
        print("✖ The current Processed_orders.xlsx holds PM numbers / vendor order numbers and could not be "
              "backed up, so it will not be replaced. Nothing was downloaded.")
        return False, {}
    return True, (carry or {})


def _finished_client_pos(workspace: str) -> set:
    """Client POs of the CURRENT sheet whose every row is fully placed with its
    vendor(s).  Read before the rebuild, so that a finished order leaving the
    sheet is not reported like an unfinished one that went missing."""
    try:
        import tsg_runlog
        by_po = {}
        for r in tsg_runlog.batch_rows(workspace):
            by_po.setdefault(r["client_po"], []).append(bool(r["done"]))
        return {po for po, done in by_po.items() if all(done)}
    except Exception as e:
        print(f"⚠️  Could not tell which orders of the current sheet are finished ({_short(e)}).")
        return set()


def _order_row_count(path: str) -> int:
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        return sum(1 for row in wb.active.iter_rows(min_row=2, max_col=4, values_only=True)
                   if len(row) > 3 and _cell_text(row[3]))
    finally:
        wb.close()


def write_to_excel(template_path, output_path, records, carry=None, previous=None):
    """Build the workbook from the template.  carry (read_existing_rows) puts
    the PM number and vendor order number(s) an order already had back on its
    row.  Returns how many rows got something carried over.

    A record with 'error' (its files could not be downloaded) gets no row —
    unless the previous sheet (previous = read_existing_rows(full=True)) held
    it with a PM number or a vendor order number: that row is then put back
    exactly as it was and the record is marked rec['kept'].  One failed
    download in a batch that is under way must not make the order — and the
    PM number it was entered under — vanish from the sheet."""
    carry = {k: list(v) for k, v in (carry or {}).items()}
    previous = {k: list(v) for k, v in (previous or {}).items()}
    carried = 0
    wb = load_workbook(template_path)
    ws = wb.active
    headers = [cell.value for cell in ws[1]]
    now = datetime.now()
    today = f"{now.month}.{now.day}.{now:%y}"   # e.g. 8.6.26
    # Style the WHOLE row: the template's default font is the Office theme
    # font (Aptos Narrow 11), so unstyled cells would not match Arial 10.
    row_font = Font(name="Arial", size=10)

    for rec in records:
        # Don't write rows for orders that were skipped by BroberryShop
        if rec.get("skipped"):
            print(f"⏭️  Omitting skipped PO {rec['PO']} from Excel output.")
            continue
        if rec.get("error"):
            po_key = str(rec["PO"]).strip()
            was = previous.get(po_key)
            if not was:
                continue                    # never had a PM number: nothing is lost, it is reported
            old_row = was.pop(0).get("row") or []
            if carry.get(po_key):
                carry[po_key].pop(0)        # keep the two lists in step for a PO on two rows
            ws.append((list(old_row) + [None] * len(headers))[:max(len(headers), len(old_row))])
            for c in range(1, len(headers) + 1):
                ws.cell(row=ws.max_row, column=c).font = row_font
            rec["kept"] = True
            continue
        row_map = {
            "Name": today,
            "Customer": "The Sourcing Group",
            "Ack": rec["email"],
            "Client PO #": rec["PO"],
            "Cust Acct": "",
            "Who began order": INITIALS,
            "BMI Order #/ Full retailers PO": "",
            "Who finalized order": INITIALS,
            "Date PO finalized": today,
            "Notes/F/up date & who": f"Order #: {rec.get('order_num','')}",
            "Vendor": " / ".join((rec.get("vendors") or ["Wrangler"])).title(),
            "Transaction ID": "Terms",
            "Order Number in vendor system": "",
            "GP%": "19%",
            "Item Amount": rec["Order-Cost"],
            "Freight (CC or N30)": "Cust Acct"
        }
        ws.append([row_map.get(h, "") for h in headers])
        for c in range(1, len(headers) + 1):
            ws.cell(row=ws.max_row, column=c).font = row_font
        kept = carry.get(str(rec["PO"]).strip())
        if kept:
            old = kept.pop(0)
            # Only a PM number that belongs to THIS client PO ("<PM>-<PO>").
            if old["G"] and old["G"].endswith("-" + str(rec["PO"]).strip()):
                ws.cell(row=ws.max_row, column=7).value = old["G"]
            if old["M"]:
                ws.cell(row=ws.max_row, column=13).value = old["M"]
            carried += 1

    try:
        import tsg_runlog
    except Exception:                       # pragma: no cover — tsg_runlog.py missing
        wb.save(output_path)
    else:
        tsg_runlog.save_workbook(wb, output_path)   # whole file or nothing — never half a workbook
    return carried

# --------------------------------------------------------------------
# Main
# --------------------------------------------------------------------
def main():
    # Ensure folders exist
    os.makedirs(CSV_FOLDER, exist_ok=True)
    os.makedirs(os.path.dirname(OUTPUT_XLSX), exist_ok=True)

    records = get_records(CSV_FOLDER)
    if not records:
        print(f"No CSV files found in: {CSV_FOLDER}")
        return 0

    # Two copies of this step would both rebuild the same workbook.
    if _tc is not None and not _tc.acquire_run_lock("download", WORKSPACE_DIR):
        print("✖ Another 'Download XML' run is already working in this folder. "
              "This copy is stopping without doing anything — let the first one finish.")
        return 1

    # Load any POs that BroberryShop.py marked as skipped so we don't crash on them
    skipped_pos = load_skipped_pos(SKIPPED_ORDERS_PATH)

    # This step REBUILDS the workbook.  Settle now — before a single download —
    # that the current one is backed up and what has to be carried over.
    ok, carry = protect_existing_workbook(OUTPUT_XLSX, WORKSPACE_DIR)
    if not ok:
        return 1
    previous = {}
    finished = set()
    if carry:
        print(f"ℹ️  The current sheet already has PM numbers / vendor order numbers for {len(carry)} PO(s); "
              "they are kept for every order that is still in the PDF folder.")
        try:
            previous = read_existing_rows(OUTPUT_XLSX, full=True)
        except Exception as e:
            print(f"⚠️  Could not read the current rows in full ({_short(e)}).")
        finished = _finished_client_pos(WORKSPACE_DIR)
    in_pm = pm_numbers_in_sheet(carry)

    require_credentials()
    print(f"[MODE] download: browser={_browser_mode()}, saving to {DOWNLOAD_FOLDER}")
    # The browser not starting, or the sign-in page not loading (no internet,
    # the admin site down), used to end this step with a program error.  Nothing
    # has been downloaded or rebuilt at this point — say so and stop cleanly.
    untouched = "  Nothing was downloaded and Processed_orders.xlsx was NOT changed. Run this step again."
    try:
        driver = setup_driver(DOWNLOAD_FOLDER)
    except Exception as e:
        print(f"✖ The browser could not be started: {_short(e)}")
        print(untouched)
        return 1
    try:
        try:
            login(driver, ADMIN_LOGIN_URL, ADMIN_EMAIL, ADMIN_PASSWORD)
        except Exception as e:
            why = _short(e)
            if why == "TimeoutException":       # a wait that ran out carries no words of its own
                why = "the sign-in page did not come up in time - the Broberry admin may be down or slow"
            print(f"✖ Could not sign in to the Broberry admin: {why}")
            print(untouched)
            return 1
        process_orders(driver, records, ORDERS_URL, skipped_pos, DOWNLOAD_FOLDER, in_pm)
    finally:
        try:
            driver.quit()
        except Exception:
            pass

    failed = [r for r in records if r.get("error")]
    good = [r for r in records if not r.get("error")]
    # A row is written for every order whose files were downloaded — and an
    # order that could NOT be downloaded keeps the row it had when that row
    # already carries a PM number or a vendor order number.
    carried = write_to_excel(TEMPLATE_XLSX, OUTPUT_XLSX, records, carry, previous)
    kept = [r for r in failed if r.get("kept")]
    lost = [r for r in failed if not r.get("kept")]
    written = sum(1 for r in good if not r.get("skipped")) + len(kept)
    skipped = sum(1 for r in good if r.get("skipped"))
    print(f"Done! Wrote {written} row(s) to {OUTPUT_XLSX}" +
          (f" ({skipped} skipped PO(s) omitted)." if skipped else "."))
    if carry:
        in_sheet = {str(r["PO"]).strip() for r in good if not r.get("skipped")} | {str(r["PO"]).strip() for r in kept}
        gone = sorted(po for po in carry if po not in in_sheet)
        print(f"ℹ️  Kept the PM number / vendor order number(s) of {carried + len(kept)} order(s) from the previous sheet.")
        still_in_pm = sorted(str(r["PO"]).strip() for r in good if r.get("in_pm"))
        if still_in_pm:
            print(f"ℹ️  {len(still_in_pm)} order(s) are in PM already and were NOT downloaded for PM again — do not "
                  f"enter them into PM a second time: {', '.join(still_in_pm[:20])}"
                  + (" …" if len(still_in_pm) > 20 else ""))
        # An order that is placed and filed away leaves the sheet as it should.
        # One that was NOT placed yet and is gone needs a person's attention.
        gone_done = [po for po in gone if po in finished]
        gone_open = [po for po in gone if po not in finished]
        if gone_done:
            print(f"ℹ️  {len(gone_done)} finished order(s) of the previous sheet (placed, their files are in the "
                  f"archive) are not part of the new sheet: {', '.join(gone_done[:20])}"
                  + (" …" if len(gone_done) > 20 else ""))
        if gone_open:
            print(f"⚠️  {len(gone_open)} order(s) with a PM number or a vendor order number that were NOT finished "
                  f"are no longer in the sheet (no CSV in the PDF folder any more): {', '.join(gone_open[:20])}"
                  + (" …" if len(gone_open) > 20 else ""))
            print("    The previous sheet is in the archive folder (see the backup line above).")
    if failed:
        print("")
        print("=" * 64)
        if lost:
            print(f"⚠️  {len(lost)} PO(s) could NOT be downloaded and are NOT in the workbook:")
            for r in lost:
                print(f"    - PO {r['PO']}: {r['error']}")
        if kept:
            print(f"⚠️  {len(kept)} PO(s) could NOT be downloaded this time. Their rows were KEPT exactly as they "
                  "were (PM number, vendor order number); their files were not downloaded again:")
            for r in kept:
                print(f"    - PO {r['PO']}: {r['error']}")
        print("Fix the cause and run this step again (it rebuilds the workbook).")
        print("=" * 64)
        return 3
    return 0

if __name__ == "__main__":
    sys.exit(main())
