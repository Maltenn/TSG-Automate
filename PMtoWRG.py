import os
import re
import sys
import glob
import csv
import datetime
import traceback
import pandas as pd
import time
import math

from openpyxl import load_workbook

import tsg_runlog
import tsg_common as tc

tc.setup_console()

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (NoSuchElementException, TimeoutException,
                                        StaleElementReferenceException)
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import Select

# ─── CONFIG ────────────────────────────────────────────────────────────────────
SCRIPT_DIR           = os.path.dirname(os.path.abspath(__file__))
# Workbook, pdfs/, the placement ledger and debug dumps all live in the
# workspace (TSG_WORKSPACE_DIR from the app; the script folder standalone).
WORKSPACE_DIR        = tc.workspace_dir(__file__)
EXCEL_PATH           = os.path.join(WORKSPACE_DIR, 'Processed_orders.xlsx')
DOWNLOAD_FOLDER      = os.getenv("TSG_DOWNLOAD_DIR", os.path.join(os.path.expanduser("~"), "Downloads"))
LOGIN_URL            = "https://wranglerb2b.com/login.php/client/NQ=="
BATCH_ORDER_URL      = "https://wranglerb2b.com/batch_order.php/ecat_view"
CHECKOUT_URL         = "https://wranglerb2b.com/tp_checkout.php/ecat_checkout"
ORDER_HISTORY_URL    = "https://wranglerb2b.com/tp_order_history.php/ecat_view"

# Folder that contains per-PO CSVs produced by your PDF extraction pipeline.
# Example: C:\TSG_Automate\pdfs\297361.csv
PDFS_DIR             = os.path.join(WORKSPACE_DIR, "pdfs")

# If the extracted ship-to value matches this (after normalization), we proceed
# with the normal checkout flow (select radio and done).
DEFAULT_SHIPTO_VALUE = "THE SOURCING GROUP, INC. | 4560 36TH STREET | ORLANDO, FL 32811 | FedEx Ground: 955617339,"
# Credentials come from the tsg_automate_app profile (env vars).  NEVER put a
# real value here: this repo is PUBLIC and anything committed stays in history.

EMAIL    = os.getenv("WRANGLER_EMAIL")  or os.getenv("WRG_EMAIL")  or ""
PASSWORD = os.getenv("WRANGLER_PASSWORD") or os.getenv("WRG_PASSWORD") or ""


def require_credentials():
    """Fail with an actionable message instead of driving a login form blank.

    Credentials are deliberately NOT stored in this file: the repo this script
    ships from is public, and anything committed to it stays in git history.
    They come from the tsg_automate_app profile, which injects them as env vars.
    """
    if EMAIL and PASSWORD:
        return
    raise SystemExit(
        "[ACTION REQUIRED] No Wrangler credentials available.\n"
        "  Open the TSG Automate app, select your profile, fill in the\n"
        "  Wrangler email + password fields, and launch this script from the app.\n"
        "  (Equivalently, set WRANGLER_EMAIL / WRANGLER_PASSWORD in the environment.)"
    )
# Default Selenium waits (seconds)
WAIT_SHORT = 10
WAIT_LONG = 25
WAIT_XLONG = 60

# Debug mode: set TSG_DEBUG=1 to (a) expose Chrome DevTools on port 9224 so an
# external tool can attach and inspect the live page, (b) HOLD the browser open
# on errors instead of crashing out.  Failure screenshots/HTML are always saved
# (see debug_dump below).
TSG_DEBUG = tc.DEBUG
DEBUG_PORT = 9224

# Wrangler's login needs a person (bot check), so there is no true headless
# mode here: 'headless' is treated as 'background' — a real window that is
# parked off-screen once signed in and brought back if the site needs you.
WRG_BROWSER_MODE = "background" if tc.BROWSER_MODE in ("background", "headless") else "visible"

# State abbreviation to full name mapping
STATE_ABBREV_MAP = {
    "AL": "Alabama", "AK": "Alaska", "AZ": "Arizona", "AR": "Arkansas",
    "CA": "California", "CO": "Colorado", "CT": "Connecticut", "DE": "Delaware",
    "DC": "District of Columbia", "FL": "Florida", "GA": "Georgia", "HI": "Hawaii",
    "ID": "Idaho", "IL": "Illinois", "IN": "Indiana", "IA": "Iowa",
    "KS": "Kansas", "KY": "Kentucky", "LA": "Louisiana", "ME": "Maine",
    "MD": "Maryland", "MA": "Massachusetts", "MI": "Michigan", "MN": "Minnesota",
    "MS": "Mississippi", "MO": "Missouri", "MT": "Montana", "NE": "Nebraska",
    "NV": "Nevada", "NH": "New Hampshire", "NJ": "New Jersey", "NM": "New Mexico",
    "NY": "New York", "NC": "North Carolina", "ND": "North Dakota", "OH": "Ohio",
    "OK": "Oklahoma", "OR": "Oregon", "PA": "Pennsylvania", "RI": "Rhode Island",
    "SC": "South Carolina", "SD": "South Dakota", "TN": "Tennessee", "TX": "Texas",
    "UT": "Utah", "VT": "Vermont", "VA": "Virginia", "WA": "Washington",
    "WV": "West Virginia", "WI": "Wisconsin", "WY": "Wyoming"
}

# ────────────────────────────────────────────────────────────────────────────────

def log(msg: str) -> None:
    """Simple logger used throughout the script."""
    print(msg, flush=True)

def debug_dump(driver, error_name="error"):
    """Save screenshot and HTML for debugging — into <workspace>/debug/, pruned
    by age.  (This script used to wipe EVERY debug_* file in the folder each
    time it started, including the other vendors' evidence.)"""
    return tc.debug_dump(driver, WORKSPACE_DIR, "wrangler", error_name)

# ─── CART (ORDER PAD) VERIFICATION & SELF-HEALING (added 2026-08-31) ──────────
# Reproduced live: Wrangler's order pad is PER-DRAFT, but create_new_draft()
# with a name that already exists RESUMES the existing draft — items included.
# A crash-and-restart therefore resumed the dirty draft (same PO name), the
# re-upload stacked on top, and the auto-submit placed DOUBLE quantities.
# Guards: after draft creation the pad must be empty (else it is cleared), and
# after upload / before submit the pad must EXACTLY match the upload file.

def wrangler_pad_units(driver) -> int:
    """Unit count from the header order-pad badge ('N Items / N Units').

    The badge (.nav-rSideInfo) is present on every page, checkout included."""
    try:
        txt = driver.execute_script(
            "var b=document.querySelector('.nav-rSideInfo'); return b ? b.textContent : ''") or ""
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return -1
    m = re.search(r"(\d+)\s*Units", txt.replace("\n", " "))
    return int(m.group(1)) if m else -1


def wrangler_active_draft(driver) -> dict:
    """The draft the ACCOUNT's order pad points at: {'order_name', 'draft_id',
    'known'}.  cart.js fills window.fs_cart_data from the server's per-account
    cart record on every page load, so this is only fresh on a freshly loaded
    page.  (The header label is just a localStorage echo — the daily stock
    tool learned that the hard way.)  known=False: the page does not expose it."""
    try:
        d = driver.execute_script(
            "try { var c = window.fs_cart_data, e = (c || {}).ecatalogs || {};"
            "  return {order_name: String(e.order_name || ''), draft_id: String(e.draft_id || ''),"
            "          known: !!(c && c.ecatalogs)}; } catch (err) { return null; }")
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        d = None
    return d or {"order_name": "", "draft_id": "", "known": False}


def require_active_draft(driver, draft_name: str, context: str) -> None:
    """Stop when the order pad belongs to a DIFFERENT draft.

    Every later gate only compares unit totals, and the steps before this one
    'continue as a last resort' when saving the draft fails — so without this
    check the script could clear and fill whatever draft happens to be active
    on the account (the stock tool's, one built by hand, another order's) and
    submit it.  A name that cannot be read is logged, not treated as a match
    or a mismatch: the unit-count gates still apply."""
    want = " ".join(str(draft_name).split()).lower()
    cur = {}
    end = time.time() + 10
    while time.time() < end:
        cur = wrangler_active_draft(driver)
        have = " ".join(cur.get("order_name", "").split()).lower()
        if have == want:
            log(f"[DRAFT] OK ({context}): the active order pad is '{cur['order_name']}'.")
            return
        if cur.get("known") and have:
            break                       # a different draft, for certain
        time.sleep(0.5)
    if not cur.get("known") or not cur.get("order_name"):
        log(f"[WARN] ({context}) this page does not say which draft is active — "
            "relying on the unit-count checks alone.")
        return
    debug_dump(driver, "wrong_active_draft")
    raise RuntimeError(
        f"WRONG DRAFT ({context}): the active order pad is '{cur['order_name']}', not '{draft_name}'. "
        "Nothing was cleared, uploaded or submitted.")


def expected_units_from_upload_file(path: str) -> int:
    """Sum the units column of a Wrangler batch upload file (.xlsx or .xml)."""
    try:
        if path.lower().endswith((".xlsx", ".xls")):
            df = pd.read_excel(path, dtype=str)
            col = None
            for c in df.columns:
                if str(c).strip().lower() in ("units", "qty", "quantity"):
                    col = c
                    break
            if col is None:
                return -1
            total = 0
            for v in df[col]:
                s = coerce_str(v)
                if s.isdigit():
                    total += int(s)
            return total
        # Best-effort XML: sum numeric qty/units tags or attributes
        with open(path, "r", encoding="utf-8", errors="replace") as fh:
            xml = fh.read()
        nums = re.findall(r"<(?:qty|units|quantity)>\s*(\d+)\s*</", xml, re.I)
        if not nums:
            nums = re.findall(r"(?:qty|units|quantity)\s*=\s*[\"'](\d+)[\"']", xml, re.I)
        return sum(int(n) for n in nums) if nums else -1
    except Exception as e:
        log(f"[WARN] Could not read expected units from '{path}': {e}")
        return -1


def wrangler_clear_pad(driver) -> None:
    """Empty the active draft's order pad via the site's own clear function.

    (The Clear All link runs confirm_clear_ecatalogs() which shows an in-page
    Yes/No modal — and the DOM contains a DECOY 'Yes' with no handler, so we
    call the real clear_ecatalogs() directly.)"""
    log("[CART_GUARD] Clearing the Wrangler order pad (clear_ecatalogs)...")
    driver.execute_script("if (typeof clear_ecatalogs === 'function') { clear_ecatalogs(); }")
    time.sleep(3.0)
    driver.refresh()
    wait_ready(driver, timeout=25)
    time.sleep(1.5)
    units = wrangler_pad_units(driver)
    if units != 0:
        debug_dump(driver, "pad_clear_failed")
        raise RuntimeError(f"Order pad still shows {units} unit(s) after Clear All — refusing to continue.")
    log("[CART_GUARD] Order pad is now empty.")


def ensure_fresh_wrangler_pad(driver) -> None:
    """Guarantee the just-activated draft's pad is EMPTY before uploading.

    If create_new_draft resumed an existing same-name draft (crashed run),
    its leftover items are cleared here — the upload then rebuilds the order
    from scratch with correct quantities."""
    time.sleep(1.5)
    units = wrangler_pad_units(driver)
    if units < 0:
        # Badge unreadable on this page — go somewhere it exists and retry.
        driver.get(BATCH_ORDER_URL)
        wait_ready(driver, timeout=25)
        time.sleep(1.0)
        units = wrangler_pad_units(driver)
    if units == 0:
        log("[INFO] Pad check: order pad is empty — OK to upload.")
        return
    log(f"[CART_GUARD] Order pad has {units} leftover unit(s) — the draft was RESUMED "
        "from a previous (crashed) run, not newly created!")
    debug_dump(driver, "leftover_pad_before_clear")
    wrangler_clear_pad(driver)


def verify_wrangler_pad(driver, expected_units: int, context: str, settle_timeout: int = 30) -> None:
    """Hard gate: pad units must EXACTLY match the upload file (polls while
    the site finishes adding batch items)."""
    if expected_units is None or expected_units < 0:
        log(f"[CART_VERIFY] SKIPPED ({context}): expected units unknown for this upload file type.")
        return
    end = time.time() + settle_timeout
    units = -1
    while time.time() < end:
        units = wrangler_pad_units(driver)
        if units == expected_units:
            log(f"[CART_VERIFY] OK ({context}): pad has {units} unit(s), expected {expected_units}.")
            return
        time.sleep(1.0)
    debug_dump(driver, f"pad_mismatch_{context.replace(' ', '_')}")
    raise RuntimeError(
        f"ORDER PAD MISMATCH ({context}): pad shows {units} unit(s) but the upload file "
        f"contains {expected_units} (waited {settle_timeout}s). NOT submitting — this is "
        "exactly how double-quantity orders happened."
    )


def debug_hold(driver, context=""):
    """TSG_DEBUG only: hold the browser open for inspection ('continue'/'abort').
    Outside debug mode this returns 'continue' — one failed order no longer
    ends the run; every order gets its own draft and a verified-empty pad."""
    return tc.debug_hold(driver, DEBUG_PORT, context)


# ─── BOT CHECK ("Let's confirm you are human") ────────────────────────────────
# wranglerb2b.com sits behind an AWS WAF challenge.  It can appear instead of
# the login page AND in the middle of a run (the token it grants expires).
# When it did, every selector on the page vanished and the run died on
# whatever step happened to be next.  It needs a person, so the script now
# recognises the page wherever it turns up, brings the window forward, waits
# for it to clear, and carries on with the step it was doing.

HUMAN_TIMEOUT = 45 * 60     # how long to wait for the person at a human check / login


# ─── THE SITE TURNS THIS CONNECTION AWAY ("403 … Request blocked") ────────────
# With a VPN on, Wrangler's front door answers every request with a bare
# "403 ERROR — The request could not be satisfied. Request blocked." page.
# Nothing on that page can be clicked and waiting does not help; turning the
# VPN off does.  The script used to wait a minute for a login form that could
# not come ("the login form never appeared") or — in the middle of a run —
# fail whatever step came next and then try every remaining order against the
# same wall.  Now the page is recognised wherever it turns up and the run
# stops there, saying why.  Nothing is retried: knocking again is exactly what
# a site's protection reacts to.

REFUSED_TEXT = ("Wrangler's site is refusing this connection (it answers '403 - request blocked'). "
                "That is what it does when a VPN is on: turn the VPN off, then start Wrangler again. "
                "If no VPN is on, wait a while before trying again.")
_REFUSED = ""       # set once the site has turned this run away


def site_refused() -> str:
    """The reason, once Wrangler's site has turned this run away; '' otherwise."""
    return _REFUSED


def _refusal_showing(driver) -> bool:
    """The front door's 'request blocked' page instead of a page of the site."""
    try:
        return bool(driver.execute_script(r"""
            if (!document.body || document.getElementById('login_email')) return false;
            var t = (document.title || '') + ' ' + (document.body.innerText || '').slice(0, 600);
            return /request could not be satisfied/i.test(t)
                && /403 error|request blocked|generated by cloudfront/i.test(t);
        """))
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return False


def stop_if_refused(driver) -> None:
    """Raise tc.SiteBlocked when that page is showing — and remember it, so
    that nothing else in this run goes to the site."""
    global _REFUSED
    if not _refusal_showing(driver):
        return
    if not _REFUSED:
        _REFUSED = REFUSED_TEXT
        log(f"[SITE_BLOCK] {REFUSED_TEXT}")
        debug_dump(driver, "site_refused")
    raise tc.SiteBlocked("forbidden", REFUSED_TEXT)


def _bot_check_showing(driver) -> bool:
    """The stand-alone 'confirm you are human' page — NOT the sign-in page.
    The sign-in form carries its own verification widget; while that form is
    on screen this must answer False, or the script would wait for the 'check'
    to clear on a page where it never does."""
    try:
        return bool(driver.execute_script(r"""
            var f = document.getElementById('login_email');
            if (f && (f.offsetParent || f.getClientRects().length)) return false;
            if (document.querySelector('.amzn-captcha-root, .amzn-captcha-verify-button, #captcha-container')) return true;
            var t = (document.title || '') + ' ' + ((document.body && document.body.innerText) || '').slice(0, 400);
            return /confirm you are human|security check before continuing/i.test(t);
        """))
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return False


def handle_bot_check(driver) -> bool:
    """If the human check is showing, hand it to the operator and wait until it
    has cleared.  Returns True if there was one.  Raises tc.SiteBlocked when
    the site is turning the connection away instead (a VPN) — that is not a
    check anybody can pass."""
    stop_if_refused(driver)
    if not _bot_check_showing(driver):
        return False
    log("[WARN] Wrangler is showing its 'confirm you are human' check.")
    was_hidden = tc.window_is_hidden(driver)
    if was_hidden:
        tc.show_window(driver)
    try:
        res = tc.ask_human("wrangler", "captcha", [
            "Wrangler is asking to confirm you are human.",
            "Complete the check in the browser window — the run continues by itself once it clears",
            "(or click 'Verification Complete' in the TSG app when you are done).",
        ], condition=lambda: not _bot_check_showing(driver), timeout=HUMAN_TIMEOUT)
        if res in ("eof", "timeout"):
            raise RuntimeError("Wrangler's human check is showing and nobody completed it"
                               + (" in time." if res == "timeout" else "."))
        tc.wait_until(lambda: not _bot_check_showing(driver), timeout=180, poll=0.5,
                      desc="Wrangler's human check to clear")
        time.sleep(1.0)
    finally:
        if was_hidden:
            tc.hide_window(driver)
    stop_if_refused(driver)     # with a VPN on, passing the check ends on the 'request blocked' page
    log("[INFO] Human check cleared — continuing.")
    return True


def coerce_str(val) -> str:
    """Convert Excel/CSV values (floats, NaN, ints, None, etc.) to a clean string."""
    if val is None:
        return ""
    if isinstance(val, float):
        if math.isnan(val):
            return ""
        # If it's an integer-like float (e.g., 13092.0), return without .0
        if val.is_integer():
            return str(int(val))
        return str(val)
    if isinstance(val, (int,)):
        return str(val)
    return str(val).strip()


def _normalize_shipto(s: str) -> str:
    """Normalize ship-to strings for robust comparisons."""
    if s is None:
        return ""
    # Standardize whitespace + pipe formatting.
    s = str(s).replace("\r", " ").replace("\n", " ")
    s = re.sub(r"\s*\|\s*", " | ", s)
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def _canonical_shipto(s: str) -> str:
    """A looser canonicalization used for fuzzy ship-to matching.

    Wrangler's saved ship-to labels often abbreviate (ST vs STREET), omit punctuation,
    and may include ZIP+4. The PDF-extracted 'shipTo' string can include commas/INC/etc.
    This helper reduces those differences so we can reliably detect the default
    "THE SOURCING GROUP" destination.
    """
    if s is None:
        return ""
    s = str(s).upper()
    # Replace common punctuation with spaces
    s = re.sub(r"[\.,]", " ", s)
    # Normalize street words
    s = s.replace("STREET", "ST")
    s = s.replace("AVENUE", "AVE")
    s = s.replace("ROAD", "RD")
    s = s.replace("DRIVE", "DR")
    # Remove common legal suffixes
    for tok in (" INC ", " INCORPORATED ", " LLC "):
        s = s.replace(tok, " ")
    # Collapse whitespace
    s = re.sub(r"\s+", " ", s).strip()
    return s


def is_default_sourcing_group_shipto(shipto_text: str) -> bool:
    """Return True if shipto_text refers to THE SOURCING GROUP at 4560 36TH ST, Orlando, FL 32811."""
    norm = _normalize_shipto(shipto_text)
    # Fast-path exact-ish match
    if norm == _normalize_shipto(DEFAULT_SHIPTO_VALUE):
        return True

    canon = _canonical_shipto(shipto_text)
    # Fuzzy token match: tolerate abbreviations and ZIP+4.
    required = [
        "THE SOURCING GROUP",
        "4560",
        "36TH",
        "ORLANDO",
        "FL",
        "32811",
    ]
    return all(tok in canon for tok in required)


def find_po_csv_path(po_number: str) -> str:
    """Find a PO CSV in PDFS_DIR.

    Prefers an exact '<po>.csv'. Otherwise, falls back to a wildcard
    search for '*<po>*...*.csv' and chooses the most recently modified.
    Returns an empty string if nothing is found.
    """
    po = str(po_number or "").strip()
    if not po:
        return ""                       # '*' + '' + '*.csv' would match every order's file
    exact = os.path.join(PDFS_DIR, f"{po}.csv")
    if os.path.exists(exact):
        return exact

    try:
        # Fallback: a file whose name contains the PO as a WHOLE number — PO
        # 31654 must never pick up 316542.csv (another order's address).
        whole = re.compile(r"(?<!\d)" + re.escape(po) + r"(?!\d)")
        candidates = [fp for fp in glob.glob(os.path.join(PDFS_DIR, f"*{po}*.[cC][sS][vV]"))
                      if whole.search(os.path.basename(fp))]
        if not candidates:
            return ""
        candidates.sort(key=lambda fp: os.path.getmtime(fp), reverse=True)
        return candidates[0]
    except Exception:
        return ""


def load_shipto_data_from_csv(po_number: str) -> dict:
    """Load ship-to data from the PO's CSV.
    
    Returns a dict with keys:
    - 'shipTo': Full ship-to text from column C (index 2)
    - 'company': shipToCompany from column K (index 10)
    - 'attention': shipToAttention from column L (index 11)
    - 'street': shipToStreet from column M (index 12)
    - 'city': shipToCity from column N (index 13)
    - 'state': shipToState from column O (index 14)
    - 'zip': shipToZip from column P (index 15)
    """
    csv_path = find_po_csv_path(po_number)
    if not csv_path:
        log(f"[WARN] PO CSV not found for {po_number}: {os.path.join(PDFS_DIR, f'{po_number}.csv')}")
        return {}

    # Try multiple encodings in order of likelihood
    encodings = ['utf-8-sig', 'cp1252', 'latin-1', 'utf-8', 'iso-8859-1']
    
    for encoding in encodings:
        try:
            with open(csv_path, newline='', encoding=encoding) as f:
                reader = csv.reader(f)
                rows = list(reader)
                
                # Skip header row (row 0), data starts at row 1
                if len(rows) < 2:
                    log(f"[WARN] CSV file for {po_number} has insufficient data rows")
                    return {}
                
                data_row = rows[1]  # First data row
                
                # Build result dict with coerced values
                result = {
                    'shipTo': coerce_str(data_row[2]) if len(data_row) > 2 else "",
                    'company': coerce_str(data_row[10]) if len(data_row) > 10 else "",
                    'attention': coerce_str(data_row[11]) if len(data_row) > 11 else "",
                    'street': coerce_str(data_row[12]) if len(data_row) > 12 else "",
                    'city': coerce_str(data_row[13]) if len(data_row) > 13 else "",
                    'state': coerce_str(data_row[14]) if len(data_row) > 14 else "",
                    'zip': coerce_str(data_row[15]) if len(data_row) > 15 else "",
                }
                
                log(f"[INFO] Successfully read CSV with {encoding} encoding")
                return result
                
        except UnicodeDecodeError:
            # Try next encoding
            continue
        except Exception as e:
            log(f"[WARN] Failed reading PO CSV '{csv_path}' with {encoding}: {e}")
            return {}
    
    # If all encodings failed
    log(f"[ERROR] Could not read CSV '{csv_path}' with any supported encoding")
    return {}


def zip5(raw) -> str:
    """'275919260' / '27591-9260' -> '27591'.  (The old code cut the ZIP to its
    first 7 characters to fit the form, turning a ZIP+4 into a wrong number.)"""
    digits = re.sub(r"\D", "", coerce_str(raw))
    if len(digits) in (3, 4):           # leading zero lost upstream (e.g. a CSV re-saved by Excel)
        return digits.zfill(5)
    if len(digits) == 8:                # same, on a ZIP+4
        return digits.zfill(9)[:5]
    return digits[:5] if len(digits) >= 5 else coerce_str(raw)


def wait_for_shipto_data(client_po: str):
    """Return ship-to data for client_po, pausing when the address CSV is missing.

    If no CSV with a ship-to address is found, emit an '[ADDRESS_MISSING]'
    marker line (the TSG app watches for it and shows a Try Again / Skip
    popup) and wait for the decision:
      - 'retry <po>' -> look for the CSV again
      - 'skip <po>'  -> return None so the caller skips this order
    Replies tagged with a different PO are ignored, and so is anything typed
    before the prompt appeared.  Never falls back to the default Sourcing
    Group address.
    """
    while True:
        shipto_data = load_shipto_data_from_csv(client_po)
        if shipto_data and shipto_data.get('shipTo'):
            return shipto_data
        decision = tc.ask_address_decision(client_po, [
            "",
            f"[WARN] No address CSV found for Client PO {client_po} in {PDFS_DIR}",
            f"[ADDRESS_MISSING] {client_po}",
            "[ACTION REQUIRED] Missing ship-to address — choose Try Again or Skip in the TSG app.",
            f"(Running standalone? Type 'retry {client_po}' or 'skip {client_po}' and press Enter.)",
        ])
        if decision == "skip":
            log(f"[INFO] Skipping Client PO {client_po} — no ship-to address.")
            return None
        log(f"[INFO] Checking again for the address CSV of Client PO {client_po}...")


def coerce_date(val) -> str:
    """Return a mm/dd/yyyy string for dates coming from Excel/datetime/strings."""
    if val is None:
        return ""
    # Already a string → trust it
    if isinstance(val, str):
        return val.strip()
    # datetime/date → format it
    if isinstance(val, (datetime.datetime, datetime.date)):
        return val.strftime("%m/%d/%Y")
    # Excel may pass floats (serials) or something odd; fall back to str
    return coerce_str(val)

def get_next_business_day(from_date=None):
    d = from_date or datetime.date.today()
    one_day = datetime.timedelta(days=1)
    d += one_day
    while d.weekday() > 4:  # Sat=5, Sun=6
        d += one_day
    return d

def _logged_in(driver) -> bool:
    """The order menu (#p7SOPt_2) only exists once signed in."""
    try:
        return bool(driver.find_elements(By.ID, "p7SOPt_2"))
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return False


def _login_form_showing(driver) -> bool:
    try:
        els = driver.find_elements(By.ID, "login_email")
        return bool(els) and els[0].is_displayed()
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return False


def _fill_login_form(driver) -> None:
    email_el = driver.find_element(By.ID, "login_email")
    if (email_el.get_attribute("value") or "").strip() != EMAIL:
        email_el.clear()
        email_el.send_keys(EMAIL)
    pwd_el = driver.find_element(By.ID, "login_password")
    if not (pwd_el.get_attribute("value") or ""):
        pwd_el.clear()
        pwd_el.send_keys(PASSWORD)


def login(driver):
    """Sign in to Wrangler B2B.  A person has to pass the site's verification;
    everything around that is tolerant of how they do it:

      * the 'confirm you are human' page may come first (or later) — handled;
      * clicking 'Verification Complete' in the app makes the script press
        Sign In; pressing Sign In yourself works just as well — the script
        notices it is signed in and moves on instead of crashing looking for a
        button that is gone;
      * already signed in (re-login after a hiccup) is recognised and skipped.
    """
    require_credentials()
    driver.get(LOGIN_URL)

    def landed():
        if _login_form_showing(driver):     # first: the form wins over everything else on the page
            return "form"
        if _refusal_showing(driver):        # 'request blocked' (a VPN): no form will ever come
            return "refused"
        if _bot_check_showing(driver):
            return "bot"
        if _logged_in(driver):
            return "in"
        return None

    where = None
    for _ in range(5):
        where = tc.wait_until(landed, timeout=60, poll=0.4, desc="the Wrangler login page")
        if where == "refused":
            stop_if_refused(driver)         # raises: the run ends here, with the reason
            continue                        # (the page moved on by itself — look again)
        if where != "bot":
            break
        handle_bot_check(driver)
    if where == "in":
        log("[INFO] Already signed in to Wrangler.")
        return
    if where != "form":
        raise RuntimeError("The Wrangler login form never appeared.")

    def _press_sign_in():
        btns = [b for b in driver.find_elements(By.CSS_SELECTOR, "button[type='submit']")
                if b.is_displayed()]
        if btns:
            safe_click(driver, btns[0])

    def _signed_in():
        return _logged_in(driver) and not _login_form_showing(driver)

    clicked_at = time.time()

    def outcome():
        if _signed_in():
            return "in"
        if _refusal_showing(driver):
            return "refused"
        if _bot_check_showing(driver):
            return "bot"
        # A verification step can reload the page to a BLANK sign-in form.
        # Only call it "back" once the page has had time to move on.
        if _login_form_showing(driver) and time.time() - clicked_at > 12:
            return "form"
        return None

    # A round = the person does the verification, then Sign In (theirs or
    # ours).  If the form comes back blank the person is asked again — its
    # verification has to be redone, which this script must never attempt.
    for round_no in (1, 2, 3):
        _fill_login_form(driver)
        was_hidden = tc.window_is_hidden(driver)
        if was_hidden:
            tc.show_window(driver)
        try:
            lines = ([
                "Please complete any login verification in the browser window now",
                "(CAPTCHA checkbox, 'I'm not a robot', or any pre-login security step), then click",
                "'Verification Complete' in the TSG app — or just click Sign In yourself; either works.",
            ] if round_no == 1 else [
                "The Wrangler sign-in page came back and needs its verification again.",
                "Complete it in the browser window, then click 'Verification Complete' in the TSG app",
                "— or click Sign In yourself.",
            ])
            # (the question also ends by itself when the site answers with its
            #  'request blocked' page — nobody can do anything on that one)
            res = tc.ask_human("wrangler", "login", lines,
                               condition=lambda: _signed_in() or _refusal_showing(driver),
                               timeout=HUMAN_TIMEOUT)
        finally:
            if was_hidden:
                tc.hide_window(driver)
        stop_if_refused(driver)
        if _signed_in():
            return
        if res in ("eof", "timeout"):
            raise RuntimeError("Wrangler's login needs a person for its verification step, and nobody "
                               "completed it" + (" in time." if res == "timeout" else "."))

        # The operator says the verification is done: press Sign In for them.
        handle_bot_check(driver)
        if _login_form_showing(driver):
            _fill_login_form(driver)      # a refresh during verification can blank the form
            _press_sign_in()
        clicked_at = time.time()

        result = None
        for _ in range(4):
            try:
                result = tc.wait_until(outcome, timeout=60, poll=0.4, desc="Wrangler to finish signing in")
            except TimeoutException:
                result = None
                break
            if result == "refused":
                stop_if_refused(driver)     # raises: the run ends here, with the reason
                continue
            if result != "bot":
                break
            handle_bot_check(driver)
            clicked_at = time.time()
        if result == "in":
            return
        if result == "form" and round_no < 3:
            log("[WARN] The sign-in form is showing again — its verification has to be redone.")
            continue
        break

    snippet = " ".join((driver.execute_script("return document.body.innerText") or "").split())[:240]
    raise RuntimeError("Wrangler sign-in did not complete — check the Wrangler email/password in "
                       "Manage Profiles and that the verification was passed. Page says: " + snippet)


def login_then_park(driver):
    """Session login hook: sign in, then (Background mode) park the window."""
    login(driver)
    if WRG_BROWSER_MODE == "background":
        tc.hide_window(driver)
        log("[INFO] Signed in — browser window parked off-screen. It comes back if Wrangler needs you.")


def open_order_menu(driver):
    wait = WebDriverWait(driver, 10)
    
    # Wait for any overlays/preloaders to disappear
    wait_for_overlay_gone(driver, timeout=15)
    time.sleep(0.5)
    
    # Wait for the order menu button to be clickable
    order_menu_btn = wait.until(EC.element_to_be_clickable((By.ID, "p7SOPt_2")))
    
    # Use safe_click to handle any remaining interception issues
    safe_click(driver, order_menu_btn)
    
    # Wait for the New Draft option to appear
    wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "a.pop-newdraft")))


def to_text(x) -> str:
    """Coerce Excel/CSV values (floats, NaN, ints, None, etc.) to a clean string."""
    if x is None:
        return ""
    if isinstance(x, float):
        if math.isnan(x):
            return ""
        if x.is_integer():
            return str(int(x))
        return str(x)
    return str(x).strip()


# ─── SHIP-DATE CALENDAR (jQuery UI datepicker) ────────────────────────────────
# Wrangler's "desired delivery date" field (input[name='desired_delivery_date'])
# is a jQuery UI 1.14 datepicker configured minDate:1, maxDate:730,
# numberOfMonths:1, showOtherMonths:false and beforeShowDay = weekdays only.
# Two consequences the old one-line pick ignored:
#   * the grid only ever holds days of the month currently on screen, and
#   * only weekdays from tomorrow onward carry data-handler='selectDay' —
#     every other cell renders as an empty, unclickable <td>.
# So as soon as the next business day rolled into the following month the old
#     //td[@data-handler='selectDay']/a[text()='{day}']
# matched nothing, element_to_be_clickable timed out, and because that bubbles
# out of create_new_draft the per-order handler re-raised and killed the run.
# (Verified live on 30 Oct 2026: with minDate = Sat 31 Oct the October grid
# contains ZERO selectable cells, so every order crashed.)
# These helpers walk the calendar to the target month first and then match the
# cell on its data-month/data-year, so the wrong month can never be clicked.

_DP_MONTHS = ["january", "february", "march", "april", "may", "june", "july",
              "august", "september", "october", "november", "december"]

# Hard stop on the month walk.  maxDate is 730 days out, so 24 hops reaches any
# date the site will accept; beyond that the calendar is misbehaving and we must
# not spin forever.
_DP_MAX_HOPS = 24


def _dp_rendered(el):
    """True if el is actually laid out on screen.

    jQuery UI positions the calendar 'fixed' when its input sits inside a fixed
    container (the fancybox popup does), so a non-zero box is kept as a second
    signal rather than trusting is_displayed() alone.  A closed datepicker stays
    in the DOM at display:none and measures 0, so this stays honest.
    """
    try:
        if el.is_displayed():
            return True
        return bool(el.size.get("height"))
    except StaleElementReferenceException:
        return False


def _dp_root(driver):
    """The on-screen jQuery UI datepicker, or None if it is not open."""
    for sel in ("#ui-datepicker-div", ".ui-datepicker-inline", ".ui-datepicker"):
        for el in driver.find_elements(By.CSS_SELECTOR, sel):
            if _dp_rendered(el):
                return el
    return None


def _dp_shown_month(driver):
    """(year, month0) drawn in the datepicker header, or None if unreadable."""
    root = _dp_root(driver)
    if root is None:
        return None

    # changeMonth/changeYear style — unused by Wrangler today, but free to support.
    try:
        m_sel = root.find_element(By.CSS_SELECTOR, "select.ui-datepicker-month")
        y_sel = root.find_element(By.CSS_SELECTOR, "select.ui-datepicker-year")
        return int(y_sel.get_attribute("value")), int(m_sel.get_attribute("value"))
    except (NoSuchElementException, StaleElementReferenceException, TypeError, ValueError):
        pass

    # Plain title style: "November 2026".
    try:
        m_txt = root.find_element(By.CSS_SELECTOR, ".ui-datepicker-month").text.strip().lower()
        y_txt = root.find_element(By.CSS_SELECTOR, ".ui-datepicker-year").text.strip()
        for i, name in enumerate(_DP_MONTHS):
            if m_txt and name.startswith(m_txt):
                return int(y_txt), i
    except (NoSuchElementException, StaleElementReferenceException, ValueError):
        pass

    # Last resort: read it off any selectable cell.
    for td in driver.find_elements(By.CSS_SELECTOR, "td[data-handler='selectDay']"):
        try:
            return int(td.get_attribute("data-year")), int(td.get_attribute("data-month"))
        except (StaleElementReferenceException, TypeError, ValueError):
            continue
    return None


def _dp_month_label(shown):
    """'November 2026' from a (year, month0) tuple, for log lines."""
    if not shown:
        return "an unreadable month"
    return f"{_DP_MONTHS[shown[1]].title()} {shown[0]}"


def _dp_day_link(driver, d):
    """The clickable <a> for date d, or None.

    Matched on the cell's data-month (0-based) and data-year so a same-numbered
    day belonging to another month can never be returned.
    """
    xp = (f"//td[@data-handler='selectDay' and @data-month='{d.month - 1}' "
          f"and @data-year='{d.year}']/a[normalize-space(text())='{d.day}']")
    for el in driver.find_elements(By.XPATH, xp):
        if _dp_rendered(el):
            return el
    return None


def _dp_hop(driver, forward=True):
    """Step the calendar one month.  False if it would not / could not move."""
    before = _dp_shown_month(driver)
    cls = "ui-datepicker-next" if forward else "ui-datepicker-prev"
    arrow = None
    for a in driver.find_elements(By.CSS_SELECTOR, f"a.{cls}"):
        if _dp_rendered(a):
            arrow = a
            break
    if arrow is None:
        return False
    # At minDate/maxDate jQuery UI greys the arrow out and drops its data-handler.
    if "ui-state-disabled" in (arrow.get_attribute("class") or ""):
        log(f"[WARN] Calendar will not move past {_dp_month_label(before)} "
            f"({'maxDate' if forward else 'minDate'} reached).")
        return False
    safe_click(driver, arrow)
    try:
        WebDriverWait(driver, 5).until(
            lambda _d: _dp_shown_month(driver) not in (None, before)
        )
    except TimeoutException:
        return False
    return True


def _dp_next_available(driver, not_before):
    """Click the earliest selectable day on/after not_before.  Returns it, or None."""
    for _ in range(_DP_MAX_HOPS):
        best = None
        for td in driver.find_elements(By.CSS_SELECTOR, "td[data-handler='selectDay']"):
            try:
                cand = datetime.date(int(td.get_attribute("data-year")),
                                     int(td.get_attribute("data-month")) + 1,
                                     int(td.text.strip()))
            except (StaleElementReferenceException, TypeError, ValueError):
                continue
            if cand >= not_before and (best is None or cand < best[0]):
                best = (cand, td)
        if best is not None:
            link = _dp_day_link(driver, best[0])
            if link is not None:
                safe_click(driver, link)
                return best[0]
        if not _dp_hop(driver, forward=True):
            return None
    return None


def _dp_field_value(driver):
    """Whatever the datepicker wrote into the desired-delivery-date input."""
    try:
        el = driver.find_element(By.CSS_SELECTOR, "input[name='desired_delivery_date']")
        return (el.get_attribute("value") or "").strip()
    except (NoSuchElementException, StaleElementReferenceException):
        return ""


def _dp_verify(driver, expected):
    """Fail loudly if the form did not receive the date we clicked."""
    try:
        WebDriverWait(driver, 5).until(lambda d: _dp_field_value(d))
    except TimeoutException:
        pass
    raw = _dp_field_value(driver)
    if not raw:
        log("[WARN] Could not read the desired-delivery-date field back; "
            "continuing on the clicked date.")
        return
    for fmt in ("%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d"):
        try:
            got = datetime.datetime.strptime(raw, fmt).date()
        except ValueError:
            continue
        if got != expected:
            debug_dump(driver, "ship_date_mismatch")
            raise RuntimeError(
                f"Ship date mismatch: clicked {expected:%Y-%m-%d} but the draft "
                f"form shows {raw!r}."
            )
        return
    log(f"[WARN] Unrecognized ship-date format {raw!r} in the draft form; "
        "continuing on the clicked date.")


def select_ship_date(driver, ship_date, timeout=WAIT_SHORT):
    """Pick ship_date in the draft popup's calendar, flipping months as needed.

    Returns the date actually selected.  If the exact day is unavailable (a
    holiday blackout, say) the next selectable day is taken and logged loudly —
    a shifted ship date beats aborting the whole run.
    """
    try:
        WebDriverWait(driver, timeout).until(lambda d: _dp_root(d) is not None)
    except TimeoutException:
        debug_dump(driver, "ship_date_no_calendar")
        raise RuntimeError(
            "The ship-date calendar never opened in the New Draft popup "
            "(expected a jQuery UI datepicker after tabbing out of the name field)."
        )

    shown = _dp_shown_month(driver)
    log(f"[INFO] Ship date wanted: {ship_date:%a %d %b %Y} "
        f"(calendar opened on {_dp_month_label(shown)}).")

    target = (ship_date.year, ship_date.month - 1)
    picked = None

    # 1) Walk to the target month, then click the exact day.
    for _ in range(_DP_MAX_HOPS):
        link = _dp_day_link(driver, ship_date)
        if link is not None:
            safe_click(driver, link)
            picked = ship_date
            break
        shown = _dp_shown_month(driver)
        if shown is None or shown == target:
            break          # right month on screen, but that day is not selectable
        if not _dp_hop(driver, forward=target > shown):
            break

    # 2) Exact day unavailable — take the next selectable one rather than abort.
    if picked is None:
        picked = _dp_next_available(driver, ship_date)
        if picked is None:
            debug_dump(driver, "ship_date_pick")
            raise RuntimeError(
                f"Could not select ship date {ship_date:%Y-%m-%d} in the draft "
                f"calendar (stuck on {_dp_month_label(_dp_shown_month(driver))})."
            )
        log(f"[WARN] {ship_date:%a %d %b %Y} is not selectable in Wrangler's "
            f"calendar — using the next available date {picked:%a %d %b %Y}.")

    # 3) Confirm the form actually took it.
    _dp_verify(driver, picked)
    log(f"[OK] Ship date set to {picked:%a %d %b %Y}.")
    return picked


def create_new_draft(driver, draft_name, ship_date):
    wait = WebDriverWait(driver, 10)
    
    # Wait for any overlays to disappear first
    wait_for_overlay_gone(driver, timeout=15)
    time.sleep(0.5)

    # Open the "New Draft" popup - wait for it to be clickable and use safe_click
    new_draft_btn = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "a.pop-newdraft")))
    safe_click(driver, new_draft_btn)

    # Safely send the draft name and tab to the date field
    safe_name = to_text(draft_name)
    wait.until(EC.visibility_of_element_located(
        (By.ID, "pfm-newdraft"))
    ).send_keys(safe_name + "\t")

    # Pick the ship date from the calendar.  Walks to the right month first —
    # the next business day often lands in the FOLLOWING month (see the
    # SHIP-DATE CALENDAR notes above).
    select_ship_date(driver, ship_date)

    # Click "Save New Draft"
    driver.find_element(
        By.XPATH, "//button[@onclick='save_new_draft()']"
    ).click()

    # Make closing the popup optional / resilient
    try:
        # Old behaviour: explicit close button
        close_btn = WebDriverWait(driver, 8).until(
            EC.element_to_be_clickable(
                (By.XPATH, "//button[@onclick='preloadCloseWindow()']")
            )
        )
        close_btn.click()
    except TimeoutException:
        # If the site changed and there is no close button anymore,
        # just wait briefly for the popup/overlay to disappear and continue.
        try:
            WebDriverWait(driver, 8).until(
                EC.invisibility_of_element_located(
                    (By.ID, "fancybox-wrap")
                )
            )
        except TimeoutException:
            # As a last resort, just continue
            pass
    
    # Final wait for any overlays to clear before moving on
    wait_for_overlay_gone(driver, timeout=10)



def find_wrangler_upload_file(order_no: str) -> str:
    """Newest Wrangler batch file for this order in the download folder.
    Raises FileNotFoundError when there is none."""
    # whole-number match only: order 2454 must not pick up order 24544's file
    pattern1 = os.path.join(DOWNLOAD_FOLDER, f"*{order_no}*wrangler*.*")
    candidates = [f for f in glob.glob(pattern1) if f.lower().endswith((".xml", ".xlsx"))
                  and tc.names_number(f, order_no)]
    if not candidates:
        pattern2 = os.path.join(DOWNLOAD_FOLDER, f"*{order_no}*.*")
        candidates = [f for f in glob.glob(pattern2) if f.lower().endswith((".xml", ".xlsx"))
                      and "broberry_" not in os.path.basename(f).lower()
                      and tc.names_number(f, order_no)]
    if not candidates:
        raise FileNotFoundError(f"No Wrangler upload file for order {order_no} in {DOWNLOAD_FOLDER}")
    # Newest file first — an old export for a re-used order number must not win
    candidates.sort(key=lambda fp: os.path.getmtime(fp), reverse=True)
    return candidates[0]


def _visible_site_messages(driver) -> str:
    """Any alert/error text Wrangler is showing (used to explain a pad mismatch)."""
    try:
        found = driver.execute_script(r"""
            return [...document.querySelectorAll(".alert, .error, .warning, [role='alert'], .errorMsg, .error-message")]
                .filter(function(e){ return (e.offsetParent || e.getClientRects().length) && (e.innerText || '').trim(); })
                .map(function(e){ return (e.innerText || '').replace(/\s+/g, ' ').trim().slice(0, 160); })
                .filter(function(t, i, a){ return a.indexOf(t) === i; }).slice(0, 3);
        """) or []
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return ""
    return " | ".join(found)


def upload_batch_order(driver, upload_path: str):
    """Batch Order page: load the file and add its items to the order pad.
    The caller proves the result with verify_wrangler_pad()."""
    wait = WebDriverWait(driver, 60)
    driver.get(BATCH_ORDER_URL)

    # Wait for page to load and any overlays to clear
    wait_ready(driver, timeout=25)
    handle_bot_check(driver)
    wait_for_overlay_gone(driver, timeout=15)

    file_input = wait.until(EC.presence_of_element_located((By.ID, "load_items_file")))
    driver.execute_script("arguments[0].style.display = 'block';", file_input)

    log(f"[INFO] Uploading file: {upload_path}")
    file_input.send_keys(upload_path)
    time.sleep(3)       # the site parses the file before the Add button is usable (the proven wait)
    add_btn = wait.until(EC.element_to_be_clickable((
        By.XPATH, "//button[contains(@onclick,'add_ecat_items_to_cart_alert')]"
    )))
    safe_click(driver, add_btn)
    time.sleep(2)       # verify_wrangler_pad() polls the badge for the rest
    return upload_path


def wait_ready(driver, timeout=25):
    WebDriverWait(driver, timeout).until(
        lambda d: d.execute_script("return document.readyState") == "complete"
    )

def wait_for_overlay_gone(driver, timeout=20):
    """Wait for common overlays/spinners to go away."""
    wait = WebDriverWait(driver, timeout)
    try:
        wait.until(EC.invisibility_of_element_located(
            (By.CSS_SELECTOR, ".fancybox-overlay, .modal-backdrop, .blockUI, .loading-overlay, .loading, [id^='fs-preloader']")
        ))
    except TimeoutException:
        pass


def safe_click(driver, el):
    """Click element, falling back to JavaScript if intercepted or not interactable."""
    from selenium.common.exceptions import ElementClickInterceptedException, ElementNotInteractableException
    try:
        el.click()
    except (ElementClickInterceptedException, ElementNotInteractableException) as e:
        log(f"[INFO] Regular click failed ({type(e).__name__}), using JavaScript click")
        driver.execute_script("arguments[0].click();", el)

def wait_modal_close(driver, timeout=10):
    """Wait for modal and overlay to disappear."""
    wait = WebDriverWait(driver, timeout)
    wait.until(EC.invisibility_of_element_located(
        (By.CSS_SELECTOR, ".fancybox-overlay")
    ))


def _dismiss_checkout_preloader(driver, timeout=25) -> None:
    """Dismiss the fs-preloader 'Continue' overlay on the checkout page.

    The overlay runs an inventory check (3-15s) and blocks every click until
    its Continue button is pressed.  Safe to call when the overlay is absent.
    """
    try:
        wait = WebDriverWait(driver, timeout)
        wait.until(EC.presence_of_element_located((By.ID, "fs-preloader-1")))
        continue_btn = wait.until(EC.visibility_of_element_located((
            By.XPATH, "//div[@id='fs-preload-continue']//button[@onclick='preloadCloseWindow()']"
        )))
        try:
            continue_btn.click()
        except Exception:
            try:
                driver.execute_script("arguments[0].click();", continue_btn)
            except Exception:
                try:
                    driver.execute_script("preloadCloseWindow();")
                except Exception as e:
                    log(f"[WARN] Could not dismiss checkout preloader: {e}")
        time.sleep(1)
        wait_for_overlay_gone(driver, timeout=10)
        log("[INFO] Checkout preloader dismissed.")
    except TimeoutException:
        pass  # overlay never appeared — nothing to dismiss


def open_and_choose_ship_to(
    driver,
    preferred_radio_id: str = None,
    preferred_value_contains: str = None,
    preferred_label_contains: str = None,
    preferred_account_number: str = None,
    max_retries: int = 5,
):
    """
    Open the Ship-To modal and select the specified ship-to address.

    Rewritten 2026-08-28 after catching the failure live:  the native click on
    the Ship-To button is reliably intercepted on this page, and the old code
    then fired a JS click as fallback — but the intercepted click had ALREADY
    triggered the fancybox, so the fallback click toggled it closed again.
    The old open-check saw the overlay during its brief open window, moved on,
    and then waited forever for radios inside a closed modal ("Wrangler just
    stops and moves on").

    Fixes here:
      - a SINGLE JS click per attempt (never native-then-JS double fire)
      - modal-open and radios-VISIBLE are verified as one unit per attempt
      - page refresh between attempts re-dismisses the inventory preloader
      - only visible radios are considered for selection
      - no silent fallback to an arbitrary radio
    """
    wait = WebDriverWait(driver, 25)

    def _visible_radios():
        out = []
        try:
            for r in driver.find_elements(By.CSS_SELECTOR, "input[name='add_addresses1']"):
                try:
                    if r.is_displayed() and (r.size or {}).get("height", 0) > 0:
                        out.append(r)
                except StaleElementReferenceException:
                    continue
        except Exception:
            pass
        return out

    def _click_shipto_button():
        try:
            btn = wait.until(EC.presence_of_element_located((
                By.CSS_SELECTOR, "button.pop-myShipTos-1, button[class*='pop-myShipTos']"
            )))
        except TimeoutException:
            btn = wait.until(EC.presence_of_element_located((
                By.XPATH, "//button[contains(., \"Available Ship-To\") or contains(., \"Ship-To\")]"
            )))
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
        driver.execute_script("arguments[0].click();", btn)   # single JS click only
        log("[DEBUG] Ship-To button JS-clicked")

    opened = False
    for attempt in range(1, max_retries + 1):
        log(f"[DEBUG] Ship-To modal attempt {attempt}/{max_retries}")
        if _visible_radios():
            opened = True
            break
        try:
            _click_shipto_button()
        except Exception as e:
            log(f"[WARN] Could not click Ship-To button: {e}")
        end = time.time() + 6
        while time.time() < end:
            if _visible_radios():
                opened = True
                break
            time.sleep(0.25)
        if opened:
            break
        log(f"[WARN] Ship-To modal not open with visible radios after attempt {attempt}.")
        debug_dump(driver, f"modal_not_open_attempt_{attempt}")
        if attempt < max_retries:
            log("[INFO] Refreshing checkout page and retrying...")
            driver.refresh()
            time.sleep(4)
            try:
                WebDriverWait(driver, 15).until(
                    lambda d: d.execute_script("return document.readyState") == "complete"
                )
            except TimeoutException:
                pass
            _dismiss_checkout_preloader(driver, timeout=20)
            wait_for_overlay_gone(driver, timeout=10)
            time.sleep(1)

    if not opened:
        raise TimeoutException(
            "Ship-To modal never opened with visible radios after multiple attempts."
        )
    log("[DEBUG] Ship-To modal open — radios visible.")

    # ── Select the requested radio (visible instances only) ──────────────────
    all_radios = _visible_radios()
    chosen_radio = None

    for radio in all_radios:
        radio_id = radio.get_attribute("id")
        radio_val = radio.get_attribute("value") or ""
        try:
            label = driver.find_element(By.XPATH, f"//label[input[@id='{radio_id}']]")
            label_text = label.text
        except NoSuchElementException:
            label_text = ""

        # The radio id is only a POSITION in the list ('add_addresses-4' = the
        # fifth entry).  If an address is ever added above it, that id belongs
        # to another company — so the id counts only when the entry also says
        # who it is.
        says_who = bool(
            (preferred_value_contains and preferred_value_contains in radio_val)
            or (preferred_label_contains and preferred_label_contains in label_text)
            or (preferred_account_number and f"account_number={preferred_account_number}" in radio_val))
        if preferred_radio_id and radio_id == preferred_radio_id:
            if says_who or not (preferred_value_contains or preferred_label_contains
                                or preferred_account_number):
                chosen_radio = radio
                log(f"[INFO] Matched ship-to by radio ID: {radio_id}")
                break
            log(f"[WARN] Ship-to entry {radio_id} is no longer the expected company "
                f"('{label_text[:60]}') — the list has changed; matching by name/account instead.")
            continue
        if preferred_value_contains and preferred_value_contains in radio_val:
            chosen_radio = radio
            log(f"[INFO] Matched ship-to by value substring: '{preferred_value_contains}'")
            break
        if preferred_label_contains and preferred_label_contains in label_text:
            chosen_radio = radio
            log(f"[INFO] Matched ship-to by label substring: '{preferred_label_contains}'")
            break
        if preferred_account_number and f"account_number={preferred_account_number}" in radio_val:
            chosen_radio = radio
            log(f"[INFO] Matched ship-to by account number: {preferred_account_number}")
            break

    if chosen_radio is None:
        # Never gamble on an arbitrary ship-to — a wrong pick means the order
        # ships/bills against the wrong account, silently.
        debug_dump(driver, "shipto_no_match")
        labels = []
        for radio in all_radios[:10]:
            try:
                rid = radio.get_attribute("id")
                lab = driver.find_element(By.XPATH, f"//label[input[@id='{rid}']]").text
                labels.append(f"{rid}: {lab[:80]}")
            except Exception:
                continue
        raise RuntimeError(
            "No ship-to radio matched THE SOURCING GROUP criteria. "
            f"Available options: {labels}"
        )

    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", chosen_radio)
    if not chosen_radio.is_selected():
        try:
            safe_click(driver, chosen_radio)
            log("[DEBUG] Radio button clicked successfully")
        except Exception as e:
            log(f"[WARN] Regular click failed: {e}, using JavaScript to select radio...")
            driver.execute_script("""
                arguments[0].checked = true;
                arguments[0].dispatchEvent(new Event('change', { bubbles: true }));
                arguments[0].dispatchEvent(new Event('click', { bubbles: true }));
            """, chosen_radio)
            log("[DEBUG] Radio button selected via JavaScript")


def _dropship_form_values(driver) -> dict:
    """What the drop-ship form actually holds right now."""
    try:
        return driver.execute_script(r"""
            function v(id){ var e = document.getElementById(id); return e ? String(e.value || '') : null; }
            return {country: v('fm-shipTo-country'), contact: v('fm-addrbook-contactName'),
                    addr1: v('fm-shipTo-addr-1'), addr2: v('fm-shipTo-addr-2'), city: v('fm-shipTo-city'),
                    state: v('fm-shipTo-state'), zip: v('fm-shipTo-zipcode'), email: v('email'),
                    instructions: v('fm-shipTo-instructions')};
        """) or {}
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return {}


def _type_plain(driver, element_id: str, value: str, wait) -> None:
    el = wait.until(EC.presence_of_element_located((By.ID, element_id)))
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
    el.clear()
    if value:
        el.send_keys(value)


def fill_drop_ship_form(driver, shipto_data: dict):
    """Fill the drop-ship form from the PO's CSV, then read every field back
    and require it to hold what was typed.

    The old version logged a [WARN] per field it could not set and carried on;
    here a field that did not take its value stops the order."""
    wait = WebDriverWait(driver, 15)
    log("[INFO] Filling drop ship form...")

    country_select = wait.until(EC.element_to_be_clickable((By.ID, "fm-shipTo-country")))
    Select(country_select).select_by_value("USA")
    log("[INFO] Set country to United States")
    time.sleep(1)  # the state dropdown repopulates after the country changes

    contact_name = shipto_data.get('company', '')
    street = shipto_data.get('street', '')
    attention = (shipto_data.get('attention', '') or '')[:50]       # field max 50 chars
    city = shipto_data.get('city', '')
    state_abbrev = (shipto_data.get('state', '') or '').upper()
    zipcode = zip5(shipto_data.get('zip', ''))
    email_text = "sales@broberry.com"
    instructions_text = "FedEx Ground 955617339"

    _type_plain(driver, "fm-addrbook-contactName", contact_name, wait)
    _type_plain(driver, "fm-shipTo-addr-1", street, wait)
    _type_plain(driver, "fm-shipTo-addr-2", attention, wait)
    _type_plain(driver, "fm-shipTo-city", city, wait)
    if state_abbrev:
        state_select = wait.until(EC.element_to_be_clickable((By.ID, "fm-shipTo-state")))
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", state_select)
        # The list repopulates after the country change — give the option a
        # moment to exist before deciding the state is not offered.
        picked = False
        for _ in range(16):
            try:
                Select(driver.find_element(By.ID, "fm-shipTo-state")).select_by_value(state_abbrev)
                picked = True
                break
            except (NoSuchElementException, StaleElementReferenceException):
                time.sleep(0.5)
        if not picked:
            raise tc.OrderAbort(f"State '{state_abbrev}' in the address CSV is not in Wrangler's "
                                "drop-ship state list. Fix the CSV or place this order by hand.")
    _type_plain(driver, "fm-shipTo-zipcode", zipcode, wait)
    _type_plain(driver, "email", email_text, wait)
    _type_plain(driver, "fm-shipTo-instructions", instructions_text, wait)

    # Read it all back.
    got = _dropship_form_values(driver)

    def same(a, b):
        return " ".join(str(a or "").split()).lower() == " ".join(str(b or "").split()).lower()

    want = {"contact": contact_name, "addr1": street, "addr2": attention, "city": city,
            "state": state_abbrev, "zip": zipcode}
    bad = []
    for key, value in want.items():
        held = got.get(key)
        if held is None:
            bad.append(f"{key}: field not found")
        elif not same(held, value):
            # the site may cap a field's length; a clean truncation of a long value is fine
            if value and held and str(value).lower().startswith(str(held).lower()) and len(held) >= 20:
                log(f"[WARN] Wrangler shortened the {key} field to {len(held)} characters: {held!r}")
                continue
            bad.append(f"{key}: wanted {value!r}, form holds {held!r}")
    if (got.get("country") or "") != "USA":
        bad.append(f"country: form holds {got.get('country')!r}")
    if not street or not city or not state_abbrev or not zipcode or not contact_name:
        bad.append("the address CSV is missing name/street/city/state/ZIP")
    if bad:
        debug_dump(driver, "dropship_form_failed")
        raise RuntimeError("Drop ship form did not take the address — " + "; ".join(bad)
                           + ". NOT submitting this order.")
    log(f"[INFO] Drop ship form filled and verified: {contact_name} | {street} | "
        f"{city}, {state_abbrev} {zipcode}")
    return got


# ─── USPS ADDRESS-CORRECTION GUARD (added 2026-12-04) ─────────────────────────
# At Submit Order Wrangler runs the ship-to past USPS and, when USPS answers
# with something else, shows "Verify Your Address" (ORIGINAL / SUGGESTED).
# The script used to take SUGGESTED every time without a word — PO 316841 went
# out with USPS's ZIP 36507 while the PO (and so the shop order / PM) said
# 36057, and nobody was told.  A silent USPS change could just as well move an
# order somewhere else, and Wrangler has no review pause.  So the suggestion is
# now read and compared with what was entered:
#   * cosmetic only (case, punctuation, ST/STREET-style abbreviations, a
#     ZIP+4 on the same 5-digit ZIP)                 -> accepted silently;
#   * ZIP / city / state / street number / street name changed, state the SAME
#     and (ZIP within one typo of the entered ZIP, or the city the same)
#                                                     -> accepted WITH a warning
#     in the log and in the order's [ORDER_RESULT] detail;
#   * anything bigger (state changed, or both ZIP and city changed and the ZIP
#     is not a near-typo), or a suggestion that cannot be read
#                                                     -> NOT submitted: the
#     popup is cancelled and the order ends as failed / not placed.
# Both addresses come from the radio buttons' value attributes, which the
# site fills as "address1=..||address2=..||city=..||zip=..||state=..";
# the suggested one falls back to its labelled <em> fields, the entered one
# to the drop-ship form.

_ADDRESS_NOTES = []     # warnings for the order being submitted (read by process_order)
_REVIEW_CTX = {}        # the order in hand, for the review pause: po, client_po, expected_units, lines


class AddressChangeRefused(tc.OrderAbort):
    """The USPS suggestion changes the ship-to too much to accept unseen.
    Continue was NOT clicked — the order was not submitted."""


_ADDR_ABBREV = {
    # street suffixes (USPS Publication 28 standard forms)
    "STREET": "ST", "STR": "ST", "AVENUE": "AVE", "AV": "AVE", "AVEN": "AVE", "ROAD": "RD",
    "DRIVE": "DR", "DRV": "DR", "BOULEVARD": "BLVD", "BOUL": "BLVD", "LANE": "LN", "COURT": "CT",
    "PLACE": "PL", "PARKWAY": "PKWY", "PKY": "PKWY", "HIGHWAY": "HWY", "HIWAY": "HWY",
    "CIRCLE": "CIR", "TERRACE": "TER", "TRAIL": "TRL", "SQUARE": "SQ", "EXPRESSWAY": "EXPY",
    "FREEWAY": "FWY", "CENTER": "CTR", "CENTRE": "CTR", "ROUTE": "RTE", "PLAZA": "PLZ",
    "POINT": "PT", "CROSSING": "XING", "ALLEY": "ALY", "TURNPIKE": "TPKE", "LOOP": "LOOP",
    "HEIGHTS": "HTS", "JUNCTION": "JCT", "MOUNTAIN": "MTN", "STATION": "STA", "COVE": "CV",
    # directionals
    "NORTH": "N", "SOUTH": "S", "EAST": "E", "WEST": "W",
    "NORTHEAST": "NE", "NORTHWEST": "NW", "SOUTHEAST": "SE", "SOUTHWEST": "SW",
    # unit designators: which word is used does not move a parcel; the number does
    "APARTMENT": "#", "APT": "#", "UNIT": "#", "SUITE": "#", "STE": "#", "NO": "#",
    "BUILDING": "BLDG", "FLOOR": "FL", "ROOM": "RM", "DEPARTMENT": "DEPT",
    # city words
    "SAINT": "ST", "FORT": "FT", "MOUNT": "MT",
    "POST": "PO", "BOX": "BOX",
}


def normalize_address_text(s) -> str:
    """Address text with every purely cosmetic difference removed: upper case,
    periods/apostrophes dropped, other punctuation -> space, runs of spaces
    collapsed, standard USPS abbreviations applied word by word ('Street' ->
    'ST', 'North' -> 'N', 'Suite'/'Apt'/'#' -> '#')."""
    t = coerce_str(s).upper().replace("#", " # ")
    t = re.sub(r"[.'`]", "", t)
    t = re.sub(r"[^A-Z0-9#]+", " ", t)
    # ordinal suffixes: "60TH" / "13TH" / "1ST" -> the number (USPS adds them)
    t = re.sub(r"\b(\d+)(ST|ND|RD|TH)\b", r"\1", t)
    words = [_ADDR_ABBREV.get(w, w) for w in t.split()]
    # "P O BOX" / "PO BOX" alike
    out = " ".join(words).replace("P O BOX", "PO BOX")
    return out


def _street_number(norm_street: str) -> str:
    """The house number: the first word when it starts with a digit."""
    first = (norm_street or "").split(" ", 1)[0]
    return first if first[:1].isdigit() else ""


def zip_near_typo(a: str, b: str) -> bool:
    """Two 5-digit ZIPs that are the same, or one keying slip apart: one digit
    different, or two neighbouring digits swapped (36057 <-> 36507)."""
    a, b = re.sub(r"\D", "", a or "")[:5], re.sub(r"\D", "", b or "")[:5]
    if len(a) != 5 or len(b) != 5:
        return False
    diff = [i for i in range(5) if a[i] != b[i]]
    if len(diff) <= 1:
        return True
    return (len(diff) == 2 and diff[1] == diff[0] + 1
            and a[diff[0]] == b[diff[1]] and a[diff[1]] == b[diff[0]])


def parse_address_radio_value(v) -> dict:
    """'address1=1 MAIN ST||address2=||city=X||zip=12345||state=AL' -> dict."""
    out = {}
    for part in coerce_str(v).split("||"):
        if "=" in part:
            k, val = part.split("=", 1)
            out[k.strip().lower()] = val.strip()
    return {"addr1": out.get("address1", ""), "addr2": out.get("address2", ""),
            "city": out.get("city", ""), "state": out.get("state", ""), "zip": out.get("zip", "")}


def format_address(a: dict) -> str:
    a = a or {}
    street = coerce_str(a.get("addr1")).strip()
    return f"{street}, {coerce_str(a.get('city')).strip()}, {coerce_str(a.get('state')).strip()} " \
           f"{coerce_str(a.get('zip')).strip()}".strip()


def classify_address_change(entered: dict, suggested: dict):
    """Compare the address that was entered with USPS's suggestion.

    Returns (verdict, changes): verdict is 'cosmetic' (accept silently),
    'warn' (accept, but tell a person) or 'refuse' (do not submit); changes
    names what differs beyond cosmetics.  The address2 line is the drop-ship
    ATTENTION line here (a person's name), so it is not compared as address —
    except that a unit USPS moved between the two lines still matches."""
    e1, e2 = normalize_address_text(entered.get("addr1")), normalize_address_text(entered.get("addr2"))
    s1, s2 = normalize_address_text(suggested.get("addr1")), normalize_address_text(suggested.get("addr2"))
    e_city, s_city = normalize_address_text(entered.get("city")), normalize_address_text(suggested.get("city"))
    e_state = re.sub(r"[^A-Z]", "", coerce_str(entered.get("state")).upper())
    s_state = re.sub(r"[^A-Z]", "", coerce_str(suggested.get("state")).upper())
    e_zip, s_zip = zip5(entered.get("zip")), zip5(suggested.get("zip"))

    # The PO often types the place into the wrong field: "HIALEAH, FLORIDA" as
    # the city, or the city (and state) at the end of the street line.  A
    # trailing state name/code and a trailing copy of the suggested city are
    # cosmetic, not a change of address.
    state_words = {w for w in (e_state, s_state,
                               normalize_address_text(STATE_ABBREV_MAP.get(e_state, "")),
                               normalize_address_text(STATE_ABBREV_MAP.get(s_state, ""))) if w}

    def _strip_place(text: str) -> str:
        t = (text or "").strip()
        for _ in range(2):
            for w in sorted(state_words, key=len, reverse=True):
                if t.endswith(" " + w) or t == w:
                    t = t[: len(t) - len(w)].strip()
            if s_city and t.endswith(" " + s_city):
                t = t[: len(t) - len(s_city)].strip()
        return t

    city_only_state = not _strip_place(e_city)
    if city_only_state and s_city and (e1.endswith(" " + s_city) or _strip_place(e1) != e1):
        # city box held only the state; the real city sits at the end of the street line
        e_city = s_city if e1.endswith(" " + s_city) else e_city
    e_city = _strip_place(e_city) or e_city
    e1 = _strip_place(e1) or e1

    if not (s1 or s2) or not s_city or not s_state or not re.fullmatch(r"\d{5}", s_zip or ""):
        return "refuse", ["the suggested address could not be read completely"]

    e_streets = {x for x in (e1, f"{e1} {e2}".strip()) if x}
    s_streets = {x for x in (s1, s2, f"{s1} {s2}".strip(), f"{s2} {s1}".strip()) if x}
    s_num = next((n for n in (_street_number(s1), _street_number(s2)) if n), "")

    changes = []
    if not (e_streets & s_streets):
        e_num = _street_number(e1)
        changes.append("street number" if e_num and s_num and e_num != s_num else "street")
    if e_city != s_city:
        changes.append("city")
    if e_state != s_state:
        changes.append("state")
    if e_zip != s_zip:
        changes.append("ZIP")

    if not changes:
        return "cosmetic", []
    if "state" in changes:
        return "refuse", changes
    if "ZIP" in changes and "city" in changes and not zip_near_typo(e_zip, s_zip):
        return "refuse", changes
    return "warn", changes


def _read_address_popup(driver) -> dict:
    """What the 'Verify Your Address' popup offers: the entered (ORIGINAL) and
    SUGGESTED addresses, from the radios' value attributes (suggested falls
    back to its <em> fields).  Missing pieces come back empty."""
    got = driver.execute_script(r"""
        function val(id){ var e = document.getElementById(id); return e ? String(e.value || '') : null; }
        function txt(id){ var e = document.getElementById(id); return e ? String(e.textContent || '').trim() : ''; }
        return {orig: val('fm-choutNumbShipTo-orig-s1'), sugg: val('fm-choutNumbShipTo-suggest-s1'),
                ems: {addr1: txt('adr1-chk-em'), addr2: txt('adr2-chk-em'), city: txt('city-chk-em'),
                      state: txt('state-chk-em'), zip: txt('zip-chk-em')}};
    """) or {}
    sugg = parse_address_radio_value(got.get("sugg")) if got.get("sugg") else {}
    if not any(sugg.values()):
        sugg = dict(got.get("ems") or {})
    orig = parse_address_radio_value(got.get("orig")) if got.get("orig") else {}
    if not any(orig.values()):
        form = _dropship_form_values(driver)
        orig = {k: form.get(k) or "" for k in ("addr1", "addr2", "city", "state", "zip")}
    return {"entered": orig, "suggested": sugg,
            "read_from": ("radio values" if got.get("sugg") else "label text" if any(sugg.values()) else "nothing")}


def _cancel_address_popup(driver) -> None:
    """Close 'Verify Your Address' WITHOUT continuing (the site's own Cancel)."""
    try:
        btns = driver.find_elements(By.XPATH, "//div[@id='address-chk-verify-2']"
                                              "//button[contains(@onclick,'cancel_chk_address_popup')]")
        if btns:
            safe_click(driver, btns[0])
        else:
            driver.execute_script("if (typeof cancel_chk_address_popup === 'function') { cancel_chk_address_popup(); }"
                                  " else if (window.jQuery && jQuery.fancybox) { jQuery.fancybox.close(); }")
        log("[INFO] Cancelled the address verification popup — Continue was NOT clicked.")
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        log(f"[WARN] Could not press Cancel on the address popup ({tc.short_err(e)}); "
            "Continue was NOT clicked either.")


def check_usps_suggestion(driver) -> None:
    """Decide on the USPS suggestion that is showing.  Returns to let the caller
    press Continue (with a warning recorded in _ADDRESS_NOTES when the ship-to
    really changed); raises AddressChangeRefused after cancelling the popup
    when the change is too big to accept unseen."""
    try:
        seen = _read_address_popup(driver)
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        _cancel_address_popup(driver)
        raise AddressChangeRefused(
            f"Wrangler/USPS suggested a different ship-to, but it could not be read ({tc.short_err(e)}). "
            "Order NOT submitted — check the address and place this order by hand.")
    entered, suggested = seen["entered"], seen["suggested"]
    old, new = format_address(entered), format_address(suggested)
    verdict, changes = classify_address_change(entered, suggested)
    log(f"[INFO] USPS address check — entered: {old} | suggested: {new} (read from {seen['read_from']})")
    if verdict == "cosmetic":
        log("[INFO] The suggestion differs only in spelling/abbreviation/ZIP+4 — accepted.")
        return
    if verdict == "warn":
        note = (f"Wrangler/USPS changed the ship-to: {old} -> {new}; check the PO and correct the "
                "shop order/PM if the PO was wrong")
        log(f"[WARN] ADDRESS CHANGED BY USPS ({', '.join(changes)}): {note}")
        _ADDRESS_NOTES.append(note)
        return
    # A big change (another state, or ZIP and city both different): a person
    # decides with the PO next to it.  (Marco 2026-12-07: no review pause for a
    # ZIP correction or a minor change — those are the 'warn' case above.)
    if review_address_change(driver, old, new, changes):
        note = (f"Wrangler/USPS changed the ship-to: {old} -> {new} — accepted at the review; correct the "
                "shop order/PM if the PO was wrong")
        log(f"[WARN] ADDRESS CHANGED BY USPS ({', '.join(changes)}), accepted at the review: {note}")
        _ADDRESS_NOTES.append(note)
        return
    _cancel_address_popup(driver)
    what = ", ".join(changes) or "the address"
    raise AddressChangeRefused(
        f"Wrangler/USPS wanted to change the ship-to too much to accept unseen ({what}): {old} -> {new}. "
        "Order NOT submitted — check the address on the PO and place this order by hand.")


def review_address_change(driver, old: str, new: str, changes) -> bool:
    """A USPS change too big to accept unseen is shown to a person, with the PO
    next to it, before Continue is pressed.  Returns True when the reviewer
    says submit; cancels the popup and raises AddressChangeRefused when they
    skip the order or nobody can be asked.  Returns False (nothing asked) when
    there is no order in hand (_REVIEW_CTX empty)."""
    po = str(_REVIEW_CTX.get("po") or "").strip()
    if not po:
        return False
    units = _REVIEW_CTX.get("expected_units", "")
    who = [x for x in (_REVIEW_CTX.get("company"), _REVIEW_CTX.get("attention")) if x]
    summary = {
        "client_po": _REVIEW_CTX.get("client_po", ""),
        "expected_units": units,
        "units": str(units),            # the pad was checked against the upload file before Submit Order
        "ship_to": "\n".join(who + [new]),
        "ship_to_entered": old,
        "po_field": po,
        "lines": list(_REVIEW_CTX.get("lines") or []),
        "warnings": [f"USPS changed the ship-to ({', '.join(changes) or 'address'}). "
                     f"Entered: {old}.  USPS suggests: {new}.  Submitting uses the USPS address."],
        "blocked": "",
        "browser_mode": tc.BROWSER_MODE,
        "screenshot": tc.review_screenshot(driver, WORKSPACE_DIR, "wrangler", po),
    }
    log(f"[REVIEW] PO {po}: USPS changed the ship-to — waiting for a person to look at it.")
    decision, _ = tc.ask_review("wrangler", po, summary)
    if decision == "submit":
        log(f"[INFO] PO {po}: the reviewer accepted the USPS address.")
        return True
    _cancel_address_popup(driver)
    why = ("was skipped at the review" if decision == "skip"
           else "could not be shown to a person (no input)")
    raise AddressChangeRefused(
        f"Wrangler/USPS wanted to change the ship-to ({', '.join(changes) or 'the address'}): {old} -> {new}, "
        f"and the order {why}. Order NOT submitted — check the address on the PO and place this order by hand.")


def handle_address_verification_popup(driver, timeout=10):
    """
    Handle the 'Verify Your Address' popup that may appear after order submission.

    This popup shows ORIGINAL and SUGGESTED addresses from USPS verification.
    The suggestion is checked first (check_usps_suggestion): a cosmetic one is
    taken silently, a real but plausible correction is taken with a warning,
    anything bigger raises AddressChangeRefused with Continue NOT clicked.

    Returns True if popup was handled, False if popup didn't appear.
    """
    try:
        # Wait for the address verification popup to appear
        popup = WebDriverWait(driver, timeout).until(
            EC.visibility_of_element_located(
                (By.ID, "pop-chk-address-verify-1")
            )
        )
        log("[INFO] Address verification popup detected!")
        
        # Check which section is visible (verify or invalid)
        try:
            verify_section = driver.find_element(By.ID, "address-chk-verify-2")
            verify_visible = driver.execute_script(
                "return window.getComputedStyle(arguments[0]).display !== 'none';", 
                verify_section
            )
            
            if verify_visible:
                log("[INFO] USPS suggested address corrections detected.")

                # Read and judge the suggestion BEFORE anything is accepted
                # (raises AddressChangeRefused, popup cancelled, when too big;
                # an unreadable suggestion is refused the same way).
                check_usps_suggestion(driver)

                # Select the SUGGESTED radio button.  (No fallback to ORIGINAL:
                # the check above judged the SUGGESTED address, and a missing
                # radio means the suggestion was not readable -> refused.)
                radios = driver.find_elements(By.ID, "fm-choutNumbShipTo-suggest-s1")
                if not radios:
                    _cancel_address_popup(driver)
                    raise AddressChangeRefused(
                        "Wrangler/USPS suggested a different ship-to, but its SUGGESTED choice could not be "
                        "found to select. Order NOT submitted — check the address and place this order by hand.")
                suggested_radio = radios[0]
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", suggested_radio)
                if not suggested_radio.is_selected():
                    safe_click(driver, suggested_radio)
                    log("[INFO] Selected SUGGESTED address")
                    time.sleep(0.3)

                # Click Continue button
                try:
                    continue_btn = driver.find_element(By.ID, "continue_chk_address")
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", continue_btn)
                    safe_click(driver, continue_btn)
                    log("[INFO] Clicked Continue on address verification popup")
                    time.sleep(1)
                    return True
                except NoSuchElementException:
                    log("[WARN] Could not find Continue button")
                    
        except NoSuchElementException:
            pass
        
        # Check if it's the "Invalid Address" popup instead
        try:
            invalid_section = driver.find_element(By.ID, "address-chk-invalid-2")
            invalid_visible = driver.execute_script(
                "return window.getComputedStyle(arguments[0]).display !== 'none';", 
                invalid_section
            )
            
            if invalid_visible:
                log("[WARN] Invalid address popup detected!")
                log("[INFO] Clicking 'Use as Entered' button...")
                
                try:
                    use_as_entered_btn = driver.find_element(By.ID, "use_as_entered")
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", use_as_entered_btn)
                    safe_click(driver, use_as_entered_btn)
                    log("[INFO] Clicked 'Use as Entered' button")
                    time.sleep(1)
                    return True
                except NoSuchElementException:
                    log("[WARN] Could not find 'Use as Entered' button")
        except NoSuchElementException:
            pass
            
    except TimeoutException:
        # Popup didn't appear - this is normal for many orders
        return False
    except AddressChangeRefused:
        raise                   # Continue was NOT clicked: the order must end as not placed
    except Exception as e:
        log(f"[WARN] Error handling address verification popup: {e}")
        return False
    
    return False


def submit_checkout(driver, timeout=25, before_click=None):
    """Submit the order checkout form.

    before_click() runs after the Submit Order button has been FOUND and the
    page shows no error banner, immediately before the click — the caller's
    write-ahead marker goes there, so "the button was never found" is not
    recorded as "Submit Order was clicked"."""
    wait = WebDriverWait(driver, timeout)
    
    # 1) Find and click the submit button
    # Try multiple selectors since the button might have different attributes
    submit_btn = None
    
    try:
        # First try: look for the button by ID (most reliable)
        submit_btn = wait.until(EC.element_to_be_clickable((By.ID, "submit_order")))
        log("[INFO] Found submit button by ID")
    except TimeoutException:
        try:
            # Second try: look for validate_checkout_form onclick
            submit_btn = wait.until(EC.element_to_be_clickable((
                By.XPATH, "//button[contains(@onclick,'validate_checkout_form')]"
            )))
            log("[INFO] Found submit button by validate_checkout_form onclick")
        except TimeoutException:
            try:
                # Third try: look for ecat_submit_order onclick (older version)
                submit_btn = wait.until(EC.element_to_be_clickable((
                    By.XPATH, "//button[contains(@onclick,'ecat_submit_order')]"
                )))
                log("[INFO] Found submit button by ecat_submit_order onclick")
            except TimeoutException:
                # Fourth try: look for Submit Order button by text
                submit_btn = wait.until(EC.element_to_be_clickable((
                    By.XPATH, "//button[contains(text(),'Submit Order')]"
                )))
                log("[INFO] Found submit button by text content")
    
    if submit_btn is None:
        raise RuntimeError("Could not find Submit Order button")

    if _submit_error_banner(driver):
        raise RuntimeError("Order submission appears to be disabled (error banner shown) — "
                           "Submit Order was NOT clicked.")
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", submit_btn)
    if before_click is not None:
        before_click()
    safe_click(driver, submit_btn)
    log("[INFO] Clicked Submit Order button")

    # 2) Handle the "Please review your order" confirmation alert
    try:
        WebDriverWait(driver, 5).until(EC.alert_is_present())
        alert = driver.switch_to.alert
        alert.accept()
        log("[INFO] Accepted confirmation alert")
    except TimeoutException:
        pass

    # 3) Handle "DON'T MISS OUT!" free-shipping modal if it shows up
    try:
        popup = WebDriverWait(driver, 4).until(
            EC.visibility_of_element_located(
                (By.ID, "not-all-qualified-pop-alert-1")
            )
        )
        log("[INFO] Free shipping popup detected")
        try:
            proceed_btn = popup.find_element(
                By.XPATH, ".//button[contains(@onclick, 'ecat_submit_order')]"
            )
            driver.execute_script(
                "arguments[0].scrollIntoView({block:'center'});", proceed_btn
            )
            safe_click(driver, proceed_btn)
            log("[INFO] Clicked Proceed on free shipping popup")
        except NoSuchElementException:
            pass
    except TimeoutException:
        pass

    # 4) Give the site a beat to process
    time.sleep(0.6)
    wait_for_overlay_gone(driver, timeout=timeout)

    # 5) Handle address verification popup if it appears
    handle_address_verification_popup(driver, timeout=8)

    # 6) Check for error banner
    try:
        err = driver.find_element(By.ID, "submit_order_error_text")
        visible = driver.execute_script(
            "return window.getComputedStyle(arguments[0]).display !== 'none';", err
        )
        if visible:
            raise RuntimeError(
                "Order submission appears to be disabled (error banner shown)."
            )
    except NoSuchElementException:
        pass


def update_order_id_in_excel(excel_path: str, row_index: int, order_id: str) -> bool:
    """Append the vendor Order ID to column M (split orders may hold several
    vendors' IDs, so never overwrite).  Retries around Excel file locks and
    falls back to order_ids_fallback.txt so a placed order's ID is never lost."""
    last_err = None
    for attempt in range(1, 4):
        try:
            wb = load_workbook(excel_path)
            ws = wb.active
            cell = ws.cell(row=row_index + 2, column=13)  # +2: header row, 1-based
            existing = coerce_str(cell.value)
            if order_id in existing.split():
                log(f"[INFO] Order ID {order_id} already recorded in column M.")
                return True
            cell.value = f"{existing} {order_id}".strip()
            tsg_runlog.save_workbook(wb, excel_path)    # whole file or nothing — never half a workbook
            log(f"[OK] Column M updated with Wrangler Order ID: {order_id}")
            return True
        except Exception as e:
            last_err = e
            log(f"[ERROR] Failed to update Excel (attempt {attempt}): {e}")
            time.sleep(2)
    try:
        fallback = os.path.join(WORKSPACE_DIR, "order_ids_fallback.txt")
        with open(fallback, "a", encoding="utf-8") as f:
            f.write(f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S}  row={row_index + 2}  order_id={order_id}\n")
        log(f"[WARN] Excel locked/unwritable — Order ID saved to {fallback}")
    except Exception as e2:
        log(f"[ERROR] Could not write fallback order-id file either: {e2} (original: {last_err})")
    return False


def _submit_error_banner(driver) -> bool:
    try:
        err = driver.find_element(By.ID, "submit_order_error_text")
        return bool(driver.execute_script(
            "return window.getComputedStyle(arguments[0]).display !== 'none';", err))
    except NoSuchElementException:
        return False


def _submit_button_visible(driver) -> bool:
    try:
        btns = driver.find_elements(By.ID, "submit_order") or driver.find_elements(
            By.XPATH,
            "//button[contains(@onclick,'validate_checkout_form') or contains(@onclick,'ecat_submit_order')]")
        return any(b.is_displayed() for b in btns)
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return False


def _po_field_value(driver) -> str:
    try:
        els = driver.find_elements(By.CSS_SELECTOR, "input#fm-shipTo-po-Order1") or \
              driver.find_elements(By.CSS_SELECTOR, "input[name='po_order_number[]']")
        for e in els:
            if e.is_displayed():
                return (e.get_attribute("value") or "").strip()
        return (els[0].get_attribute("value") or "").strip() if els else ""
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return ""


def _click_select_in_shipto_modal(driver, wait) -> None:
    """Confirm the ship-to choice.  (The old code logged '[WARN] Could not find
    Select button' and carried on — with no ship-to applied.)"""
    try:
        select_btn = wait.until(EC.element_to_be_clickable((
            By.XPATH, "//button[@onclick='return selected_my_shiptos()']")))
    except TimeoutException:
        debug_dump(driver, "shipto_select_missing")
        raise RuntimeError("The Ship-To popup's Select button never became clickable — "
                           "the ship-to was NOT applied.")
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", select_btn)
    safe_click(driver, select_btn)
    log("[INFO] Clicked Select button")
    try:
        wait_modal_close(driver, timeout=12)
    except TimeoutException:
        # one more push, then insist
        try:
            driver.execute_script("arguments[0].click();", select_btn)
            wait_modal_close(driver, timeout=10)
        except Exception as e:
            if tc.is_browser_dead(e):
                raise
            debug_dump(driver, "shipto_modal_stuck")
            raise RuntimeError("The Ship-To popup did not close after Select.")


def checkout_and_ship(driver, po_number: str, client_po: str, shipto_data: dict = None,
                      expected_units: int = None):
    """Checkout page up to (NOT including) Submit Order:
      - default Sourcing Group address: pick its ship-to
      - any other address: pick Sourcing Group, then Drop Ship + the form
      - PO number
      - final quantity gate
    Every step must show its result before the next one starts."""
    if shipto_data is None:
        shipto_data = load_shipto_data_from_csv(client_po)
    if not shipto_data or not shipto_data.get('shipTo'):
        # Safety net: never silently submit to the default Sourcing Group
        # address when the PO's address data is missing.
        raise tc.OrderAbort(
            f"No ship-to address available for Client PO {client_po}; "
            "refusing to submit with the default Sourcing Group address.")

    is_default_shipto = is_default_sourcing_group_shipto(shipto_data['shipTo'])
    form_snapshot = {}

    # 1) Navigate to checkout; the inventory-check preloader blocks every click
    #    until its Continue button is pressed (3-15s).
    driver.get(CHECKOUT_URL)
    wait_ready(driver, timeout=25)
    handle_bot_check(driver)
    # Fresh page, fresh cart record: still this order's draft?  (Another
    # automation on the same account could have activated its own since.)
    require_active_draft(driver, po_number, "at checkout")
    log("[INFO] Waiting for inventory check preloader...")
    _dismiss_checkout_preloader(driver, timeout=30)
    wait = WebDriverWait(driver, 25)

    # 2) Ship-to: always The Sourcing Group account entry
    if is_default_shipto:
        log("[INFO] Default ship-to address detected; selecting The Sourcing Group ship-to.")
    else:
        log("[INFO] Non-default ship-to address detected; using the Drop Ship form.")
    open_and_choose_ship_to(
        driver,
        preferred_radio_id="add_addresses-4",
        preferred_value_contains="store=THE SOURCING GROUP",
        preferred_label_contains="THE SOURCING GROUP",
        preferred_account_number="1000263820",
    )
    _click_select_in_shipto_modal(driver, wait)

    if not is_default_shipto:
        wait_for_overlay_gone(driver, timeout=20)
        time.sleep(1)
        # Drop Ship MUST succeed for a non-default address; warning-and-
        # continuing here is how orders went out against the wrong ship-to.
        try:
            drop_ship_btn = wait.until(EC.element_to_be_clickable((
                By.XPATH, "//button[@onclick='BTNaddNewShipToAddress()']")))
        except TimeoutException:
            debug_dump(driver, "dropship_btn_missing")
            raise RuntimeError("Drop Ship button never became clickable — cannot enter the "
                               "drop-ship address for this order.")
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", drop_ship_btn)
        safe_click(driver, drop_ship_btn)
        log("[INFO] Clicked Drop Ship button")
        time.sleep(1)
        form_snapshot = fill_drop_ship_form(driver, shipto_data)

    wait_for_overlay_gone(driver, timeout=20)
    time.sleep(0.3)

    # 3) PO number — typed, then read back
    try:
        po_input = WebDriverWait(driver, 8).until(
            EC.element_to_be_clickable((By.CSS_SELECTOR, "input#fm-shipTo-po-Order1")))
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", po_input)
        po_input.clear()
        po_input.send_keys(po_number)
    except TimeoutException:
        inputs = wait.until(EC.presence_of_all_elements_located(
            (By.CSS_SELECTOR, "input[name='po_order_number[]']")))
        for inp in inputs:
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", inp)
            try:
                WebDriverWait(driver, 5).until(EC.element_to_be_clickable(inp))
                inp.clear()
                inp.send_keys(po_number)
            except TimeoutException:
                driver.execute_script("arguments[0].value = arguments[1];", inp, po_number)
    held = _po_field_value(driver)
    if held != str(po_number).strip():
        debug_dump(driver, "po_not_set")
        raise RuntimeError(f"The PO field holds {held!r} instead of {po_number!r}.")
    log(f"[INFO] PO number entered and verified: {po_number}")

    # 4) FINAL QUANTITY GATE: the checkout badge must still match the upload
    #    file exactly.  This is the last line of defense against doubled orders.
    if expected_units is not None:
        verify_wrangler_pad(driver, expected_units, "final pre-submit", settle_timeout=15)
    if not is_default_shipto:
        # The drop-ship form must still hold, at the moment of submit, exactly
        # what was verified when it was filled (compared with that snapshot —
        # the site may have shortened a long field, which was accepted there).
        got = _dropship_form_values(driver)
        changed = [k for k in ("contact", "addr1", "city", "state", "zip")
                   if " ".join(str(got.get(k) or "").split()).lower()
                   != " ".join(str(form_snapshot.get(k) or "").split()).lower()]
        if changed:
            raise RuntimeError("The drop-ship form no longer holds this order's address "
                               f"(changed: {', '.join(changed)}; street now {got.get('addr1')!r}).")


def _history_rows_loaded(driver, timeout=20) -> bool:
    try:
        handle_bot_check(driver)
        WebDriverWait(driver, timeout).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, "li.TD-row")))
        return True
    except Exception as e:
        if tc.is_browser_dead(e) or isinstance(e, tc.SiteBlocked):
            raise
        return False


def lookup_order_id_in_history(driver, po_number: str, max_pages: int = 4):
    """Wrangler Order ID for this PO from Order History.

    Returns the id; '' when History was READ and does not list the PO; None
    when History could not be read at all — the two are not the same thing,
    and only the first is evidence that the order is not there.  Looks at the
    first page (scrolled, then reloaded once) and then at older pages, as the
    original Get Order IDs did."""
    po = str(po_number).strip()
    try:
        driver.get(ORDER_HISTORY_URL)
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        log(f"[WARN] Order History did not load: {tc.short_err(e)}")
        return None
    if not _history_rows_loaded(driver):
        log("[WARN] Order History did not show its list.")
        return None
    xpath_li = (f"//li[contains(@class,'TD-row') and .//span[em[text()='PO#:'] and contains(., '{po}')]]")

    def find():
        try:
            block = driver.find_element(By.XPATH, xpath_li)
            sid = block.find_element(By.XPATH, ".//span[em[text()='Order ID:']]").text
            return sid.replace("Order ID:", "").strip()
        except (NoSuchElementException, StaleElementReferenceException):
            return ""

    oid = find()
    if oid:
        return oid
    driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
    time.sleep(2.5)
    oid = find()
    if oid:
        return oid
    driver.refresh()
    if not _history_rows_loaded(driver):
        log("[WARN] Order History did not come back after a reload.")
        return None
    time.sleep(1.5)
    oid = find()
    if oid:
        return oid
    for _ in range(max_pages):          # older pages
        try:
            nxt = driver.find_element(By.ID, "next-link")
            if not nxt.is_displayed():
                break
            safe_click(driver, nxt)
        except (NoSuchElementException, StaleElementReferenceException):
            break
        time.sleep(2.5)
        if not _history_rows_loaded(driver, timeout=15):
            return None
        oid = find()
        if oid:
            return oid
    return ""


def submit_and_confirm(driver, po_number: str, expected_units: int) -> str:
    """Click Submit Order and prove what happened.  Returns the Wrangler Order ID.

    Raises RuntimeError while the order is provably NOT placed (Submit Order
    was never clicked, or the site answered with its error banner) — safe to
    retry.  Raises tc.SubmitUncertain once the click has gone out and neither
    a receipt nor Order History proves the order — never retried: "the page
    did not seem to move" is not proof of anything.

    The old check treated "the Submit button is gone and nothing is loading"
    as success.  Wrangler's human-check page replaces the checkout in exactly
    that way, so a blocked submit was recorded as a placed order."""
    po = str(po_number).strip()

    # The stock check can start while an order is being prepared; with both on
    # the account's one order pad, a submit now could send the wrong contents.
    busy = tc.running_scripts(OTHER_WRANGLER_JOBS)
    if busy:
        raise RuntimeError(f"The daily Wrangler stock check started on this PC ({', '.join(busy)}) while "
                           "this order was being prepared — Submit Order was NOT clicked.")

    def _mark():
        # Checkpoint at the last possible moment: if the run dies after the
        # click, the next run must not place the order again.
        if not tsg_runlog.record_submitting(WORKSPACE_DIR, po, "wrangler"):
            raise RuntimeError("The placed-orders record could not be written, so Submit Order was "
                               "NOT clicked (close anything that has placed_orders.json open).")

    log(f"[INFO] Submitting order for PO '{po}'...")
    _ADDRESS_NOTES.clear()
    try:
        submit_checkout(driver, timeout=25, before_click=_mark)
    except AddressChangeRefused as e:
        # Continue on the USPS popup was NOT clicked: Wrangler submits only
        # from that button, so nothing was placed.  Take back the write-ahead
        # marker and end the order as not placed (OrderAbort: not retried).
        debug_dump(driver, "usps_address_refused")
        tsg_runlog.clear_entry(WORKSPACE_DIR, po, "wrangler")
        raise tc.OrderAbort(str(e))
    except RuntimeError as e:
        if "error banner" in str(e):
            # The site refused the order outright — nothing was placed.
            debug_dump(driver, "submit_error_banner")
            tsg_runlog.clear_entry(WORKSPACE_DIR, po, "wrangler")
            raise RuntimeError("Wrangler shows a submit-order error banner — order NOT placed.")
        raise

    end = time.time() + 90
    while time.time() < end:
        if handle_bot_check(driver):
            end = max(end, time.time() + 60)    # the check used up the window; look again
            continue
        try:
            body = driver.execute_script("return document.body.innerText") or ""
        except Exception as e:
            if tc.is_browser_dead(e):
                raise
            body = ""
        # The receipt: the checkout is gone (no Submit Order button) AND the
        # page shows this PO with an Order ID.  (The PO alone proves nothing —
        # the header prints the draft's name, which IS the PO, on every page.)
        if po and po in body and not _submit_button_visible(driver):
            m = re.search(r"Order ID:\s*([A-Za-z0-9]{6,})", body)
            if m:
                log(f"[OK] Receipt shows PO {po} with Order ID {m.group(1)}.")
                return m.group(1)
        if _submit_error_banner(driver):
            debug_dump(driver, "submit_error_banner")
            tsg_runlog.clear_entry(WORKSPACE_DIR, po, "wrangler")
            raise RuntimeError("Wrangler shows a submit-order error banner — order NOT placed.")
        time.sleep(1.0)

    # No receipt.  Order History is the only other proof this script can get —
    # and "not listed" is not proof of the opposite (it can lag, or fail to
    # load), so nothing is ever re-submitted from here.  The vendor's
    # acknowledgment e-mail (VerifyOrders) or a person settles it.
    debug_dump(driver, "submit_no_receipt")
    order_id = lookup_order_id_in_history(driver, po)
    if order_id:
        log(f"[OK] No receipt page, but Order History lists PO {po} as Order ID {order_id}.")
        return order_id
    raise tc.SubmitUncertain(
        "Submit Order was clicked; no receipt appeared and Order History "
        + ("could not be read" if order_id is None else "does not list this PO yet"))



def recover_wrangler(session, why: str = "") -> None:
    """Get back to a usable, signed-in session after a failed attempt.
    A dead browser means a fresh login (which needs the operator); otherwise
    clear the human check / an expired session and close stray popups."""
    if _REFUSED:        # the site turned this run away: do not go back to it
        return
    if not session.alive():
        session.restart(why or "the browser window is gone")
        return
    driver = session.driver
    try:
        handle_bot_check(driver)
        try:
            driver.execute_script(
                "try { if (window.jQuery && jQuery.fancybox) { jQuery.fancybox.close(); } } catch (e) {}"
                "try { if (typeof preloadCloseWindow === 'function') { preloadCloseWindow(); } } catch (e) {}")
        except Exception as e:
            if tc.is_browser_dead(e):
                raise
        driver.get(BATCH_ORDER_URL)
        wait_ready(driver, timeout=25)
        handle_bot_check(driver)
        if _login_form_showing(driver) or not _logged_in(driver):
            log("[RECOVER] The Wrangler session expired — signing in again.")
            login_then_park(driver)
    except Exception as e:
        if not session.alive():
            session.restart("the browser died during recovery")
            return
        log(f"[RECOVER] Recovery hit a problem ({tc.short_err(e)}) — the next order will try again.")


def _safe_recover(session, why: str) -> None:
    try:
        recover_wrangler(session, why)
    except Exception as e:
        log(f"[RECOVER] Recovery raised ({tc.short_err(e)}) — the next order will try again.")


def prepare_order(driver, draft_name: str, client_po: str, shipto_data: dict,
                  upload_path: str, expected_units: int) -> None:
    """Everything up to (not including) Submit Order, each step verified."""
    ship_date = get_next_business_day()
    tc.run_step(driver, "open the order menu", lambda: open_order_menu(driver), attempts=3)
    tc.run_step(driver, "create/activate the draft",
                lambda: create_new_draft(driver, draft_name, ship_date), attempts=2,
                recover=lambda: (driver.get(BATCH_ORDER_URL), wait_ready(driver, timeout=25),
                                 open_order_menu(driver)))

    # WHICH draft is active?  create_new_draft carries on even when saving the
    # draft failed, and the pad guard below clears whatever is active — so
    # prove, on a freshly loaded page, that the account's order pad is THIS
    # order's draft before anything is cleared or uploaded.
    def _load_and_check_draft():
        driver.get(BATCH_ORDER_URL)
        wait_ready(driver, timeout=25)
        handle_bot_check(driver)
        require_active_draft(driver, draft_name, "after creating the draft")

    tc.run_step(driver, "confirm the order pad is this order's draft", _load_and_check_draft, attempts=1)

    # CART GUARD: if the draft name already existed, the site just RESUMED that
    # draft — leftover items and all.  Clear before uploading so quantities can
    # never stack across restarts.
    tc.run_step(driver, "start from an empty order pad", lambda: ensure_fresh_wrangler_pad(driver),
                done=lambda: wrangler_pad_units(driver) == 0, attempts=2, skip_if_done=False,
                verify_timeout=10)

    def _upload_and_verify():
        upload_batch_order(driver, upload_path)
        try:
            verify_wrangler_pad(driver, expected_units, "after upload")
        except RuntimeError as e:
            said = _visible_site_messages(driver)
            raise RuntimeError(str(e) + (f" Wrangler says: {said}" if said else ""))

    tc.run_step(driver, "upload the batch file", _upload_and_verify,
                done=lambda: wrangler_pad_units(driver) == expected_units, attempts=2,
                skip_if_done=False, recover=lambda: wrangler_clear_pad(driver))

    tc.run_step(driver, "checkout: ship-to, PO, quantity gate",
                lambda: checkout_and_ship(driver, draft_name, client_po, shipto_data,
                                          expected_units=expected_units),
                attempts=2)


def process_order(session, order: dict, report) -> None:
    """One order, start to finish, with retries.  Never raises for an
    order-level problem — the outcome goes into the report and the run moves on."""
    t0 = time.time()
    draft_name, client_po = order["po"], order["client_po"]
    log("")
    log(f"[{order['n']}/{order['total']}] Processing Order:")
    log(f"  - PO Number: {draft_name}")
    log(f"  - Client PO: {client_po}")
    log(f"  - Order File: {order['order_no']}")

    # Look at the record again at the moment of placing: the pre-flight read it
    # once, but the sheet can list the same PO on two rows, and an earlier row
    # of THIS run may have placed it since.
    prior = tsg_runlog.already_placed(WORKSPACE_DIR, draft_name, "wrangler")
    if prior:
        if tsg_runlog.entry_status(prior) == tsg_runlog.STATUS_PLACED:
            log(f"[SKIP] PO {draft_name} was placed with Wrangler earlier in this run "
                f"(Order ID: {prior.get('order_id') or 'n/a'}) — the sheet lists it more than once.")
            report.add(draft_name, client_po, "already_placed", "listed more than once in the sheet",
                       prior.get("order_id", ""), seconds=time.time() - t0)
        else:
            log(f"[NEEDS_CHECK] PO {draft_name}: an earlier submit of this PO was never confirmed — "
                "not placing it again.")
            report.add(draft_name, client_po, "unconfirmed",
                       "earlier submit never confirmed — check Wrangler's Order History",
                       seconds=time.time() - t0)
        return
    # ...and for the same customer PO under another column-G text (an earlier
    # row of this run, or an earlier batch).
    held = tc.order_hold("wrangler", WORKSPACE_DIR, draft_name, client_po)
    if held:
        report.add(draft_name, client_po, "held", held, seconds=time.time() - t0)
        return

    # Require ship-to data BEFORE touching the vendor site so a missing
    # address CSV can be fixed (Try Again) or the order skipped cleanly.
    shipto_data = wait_for_shipto_data(client_po)
    if shipto_data is None:
        report.add(draft_name, client_po, "skipped", "no ship-to address CSV (skipped)",
                   seconds=time.time() - t0)
        return

    try:
        upload_path = find_wrangler_upload_file(order["order_no"])
    except FileNotFoundError as e:
        log(f"[ORDER_ERROR] {draft_name}: {e}")
        report.add(draft_name, client_po, "failed", str(e), seconds=time.time() - t0)
        return
    expected_units = expected_units_from_upload_file(upload_path)
    log(f"[INFO] Upload file {os.path.basename(upload_path)} expects {expected_units} unit(s).")
    _REVIEW_CTX.clear()
    _REVIEW_CTX.update({"po": draft_name, "client_po": client_po, "expected_units": expected_units,
                        "lines": tc.upload_lines(upload_path),
                        "company": str(shipto_data.get("company") or "").strip(),
                        "attention": str(shipto_data.get("attention") or "").strip()})
    if expected_units <= 0:
        report.add(draft_name, client_po, "failed",
                   f"could not read quantities from {os.path.basename(upload_path)}",
                   seconds=time.time() - t0)
        return

    last_err = None
    for attempt in range(1, tc.ORDER_ATTEMPTS + 1):
        if attempt > 1:
            log(f"[RECOVER] Retrying {draft_name} (attempt {attempt}/{tc.ORDER_ATTEMPTS})...")
        try:
            # Checked HERE, after any address prompt: the stock check may have
            # started while this order was waiting for an answer.
            if not _wait_for_other_wrangler_jobs():
                report.add(draft_name, client_po, "failed",
                           "the Wrangler stock check was still running on this PC — not sent",
                           seconds=time.time() - t0)
                return
            if not session.alive():
                session.restart("the browser window is gone")
            driver = session.driver
            prepare_order(driver, draft_name, client_po, shipto_data, upload_path, expected_units)

            if tc.DRY_RUN:
                log(f"[DRY_RUN] {draft_name}: every pre-submit check passed — {expected_units} unit(s) "
                    f"for Client PO {client_po}. Submit skipped.")
                shot = tc.review_screenshot(driver, WORKSPACE_DIR, "wrangler", draft_name)
                if shot:
                    log(f"[DRY_RUN] Checkout screenshot: {shot}")
                try:
                    wrangler_clear_pad(driver)
                except Exception as e:
                    if tc.is_browser_dead(e):
                        raise
                    log(f"[WARN] Could not empty the pad after the dry run: {tc.short_err(e)}")
                report.add(draft_name, client_po, "dry_run_ok",
                           "all checks passed; submit skipped (dry run)", seconds=time.time() - t0)
                return

            order_id = submit_and_confirm(driver, draft_name, expected_units)
            tsg_runlog.record_placed(WORKSPACE_DIR, draft_name, "wrangler", order_id)
            log(f"[OK] Order {draft_name} placed — Wrangler Order ID {order_id}.")
            update_order_id_in_excel(EXCEL_PATH, order["idx"], order_id)
            # A ship-to USPS changed (and the script accepted) is named in the
            # order's result, so the PO / shop order / PM can be corrected.
            warn = "; ".join("WARNING: " + n for n in _ADDRESS_NOTES)
            if warn:
                log(f"[WARN] PO {draft_name} was placed, but {warn}")
            report.add(draft_name, client_po, "placed", warn, order_id, seconds=time.time() - t0)
            time.sleep(1.5)     # let the site settle before the next order
            return

        except tc.SubmitUncertain as e:
            note = str(e) + "".join("; WARNING: " + n for n in _ADDRESS_NOTES)
            log(f"[ORDER_ERROR] {draft_name}: {note}")
            tsg_runlog.record_unconfirmed(WORKSPACE_DIR, draft_name, "wrangler", note)
            log("[WARNING] Recorded as NEEDS CHECK. It will not be placed again automatically;")
            log("[WARNING] 'Get Order IDs' settles it once Wrangler's Order History lists the PO.")
            report.add(draft_name, client_po, "unconfirmed", note, seconds=time.time() - t0)
            _safe_recover(session, note)
            return

        except tc.OrderAbort as e:
            log(f"[ORDER_ERROR] {draft_name} (Client PO {client_po}): {e}")
            report.add(draft_name, client_po, "failed", str(e), seconds=time.time() - t0)
            _safe_recover(session, str(e))
            return

        except tc.SiteBlocked as e:
            # Wrangler's site turned the connection away (a VPN).  Not retried,
            # and nothing else goes to the site in this run (see main()).
            entry = tsg_runlog.already_placed(WORKSPACE_DIR, draft_name, "wrangler")
            if tsg_runlog.entry_status(entry) == tsg_runlog.STATUS_SUBMITTING:
                note = f"Submit Order had been clicked when the site turned the connection away. {e}"
                tsg_runlog.record_unconfirmed(WORKSPACE_DIR, draft_name, "wrangler", note)
                log(f"[ORDER_ERROR] {draft_name}: {note}")
                log("[WARNING] Recorded as NEEDS CHECK. It will not be placed again automatically;")
                log("[WARNING] 'Get Order IDs' settles it once Wrangler's Order History lists the PO.")
                report.add(draft_name, client_po, "unconfirmed", note, seconds=time.time() - t0)
            else:
                log(f"[ORDER_ERROR] {draft_name} (Client PO {client_po}): not placed. {e}")
                report.add(draft_name, client_po, "failed", f"not placed — {e}", seconds=time.time() - t0)
            return

        except Exception as e:
            last_err = e
            log(f"[ORDER_ERROR] {draft_name} (Client PO {client_po}) attempt {attempt}/{tc.ORDER_ATTEMPTS}: "
                f"{tc.short_err(e)}")
            if not tc.is_browser_dead(e):
                traceback.print_exc()
                try:
                    debug_dump(session.driver, f"order_{client_po}")
                except Exception:
                    pass
            # If Submit Order had already been clicked, this is NOT retryable.
            entry = tsg_runlog.already_placed(WORKSPACE_DIR, draft_name, "wrangler")
            if tsg_runlog.entry_status(entry) == tsg_runlog.STATUS_SUBMITTING:
                note = (f"the run failed right after Submit Order was clicked: {tc.short_err(e)}"
                        + "".join("; WARNING: " + n for n in _ADDRESS_NOTES))
                tsg_runlog.record_unconfirmed(WORKSPACE_DIR, draft_name, "wrangler", note)
                log("[WARNING] Submit Order had already been clicked — recorded as NEEDS CHECK, not retrying.")
                report.add(draft_name, client_po, "unconfirmed", note, seconds=time.time() - t0)
                _safe_recover(session, note)
                return
            if _REFUSED:    # the site turned the run away somewhere inside this attempt: no second one
                report.add(draft_name, client_po, "failed", f"not placed — {_REFUSED}", seconds=time.time() - t0)
                return
            if tc.DEBUG and session.alive():
                if debug_hold(session.driver, f"Order {draft_name} failed mid-flow: {tc.short_err(e)}") == "abort":
                    raise KeyboardInterrupt("aborted from the debug hold")
            _safe_recover(session, tc.short_err(e))

    report.add(draft_name, client_po, "failed",
               f"{tc.short_err(last_err)} (after {tc.ORDER_ATTEMPTS} attempt(s))", seconds=time.time() - t0)


# The daily Wrangler stock check on this PC (BroberryALL\VendorScripts\Wrangler\
# StockAutomate, weekdays ~8:00-9:05) signs in to the same Wrangler account and
# keeps its own draft ("Inventory Automate") ACTIVE to probe stock.  Wrangler's
# active draft / cart is one record per ACCOUNT, not per browser — two
# automations on it at once could put the stock check's items into a customer
# order (or ours into its draft).  So orders wait until it has finished.
OTHER_WRANGLER_JOBS = ("WR_Stock.py", "wr_stock_dates.py", "wr_daily.py")


def _wait_for_other_wrangler_jobs() -> bool:
    return tc.wait_while_running(
        OTHER_WRANGLER_JOBS, "The daily Wrangler stock check",
        "It uses the same Wrangler account and order pad, so placing orders now could mix its items "
        "into an order.", max_minutes=90)


def main() -> int:
    """Places the Wrangler orders in Processed_orders.xlsx."""
    log("")
    log("=" * 60)
    log("*** WRANGLER B2B ORDER AUTOMATION SCRIPT ***")
    log("=" * 60)
    log(f"Script started at: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    log(f"Excel file: {EXCEL_PATH}")
    log(f"PDF directory: {PDFS_DIR}")
    log("=" * 60)
    tc.mode_banner("wrangler")
    if tc.BROWSER_MODE == "headless":
        log("[MODE] Wrangler needs a real window for its human check — using Background mode "
            "(window parked off-screen after login) instead of headless.")
    tc.prune_debug(WORKSPACE_DIR)
    tc.set_blocker_check(handle_bot_check)
    report = tc.RunReport("wrangler", WORKSPACE_DIR)

    if not os.path.isfile(EXCEL_PATH):
        return tc.fatal("wrangler", f"Processed_orders.xlsx not found at {EXCEL_PATH}")
    if tc.preflight_stop("wrangler", WORKSPACE_DIR, EXCEL_PATH):
        return tc.EXIT_FATAL
    try:
        log("[INFO] Loading Excel file...")
        df = pd.read_excel(EXCEL_PATH, engine="openpyxl", dtype=str)
    except Exception as e:
        return tc.fatal("wrangler", f"Could not read {EXCEL_PATH}", e)
    col_g = df.columns[6]   # draft-name / PO column
    col_d = df.columns[3]   # Client PO # (address CSV: pdfs\<Client PO #>.csv)
    col_j = df.columns[9]   # the raw order field
    col_k = df.columns[10]  # vendor column – only rows containing "Wrangler"
    # NOTE: original sheet indices are kept (no reset_index) — they are what
    # update_order_id_in_excel needs to hit the right row in column M.
    df = df[df[col_k].fillna("").str.contains("Wrangler", case=False, na=False)]
    col_m = df.columns[12] if len(df.columns) > 12 else None    # order number(s) in the vendor's system

    def col_m_text(row):
        return coerce_str(row[col_m]) if col_m is not None else ""

    # ── Pre-flight: decide what there is to do BEFORE opening a browser ──────
    todo = []
    for idx, row in df.iterrows():
        draft_name = coerce_str(row[col_g])
        client_po = coerce_str(row[col_d])
        if not draft_name:
            log(f"[SKIP] Row {idx + 2}: blank PO in column G (PM number not entered yet).")
            report.add(f"(row {idx + 2})", client_po, "failed", "no PM number in column G yet")
            continue
        # CHECKPOINT: skip orders this vendor already placed (survives
        # crashes/restarts; vendor-aware so split orders are safe).
        prior = tsg_runlog.already_placed(WORKSPACE_DIR, draft_name, "wrangler")
        state = tsg_runlog.entry_status(prior)
        if state == tsg_runlog.STATUS_PLACED:
            log(f"[SKIP] {draft_name} already placed with Wrangler on {prior.get('when', '?')} "
                f"(Order ID: {prior.get('order_id') or 'n/a'}).")
            # A run that died between recording the order and saving the
            # sheet left column M empty: put the number in now.
            owed = tc.backfill_due(prior, col_m_text(row))
            if owed:
                log(f"[RECOVER] {draft_name}: Wrangler order {owed} is in the record but not in column M — "
                    "writing it now.")
                update_order_id_in_excel(EXCEL_PATH, idx, owed)
            report.add(draft_name, client_po, "already_placed", order_id=prior.get("order_id", ""))
            continue
        if state in (tsg_runlog.STATUS_SUBMITTING, tsg_runlog.STATUS_UNCONFIRMED):
            log(f"[NEEDS_CHECK] {draft_name}: Submit Order was clicked on {prior.get('when', '?')} but never "
                f"confirmed ({prior.get('note', 'no detail')}). NOT placing it again — run 'Get Order IDs' "
                "or check Wrangler's Order History.")
            report.add(draft_name, client_po, "unconfirmed",
                       "earlier submit never confirmed — run Get Order IDs / check Order History")
            continue
        # Second line of defence: the record knows nothing about this order,
        # but the sheet may (record lost, or column G changed after placing).
        verdict, in_sheet = tc.sheet_says_placed(coerce_str(row[col_k]), col_m_text(row), WORKSPACE_DIR)
        if verdict == "placed":
            log(f"[SKIP] {draft_name}: column M already shows '{in_sheet}' — not placing it again. "
                "(Empty column M on this row if it really has to be placed.)")
            report.add(draft_name, client_po, "already_placed",
                       "column M already has an order number", order_id=in_sheet)
            continue
        if verdict == "unknown":
            log(f"[NEEDS_CHECK] {draft_name}: column M shows '{in_sheet}' on a row shared with another vendor, "
                "and there is no placed-orders record to say whose number it is. NOT placing it — "
                "check Wrangler's Order History, or run 'Check Orders vs Vendor E-mails' to rebuild the record.")
            report.add(draft_name, client_po, "failed",
                       "column M has an order number but the placed-orders record is missing — check before placing")
            continue
        # Third: the same CUSTOMER PO already with Wrangler under another
        # column-G text, or a PM number the Broberry admin does not confirm.
        held = tc.order_hold("wrangler", WORKSPACE_DIR, draft_name, client_po)
        if held:
            report.add(draft_name, client_po, "held", held)
            continue
        m = re.search(r"\d+", coerce_str(row[col_j]))
        if not m:
            log(f"[ORDER_ERROR] {draft_name}: cannot read the order number from column J "
                f"('{coerce_str(row[col_j])}').")
            report.add(draft_name, client_po, "failed", "column J has no order number")
            continue
        todo.append({"idx": idx, "po": draft_name, "client_po": client_po, "order_no": m.group()})

    todo = tc.apply_order_limit(todo, report)      # may leave nothing (every pending order held back)
    if not todo:
        log("[INFO] No Wrangler orders left to place — not opening a browser.")
        return report.finish()
    for n, o in enumerate(todo, 1):
        o["n"], o["total"] = n, len(todo)
    log("")
    log("=" * 60)
    log(f"[INFO] Starting Order Placement - {len(todo)} Wrangler order(s) to process")
    log("=" * 60)
    for o in todo:
        try:
            f = os.path.basename(find_wrangler_upload_file(o["order_no"]))
        except FileNotFoundError:
            f = "MISSING upload file"
        log(f"  - {o['po']} (client {o['client_po']}): {f}")

    try:
        require_credentials()
    except SystemExit as e:
        log(str(e))
        return tc.EXIT_FATAL

    if not _wait_for_other_wrangler_jobs():
        for o in todo:
            report.add(o["po"], o["client_po"], "failed",
                       "the Wrangler stock check was still running on this PC — nothing was sent")
        return report.finish()

    # The window must be visible for the login check even in Background mode.
    session = tc.Session("wrangler", login_then_park, debug_port=DEBUG_PORT,
                         mode=WRG_BROWSER_MODE, start_hidden=False)
    try:
        try:
            log("[INFO] Logging in to Wrangler B2B...")
            session.start()
            log("[OK] Login successful!")
        except Exception as e:
            log(f"[ERROR] Wrangler login failed: {tc.short_err(e)}")
            if session.driver is not None and not tc.is_browser_dead(e):
                debug_dump(session.driver, "login_failed")
                if tc.DEBUG:
                    debug_hold(session.driver, f"Login failed: {tc.short_err(e)}")
            for o in todo:
                report.add(o["po"], o["client_po"], "failed",
                           f"not attempted — {_REFUSED}" if _REFUSED else "could not sign in to Wrangler")
            return report.finish(tc.EXIT_FATAL)

        blocked = False
        for o in todo:
            if report.stop_if_app_gone(todo):
                break
            if _REFUSED:
                # The site turned this run away: nothing else is sent to it.
                report.add(o["po"], o["client_po"], "failed", f"not attempted — {_REFUSED}")
                continue
            # The stock check can START while orders are being placed.
            if blocked or not _wait_for_other_wrangler_jobs():
                blocked = True
                report.add(o["po"], o["client_po"], "failed",
                           "the Wrangler stock check was still running on this PC — not sent")
                continue
            process_order(session, o, report)
    except KeyboardInterrupt:
        log("[INFO] Run stopped.")
        report.mark_unreached(todo, "the run was stopped before this order was finished")
    finally:
        log("[INFO] Closing browser...")
        session.quit()
        log("[INFO] Browser closed.")

    return report.finish()

if __name__ == "__main__":
    try:
        sys.exit(main())
    except tsg_runlog.LedgerError as e:     # unreadable placed-orders record: place nothing
        print("")
        print(f"[FATAL] {e}")
        sys.exit(1)
