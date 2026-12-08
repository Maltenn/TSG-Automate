import os
import sys
import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.common.exceptions import (
    ElementClickInterceptedException,
    NoSuchElementException,
    StaleElementReferenceException,
    TimeoutException,
)
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service as ChromeService
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.common.keys import Keys

# UTF-8 console: a print() with an emoji killed standalone/redirected runs.
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)
    sys.stderr.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)
except Exception:
    pass

# From tsg_common, when it is there: printing that can never fail (the app was
# closed while this step was running — a failed print used to crash the step in
# the middle of an order), and "only one copy of this step per workspace".
try:
    import tsg_common as _tc
    _tc.setup_console()
except Exception:                   # noqa: BLE001 — tsg_common.py missing: run as before
    _tc = None

# The stored back-order list (tsg_backorders.py), when it is there: a PO skipped
# for a back order is written to it with what was short and the shop's date.
try:
    import tsg_backorders as _bo
except Exception:                   # noqa: BLE001 — missing: skips are logged to the workbook only
    _bo = None


def backorder_lines_for_list(hard_blockers) -> list:
    """The lines that stopped a PO, in the stored list's shape."""
    kinds = {"size not found on page": "not_offered", "qty input disabled": "unavailable",
             "sold out with no restock date (greyed price)": "no_date"}
    out = []
    for b in hard_blockers or []:
        why = str(b.get("why") or "")
        kind = kinds.get(why, "backorder" if "back order" in (why + " " + str(b.get("reason") or "")).lower()
                         else "unavailable")
        size = f"{b.get('waist')}x{b.get('inseam')}" if b.get("inseam") is not None else str(b.get("waist", ""))
        out.append({"item": b.get("sku", ""), "size": size, "qty": b.get("qty", ""),
                    "restock": b.get("restock", "") if kind == "backorder" else "", "kind": kind})
    return out

# ─── STATE ABBREVIATION → DROPDOWN VISIBLE NAME ───────────────────────────────
# Used to select the correct state in the shipping-state <select>.
STATE_ABBR_TO_NAME = {
    "AL": "Alabama",
    "AK": "Alaska",
    "AZ": "Arizona",
    "AR": "Arkansas",
    "CA": "California",
    "CO": "Colorado",
    "CT": "Connecticut",
    "DE": "Delaware",
    "FL": "Florida",
    "GA": "Georgia",
    "HI": "Hawaii",
    "ID": "Idaho",
    "IL": "Illinois",
    "IN": "Indiana",
    "IA": "Iowa",
    "KS": "Kansas",
    "KY": "Kentucky",
    "LA": "Louisiana",
    "ME": "Maine",
    "MD": "Maryland",
    "MA": "Massachusetts",
    "MI": "Michigan",
    "MN": "Minnesota",
    "MS": "Mississippi",
    "MO": "Missouri",
    "MT": "Montana",
    "NE": "Nebraska",
    "NV": "Nevada",
    "NH": "New Hampshire",
    "NJ": "New Jersey",
    "NM": "New Mexico",
    "NY": "New York",
    "NC": "North Carolina",
    "ND": "North Dakota",
    "OH": "Ohio",
    "OK": "Oklahoma",
    "OR": "Oregon",
    "PA": "Pennsylvania",
    "RI": "Rhode Island",
    "SC": "South Carolina",
    "SD": "South Dakota",
    "TN": "Tennessee",
    "TX": "Texas",
    "UT": "Utah",
    "VT": "Vermont",
    "VA": "Virginia",
    "WA": "Washington",
    "WV": "West Virginia",
    "WI": "Wisconsin",
    "WY": "Wyoming",
    # Optional extras (harmless if ever present in data)
    "DC": "District Of Columbia",
}

# ─── CUSTOM EXCEPTIONS ───────────────────────────────────────────────────
class UnorderableSizeError(Exception):
    """Raised when the desired size exists on the page but is not orderable (no qty input)."""


# ─── CONFIG ────────────────────────────────────────────────────────────────────
CREDENTIALS = {
    "jmccarthy@thesourcinggroup.com": "TSG2025$",
    "ashotwell@thesourcinggroup.com": "Welcome2TSG!",
    "mdelgado@thesourcinggroup.com": "TSG2024$",
    # add others like "alvina@..." / "jessica@..." if needed
}

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
# The app passes the workspace as TSG_WORKSPACE_DIR; standalone runs use the
# script's own folder (the same place in a normal install).
WORKSPACE_DIR = os.path.abspath(os.getenv("TSG_WORKSPACE_DIR") or SCRIPT_DIR)
PDF_DIR = os.path.join(WORKSPACE_DIR, "pdfs")
CSV_DIRS = [PDF_DIR, WORKSPACE_DIR]          # search both

LOGIN_URL = "https://shop.broberry.com/login"
ORDER_HISTORY_URL = "https://shop.broberry.com/account/order-history"
SUMMARY_URL = "https://shop.broberry.com/shop/order/summary"
ADDRESS_URL = "https://shop.broberry.com/shop/order/address"

# "sizes" = the size columns of each product page as the shop showed them on
# 2026-12-07.  The list does NOT decide what can be ordered: the page's own
# size table does (see _locate_qty_input_and_context).  It is only used to
# recognise that table once the page has loaded (size_grid_loaded), so a size
# the shop adds later needs no change here.
PRODUCT_MAP = {
    "3W045CH": {
        "url": "https://shop.broberry.com/shop/product/1462529",
        "sizes": [30, 31, 32, 33, 34, 35, 36, 38, 40, 42, 44, 46],
        "mode": "grid",
    },
    "3W045DK": {
        "url": "https://shop.broberry.com/shop/product/1462564",
        "sizes": [30, 31, 32, 33, 34, 35, 36, 38, 40, 42, 44, 46],
        "mode": "grid",
    },
    "3W060BR": {
        "url": "https://shop.broberry.com/shop/product/1462875",
        "sizes": [29, 30, 31, 32, 33, 34, 35, 36, 38, 40, 42, 44, 46, 48, 50, 52, 54, 56, 58, 60, 62, 64, 66],
        "mode": "grid",
    },
    "10FR13MWZ": {
        "url": "https://shop.broberry.com/shop/product/1444629",
        "sizes": [28, 29, 30, 31, 32, 33, 34, 35, 36, 38, 40, 42, 44, 46, 48, 50, 52, 54],
        "mode": "auto",
    },
    "10FR13MMS": {
        "url": "https://shop.broberry.com/shop/product/1444608",
        "sizes": [28, 29, 30, 31, 32, 33, 34, 35, 36, 38, 40, 42],
        "mode": "auto",
    },
    "10FR47MLW": {
        "url": "https://shop.broberry.com/shop/product/1445120",
        "sizes": [28, 29, 30, 31, 32, 33, 34, 35, 36, 38, 40, 42, 44, 46, 50, 52, 54],
        "mode": "auto",
    },
    "F52944X250": {
        "url": "https://shop.broberry.com/shop/product/1095437",
        "sizes": [28, 30, 32, 34, 36, 38, 40, 42, 44, 46, 48, 50, 52, 54, 56],
        "mode": "auto",
    },
    "F52594X250": {
        "url": "https://shop.broberry.com/shop/product/1094476",
        "sizes": [2, 4, 6, 8, 10, 12, 14, 16, 18, 20, 22, 24],
        "mode": "length_grid",
    },
    "10030232": {
        "url": "https://shop.broberry.com/shop/product/1083190",
        "sizes": [28, 29, 30, 31, 32, 33, 34, 35, 36, 38, 40, 42, 44, 46, 48, 50],
        "mode": "auto",
    },
}

# CH<->DK can sub for each other
PAIRABLE = {
    # CH<->DK can sub for each other
    "3W045CH": "3W045DK",
    "3W045DK": "3W045CH",

    # 10FR13MWZ <-> 10FR13MMS can sub for each other (back order / unavailable)
    "10FR13MWZ": "10FR13MMS",
    "10FR13MMS": "10FR13MWZ",
}

# ─── LENGTH NORMALISATION (F52594X250: Short/Regular/Long/Unhemmed row labels) ──
LENGTH_ALIASES = {
    # Short
    "s": "Short", "sh": "Short", "sht": "Short", "short": "Short",
    # Regular
    "r": "Regular", "reg": "Regular", "regular": "Regular", "regl": "Regular",
    # Long
    "l": "Long", "lng": "Long", "long": "Long",
    # Unhemmed
    "u": "Unhemmed", "unh": "Unhemmed", "unhemmed": "Unhemmed", "unhem": "Unhemmed",
}


def normalize_length(val):
    """Normalise a length abbreviation → 'Short'/'Regular'/'Long'/'Unhemmed'.
    Returns None if the value is not a recognised length alias."""
    if val is None:
        return None
    return LENGTH_ALIASES.get(str(val).strip().lower())


def resolve_length_grid_dims(size1_raw, size2_raw):
    """Determine which CSV field is the numeric size and which is the length label
    for 'length_grid' products (F52594X250).

    Strategy:
      1. If one field is a plain integer and the other normalises to a length → clear win.
      2. If only one is an integer → treat as size; attempt to normalise the other as length.
      3. If only one normalises as a length → treat as length; other assumed to be size.
      4. Ambiguous (both text, both lengths) → prefer size1 as length, warn.

    Returns (numeric_size: int | None, length_label: str | None).
    """
    def _to_int(v):
        try:
            return int(str(v).strip())
        except (ValueError, TypeError):
            return None

    s1 = str(size1_raw).strip() if size1_raw is not None else ""
    s2 = str(size2_raw).strip() if size2_raw is not None else ""

    n1, n2 = _to_int(s1), _to_int(s2)
    l1, l2 = normalize_length(s1), normalize_length(s2)

    # Unambiguous cases
    if n1 is not None and l2 is not None:
        return n1, l2        # size1=number, size2=length  ← typical
    if n2 is not None and l1 is not None:
        return n2, l1        # size2=number, size1=length  ← reversed

    # One side is numeric, length side unrecognised
    if n1 is not None:
        return n1, l2        # l2 may be None; caller will log warning
    if n2 is not None:
        return n2, l1

    # Neither is numeric; both text
    if l1 is not None and l2 is None:
        return None, l1
    if l2 is not None and l1 is None:
        return None, l2

    # Both look like length aliases (e.g. "S", "L") — default: size1=length
    if l1 is not None:
        print(f"⚠️  Ambiguous dims for length_grid product "
              f"(size1={s1!r}, size2={s2!r}). Treating size1 as length.")
        return None, l1

    return None, None


# ─── DRIVER SETUP ───────────────────────────────────────────────────────────────
def _browser_mode() -> str:
    m = os.getenv("TSG_BROWSER_MODE", "visible").strip().lower()
    return m if m in ("visible", "background", "headless") else "visible"


def init_driver():
    """Launch Chrome.  TSG_BROWSER_MODE=headless runs with no window at all;
    'background' parks the window off-screen; default is the visible window."""
    mode = _browser_mode()
    opts = webdriver.ChromeOptions()
    if mode == "headless":
        opts.add_argument("--headless=new")
        opts.add_argument("--window-size=1920,1200")
    # launch clean each time
    opts.add_argument("--incognito")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_argument("--disable-save-password-bubble")
    opts.add_argument("--disable-features=AutofillKeyBoardAccessoryView,PasswordManagerOnboarding,OptimizationHints")
    # keep a hidden / covered window running at full speed
    opts.add_argument("--disable-backgrounding-occluded-windows")
    opts.add_argument("--disable-renderer-backgrounding")
    opts.add_argument("--disable-background-timer-throttling")
    opts.add_experimental_option("prefs", {
        "credentials_enable_service": False,
        "profile.password_manager_enabled": False,
        "profile.password_manager_leak_detection": False,
    })
    try:
        driver = webdriver.Chrome(service=ChromeService(ChromeDriverManager().install()), options=opts)
    except Exception as e:
        # webdriver-manager needs to reach its download host; Selenium's own
        # driver manager is a fine fallback when that fails.
        print(f"⚠️  webdriver-manager failed ({str(e).splitlines()[0][:120]}); using Selenium's driver manager.")
        driver = webdriver.Chrome(options=opts)
    # (Headless runs as what it is: the browser's own identification is not
    # altered — the shop takes a headless browser as it comes.)
    if mode != "headless":
        driver.maximize_window()
        if mode == "background":
            try:
                driver.set_window_position(-6000, 0)
            except Exception:
                pass
    driver.implicitly_wait(5)
    try:
        driver.set_page_load_timeout(90)
    except Exception:
        pass
    return driver

# ─── LOGIN / LOGOUT ─────────────────────────────────────────────────────────────
def login(driver, email, password):
    print(f"⇢ Logging in as {email} …")
    driver.get(LOGIN_URL)
    wait = WebDriverWait(driver, 20)

    email_in = wait.until(EC.element_to_be_clickable((By.NAME, "email")))
    email_in.clear(); email_in.send_keys(email)

    pwd_in = wait.until(EC.element_to_be_clickable((By.NAME, "password")))
    pwd_in.clear(); pwd_in.send_keys(password)

    sign_in_btn = wait.until(EC.element_to_be_clickable(
        (By.XPATH, "//button[@type='submit' and normalize-space(text())='Sign in']")))
    sign_in_btn.click()

    # consider both redirect and dom confirmation
    try:
        WebDriverWait(driver, 20).until(
            EC.any_of(
                EC.url_contains("/account"),
                EC.presence_of_element_located((By.XPATH, "//*[contains(.,'Order History') or contains(.,'My Account')]"))
            )
        )
        print(f"→ Logged in as {email}")
        return True
    except TimeoutException:
        print(f"✖ Login did not complete for {email}. Check credentials or MFA prompts.")
        return False

# ─── CSV DISCOVERY / ACCOUNT EXTRACTION ─────────────────────────────────────────
def _discover_csvs():
    seen, found = set(), []
    for base in CSV_DIRS:
        if not os.path.isdir(base): continue
        for f in os.listdir(base):
            if f.lower().endswith(".csv"):
                p = os.path.join(base, f)
                if p not in seen:
                    seen.add(p); found.append(p)
    return sorted(found, key=lambda p: os.path.basename(p).lower())

def _read_account_from_df(df):
    lower = {c.lower(): c for c in df.columns}
    for key in ("email", "account", "acct"):
        if key in lower:
            return str(df.iloc[0][lower[key]]).strip().lower()
    # fallback: first column's first value
    first_col = df.columns[0]
    return str(df.iloc[0][first_col]).strip().lower()

UNREADABLE_CSVS = []        # (path, why) of the CSVs the last discovery could not use


def discover_csvs_with_accounts():
    """[(csv path, account)] for every order CSV.  A CSV that cannot be read
    (or holds no order line) is remembered in UNREADABLE_CSVS: main() reports
    it as a failed order — it used to be passed over with one line in the log,
    and the order was simply missing from the batch."""
    items = []
    del UNREADABLE_CSVS[:]
    for p in _discover_csvs():
        try:
            df = pd.read_csv(p)
            acct = _read_account_from_df(df)
            items.append((p, acct))
        except Exception as e:
            print(f"⚠️  Could not read {os.path.basename(p)} ({e}). Skipping.")
            UNREADABLE_CSVS.append((p, "its CSV cannot be read or holds no order lines — "
                                       "run 'Extract From PDF' again"))
    return items

# ─── SKIPPED ORDERS EXCEL HELPER ────────────────────────────────────────────────

SKIPPED_ORDERS_PATH = os.path.join(WORKSPACE_DIR, "skipped_orders.xlsx")

def log_skipped_order(po_number, reason):
    """
    Append a row to skipped_orders.xlsx in the script directory.
    Creates the file if it does not exist yet.
    """
    new_row = pd.DataFrame([{"PO": po_number, "Reason": reason}])
    try:
        if os.path.exists(SKIPPED_ORDERS_PATH):
            existing = pd.read_excel(SKIPPED_ORDERS_PATH)
            updated = pd.concat([existing, new_row], ignore_index=True)
        else:
            updated = new_row
        updated.to_excel(SKIPPED_ORDERS_PATH, index=False)
        print(f"📝 Logged skipped order {po_number} to skipped_orders.xlsx: {reason}")
    except Exception as e:
        print(f"⚠️  Could not log skipped order {po_number} to Excel: {e}")


# ─── PRODUCT / SUMMARY HELPERS ──────────────────────────────────────────────────

# What a style is offered in is read from its product page — the size table's
# own header row (waists / sizes) and first column (inseams / lengths) — never
# from a list in this file.  Until 2026-12-07 PRODUCT_MAP's "sizes" decided it:
#   * a waist missing from that list was called "not offered" without a look at
#     the page (10030232 46x32 on PO 317026: the shop had added 46, 48 and 50);
#   * a waist ON the list but not on the page was looked up by its POSITION in
#     the list — another size's column as soon as list and page differ.
# One JS call reads the table the way a person does: the header row with the
# most cells gives the column labels, the first cell of each body row the row
# label, and a size is the cell where its column and its row meet.  Every size
# cell carries a small price table of its own (the hover box), so only a table
# that is not inside another table's cell can be the size table.
_SIZE_TABLE_JS = r"""
    var wantCol = String(arguments[0] == null ? '' : arguments[0]);
    var wantRow = String(arguments[1] == null ? '' : arguments[1]);
    function txt(e) { return (e.innerText || e.textContent || '').replace(/\s+/g, ' ').trim(); }
    function cellsOf(tr) {
        var list = [], pos = 0;
        for (var i = 0; i < tr.children.length; i++) {
            var c = tr.children[i];
            if (c.tagName !== 'TD' && c.tagName !== 'TH') continue;
            list.push({el: c, at: pos});
            pos += (c.colSpan > 0 ? c.colSpan : 1);
        }
        return {cells: list, width: pos};
    }
    var all = document.querySelectorAll('table'), best = null, bestScore = 0;
    for (var i = 0; i < all.length; i++) {
        var t = all[i];
        if (t.parentElement && t.parentElement.closest('table')) continue;
        var score = t.querySelectorAll("input[type='number']").length * 1000
                  + t.querySelectorAll("td[class*='sticky']").length;
        if (score > bestScore) { best = t; bestScore = score; }
    }
    var out = {found: !!best, tables: all.length, cols: [], rows: [], sticky: 0, inputs: 0,
               colHits: 0, rowHits: 0, aligned: true, cell: null, input: null, pill: '', blank: false};
    if (!best) return out;
    out.inputs = best.querySelectorAll("input[type='number']").length;
    out.sticky = best.querySelectorAll("td[class*='sticky']").length;
    var headRow = null, hc = null;
    var hrows = best.tHead ? best.tHead.rows : (best.rows.length ? [best.rows[0]] : []);
    for (var i = 0; i < hrows.length; i++) {
        var c = cellsOf(hrows[i]);
        if (!hc || c.cells.length > hc.cells.length) { hc = c; headRow = hrows[i]; }
    }
    if (!hc) return out;
    var colAt = -1;
    for (var i = 0; i < hc.cells.length; i++) {
        var label = hc.cells[i].el.querySelector('input') ? '' : txt(hc.cells[i].el);
        if (!label) continue;
        out.cols.push(label);
        if (wantCol && label === wantCol) { out.colHits++; colAt = hc.cells[i].at; }
    }
    var rc = null;
    for (var b = 0; b < best.tBodies.length; b++) {
        var rs = best.tBodies[b].rows;
        for (var r = 0; r < rs.length; r++) {
            if (rs[r] === headRow) continue;
            var c = cellsOf(rs[r]);
            if (!c.cells.length) continue;
            var first = c.cells[0].el;
            var label = first.querySelector('input') ? '' : txt(first);
            if (!label || label.length > 24) continue;
            out.rows.push(label);
            if (wantRow && label === wantRow) { out.rowHits++; rc = c; }
        }
    }
    if (out.colHits === 1 && out.rowHits === 1) {
        out.aligned = (rc.width === hc.width);
        for (var i = 1; out.aligned && i < rc.cells.length; i++) {
            if (rc.cells[i].at !== colAt) continue;
            var cell = rc.cells[i].el;
            if (cell.colSpan > 1) break;
            out.cell = cell;
            out.input = cell.querySelector("input[type='number']");
            var spans = cell.querySelectorAll('span');
            for (var s = 0; s < spans.length; s++) {
                if ((spans[s].innerText || spans[s].textContent || '').indexOf('$') >= 0) {
                    out.pill = String(spans[s].className || '');
                    break;
                }
            }
            out.blank = !out.input && !out.pill && txt(cell) === '';
            break;
        }
        if (!out.cell) out.aligned = false;
    }
    return out;
"""


def _read_size_table(driver, col_label="", row_label="") -> dict:
    """The style's size table as the product page shows it right now:
    'found', 'cols' (the header's labels), 'rows' (the first column's labels),
    'sticky' / 'inputs' (how many row-header cells and quantity boxes it has)
    and, when a column and a row are named and each is there exactly once,
    'cell' / 'input' (the elements), 'pill' (the price pill's classes),
    'blank' (an empty cell) and 'aligned' (the row lines up with the header).
    {'error': why} when the page could not be asked."""
    try:
        t = driver.execute_script(_SIZE_TABLE_JS, col_label, row_label)
    except Exception as e:
        return {"error": _short(e)}
    return t if isinstance(t, dict) else {"error": "the page gave no answer"}


# What the page showed the last time a size was not found on it (one line for
# the log and for skipped_orders.xlsx, so a person can check the verdict).
_NOT_OFFERED = {"why": ""}


def _locate_qty_input_and_context(driver, sku, waist, inseam):
    """Find the quantity box of one size of a style on its product page.

    Returns (qty_input, cell) when the size is there and takes a quantity, and
    None when the page's own size table shows that the style does not come in
    that size: no such column, no such row, or an empty cell where they meet
    (what was seen is left in _NOT_OFFERED).  Raises UnorderableSizeError when
    the size is there but takes no quantity (.sold_out: greyed price, i.e.
    sold out with no restock date), and SizeGridNotLoaded when the table cannot
    be read — the answer is never a guess.

    Tables: a waist x inseam grid (modes 'grid' / 'auto'), a size x length grid
    ('length_grid': Short / Regular / Long / Unhemmed rows), or a single list
    of sizes down the side ('row', and 'auto' when the table has no row
    headers).
    """
    mode = PRODUCT_MAP[sku].get("mode", "auto")
    _NOT_OFFERED["why"] = ""

    try:
        waist_i = int(waist) if waist is not None and str(waist).strip() != "" else None
    except Exception:
        waist_i = None
    try:
        inseam_i = int(inseam) if inseam is not None and str(inseam).strip() != "" else None
    except Exception:
        inseam_i = None
    # Raw string form needed for length_grid products (Short/Regular/Long/Unhemmed)
    inseam_str = str(inseam).strip() if inseam is not None else ""

    def try_row():
        # single-dimension table where the size is a row label
        row = driver.find_element(By.XPATH, f"//tr[.//*[self::td or self::th][normalize-space()='{waist_i}']]")
        qty_inputs = row.find_elements(By.CSS_SELECTOR, "input[type='number']")
        if not qty_inputs:
            raise UnorderableSizeError(f"{sku} size {waist_i} is not orderable (no qty input)")
        qty_input = qty_inputs[0]
        return qty_input, row

    if mode == "row":
        try:
            return try_row()
        except Exception:
            return None

    if mode == "length_grid":
        col_name, row_name = "size", "length"
        row_label = normalize_length(inseam_str) or inseam_str
        size = f"{waist_i} {row_label}".strip()
    else:
        col_name, row_name = "waist", "inseam"
        row_label = "" if inseam_i is None else str(inseam_i)
        size = f"{waist_i}{('x' + row_label) if row_label else ''}"
    col_label = "" if waist_i is None else str(waist_i)

    t = _read_size_table(driver, col_label, row_label)
    cols, rows = list(t.get("cols") or []), list(t.get("rows") or [])
    if mode == "auto" and t.get("found") and not t.get("sticky"):
        # No row headers: a single list of sizes, each size a row of its own.
        # (Never on a waist x inseam grid — there the first row whose label
        # happened to equal the wanted waist would be an INSEAM row.)
        try:
            return try_row()
        except Exception:
            return None
    if t.get("error") or not t.get("found") or not t.get("sticky") or len(cols) < 2 or not rows:
        why = t.get("error") or (f"{len(cols)} column label(s), {len(rows)} row label(s), "
                                 f"{t.get('tables', 0)} table(s) on the page")
        raise SizeGridNotLoaded(f"the size table of {sku} could not be read ({why}) — nothing is known about "
                                "the size; the PO was NOT skipped, re-run to retry")
    listed = f"the shop's size table for {sku} lists {col_name} {', '.join(cols)} and {row_name} {', '.join(rows)}"
    if not col_label or not row_label:
        _NOT_OFFERED["why"] = (f"the order line gives no {row_name if col_label else col_name} "
                               f"({listed}; a size needs both)")
        return None
    if col_label not in cols or row_label not in rows:
        _NOT_OFFERED["why"] = f"{listed} — {size} is not in it"
        return None
    if t.get("colHits") != 1 or t.get("rowHits") != 1 or not t.get("aligned") or t.get("cell") is None:
        raise SizeGridNotLoaded(f"the size table of {sku} could not be read for {size} (its rows and header do "
                                "not line up, or a label is there twice) — nothing is known about the size; "
                                "the PO was NOT skipped, re-run to retry")
    cell, qty_input = t["cell"], t.get("input")
    if qty_input is not None:
        return qty_input, cell
    if t.get("blank"):
        _NOT_OFFERED["why"] = (f"the shop's size table for {sku} has {col_name} {col_label} and {row_name} "
                               f"{row_label}, but the cell for {size} is empty — the style is not made in "
                               "that combination")
        return None
    # The size is on the page but takes no quantity.  A greyed (slate) price is
    # the shop's "sold out, no restock date" — the same pill _cell_shows_sold_out
    # looks for when the cell does have a quantity box.
    pill = str(t.get("pill") or "")
    err = UnorderableSizeError(f"{sku} size {size} is not orderable (no qty input)")
    err.sold_out = "bg-slate-100" in pill and "text-slate-500" in pill
    raise err


def _cell_shows_sold_out(driver, context):
    """True when the located size cell/row carries the slate 'sold out' price
    pill (bg-slate-100 text-slate-500).

    Pill colors on the size grid: green/amber = in stock, red = back-ordered
    WITH a restock date, slate = sold out with NO restock date.  Slate cells
    normally have no qty input at all, but the shop sometimes renders one
    anyway — ordering those goes through silently even though nothing can
    ship, so they must be treated as out of stock.  Checked via JS because
    find_elements would eat the driver's 5s implicit wait on every in-stock
    line.
    """
    try:
        return bool(driver.execute_script(
            """
            const ctx = arguments[0];
            for (const s of ctx.querySelectorAll('span')) {
                const cls = s.className || '';
                if (cls.includes('bg-slate-100') && cls.includes('text-slate-500')
                        && (s.innerText || '').includes('$')) return true;
            }
            return false;
            """,
            context))
    except Exception:
        return False


class SizeGridNotLoaded(RuntimeError):
    """The product page never showed its size grid (slow page, error page,
    signed out).  This is an ORDER FAILURE (retried, then reported as failed)
    — never a 'size not offered' skip: nothing about the sizes is known."""


# How hard to try for the size grid: page loads, and seconds to wait per load.
GRID_LOADS = 3
GRID_WAIT_S = 15.0
GRID_POLL_S = 0.5

# One look at every <table> on the page: the cell labels (cells without an
# input — the same cells _col_index_for_waist / try_row match on), the number
# of sticky row-header cells (what try_grid / try_length_grid match on) and the
# qty inputs.  One JS call: find_elements would cost the 5s implicit wait.
_SIZE_GRID_JS = """
    var out = {ready: document.readyState, path: location.pathname,
               login: !!document.querySelector("input[type='password']"), tables: []};
    var ts = document.querySelectorAll('table');
    for (var i = 0; i < ts.length; i++) {
        var t = ts[i], labels = [];
        var cells = t.querySelectorAll('th, td');
        for (var j = 0; j < cells.length && labels.length < 400; j++) {
            var c = cells[j];
            if (c.querySelector('input')) continue;
            var s = (c.innerText || c.textContent || '').replace(/\\s+/g, ' ').trim();
            if (s && s.length <= 12) labels.push(s);
        }
        out.tables.push({labels: labels,
                         sticky: t.querySelectorAll("td[class*='sticky']").length,
                         inputs: t.querySelectorAll("input[type='number']").length});
    }
    return out;
"""


def _size_grid_probe(driver):
    try:
        with _no_implicit(driver):
            p = driver.execute_script(_SIZE_GRID_JS)
        return p if isinstance(p, dict) else {"error": "the page could not be read"}
    except Exception as e:
        return {"error": _short(e)}


def size_grid_loaded(probe, sku) -> bool:
    """The size grid is PRESENT and LOADED when:
      - the page finished loading (document.readyState 'complete') and is not
        the sign-in page, and
      - one <table> carries, as plain label cells (no input inside), at least
        two of the style's known sizes (PRODUCT_MAP[sku]['sizes']; all of them
        when it lists fewer than two), and
      - for 'grid' / 'length_grid' styles that table also has a sticky
        row-header cell (the inseam / length labels try_grid matches on).
    Only then may a size that cannot be found be called 'not offered'."""
    if not isinstance(probe, dict) or probe.get("error"):
        return False
    if probe.get("ready") != "complete" or probe.get("login"):
        return False
    info = PRODUCT_MAP.get(sku, {})
    mode = info.get("mode", "auto")
    known = {str(s) for s in (info.get("sizes") or [])}
    need = min(2, len(known))
    for t in probe.get("tables") or []:
        labels = {str(x).strip() for x in (t.get("labels") or [])}
        if need and len(known & labels) < need:
            continue
        if not need and not t.get("inputs"):
            continue
        if mode in ("grid", "length_grid") and not t.get("sticky"):
            continue
        return True
    return False


def _describe_probe(probe) -> str:
    if not isinstance(probe, dict):
        return "the page could not be read"
    if probe.get("error"):
        return probe["error"]
    if probe.get("login"):
        return "the shop is showing its sign-in page"
    if probe.get("ready") != "complete":
        return f"the page was still loading ({probe.get('ready')})"
    return f"no size table on the page ({len(probe.get('tables') or [])} table(s), page {probe.get('path') or '?'})"


def open_product_page(driver, sku) -> None:
    """Load the style's product page and wait until its size grid is there
    (size_grid_loaded).  Reloads up to GRID_LOADS times; raises
    SizeGridNotLoaded when it never comes up."""
    url = PRODUCT_MAP[sku]["url"]
    polls = max(1, int(GRID_WAIT_S / GRID_POLL_S))
    why = ""
    for load in range(1, GRID_LOADS + 1):
        if load > 1:
            print(f"↻ {sku}: the size grid did not load ({why}) — reloading the product page "
                  f"({load}/{GRID_LOADS}).")
        try:
            driver.get(url)
        except Exception as e:
            why = f"the page did not load: {_short(e)}"
            time.sleep(2.0)
            continue
        for _ in range(polls):
            probe = _size_grid_probe(driver)
            if size_grid_loaded(probe, sku):
                return
            time.sleep(GRID_POLL_S)
        why = _describe_probe(probe)
    raise SizeGridNotLoaded(f"the size grid of {sku} did not load after {GRID_LOADS} tries ({why}) "
                            "— nothing is known about the size; the PO was NOT skipped, re-run to retry")


def try_add_line(driver, sku, waist, inseam, qty):
    # Raises SizeGridNotLoaded (an order failure for place_one to retry and
    # report) when the size grid never shows: a slow page is not 'not offered'.
    open_product_page(driver, sku)

    try:
        located = _locate_qty_input_and_context(driver, sku, waist, inseam)
        if not located:
            # The grid was there a moment ago: look once more before calling
            # the size missing (a grid still filling in).
            time.sleep(1.0)
            if not size_grid_loaded(_size_grid_probe(driver), sku):
                open_product_page(driver, sku)
            located = _locate_qty_input_and_context(driver, sku, waist, inseam)
    except UnorderableSizeError as e:
        if getattr(e, "sold_out", False):
            # On the page, greyed price, no quantity box: sold out with no
            # restock date — not "a size the style does not come in".
            print(f"ℹ️  {e}: the shop shows it sold out with no restock date (greyed price).")
            return ('unavailable', 'sold out with no restock date (greyed price)')
        return ('fatal_unorderable_size', str(e))
    if not located:
        # Only here, with the size table read from the page itself: not offered.
        if _NOT_OFFERED["why"]:
            print(f"ℹ️  {sku}: {_NOT_OFFERED['why']}.")
        return ('unavailable', 'size not found on page')

    qty_input, context = located

    if qty_input.get_attribute("disabled") or qty_input.get_attribute("readonly"):
        return ('unavailable', 'qty input disabled')

    if _cell_shows_sold_out(driver, context):
        return ('unavailable', 'sold out with no restock date (greyed price)')

    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", qty_input)
    # JS focus instead of .click(): each cell now has a hover-triggered price tooltip
    # (absolute-positioned w-80 div, group-hover:flex) that intercepts mouse clicks.
    driver.execute_script("arguments[0].focus();", qty_input)
    qty_input.send_keys(Keys.CONTROL, "a")
    qty_input.send_keys(Keys.DELETE)
    qty_input.send_keys(str(qty))
    qty_input.send_keys(Keys.TAB)

    # find Add button as close to the input as possible
    try:
        form = context.find_element(By.XPATH, "ancestor::form[1]")
        add_btn = form.find_element(
            By.XPATH,
            ".//button[@type='submit' and (contains(@class,'bg-green-600') or contains(., 'Add'))]"
        )
    except NoSuchElementException:
        add_btn = driver.find_element(
            By.XPATH,
            "//button[@type='submit' and (contains(@class,'bg-green-600') or contains(., 'Add'))]"
        )

    try:
        driver.execute_script("arguments[0].click();", add_btn)
    except Exception:
        add_btn.click()

    time.sleep(1)
    return ('added', None)

def extract_sku_from_text(text):
    for code in PRODUCT_MAP.keys():
        if code in text:
            return code
    return None

def find_summary_row(driver, sku, waist, inseam):
    rows = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
    for tr in rows:
        tds = tr.find_elements(By.CSS_SELECTOR, "td")
        if not tds or len(tds) < 9:
            continue
        item_text = tds[0].text.strip()
        if sku and sku not in item_text:
            continue

        # Standard layout: waist in col 5, inseam in col 6
        try:
            w = int(tds[4].text)
        except ValueError:
            continue

        # If inseam is missing/NA for this product, match on waist only.
        if inseam is None or str(inseam).strip() == "":
            if w == int(waist):
                return tr
            continue

        try:
            i = int(tds[5].text)
        except ValueError:
            continue

        if w == int(waist) and i == int(inseam):
            return tr
    return None

def is_backorder_row(tr):
    try:
        return "Back Order" in tr.text
    except StaleElementReferenceException:
        return False

def remove_summary_row(driver, tr):
    wait = WebDriverWait(driver, 10)
    btn = tr.find_element(By.CSS_SELECTOR, "button.text-rose-600")
    driver.execute_script("arguments[0].click();", btn)
    try:
        delete_xpath = (
            "//button[normalize-space()='Delete' and contains(@class,'bg-red-')]"
            " | //div[contains(@class,'modal') or contains(@role,'dialog')]//button[normalize-space()='Delete']"
            " | //button[normalize-space()='Remove']"
            " | //button[normalize-space()='Yes, delete']"
        )
        delete_btn = wait.until(EC.element_to_be_clickable((By.XPATH, delete_xpath)))
        driver.execute_script("arguments[0].click();", delete_btn)
    except TimeoutException:
        pass
    wait.until(EC.staleness_of(tr))
    time.sleep(0.3)

# ─── ORDER PROCESSING ─────────────────────────────────────

# Propper and Wrangler items ship on TSG's own carrier account: its number goes
# into the Shipper Number box of the shipping page.  The item numbers below are
# the PO's.  The shop writes the RIGGS ones with "10" in front (103W045DK for
# the PO's 3W045DK), so an item is recognised by what its number CONTAINS: the
# test used to be "starts with", and no RIGGS order got the number
# (seen on the shop's own review page, 2026-12-08).
SHIPPER_NUMBER = "955617339"
SHIPPER_ACCOUNT_ITEMS = ("F52944", "F52594", "3W045", "3W060", "10FR13", "10FR47")


def ships_on_shipper_account(item_text) -> bool:
    """True for a Propper or Wrangler item number, as the PO writes it
    (3W045DK) or as the shop does (103W045DK)."""
    t = "".join(str(item_text or "").split()).upper()
    return any(code in t for code in SHIPPER_ACCOUNT_ITEMS)


# The item numbers of the cart as the shop hands them to its own Cart Summary
# page (see _CART_DATA_JS): there the moment the page has loaded, drawn or not.
_CART_ITEMS_JS = """
    try {
        var p = JSON.parse(document.getElementById('app').dataset.page);
        if (p.component !== 'Shop/Order/Summary') return [];
        var d = (p.props.orderProductItems || {}).data;
        return Array.isArray(d) ? d.map(function(s){ return String((s && s.style_no) || ''); }) : [];
    } catch (e) { return []; }
"""


def has_propper_or_wrangler_items(driver, order_items=None):
    """Does this order hold a Propper or Wrangler item (-> shipper number)?

    Asked three ways, and one yes is enough: the order's own items
    (order_items: the item numbers this run put in the cart for the PO), the
    rows the Cart Summary page has drawn, and the list that page arrives with.
    A page that cannot be read no longer means 'no'."""
    items = [str(i) for i in (order_items or []) if i]
    try:
        driver.get(SUMMARY_URL)
        time.sleep(0.5)
        for tr in driver.find_elements(By.CSS_SELECTOR, "table tbody tr"):
            tds = tr.find_elements(By.CSS_SELECTOR, "td")
            if tds:
                items.append(tds[0].text or tds[0].get_attribute("textContent") or "")
        listed = driver.execute_script(_CART_ITEMS_JS)
        if isinstance(listed, list):
            items += [str(s) for s in listed if s]
    except Exception as e:
        print(f"⚠️  Could not read the cart for Propper/Wrangler items: {e}")
    return any(ships_on_shipper_account(i) for i in items)

def clear_cart(driver):
    """Remove all lines from the cart summary (used when skipping an order)."""
    driver.get(SUMMARY_URL)
    time.sleep(0.8)
    while True:
        rows = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
        if not rows:
            break
        try:
            remove_summary_row(driver, rows[0])
        except Exception:
            driver.get(SUMMARY_URL)
            time.sleep(0.8)
    print("🧹 Cart cleared (order skipped).")


# ─── PLACEMENT GUARDS (added 2026-12-01) ──────────────────────────────────────
# The shop keeps its cart server-side and this script used to have no memory of
# what it had already placed.  So a run that died at order 20 could neither be
# resumed (re-running placed orders 1-19 a second time) nor trusted (items left
# in the cart from the failed order went into the next one).  These guards make
# a run safe to repeat:
#   * before placing, the shop's own Order History is searched for the PO;
#   * every order starts from a verified-empty cart;
#   * the review page must show this PO, this ZIP and the CSV's total quantity
#     before Complete Checkout is clicked;
#   * after the click the order must APPEAR in Order History — the old
#     "confirmation not detected. Proceeding." is gone.

DRY_RUN = os.getenv("TSG_DRY_RUN", "").strip().lower() not in ("", "0", "false", "no", "off")
RESULTS_PATH = os.path.join(WORKSPACE_DIR, "shop_results.json")

_submit_clicked = False     # set the instant Complete Checkout is clicked


def _short(e) -> str:
    if _tc is not None and hasattr(_tc, "short_err"):
        return _tc.short_err(e)[:300]       # (says a lost internet connection in plain words)
    s = str(e).strip()
    first = s.splitlines()[0] if s else ""
    if first.lower().startswith("message:"):
        first = first[8:].strip()
    return (first or type(e).__name__)[:300]


def _no_implicit(driver):
    """Context manager: turn the 5s implicit wait off for quick 'is it there?' checks."""
    class _Ctx:
        def __enter__(self_inner):
            driver.implicitly_wait(0)

        def __exit__(self_inner, *a):
            driver.implicitly_wait(5)
    return _Ctx()


class ShopPageError(RuntimeError):
    """Order History did not come up as Order History (the session ended, an
    error page, a page that did not finish loading)."""


_ORDER_HISTORY_JS = """
    var box = document.querySelector("input[name='search']");
    return {
        path: location.pathname,
        search: box ? box.value : null,
        login: !!document.querySelector("input[type='password']"),
        heads: [...document.querySelectorAll('table thead th')].map(function(e){
            return (e.innerText || '').trim().toUpperCase(); }),
        rows: [...document.querySelectorAll('table tbody tr')].map(function(r){
            return [...r.querySelectorAll('td')].slice(0, 6).map(function(c){
                return (c.innerText || '').trim(); }); })
    };
"""


def shop_orders_for_po(driver, po) -> list:
    """Order #s of every shop order carrying exactly this Customer PO.

    Uses the account's own Order History search — the shop's record of what
    exists, not this script's memory of what it thinks it did.

    Raises ShopPageError unless the page PROVES it is Order History filtered
    for this PO (its search box shows the PO, its table has the Customer PO
    column).  A signed-out session lands on the sign-in page, which has no
    order rows either: without that proof it read as "not in the shop yet" and
    the PO was placed a second time."""
    po = str(po).strip()
    driver.get(f"{ORDER_HISTORY_URL}?search={po}")
    time.sleep(0.8)
    with _no_implicit(driver):
        data = driver.execute_script(_ORDER_HISTORY_JS) or {}
    heads = list(data.get("heads") or [])
    if data.get("login"):
        raise ShopPageError("the shop is showing its sign-in page (the session ended)")
    if "CUSTOMER PO" not in heads:
        raise ShopPageError(f"the shop's Order History did not load (page {data.get('path') or '?'})")
    if str(data.get("search") or "").strip() != po:
        raise ShopPageError("the shop's Order History is not showing the search for this PO")
    c_po = heads.index("CUSTOMER PO")
    c_no = heads.index("ORDER #") if "ORDER #" in heads else 0
    return [cells[c_no] for cells in (data.get("rows") or [])
            if len(cells) > max(c_po, c_no) and cells[c_po] == po and cells[c_no]]


def shop_order_for_po(driver, po) -> str:
    """Order # of the shop order carrying this Customer PO ('' if none);
    ShopPageError when Order History could not be read."""
    found = shop_orders_for_po(driver, po)
    if len(found) > 1:
        print(f"⚠️  PO {po} is in the shop {len(found)} times (orders #{', #'.join(found)}) — "
              "one of them is a duplicate; cancel the extra one in the admin.")
    return found[0] if found else ""


def wait_for_shop_order(driver, po, timeout: int = 40) -> str:
    """Poll Order History until the PO shows up; returns its order # or ''.
    ShopPageError when the page could not be read even at the end."""
    end = time.time() + timeout
    while True:
        try:
            num, err = shop_order_for_po(driver, po), None
        except ShopPageError as e:
            num, err = "", e
        if num:
            return num
        if time.time() >= end:
            if err is not None:
                raise err
            return ""
        time.sleep(2.0)


# The cart as the shop hands it to its own Cart Summary page: the page data
# that arrives with the page (the list the table is drawn from).  It is there
# the moment the page has loaded.  The table is drawn afterwards — and never
# for an empty cart, where the page stays blank (seen 2026-12-07) — so drawn
# rows alone cannot tell "empty" from "not drawn yet".
_CART_DATA_JS = """
    try {
        var p = JSON.parse(document.getElementById('app').dataset.page);
        if (p.component !== 'Shop/Order/Summary') return null;
        var d = (p.props.orderProductItems || {}).data;
        return Array.isArray(d) ? d.length : null;
    } catch (e) { return null; }
"""


def cart_row_count(driver) -> int:
    """Lines in the cart: what the Cart Summary page's own data lists or the
    rows it has drawn, whichever is more."""
    driver.get(SUMMARY_URL)
    time.sleep(0.8)
    with _no_implicit(driver):
        rows = len(driver.find_elements(By.CSS_SELECTOR, "table tbody tr"))
        try:
            listed = driver.execute_script(_CART_DATA_JS)
        except Exception:
            listed = None
    if isinstance(listed, int) and not isinstance(listed, bool):
        return max(rows, listed)
    return rows


def ensure_empty_cart(driver) -> None:
    """Every order must start from an empty cart — leftovers from a failed
    order would otherwise be checked out as part of the next one."""
    n = cart_row_count(driver)
    if n:
        print(f"🧹 Cart has {n} leftover line(s) from an earlier attempt — clearing before this order.")
        clear_cart(driver)
        left = cart_row_count(driver)
        if left:
            raise RuntimeError(f"could not empty the cart ({left} line(s) remain)")


def expected_total_qty(csv_path) -> int:
    df = pd.read_csv(csv_path, dtype=str)
    col = "qty" if "qty" in df.columns else ("Qty" if "Qty" in df.columns else None)
    if col is None:
        return -1
    total = 0
    for v in df[col]:
        s = str(v).strip()
        if s.isdigit():
            total += int(s)
    return total


def zip5(raw) -> str:
    """'275919260' / '27591-9260' -> '27591'.  The shop's ZIP box is a number
    field, so only the 5-digit ZIP can go in."""
    s = "" if raw is None else str(raw).strip()
    if s.lower() == "nan":
        return ""
    if s.endswith(".0"):
        s = s[:-2]
    digits = "".join(c for c in s if c.isdigit())
    if len(digits) == 9:
        return digits[:5]
    if len(digits) in (3, 4):
        return digits.zfill(5)      # a leading zero lost somewhere upstream
    return digits or s


# ─── THE ORDER, SIZE BY SIZE (added 2026-12-07) ───────────────────────────────
# The last gate used to compare the PO number, the ZIP and the TOTAL quantity.
# A line that went into another size's box (the stale size list found with
# PO 317026 could do that) or onto another product's page (a product link gone
# stale) leaves all three unchanged.  The shop's own order table on 'Review
# Your Order' — Item #, Size, Size2, QTY, written by the shop from what is
# really in the order — is the independent witness: it must list the PO's
# lines, size by size, before Complete Checkout is clicked.

def _size_text(v) -> str:
    """One size the way it is compared: '34' for 34 / '34.0' / ' 34 ', a length
    in lower case ('regular' for 'Reg' / 'REGULAR'), '' for none."""
    s = "" if v is None else str(v).strip()
    if not s or s.lower() in ("nan", "none"):
        return ""
    try:
        f = float(s)
        if f == int(f):
            return str(int(f))
    except (ValueError, OverflowError):
        pass
    return (normalize_length(s) or s).lower()


def _line_name(key) -> str:
    """'3W045DK 34x32' / 'F52594X250 8 Regular' — a line in a message."""
    style, a, b = key
    size = f"{a}x{b}" if a.isdigit() and b.isdigit() else f"{a} {b.capitalize()}".strip()
    return f"{style} {size}".strip()


def expected_order_lines(po_lines, subs=None) -> dict:
    """What the order must hold, as {(style, size, size2): quantity}: the PO's
    lines, a line this run substituted (3W045CH <-> 3W045DK …) counted under
    its substitute.  po_lines: dicts with sku / waist / inseam / qty; subs:
    {(sku, size, size2): substitute} as recorded when the substitute went in."""
    subs = subs or {}
    want = {}
    for ln in po_lines or []:
        sku = str(ln.get("sku") or "").strip().upper()
        a, b = _size_text(ln.get("waist")), _size_text(ln.get("inseam"))
        style = str(subs.get((sku, a, b)) or sku).strip().upper()
        try:
            qty = int(ln.get("qty") or 0)
        except (TypeError, ValueError):
            qty = 0
        want[(style, a, b)] = want.get((style, a, b), 0) + qty
    return want


def _style_of(item_text, known) -> str:
    """The item number the PO uses for a line of the shop's order table.  The
    shop writes its own style number there ('103W045DK' for the PO's 3W045DK),
    so: the known item number that the text contains, the longest one first."""
    t = " ".join(str(item_text or "").split()).upper()
    for code in sorted({str(k).upper() for k in known if k}, key=len, reverse=True):
        if code and code in t:
            return code
    return t


def shown_order_lines(heads, rows, known_styles) -> tuple:
    """Read the shop's order table: ({(style, size, size2): quantity}, problems).
    Columns are found by their headings, never by position."""
    as_shown = [" ".join(str(h or "").split()) for h in heads or []]
    names = [h.lower() for h in as_shown]
    missing = [h for h in ("Item #", "Size", "Size2", "QTY") if h.lower() not in names]
    if missing:
        return {}, [f"the order table has no {' / '.join(missing)} column (its columns: "
                    f"{', '.join(h or '(blank)' for h in as_shown) or 'none'}) — the sizes could not be checked"]
    ci, c1, c2, cq = (names.index(h) for h in ("item #", "size", "size2", "qty"))
    got, problems = {}, []
    for n, r in enumerate(rows or [], 1):
        if not r:
            continue
        if max(ci, c1, c2, cq) >= len(r):
            problems.append(f"line {n} of the order table has {len(r)} cell(s) where {len(names)} were expected")
            continue
        qty = str(r[cq]).strip()
        style = _style_of(r[ci], known_styles)
        key = (style, _size_text(r[c1]), _size_text(r[c2]))
        if not qty.isdigit() or not style:
            problems.append(f"line {n} of the order table could not be read (item {str(r[ci])[:30]!r}, "
                            f"quantity {qty[:12]!r})")
            continue
        got[key] = got.get(key, 0) + int(qty)
    return got, problems


def order_line_problems(expected, shown) -> list:
    """Every difference between what the PO asks for and what the shop's order
    table lists, in plain words ([] = the same, size by size)."""
    out = []
    for key in sorted(set(expected) | set(shown)):
        w, g = expected.get(key, 0), shown.get(key, 0)
        if w == g:
            continue
        if not g:
            out.append(f"{_line_name(key)} x{w} is on the PO but not in the order")
        elif not w:
            out.append(f"{_line_name(key)} x{g} is in the order but not on the PO")
        else:
            out.append(f"{_line_name(key)}: the order has {g}, the PO {w}")
    return out


# The review page as it stands: the PO and ship-to blocks, and every table with
# its headings and rows.  Cell text is read as written (textContent): on a
# narrow window the shop hides most of the columns, and the answer must not
# depend on the window.
_REVIEW_JS = """
    function cell(e){ return (e.textContent || '').replace(/\\s+/g, ' ').trim(); }
    function block(label){
        var e = [...document.querySelectorAll('div')].filter(function(x){
            var t = (x.innerText || '').trim();
            return t.indexOf(label) === 0 && t.length < 400; });
        e.sort(function(a, b){ return a.innerText.length - b.innerText.length; });
        return e.length ? e[0].innerText : '';
    }
    var tables = [...document.querySelectorAll('table')].map(function(t){
        return {heads: [...t.querySelectorAll('thead th')].map(cell),
                rows: [...t.querySelectorAll('tbody tr')].map(function(r){
                    return [...r.querySelectorAll('td')].map(cell); })};
    });
    return {tables: tables, ship: block('Shipping address:'), po: block('Purchase Order:')};
"""
REVIEW_WAIT_S = 10.0        # how long the review page gets to draw its order table


def _review_table(data) -> dict:
    """The order table of the review page: the one with a QTY column."""
    for t in (data or {}).get("tables") or []:
        if "QTY" in [str(h).strip().upper() for h in t.get("heads") or []]:
            return t
    return {}


def verify_review_page(driver, po_number, expected_qty: int, ship_zip, expected_lines=None) -> None:
    """Refuse to check out unless 'Review Your Order' shows THIS order: the PO
    number, the ZIP, the total quantity and — when expected_lines is given
    ({(style, size, size2): quantity}, see expected_order_lines) — the same
    items size by size."""
    WebDriverWait(driver, 20).until(EC.url_contains("/shop/order/review"))
    time.sleep(0.5)
    # The page draws itself after the address bar has changed: look until the
    # PO and the order table with at least one line are there.
    end = time.time() + REVIEW_WAIT_S
    while True:
        with _no_implicit(driver):
            data = driver.execute_script(_REVIEW_JS) or {}
        table = _review_table(data)
        if ((data.get("po") or "").strip() and table.get("rows")) or time.time() >= end:
            break
        time.sleep(0.25)
    po = str(po_number).strip()
    po_block = " ".join((data.get("po") or "").split())
    if po not in po_block.split():
        raise RuntimeError(f"review page shows Purchase Order {po_block!r}, expected {po}")
    ship = " ".join((data.get("ship") or "").split())
    z = zip5(ship_zip)
    if z and z not in ship:
        raise RuntimeError(f"review page ship-to has no ZIP {z}: {ship!r}")
    heads = [str(h).strip() for h in table.get("heads") or []]
    rows = [r for r in (table.get("rows") or []) if r]
    if "QTY" not in [h.upper() for h in heads]:
        seen = [h for t in data.get("tables") or [] for h in t.get("heads") or []]
        raise RuntimeError(f"review page has no QTY column (headers: {seen})")
    qi = [h.upper() for h in heads].index("QTY")
    total = 0
    for r in rows:
        if qi < len(r) and r[qi].isdigit():
            total += int(r[qi])
    lines_note = ""
    if expected_lines is not None:
        # Size by size first: it names the line that is wrong, where the total
        # below can only say that something is.
        known = set(PRODUCT_MAP) | {k[0] for k in expected_lines}
        shown, problems = shown_order_lines(heads, rows, known)
        problems = problems or order_line_problems(expected_lines, shown)
        if problems:
            # Every difference goes to the log; the order's result line (cut
            # at 300 characters) names the first three.
            print(f"✖ PO {po}: the order on the shop's review page is not what the PO orders:")
            for p in problems:
                print(f"     - {p}")
            raise RuntimeError("the shop's order is not the PO, size by size — NOT checked out: "
                               + "; ".join(problems[:3])
                               + (f"; and {len(problems) - 3} more (see the log)" if len(problems) > 3 else ""))
        lines_note = f" in {len(shown)} line(s) that match the PO size by size"
    # The total comes from the PO file itself (expected_total_qty), not from
    # the lines this run worked through: it also catches a PO line that was
    # left out before anything was added.
    if expected_qty >= 0 and total != expected_qty:
        raise RuntimeError(f"review page totals {total} unit(s) but the PO has {expected_qty} "
                           "(a line was dropped or is missing)")
    print(f"✓ Review page verified: PO {po}, {total} unit(s){lines_note}, "
          f"ship-to {ship.replace('Shipping address:', '').strip()[:90]}")


def load_results() -> dict:
    try:
        import json
        with open(RESULTS_PATH, "r", encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def save_result(po, status, order_num="", detail="") -> None:
    try:
        import json
        import datetime
        d = load_results()
        d[str(po)] = {"status": status, "order_num": str(order_num or ""), "detail": str(detail or "")[:300],
                      "when": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
        tmp = RESULTS_PATH + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(d, f, indent=2)
        os.replace(tmp, RESULTS_PATH)
    except Exception as e:
        print(f"⚠️  Could not write shop_results.json: {_short(e)}")


def debug_shot(driver, name) -> None:
    try:
        import datetime
        ddir = os.path.join(WORKSPACE_DIR, "debug")
        os.makedirs(ddir, exist_ok=True)
        p = os.path.join(ddir, f"shop_{name}_{datetime.datetime.now():%Y%m%d_%H%M%S}.png")
        driver.save_screenshot(p)
        print(f"[DEBUG] Screenshot saved: {p}")
    except Exception:
        pass


def place_one(driver, csv_path, account_email, po) -> tuple:
    """Place one PO.  Returns (status, shop_order_number, detail) with status
    'placed', 'already_placed', 'skipped', 'dry_run_ok', 'unconfirmed' or 'failed'."""
    global _submit_clicked
    existing = shop_order_for_po(driver, po)        # ShopPageError: main() signs in again
    if existing:
        print(f"↷ PO {po} is already in the shop as order #{existing} — not placing it again.")
        return ("already_placed", existing, "")

    # Second witness: this PC's own record of what it placed.  If that says
    # the PO went in but Order History does not list it, something is off
    # (wrong account, the order was removed) — a person decides, not a retry.
    earlier = load_results().get(str(po)) or {}
    if (not DRY_RUN and earlier.get("status") in ("placed", "already_placed")
            and str(earlier.get("order_num") or "").strip()):
        time.sleep(3.0)
        existing = shop_order_for_po(driver, po)
        if existing:
            print(f"↷ PO {po} is already in the shop as order #{existing} — not placing it again.")
            return ("already_placed", existing, "")
        return ("held", earlier["order_num"],
                f"this PC placed it on {earlier.get('when', '?')} as shop order #{earlier['order_num']}, but the "
                "shop's Order History does not list it now — NOT placed again. If that order was really "
                "cancelled, remove this PO from shop_results.json and run the step again.")

    want_qty = expected_total_qty(csv_path)
    last = ""
    for attempt in (1, 2):
        _submit_clicked = False
        try:
            ensure_empty_cart(driver)
            status = process_csv(driver, csv_path, account_email=account_email, expected_qty=want_qty)
            if status == "skipped":
                return ("skipped", "", "back order / unorderable size — logged to skipped_orders.xlsx")
            if status == "dry_run":
                return ("dry_run_ok", "", "review page verified; checkout not clicked (dry run)")
            num = wait_for_shop_order(driver, po, timeout=40)
            if num:
                return ("placed", num, "placed as an approved back order" if backorder_approved(po) else "")
            if cart_row_count(driver) > 0:
                raise RuntimeError("checkout did not complete — the items are still in the cart")
            return ("unconfirmed", "", "Complete Checkout was clicked and the cart emptied, but the "
                                       "PO is not in Order History yet")
        except Exception as e:
            last = _short(e)
            print(f"✖ PO {po} attempt {attempt}/2 failed: {last}")
            debug_shot(driver, f"po_{po}")
            # Did it go through anyway?
            history_read = True
            try:
                num = wait_for_shop_order(driver, po, timeout=25 if _submit_clicked else 0)
            except Exception as he:
                num, history_read = "", False
                print(f"⚠️  Order History could not be read: {_short(he)}")
            if num:
                return ("placed", num, "confirmed in Order History after an error")
            if _submit_clicked and not history_read:
                # The click went out and the shop cannot be asked what became
                # of it: never a second attempt on a guess.
                return ("unconfirmed", "", "Complete Checkout was clicked and Order History could not be "
                                           f"read afterwards ({last})")
            if not history_read:
                raise ShopPageError(f"Order History could not be read ({last})")
            try:
                rows = cart_row_count(driver)
            except Exception:
                rows = -1
            if _submit_clicked and rows == 0:
                return ("unconfirmed", "", f"checkout clicked, cart emptied, PO not in history ({last})")
            if rows > 0:
                try:
                    clear_cart(driver)
                except Exception as ce:
                    print(f"⚠️  Could not clear the cart: {_short(ce)}")
    return ("failed", "", last)

def fill_address_and_notes(driver, po, notes, account_email=None,
                           ship_company=None, ship_attention=None,
                           ship_street=None, ship_city=None, ship_state=None, ship_zip=None):
    """Fill PO + notes and the new-address shipping fields.

    Billing section is left untouched (existing address default is kept).
    For shipping, we switch to the 'I want to use a new address' option and
    populate every field from scratch.
    """
    wait = WebDriverWait(driver, 10)
    driver.get(ADDRESS_URL)

    po_fld  = wait.until(EC.element_to_be_clickable((By.ID, "order-purchase-order")))
    po_fld.clear()
    po_fld.send_keys(str(po))

    notes_f = wait.until(EC.element_to_be_clickable((By.NAME, "order[notes]")))
    notes_f.clear()
    if notes:
        notes_f.send_keys("\n".join(notes))

    # Switch shipping section to "I want to use a new address"
    new_addr_radio = wait.until(EC.presence_of_element_located((
        By.CSS_SELECTOR, 'input[name="user_address[shipping][select_address]"][value="newAddressShipping"]'
    )))
    driver.execute_script("arguments[0].click();", new_addr_radio)

    # Wait for the new-address shipping panel to become visible (required attrs appear on first-name)
    wait.until(EC.visibility_of_element_located((By.ID, "shipping-first-name")))

    def _norm(v):
        if v is None:
            return ""
        s = str(v).strip()
        return "" if (not s or s.lower() == "nan") else s

    # Company line: ship_company + ship_attention combined (carries the real customer name)
    company_line_parts = [p for p in (_norm(ship_company), _norm(ship_attention)) if p]
    company_line = " ".join(company_line_parts).strip()

    def _get_by_id(id_, timeout=2):
        try:
            return WebDriverWait(driver, timeout).until(EC.presence_of_element_located((By.ID, id_)))
        except Exception:
            return None

    email_el = _get_by_id("shipping-email-address", timeout=2)
    comp_el  = _get_by_id("shipping-company", timeout=2)
    fn_el    = _get_by_id("shipping-first-name", timeout=2)
    ln_el    = _get_by_id("shipping-last-name", timeout=2)
    addr_el  = _get_by_id("shipping-address-1", timeout=2)
    city_el  = _get_by_id("shipping-city", timeout=2)
    zip_el   = _get_by_id("shipping-postal-code", timeout=2)
    st_el    = _get_by_id("shipping-state", timeout=2)
    phone_el = _get_by_id("shipping-phone-no", timeout=2)

    if email_el and _norm(account_email):
        email_el.clear(); email_el.send_keys(_norm(account_email))
    if comp_el and company_line:
        comp_el.clear(); comp_el.send_keys(company_line)
    if fn_el:
        fn_el.clear(); fn_el.send_keys(str(po))
    if ln_el:
        ln_el.clear(); ln_el.send_keys(str(po))
    if addr_el and _norm(ship_street):
        addr_el.clear(); addr_el.send_keys(_norm(ship_street))
    if city_el and _norm(ship_city):
        city_el.clear(); city_el.send_keys(_norm(ship_city))
    if zip_el and _norm(ship_zip):
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", zip_el)
        # JS focus instead of .click(): the right-column order summary overlays the
        # zip field at some scroll positions and intercepts mouse clicks. CTRL+A +
        # send_keys is kept because .clear() is unreliable on type=number inputs.
        driver.execute_script("arguments[0].focus();", zip_el)
        zip_el.send_keys(Keys.CONTROL, "a")
        zip_el.send_keys(_norm(ship_zip))
    if phone_el:
        phone_el.clear(); phone_el.send_keys("407.682.1400")

    if st_el and _norm(ship_state):
        state_in = _norm(ship_state).upper()
        state_name = STATE_ABBR_TO_NAME.get(state_in, _norm(ship_state))
        try:
            from selenium.webdriver.support.ui import Select
            Select(st_el).select_by_visible_text(state_name)
        except Exception:
            pass

    # JS click: the 2-column checkout layout has a short right column, so after
    # scrolling the zip field into view this button ends up above the viewport
    # and a coordinate-based click is rejected.
    continue_btn = wait.until(EC.element_to_be_clickable((
        By.CSS_SELECTOR, "button.w-full.rounded-md.bg-rose-600"
    )))
    driver.execute_script("arguments[0].click();", continue_btn)
    time.sleep(1)

def fill_shipper_number(driver, shipper_number):
    """Fill the shipper number field on the shipping-and-payment page."""
    if not shipper_number:
        return
    
    wait = WebDriverWait(driver, 10)
    try:
        shipper_field = wait.until(EC.element_to_be_clickable((By.ID, "order-shipper-number")))
        shipper_field.clear()
        shipper_field.send_keys(str(shipper_number))
        held = (shipper_field.get_attribute("value") or "").strip()
        if held == str(shipper_number):
            print(f"✓ Shipper number {shipper_number} added to order")
        else:
            print(f"⚠️  The Shipper Number box holds {held!r} after {shipper_number} was typed into it.")
    except Exception as e:
        print(f"⚠️  Could not fill shipper number field: {e}")


# The shipping lines of 'Review Your Order', as the shop writes them:
# "Shipping Method: (1.50lbs) | Shipper Account : 955617339" — the shipper
# number stands behind the name of the shipping option.
_REVIEW_SHIPPING_JS = """
    function cell(e){ return (e.textContent || '').replace(/\\s+/g, ' ').trim(); }
    var dt = [...document.querySelectorAll('dt')].filter(function(x){
        return cell(x).indexOf('Shipping Method:') === 0; })[0];
    if (!dt) return '';
    var parts = [...dt.children].map(cell).filter(Boolean);
    return parts.length ? parts.join(' | ') : cell(dt);
"""


def shipper_number_on_review(driver, po_number, shipper_number) -> bool:
    """Say in the log whether 'Review Your Order' shows the shipper number that
    was entered.  It only reports: the order is the PO's either way, and it is
    not held back for this (it was not before this look existed)."""
    try:
        with _no_implicit(driver):
            line = " ".join(str(driver.execute_script(_REVIEW_SHIPPING_JS) or "").split())
    except Exception as e:
        line = f"could not be read: {_short(e)}"
    if str(shipper_number) in line:
        print(f"✓ Review page shows shipper number {shipper_number} ({line[:80]})")
        return True
    print(f"⚠️  PO {po_number}: shipper number {shipper_number} was entered, but the review page does not show it "
          f"(its shipping lines: {line[:140] or 'none found'}). The order is not held back for this — "
          "check the shipper number on this order in the shop.")
    return False

def submit_order(driver) -> bool:
    """Click Complete Checkout.  Returns True if the shop's confirmation was
    seen.  (The caller proves the order in Order History either way — a missed
    confirmation is no longer waved through.)"""
    global _submit_clicked
    wait = WebDriverWait(driver, 20)
    try:
        complete_btn = wait.until(EC.element_to_be_clickable((
            By.XPATH, "//button[.//span[normalize-space()='Complete Checkout'] and not(@disabled)]"
        )))
    except TimeoutException:
        complete_btn = wait.until(EC.element_to_be_clickable((
            By.XPATH, "//button[contains(@class,'bg-green-600') and not(@disabled)]"
        )))
    _submit_clicked = True
    try:
        driver.execute_script("arguments[0].click();", complete_btn)
    except Exception:
        complete_btn.click()
    try:
        WebDriverWait(driver, 25).until(
            EC.any_of(
                EC.url_contains("/shop/order/complete"),
                EC.url_contains("/shop/order/confirmation"),
                EC.presence_of_element_located((By.XPATH, "//*[contains(., 'Thank you for your order') or contains(., 'Order Complete')]"))
            )
        )
        print("✅ Order submitted.")
        return True
    except TimeoutException:
        print("⚠️  Checkout clicked, but the confirmation page was not detected — checking Order History.")
        return False

# Back orders the customer has APPROVED (TSG answered the back-order notice).
# Only the POs named here keep back-order lines and go to checkout; every
# other PO with a back-order line is skipped exactly as before, so approved
# back orders and a new batch can share one run.  A line that cannot be put
# in the cart at all (size not offered, sold out with no restock date) still
# skips the whole PO — nothing is ever placed short.
BACKORDER_POS_ENV = "TSG_SHOP_BACKORDER_POS"


def backorder_pos() -> set:
    """Client POs listed in TSG_SHOP_BACKORDER_POS (comma / space separated;
    'TSG 316830' and '316830' both mean 316830).  Read when it matters."""
    import re as _re
    raw = os.environ.get(BACKORDER_POS_ENV, "")
    out = set()
    for tok in _re.split(r"[,;\s]+", raw):
        tok = tok.strip()
        if tok and tok.upper() != "TSG":
            out.add(tok)
    return out


def backorder_approved(po_number) -> bool:
    po = str(po_number or "").strip()
    return bool(po) and po in backorder_pos()


def process_csv(driver, csv_path, account_email=None, expected_qty=-1):
    """Add the PO's lines, check out and submit.  Returns 'submitted',
    'skipped' (back order — logged to skipped_orders.xlsx) or 'dry_run'."""
    print(f"\n=== Processing {os.path.basename(csv_path)} ===")
    # dtype=str: read as numbers, a ZIP like 01234 lost its leading zero.
    df = pd.read_csv(csv_path, dtype=str)
    
    # Handle both old and new column name formats
    column_map = {
        'po': 'PO',
        'productId': 'Item-Number',
        'size1': 'Size-1',
        'size2': 'Size-2',
        'qty': 'Qty'
    }
    
    # Rename columns if they match the new format
    df = df.rename(columns=column_map)
    
    po_number = str(df.iloc[0]["PO"])
    notes = []

    # --- Ship-to fields from the new extraction format ---
    def _get_col(*cands):
        cols_lower = {c.lower(): c for c in df.columns}
        for c in cands:
            if c in df.columns:
                return c
            if c.lower() in cols_lower:
                return cols_lower[c.lower()]
        return None

    ship_company   = df.iloc[0].get(_get_col("ShipToCompany", "shipToCompany", "ShiptoCompany"), "")
    ship_attention = df.iloc[0].get(_get_col("ShipToAttention", "shipToAttention", "ShiptoAttention"), "")
    ship_street    = df.iloc[0].get(_get_col("ShipToStreet", "shipToStreet", "ShiptoStreet", "ShipToAddress1", "shipToAddress1"), "")
    ship_city      = df.iloc[0].get(_get_col("ShipToCity", "shipToCity", "ShiptoCity"), "")
    ship_state     = df.iloc[0].get(_get_col("ShipToState", "shipToState", "ShiptoState"), "")
    ship_zip       = df.iloc[0].get(_get_col("ShipToZip", "shipToZip", "ShiptoZip", "ShipToPostalCode", "shipToPostalCode"), "")

    # Add all requested lines, attempt substitutions for unavailable
    unavailable_lines = []
    po_lines = []   # every line as the PO orders it — what the review page must list, size by size
    subs = {}       # (item, size, size2) -> the substitute this run put in its place
    for _, row in df.iterrows():
        sku    = str(row["Item-Number"]).strip()
        waist_v  = row.get("Size-1", "")
        inseam_v = row.get("Size-2", "")

        # length_grid products (F52594X250): one dim is a text label (Short/Regular/Long/Unhemmed)
        # and the other is the numeric size 2-24.  Resolve which is which automatically.
        if PRODUCT_MAP.get(sku, {}).get("mode") == "length_grid":
            waist, inseam = resolve_length_grid_dims(waist_v, inseam_v)
            if inseam is None:
                print(f"⚠️  Could not determine length for {sku} "
                      f"(size1={waist_v!r}, size2={inseam_v!r}). Skipping line.")
                continue
            if waist is None:
                print(f"⚠️  Could not determine numeric size for {sku} "
                      f"(size1={waist_v!r}, size2={inseam_v!r}). Skipping line.")
                continue
        else:
            # Standard products: size1=waist (int), size2=inseam (int or blank)
            waist  = int(waist_v)  if str(waist_v).strip()  != "" and str(waist_v).lower()  != "nan" else None
            inseam = int(inseam_v) if str(inseam_v).strip() != "" and str(inseam_v).lower() != "nan" else None
        qty_v  = row.get("Qty", 0)
        qty    = int(qty_v) if str(qty_v).strip() != "" and str(qty_v).lower() != "nan" else 0
        po_lines.append({"sku": sku, "waist": waist, "inseam": inseam, "qty": qty})

        status, reason = try_add_line(driver, sku, waist, inseam, qty)
        if status == 'fatal_unorderable_size':
            print(f"⛔ Skipping order {po_number}: {reason}")
            # Log it like every other stock-based skip so the back-orders
            # pipeline (BroberryShop_Backorders.py) can pick the PO up.
            log_skipped_order(po_number, f"Order skipped due to back order ({reason})")
            clear_cart(driver)
            return "skipped"
        if status == 'unavailable':
            unavailable_lines.append({"sku": sku, "waist": waist, "inseam": inseam, "qty": qty,
                                      "why": reason or "unavailable",
                                      # what the page showed, for the person who reads the skip
                                      "seen": _NOT_OFFERED["why"] if reason == 'size not found on page' else ""})

    still_unresolved = []
    for rec in unavailable_lines:
        sku = rec["sku"]
        if sku in PAIRABLE:
            alt = PAIRABLE[sku]
            status, _ = try_add_line(driver, alt, rec["waist"], rec["inseam"], rec["qty"])
            if status == 'added':
                notes.append(f"{sku} {rec['waist']}{('x'+str(rec['inseam'])) if rec['inseam'] is not None else ''} subbed to {alt} due to unavailable size.")
                subs[(str(sku).upper(), _size_text(rec["waist"]), _size_text(rec["inseam"]))] = alt
            else:
                still_unresolved.append(rec)
        else:
            still_unresolved.append(rec)

    # Backorder handling on summary
    driver.get(SUMMARY_URL); time.sleep(1)
    rows = driver.find_elements(By.CSS_SELECTOR, "table tbody tr")
    backorders = []
    for tr in rows:
        if not is_backorder_row(tr): continue
        tds = tr.find_elements(By.CSS_SELECTOR, "td")
        if len(tds) < 9: continue
        item_text = tds[0].text.strip()
        sku = extract_sku_from_text(item_text)
        if not sku: continue
        try:
            waist = int(tds[4].text)
        except ValueError:
            continue
        try:
            inseam = int(tds[5].text)
        except ValueError:
            inseam = None
        qty = int(tds[7].find_element(By.CSS_SELECTOR, "input[type='number']").get_attribute("value"))
        try:
            restock = _bo.restock_from_row_text(tr.text) if _bo else ""
        except Exception:
            restock = ""
        backorders.append({"tr": tr, "sku": sku, "waist": waist, "inseam": inseam, "qty": qty,
                           "restock": restock})

    hard_blockers = []
    approved_bo = backorder_approved(po_number)
    for bo in backorders:
        sku, waist, inseam, qty, tr = bo["sku"], bo["waist"], bo["inseam"], bo["qty"], bo["tr"]
        if approved_bo:
            # The customer approved this PO as a back order: the line stays in
            # the cart exactly as ordered (no substitute).
            print(f"[BACK_ORDER] PO {po_number}: {sku} {waist}{('x'+str(inseam)) if inseam is not None else ''} "
                  f"x{qty} is on back order — kept, the customer approved this PO as a back order "
                  f"({BACKORDER_POS_ENV}).")
            continue
        if sku in PAIRABLE:
            alt = PAIRABLE[sku]
            status, _ = try_add_line(driver, alt, waist, inseam, qty)
            driver.get(SUMMARY_URL); time.sleep(1)
            alt_row = find_summary_row(driver, alt, waist, inseam)
            alt_is_backorder = is_backorder_row(alt_row) if alt_row else True
            if alt_row and not alt_is_backorder:
                orig_row = find_summary_row(driver, sku, waist, inseam)
                if orig_row: remove_summary_row(driver, orig_row)
                notes.append(f"{sku} {waist}{('x'+str(inseam)) if inseam is not None else ''} subbed to {alt} due to back order.")
                subs[(str(sku).upper(), _size_text(waist), _size_text(inseam))] = alt
            else:
                if alt_row: remove_summary_row(driver, alt_row)
                hard_blockers.append({"sku": sku, "waist": waist, "inseam": inseam, "qty": qty,
                                      "reason": "both CH/DK backorder", "restock": bo.get("restock", ""),
                                      "why": f"on back order, and so is the substitute {alt}"})
        else:
            hard_blockers.append({"sku": sku, "waist": waist, "inseam": inseam, "qty": qty,
                                  "reason": "060BR backorder", "why": "on back order",
                                  "restock": bo.get("restock", "")})

    for rec in still_unresolved:
        if rec["sku"] in PAIRABLE:
            hard_blockers.append({**rec, "reason": "both CH/DK unavailable"})
        else:
            hard_blockers.append({**rec, "reason": "060BR unavailable"})

    if hard_blockers:
        print("Unresolvable lines:", hard_blockers)
        # Say WHICH line and WHY: "back order" used to cover a size that is out
        # of stock, one with no restock date, and one the product does not come
        # in at all — three different answers to the customer.
        plain = {"size not found on page": "this size is not offered for the style (nothing to back-order)",
                 "qty input disabled": "cannot be ordered right now (quantity box is disabled)",
                 "sold out with no restock date (greyed price)": "sold out with no restock date"}
        detail = "; ".join(
            f"{b['sku']} {b['waist']}{('x' + str(b['inseam'])) if b.get('inseam') is not None else ''} "
            f"x{b['qty']}: {plain.get(b.get('why', ''), b.get('why') or b['reason'])}"
            + (f" [{b['seen']}]" if b.get("seen") else "")
            for b in hard_blockers)
        log_skipped_order(po_number, f"Order skipped (back order or unavailable size) — {detail}")
        if _bo is not None and not DRY_RUN:
            try:
                if _bo.record_skip(WORKSPACE_DIR, po_number, backorder_lines_for_list(hard_blockers), "shop"):
                    print(f"[BACK_ORDER_LIST] PO {po_number} is on the back-order list (Back Orders in the app: "
                          "the e-mail for the customer, and where to mark it approved).")
            except Exception as e:
                print(f"⚠️  PO {po_number} could not be added to the back-order list: {e}")
        clear_cart(driver)
        print(f"⛔ Order {po_number} skipped — back order could not be resolved.")
        return "skipped"

    # Proceed to checkout flow
    # Quick data sanity notes (optional; can be removed to speed up)
    # ... (kept minimal to focus on login/session fix)

    # Check if order contains Propper or Wrangler items (RIGGS included: the
    # order's own item numbers are asked too, not only what the cart page shows).
    shipper_number = None
    if has_propper_or_wrangler_items(driver, [style for style, _a, _b in expected_order_lines(po_lines, subs)]):
        shipper_number = SHIPPER_NUMBER
        print(f"✓ Order contains Propper/Wrangler items - will use shipper number {shipper_number}")

    # Go to checkout/address page directly (more reliable than clicking a button
    # whose text/classes can change).
    fill_address_and_notes(driver, po_number, notes, account_email,
                          ship_company, ship_attention,
                          ship_street, ship_city, ship_state, zip5(ship_zip))

    wait = WebDriverWait(driver, 10)
    continue_btn = wait.until(EC.element_to_be_clickable((
        By.XPATH, "//button[contains(., 'Continue To Shipping and Payment Method')]"
    )))
    driver.execute_script("arguments[0].click();", continue_btn)

    # Shipping method: try normal option first; if not available, fall back to UPS Ground (value=4 / id=4).
    try:
        ship_radio = WebDriverWait(driver, 2).until(EC.element_to_be_clickable((By.CSS_SELECTOR, 'input[name="order[shipping_id]"][value="1"]')))
        driver.execute_script("arguments[0].click();", ship_radio)
    except Exception:
        try:
            ship_radio = WebDriverWait(driver, 2).until(EC.element_to_be_clickable((By.CSS_SELECTOR, 'input[name="order[shipping_id]"][value="4"]')))
        except Exception:
            ship_radio = WebDriverWait(driver, 2).until(EC.element_to_be_clickable((By.ID, "4")))
        driver.execute_script("arguments[0].click();", ship_radio)

    # Fill shipper number on the shipping-and-payment page if needed.
    # Must happen AFTER the shipping radio click — the Shipper Number input is
    # only revealed/interactable once the Wrangler - Shipper Account option is selected.
    if shipper_number:
        fill_shipper_number(driver, shipper_number)
    pay = wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, 'input[name="order[payment_id]"][value="1"]')))
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", pay)
    try:
        wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, 'input[name="order[payment_id]"][value="1"]'))).click()
    except ElementClickInterceptedException:
        driver.execute_script("arguments[0].click();", pay)

    review_btn = wait.until(EC.element_to_be_clickable((
        By.XPATH, "//button[contains(., 'Continue and Review Order')]"
    )))
    driver.execute_script("arguments[0].click();", review_btn)

    # Last gate: the review page must show THIS order before checkout — the PO,
    # the ZIP, the total quantity and the PO's own items, size by size.
    verify_review_page(driver, po_number, expected_qty, ship_zip, expected_order_lines(po_lines, subs))
    if shipper_number:
        shipper_number_on_review(driver, po_number, shipper_number)
    if DRY_RUN:
        print(f"[DRY_RUN] PO {po_number}: review page verified — checkout NOT clicked.")
        clear_cart(driver)
        return "dry_run"
    submit_order(driver)
    return "submitted"

# ─── MAIN (RESTART CHROME ON ACCOUNT SWITCH) ────────────────────────────────────
def main():
    resume = "--resume" in sys.argv
    # Two copies of this step in one workspace would work the same carts (and
    # the second would wipe the first one's skipped-orders list): checked
    # before anything is touched.
    if _tc is not None and not _tc.acquire_run_lock("shop", WORKSPACE_DIR):
        print("✖ Another 'Place in Broberry Shop' run is already working in this folder. "
              "This copy is stopping without doing anything — let the first one finish.")
        return 1
    # Clear skipped orders log from any previous run (kept when resuming a batch).
    # Every PO is looked at again on each run, so the list is rebuilt in full.
    if os.path.exists(SKIPPED_ORDERS_PATH) and not resume:
        try:
            os.remove(SKIPPED_ORDERS_PATH)
            print("🗑️  Cleared skipped_orders.xlsx from previous run.")
        except OSError as e:
            print(f"✖ skipped_orders.xlsx cannot be reset ({_short(e)}) — is it open in Excel? "
                  "Close it and run this step again.")
            return 1

    print(f"[MODE] shop: browser={_browser_mode()}" + (", DRY RUN (checkout is never clicked)" if DRY_RUN else ""))
    if backorder_pos():
        print(f"[MODE] approved back orders ({BACKORDER_POS_ENV}): " + ", ".join(sorted(backorder_pos()))
              + " — these POs are placed even with lines on back order; every other PO is skipped as before.")
    driver = None
    current_account = None
    outcomes = []       # (po, status, order_num, detail)
    try:
        csvs = discover_csvs_with_accounts()
        for bad_path, why in UNREADABLE_CSVS:
            outcomes.append((os.path.splitext(os.path.basename(bad_path))[0], "failed", "", why))
        if not csvs and not outcomes:
            print("No CSVs found in ./pdfs or script directory.")
            return 0

        # Normalize credentials lookup
        creds_lower = {k.lower(): v for k, v in CREDENTIALS.items()}
        total = len(csvs)
        t_run = time.time()
        app_gone = False
        unreachable = 0     # sign-in pages in a row that could not even be LOADED (no internet...)
        cut_off = ""        # set once the shop cannot be reached: no further order is started

        for n, (csv_path, acct) in enumerate(csvs, 1):
            po = os.path.splitext(os.path.basename(csv_path))[0]
            try:
                po = str(pd.read_csv(csv_path, dtype=str).iloc[0]["PO"]).strip() or po
            except Exception:
                pass
            if cut_off:
                outcomes.append((po, "failed", "", cut_off))
                continue
            # The app that started this step is gone: finish nothing further —
            # nobody could see, stop or answer for what happens next.
            if app_gone or (_tc is not None and _tc.console_lost()):
                app_gone = True
                outcomes.append((po, "failed", "", "not started — the app was closed while this step was running"))
                continue
            acct_norm = (acct or "").strip().lower()
            if acct_norm not in creds_lower:
                print(f"⚠️  {os.path.basename(csv_path)}: unknown or unmapped account '{acct}'. Skipping.")
                outcomes.append((po, "failed", "", f"no shop login is configured for account '{acct}'"))
                continue

            # (Re)start the browser when the account changes or the browser died
            alive = False
            if driver is not None:
                try:
                    _ = driver.current_url
                    alive = True
                except Exception:
                    alive = False
            if current_account != acct_norm or not alive:
                if driver:
                    try:
                        driver.quit()
                    except Exception:
                        pass
                    driver = None
                # Opening the browser and the sign-in page can fail outright (no
                # internet, the shop is down, Chrome will not start).  That used
                # to end the whole step with a program error and no summary; it
                # is this order's failure, reported like any other.
                why, not_loaded = "", False
                try:
                    driver = init_driver()
                    ok = login(driver, acct_norm, creds_lower[acct_norm])
                except Exception as e:
                    ok, why = False, _short(e)
                    if why == "TimeoutException":       # a wait that ran out carries no words of its own
                        why = "the sign-in page did not come up in time - the shop may be down or slow"
                    not_loaded = bool(_tc is not None and hasattr(_tc, "net_error_code") and _tc.net_error_code(e))
                    print(f"✖ The shop's sign-in page could not be used: {why}")
                if not ok:
                    print(f"✖ Skipping {os.path.basename(csv_path)} — login failed for {acct_norm}.")
                    outcomes.append((po, "failed", "", f"could not sign in to the shop as {acct_norm}"
                                     + (f" ({why})" if why else "")))
                    current_account = None
                    # Twice in a row the page could not even be loaded: the shop
                    # cannot be reached from this PC right now.  Stop here instead
                    # of opening a browser for every remaining order.
                    unreachable = unreachable + 1 if not_loaded else 0
                    if unreachable >= 2:
                        cut_off = f"not attempted — the shop could not be reached ({why})"
                        print("✖ The shop cannot be reached from this PC right now — no further order is started. "
                              "Check the internet connection and run this step again; nothing was placed twice.")
                    continue
                unreachable = 0
                current_account = acct_norm
                print(f"→ New session for account {current_account}")

            print(f"\n[{n}/{total}] PO {po} — account {current_account}")
            t0 = time.time()
            try:
                try:
                    status, num, detail = place_one(driver, csv_path, current_account, po)
                except ShopPageError as e:
                    # The session ended (or the shop served something else):
                    # a fresh browser and sign-in, then this PO once more.
                    print(f"↻ PO {po}: {_short(e)} — signing in again and trying this PO once more.")
                    try:
                        driver.quit()
                    except Exception:
                        pass
                    driver, current_account = None, None
                    driver = init_driver()
                    if not login(driver, acct_norm, creds_lower[acct_norm]):
                        raise RuntimeError(f"could not sign in to the shop again as {acct_norm}") from e
                    current_account = acct_norm
                    status, num, detail = place_one(driver, csv_path, current_account, po)
            except Exception as e:
                status, num, detail = "failed", "", _short(e)
                print(f"✖ PO {po}: {detail}")
            outcomes.append((po, status, num, detail))
            if _bo is not None and not DRY_RUN and status in ("placed", "already_placed"):
                try:
                    _bo.mark_placed(WORKSPACE_DIR, po, "shop", num)     # only a PO approved on the list changes
                except Exception:
                    pass
            # 'held' keeps the earlier entry: it is the reason for the hold.
            if not DRY_RUN and status != "held":
                save_result(po, status, num, detail)
            print(f"[SHOP_RESULT] po={po} status={status} order={num or '-'} "
                  f"({time.time() - t0:.0f}s){' — ' + detail if detail else ''}")

        # ── Summary ──────────────────────────────────────────────────────────
        counts = {}
        for _, st, _, _ in outcomes:
            counts[st] = counts.get(st, 0) + 1
        print("")
        print("=" * 64)
        print(f"*** BROBERRY SHOP SUMMARY — {len(outcomes)} order(s), {(time.time() - t_run) / 60:.1f} min ***")
        for st, label in (("placed", "placed"), ("already_placed", "already in the shop"),
                          ("dry_run_ok", "dry run ok (not submitted)"),
                          ("skipped", "skipped (back order)"), ("unconfirmed", "NEEDS CHECK"),
                          ("held", "HELD (needs your decision)"), ("failed", "FAILED")):
            if counts.get(st):
                print(f"  {label:<28} {counts[st]}")
        bad = [o for o in outcomes if o[1] in ("failed", "unconfirmed", "held")]
        if bad:
            print("")
            print("  Orders that still need attention:")
            for po, st, _, detail in bad:
                print(f"    - PO {po}: {st} — {detail}")
            print("  Re-run this step to retry them: orders already in the shop are skipped.")
        print("=" * 64)
        return 3 if bad else 0

    finally:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass

if __name__ == "__main__":
    sys.exit(main())