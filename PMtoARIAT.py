import os
import re
import sys
import glob
import time
import math
import datetime
import traceback
import pandas as pd
from openpyxl import load_workbook

import tsg_runlog
import tsg_common as tc
try:
    import tsg_backorders as _bo        # the stored back-order list (display + approvals)
except Exception:                       # noqa: BLE001 — missing: a hold is reported in the log only
    _bo = None

# Make stdout/stderr robust to non-UTF-8 consoles (e.g. Windows cp1252 when this
# script is launched standalone or with its output redirected).  Without this a
# print() containing a non-cp1252 character raised UnicodeEncodeError and killed
# the whole run.  The GUI app already forces PYTHONUTF8=1, but standalone runs
# (double-click, console, redirected logs) did not — making the script appear to
# "fail randomly" depending on how it was launched.
tc.setup_console()

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    TimeoutException,
    ElementClickInterceptedException,
    ElementNotInteractableException,
    StaleElementReferenceException,
)
from selenium.webdriver.common.action_chains import ActionChains


# ─── CONFIG ────────────────────────────────────────────────────────────────────
SCRIPT_DIR      = os.path.dirname(os.path.abspath(__file__))
# Workbook, pdfs/, the placement ledger and debug dumps all live in the
# workspace (TSG_WORKSPACE_DIR from the app; the script folder standalone).
WORKSPACE_DIR   = tc.workspace_dir(__file__)
EXCEL_PATH      = os.path.join(WORKSPACE_DIR, "Processed_orders.xlsx")

DOWNLOAD_FOLDER = os.getenv("TSG_DOWNLOAD_DIR", os.path.join(os.path.expanduser("~"), "Downloads"))
PDF_DIR = os.getenv("TSG_PDF_DIR", os.path.join(WORKSPACE_DIR, "pdfs"))

ARIAT_URL       = "https://b2b.ariat.com/"

# Credentials come from the TSG app profile via the environment.  They are
# stripped because a trailing newline in a stored password makes send_keys()
# press ENTER, which submits the login form before the script looks for the
# Login button (2026-10-16: this is what the TSG staff PC was doing — every
# run landed on the logged-in home page and then died hunting for a button).
# Credentials come from the tsg_automate_app profile (env vars).  NEVER put a
# real value here: this repo is PUBLIC and anything committed stays in history.
_RAW_ARIAT_USERNAME = os.getenv("ARIAT_USERNAME", "")
_RAW_ARIAT_PASSWORD = os.getenv("ARIAT_PASSWORD", "")
ARIAT_USERNAME  = _RAW_ARIAT_USERNAME.strip()
ARIAT_PASSWORD  = _RAW_ARIAT_PASSWORD.strip()



def require_credentials():
    """Fail with an actionable message instead of driving a login form blank.

    Credentials are deliberately NOT stored in this file: the repo this script
    ships from is public, and anything committed to it stays in git history.
    They come from the tsg_automate_app profile, which injects them as env vars.
    """
    if ARIAT_USERNAME and ARIAT_PASSWORD:
        return
    raise SystemExit(
        "[ACTION REQUIRED] No Ariat credentials available.\n"
        "  Open the TSG Automate app, select your profile, fill in the\n"
        "  Ariat username + password fields, and launch this script from the app.\n"
        "  (Equivalently, set ARIAT_USERNAME / ARIAT_PASSWORD in the environment.)"
    )
WAIT_LONG  = 90
WAIT_MED   = 30
WAIT_SHORT = 10

# Debug mode: set TSG_DEBUG=1 to (a) expose Chrome DevTools on port 9222 so an
# external tool can attach and inspect the live page, (b) dump a screenshot +
# HTML on any failure, and (c) HOLD the browser open on errors instead of
# crashing out, so the failing page state can be examined.
TSG_DEBUG = tc.DEBUG
DEBUG_PORT = 9222
# ────────────────────────────────────────────────────────────────────────────────


def debug_dump(driver, error_name="error"):
    """Save a screenshot + page HTML + URL so a failure can be diagnosed later.
    Dumps go to <workspace>/debug/ (pruned by age) instead of littering the
    script folder."""
    return tc.debug_dump(driver, WORKSPACE_DIR, "ariat", error_name)


def debug_hold(driver, context=""):
    """TSG_DEBUG only: hold the browser open for inspection ('continue'/'abort').
    Outside debug mode this returns 'continue' — one failed order no longer
    ends the run; the cart guards make moving on to the next order safe."""
    return tc.debug_hold(driver, DEBUG_PORT, context)


def _find_displayed(driver, by, sel, timeout=WAIT_MED, context=""):
    """Return the first VISIBLE element matching sel.

    Unlike EC.visibility_of_element_located, this scans ALL matches each poll.
    Dojo keeps the previous order's dialogs/buttons hidden in the DOM, so after
    the first order a first-match lookup often lands on a stale hidden node and
    times out (or worse, reads stale text) even though a fresh visible instance
    exists further down the DOM.
    """
    end = time.time() + timeout
    while time.time() < end:
        for e in driver.find_elements(by, sel):
            try:
                if e.is_displayed():
                    return e
            except Exception:
                continue
        time.sleep(0.25)
    raise TimeoutException(f"No VISIBLE element matching {sel!r} within {timeout}s. {context}")


def _any_displayed(driver, by, sel) -> bool:
    """True if at least one element matching sel is currently visible."""
    try:
        return any(e.is_displayed() for e in driver.find_elements(by, sel))
    except Exception:
        return False


def _wait_none_displayed(driver, by, sel, timeout=WAIT_MED) -> bool:
    """Wait until NO element matching sel is visible. True on success."""
    end = time.time() + timeout
    while time.time() < end:
        if not _any_displayed(driver, by, sel):
            return True
        time.sleep(0.25)
    return False


# ─── PAGE STATE & CLICK PRIMITIVES (added 2026-12-01) ─────────────────────────
# The SPA route is the one honest "where am I" signal on this site:
#   #builder,order -> #builder,cart,detail -> #builder,cart,salesprograms
#                  -> #builder,cart,checkout
# Every navigation below is driven by it instead of by "I clicked, so I must
# have arrived" — the assumption behind most of the old silent failures.
HASH_ORDER = "#builder,order"
HASH_CART_PREFIX = "#builder,cart"
HASH_PROGRAMS = "#builder,cart,salesprograms"
HASH_CHECKOUT = "#builder,cart,checkout"


def page_hash(driver) -> str:
    try:
        return (driver.execute_script("return location.hash") or "").strip()
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return ""


def _blur_active(driver) -> None:
    """Commit whichever field currently has focus.

    Dojo text boxes push their value into the form's model on BLUR.  A
    JavaScript click does not move focus, so saving a form that way left the
    last-typed field out of the saved data.  Caught live 2026-12-01: the ZIP
    (always typed last) was silently dropped from every drop-ship address —
    Ariat's address suggestion usually put it back, but an address it could not
    verify was saved with a blank or stale ZIP."""
    try:
        driver.execute_script(
            "var a=document.activeElement;"
            "if(a && a!==document.body && a.blur){a.blur();}")
    except Exception as e:
        if tc.is_browser_dead(e):
            raise


def _plain_click(driver, el) -> None:
    """Click with a JS fallback and no modal side effects (used for cleanup)."""
    try:
        el.click()
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        driver.execute_script("arguments[0].click();", el)


def _visible_dijit_dialogs(driver) -> list:
    out = []
    for dlg in driver.find_elements(By.CSS_SELECTOR, ".dijitDialog"):
        try:
            if dlg.is_displayed():
                out.append(dlg)
        except Exception as e:
            if tc.is_browser_dead(e):
                raise
            continue
    return out


def _dijit_button_xpath(label: str, scoped: bool) -> str:
    lead = ".//" if scoped else "//"
    return (f"{lead}span[contains(@class,'dijitButtonText') and normalize-space()=\"{label}\"]"
            "/ancestor::span[contains(concat(' ',normalize-space(@class),' '),' dijitButton ')][1]")


def click_dijit_button(driver, label: str, scope=None, timeout=WAIT_MED) -> bool:
    """Click the VISIBLE Dojo button labelled `label` with a real click on the
    widget's OUTER node.

    The old helper aimed at the inner role=button span, which its own parent
    always covers — so every click was "intercepted" and fell back to a JS
    click (no focus change, see _blur_active).  The outer node takes a native
    click cleanly.  `scope` (a dialog element) keeps the search inside the
    dialog that is actually on screen; Dojo leaves hidden copies of old dialogs
    in the page.  Raises TimeoutException when no visible button exists."""
    xp = _dijit_button_xpath(label, scoped=scope is not None)
    root = scope if scope is not None else driver
    end = time.time() + timeout
    while True:
        btn = None
        try:
            for b in root.find_elements(By.XPATH, xp):
                if b.is_displayed():
                    btn = b
                    break
        except StaleElementReferenceException:
            btn = None
        if btn is not None:
            try:
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
            except Exception:
                pass
            _click_dijit_node(driver, btn)
            return True
        if time.time() >= end:
            raise TimeoutException(f"No visible Dojo button labelled {label!r}.")
        time.sleep(0.2)


def _visible_dijit_button(scope, label: str, timeout=WAIT_SHORT):
    """The visible Dojo button labelled `label` inside `scope` (its OUTER
    widget node).  Raises TimeoutException when there is none — locating is
    kept apart from clicking so 'no such button' can never be confused with
    'the click may have gone out'."""
    xp = _dijit_button_xpath(label, scoped=True)
    end = time.time() + timeout
    while True:
        try:
            for b in scope.find_elements(By.XPATH, xp):
                if b.is_displayed():
                    return b
        except StaleElementReferenceException:
            pass
        if time.time() >= end:
            raise TimeoutException(f"No visible Dojo button labelled {label!r}.")
        time.sleep(0.2)


def _click_dijit_node(driver, outer) -> None:
    """Click a Dojo button given its outer widget node.

    A native click on the outer node lands on the label and bubbles through the
    child that carries Dojo's click handler — proven live.  When something
    covers the button the fallback is a JS click on the INNER role=button node
    (what the original script effectively did for months): a JS click on the
    outer node itself never reaches the handler and would only LOOK like a
    click."""
    try:
        outer.click()
        return
    except (ElementClickInterceptedException, ElementNotInteractableException):
        pass
    if not _IN_AVAIL_MODAL_HANDLER:
        try:
            if handle_availability_cancel_date_popup(driver, timeout=0):
                try:
                    outer.click()
                    return
                except (ElementClickInterceptedException, ElementNotInteractableException):
                    pass
        except StaleElementReferenceException:
            raise
        except Exception as e:
            _reraise_hold(e)
            if tc.is_browser_dead(e):
                raise
            print(f"[WARN] Could not resolve a blocking modal before retrying the click: {_short_err(e)}")
    inner = None
    for css in ("[role='button']", ".dijitButtonNode"):
        found = outer.find_elements(By.CSS_SELECTOR, css)
        if found:
            inner = found[0]
            break
    _blur_active(driver)
    driver.execute_script("arguments[0].click();", inner if inner is not None else outer)


def _react_button(driver, text: str):
    """The visible React <button> whose text is exactly `text` (None if absent)."""
    for b in driver.find_elements(By.XPATH, f"//button[normalize-space()='{text}']"):
        try:
            if b.is_displayed():
                return b
        except StaleElementReferenceException:
            continue
    return None


def _click_react_button(driver, text: str, timeout=WAIT_MED):
    """Click a React button once it is visible AND enabled (these buttons stay
    disabled until the page is ready for the next step)."""
    end = time.time() + timeout
    while time.time() < end:
        b = _react_button(driver, text)
        if b is not None:
            try:
                if b.is_enabled():
                    safe_click(driver, b)
                    return b
            except StaleElementReferenceException:
                pass
        time.sleep(0.2)
    raise TimeoutException(f"No enabled '{text}' button within {timeout}s.")


def need_human(driver, reason: str, lines, condition=None) -> str:
    """Hand a step to the operator, bringing the browser on-screen if it is
    parked.  A headless run has no window to hand over, so it fails the order
    with instructions instead of hanging forever."""
    if tc.BROWSER_MODE == "headless":
        raise tc.OrderAbort(
            "This order needs a person in the browser (" + reason.replace("_", " ") +
            "), which a headless run cannot offer. Run Ariat with the browser "
            "Visible or in Background mode for this order.")
    was_hidden = tc.window_is_hidden(driver)
    if was_hidden:
        tc.show_window(driver)
    try:
        return tc.ask_human("ariat", reason, lines, condition=condition)
    finally:
        if was_hidden:
            tc.hide_window(driver)


def dismiss_overlays(driver) -> int:
    """Best-effort: close whatever is left open on top of the page — the
    previous order's success popup, the import view, React modals, Dojo
    dialogs.  Returns how many things were closed.

    Used when an order STARTS and when recovering from a failed one.  Never
    used mid-step, where an open dialog means something.  Always answers
    'Cancel'/'Close' — never a button that commits anything."""
    closed = 0
    for _ in range(8):
        acted = False
        try:
            if _success_dialog(driver) is not None:
                _close_success_dialog(driver)
                acted = True
            elif _import_view_open(driver):
                b = _react_button(driver, "Close")
                if b is not None:
                    _plain_click(driver, b)
                    acted = True
            else:
                modals = [m for m in driver.find_elements(By.CSS_SELECTOR, ".ReactModal__Content")
                          if m.is_displayed()]
                if modals:
                    btn = None
                    for label in ("Cancel", "Close"):
                        for b in modals[0].find_elements(By.XPATH, f".//button[normalize-space()='{label}']"):
                            if b.is_displayed():
                                btn = b
                                break
                        if btn is not None:
                            break
                    if btn is not None:
                        _plain_click(driver, btn)
                    else:
                        ActionChains(driver).send_keys(Keys.ESCAPE).perform()
                    acted = True
                else:
                    dialogs = _visible_dijit_dialogs(driver)
                    if dialogs:
                        dlg = dialogs[0]
                        for label in ("Cancel", "Okay", "OK", "Close"):
                            try:
                                click_dijit_button(driver, label, scope=dlg, timeout=0.3)
                                acted = True
                                break
                            except TimeoutException:
                                continue
                        if not acted:
                            icons = [i for i in dlg.find_elements(By.CSS_SELECTOR, ".dijitDialogCloseIcon")
                                     if i.is_displayed()]
                            if icons:
                                _plain_click(driver, icons[0])
                            else:
                                ActionChains(driver).send_keys(Keys.ESCAPE).perform()
                            acted = True
        except Exception as e:
            if tc.is_browser_dead(e):
                raise
            print(f"[WARN] dismiss_overlays: {_short_err(e)}")
            break
        if not acted:
            break
        closed += 1
        time.sleep(0.6)
    if closed:
        print(f"[RECOVER] Closed {closed} leftover dialog(s)/view(s).")
    return closed
# ────────────────────────────────────────────────────────────────────────────────


# ─── CART VERIFICATION & SELF-HEALING (added 2026-08-31) ──────────────────────
# Root cause of the doubled-quantity orders: Ariat persists the working draft
# server-side.  A crashed run leaves its items in the draft; the next login
# resumes that SAME draft and the fresh import stacks on top (1 leftover unit +
# 1 imported unit = order placed with 2).  These helpers make every order
# (a) start from a provably empty cart and (b) refuse to submit when the cart
# quantity does not exactly match the upload file.

def expected_units_from_upload(path: str) -> int:
    """Sum the qty column of an Ariat/Carhartt upload workbook (upc, qty)."""
    df = pd.read_excel(path, dtype=str)
    qty_col = None
    for c in df.columns:
        if str(c).strip().lower() in ("qty", "quantity", "units"):
            qty_col = c
            break
    if qty_col is None:
        qty_col = df.columns[1]  # historical layout: A=upc, B=qty
    total = 0
    for v in df[qty_col]:
        s = coerce_str(v)
        if s.isdigit():
            total += int(s)
    return total


def ariat_cart_units(driver) -> int:
    """Unit count from the header cart badge ('N Units / $..').  -1 = unreadable."""
    try:
        # the VISIBLE badge: after a real submit the previous order's DOM stays
        # in the page hidden, and a first-match lookup can land on a dead copy
        txt = driver.execute_script(
            "var all=[...document.querySelectorAll(\"[data-testid='nav-cart-btn']\")];"
            "var b=all.filter(function(e){return e.offsetParent || e.getClientRects().length;})[0] || all[0];"
            "var t=b ? (b.innerText||'') : '';"
            "return /Units/.test(t) ? t : (document.body.innerText||'');") or ""
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return -1
    m = re.search(r"(\d+)\s*Units\s*/", txt)
    return int(m.group(1)) if m else -1


def _read_stable_units(driver, max_wait: float = 6.0) -> int:
    """Right after the shell loads the badge can read 0 for a moment before a
    resumed draft's real units render — trust a value only once two reads
    ~1s apart agree."""
    units = ariat_cart_units(driver)
    end = time.time() + max_wait
    while time.time() < end:
        time.sleep(0.8)
        cur = ariat_cart_units(driver)
        if cur == units and cur >= 0:
            return cur
        units = cur
    return units


# The site's wording for "throw the draft away".  It was "Don't Save" until a
# site update in late 2026 renamed it "Continue" (dialog: Cancel / Save /
# Continue) — the old hard-coded label made the cart guard give up with
# "Cart still shows N unit(s) after discarding the draft", ending the run
# right after any crash that left items behind.
_DISCARD_LABELS = ("Continue", "Don't Save")


def _confirm_discard(driver, timeout=WAIT_SHORT) -> bool:
    """Answer the 'Your order has not been saved…' dialog so the draft is
    DISCARDED.  Returns True if the dialog showed up and was answered."""
    end = time.time() + timeout
    while time.time() < end:
        for dlg in _visible_dijit_dialogs(driver):
            try:
                text = (dlg.text or "").lower()
            except StaleElementReferenceException:
                continue
            if "not been saved" not in text and "unsaved" not in text:
                continue
            for label in _DISCARD_LABELS:
                try:
                    click_dijit_button(driver, label, scope=dlg, timeout=0.5)
                    print(f"[CART_GUARD] Answered the unsaved-order dialog with '{label}' — draft discarded.")
                    return True
                except TimeoutException:
                    continue
            raise RuntimeError(
                "The unsaved-order dialog is open but has none of the expected buttons "
                f"{_DISCARD_LABELS}. Dialog text: {text[:200]!r}")
        time.sleep(0.25)
    return False


def discard_ariat_order(driver) -> None:
    """Throw the working draft away and come back to an EMPTY order builder:
    Menu -> New Order -> (discard dialog, if any) -> catalog -> builder -> 0 units.

    The unsaved-order dialog only appears when the draft has unsaved changes;
    a draft the site already saved goes straight to the catalog.  So the proof
    that New Order worked is LEAVING THE BUILDER, not the dialog — and if
    neither happens the click is repeated rather than assumed."""
    dismiss_overlays(driver)
    if not _shell_is_ready(driver):
        enter_order_builder(driver, timeout=WAIT_LONG)
        wait_ready(driver)

    left_builder = False
    for attempt in (1, 2, 3):
        try:
            click_menu_item(driver, "New Order", timeout=WAIT_MED)
        except Exception as e:
            if tc.is_browser_dead(e):
                raise
            print(f"[CART_GUARD] Could not click Menu -> New Order (attempt {attempt}/3): {_short_err(e)}")
            dismiss_overlays(driver)
            continue
        end = time.time() + 12
        while time.time() < end:
            _confirm_discard(driver, timeout=0.3)
            if not page_hash(driver).startswith("#builder"):
                left_builder = True
                break
            time.sleep(0.3)
        if left_builder:
            break
        print(f"[CART_GUARD] Menu -> New Order had no effect (attempt {attempt}/3) — trying again.")
        dismiss_overlays(driver)
    if not left_builder:
        # Last resort: reload the site.  A draft the site has saved is resumed
        # on reload, so this alone may not empty the cart — the check below says.
        print("[CART_GUARD] New Order never left the builder — reloading the site.")
        driver.get(ARIAT_URL)
        wait_ready(driver)

    enter_order_builder(driver, timeout=WAIT_LONG)
    wait_ready(driver)
    try:
        tc.wait_until(lambda: ariat_cart_units(driver) == 0, timeout=20,
                      desc="the fresh order's cart to read 0 units")
    except TimeoutException:
        units = ariat_cart_units(driver)
        debug_dump(driver, "cart_not_empty_after_discard")
        raise RuntimeError(
            f"Cart still shows {units} unit(s) after discarding the draft — refusing to import.")
    print("[CART_GUARD] Fresh order confirmed: cart is empty.")


def ensure_fresh_ariat_order(driver):
    """Guarantee the builder holds an EMPTY cart, on the order page, before an
    import.  A resumed draft with leftover units (crashed previous run) is
    discarded first — importing on top of it is what doubled quantities."""
    units = _read_stable_units(driver)
    if units == 0 and page_hash(driver).startswith(HASH_ORDER):
        print("[INFO] Cart check: builder cart is empty — OK to import.")
        return
    if units == 0:
        print(f"[INFO] Cart is empty but the page is at {page_hash(driver)!r} — starting a fresh order.")
    else:
        print(f"[CART_GUARD] Builder cart has {units} leftover unit(s) from a previous run — discarding the draft.")
    discard_ariat_order(driver)


def open_main_menu_v2(driver, timeout=WAIT_MED):
    """Open the builder Menu via Dojo's own dropdown API.

    The old click-strategy ladder still exists as a fallback, but the widget
    API is deterministic — and immune to the stuck popupactive='true'
    attribute that makes is_main_menu_open() lie after the menu has been used
    once in the same shell.
    """
    opened = driver.execute_script("""
        var t=[...document.querySelectorAll('div.mainMenu')].filter(e=>e.offsetParent)[0];
        if(!t || !window.dijit || !dijit.registry) return false;
        var w = dijit.registry.getEnclosingWidget(t);
        var probe = w, hops = 0;
        while (probe && hops < 4) {
            if (probe.openDropDown) { probe.openDropDown(); return true; }
            probe = dijit.registry.getEnclosingWidget(probe.domNode.parentNode);
            hops++;
        }
        return false;
    """)
    if opened:
        end = time.time() + 5
        while time.time() < end:
            if _any_displayed(driver, By.CSS_SELECTOR, "td.dijitMenuItemLabel"):
                return
            time.sleep(0.2)
    # Fallback: the historical strategy ladder
    open_main_menu(driver, timeout=timeout)


def click_menu_item(driver, label: str, timeout=WAIT_MED):
    """Click a VISIBLE main-menu item by its label text."""
    open_main_menu_v2(driver, timeout=timeout)
    item = _find_displayed(
        driver, By.XPATH,
        f"//td[contains(@class,'dijitMenuItemLabel') and normalize-space()='{label}']",
        timeout=timeout, context=f"(menu item '{label}')")
    safe_click(driver, item)


def verify_ariat_cart(driver, expected_units: int, context: str, settle_timeout: int = 30):
    """Hard gate: header-badge units must EXACTLY match the upload file.

    Polls up to settle_timeout — the badge updates a few seconds AFTER the
    import dialog closes (server round-trip), so a single immediate read can
    race and report 0 (observed live 2026-08-31)."""
    end = time.time() + settle_timeout
    units = -1
    while time.time() < end:
        units = ariat_cart_units(driver)
        if units == expected_units:
            print(f"[CART_VERIFY] OK ({context}): cart has {units} unit(s), expected {expected_units}.")
            return
        time.sleep(1.0)
    debug_dump(driver, f"cart_mismatch_{context.replace(' ', '_')}")
    raise RuntimeError(
        f"CART MISMATCH ({context}): cart shows {units} unit(s) but the upload file "
        f"contains {expected_units} (waited {settle_timeout}s). A leftover/dirty cart "
        "would double-order — NOT proceeding."
    )
# ────────────────────────────────────────────────────────────────────────────────


US_STATE_ABBR_TO_NAME = {
    "AL":"Alabama","AK":"Alaska","AZ":"Arizona","AR":"Arkansas","CA":"California","CO":"Colorado","CT":"Connecticut",
    "DE":"Delaware","FL":"Florida","GA":"Georgia","HI":"Hawaii","ID":"Idaho","IL":"Illinois","IN":"Indiana",
    "IA":"Iowa","KS":"Kansas","KY":"Kentucky","LA":"Louisiana","ME":"Maine","MD":"Maryland","MA":"Massachusetts",
    "MI":"Michigan","MN":"Minnesota","MS":"Mississippi","MO":"Missouri","MT":"Montana","NE":"Nebraska","NV":"Nevada",
    "NH":"New Hampshire","NJ":"New Jersey","NM":"New Mexico","NY":"New York","NC":"North Carolina","ND":"North Dakota",
    "OH":"Ohio","OK":"Oklahoma","OR":"Oregon","PA":"Pennsylvania","RI":"Rhode Island","SC":"South Carolina",
    "SD":"South Dakota","TN":"Tennessee","TX":"Texas","UT":"Utah","VT":"Vermont","VA":"Virginia","WA":"Washington",
    "WV":"West Virginia","WI":"Wisconsin","WY":"Wyoming","DC":"District of Columbia",
}


def _short_err(e) -> str:
    """First line of an exception message — WebDriver errors append a full
    chromedriver stacktrace to str(e), which drowned the logs on every
    expected-failure click attempt.  (A page that could not be loaded is put
    in plain words: see tsg_common.short_err.)"""
    return tc.short_err(e)


def coerce_str(val) -> str:
    if val is None:
        return ""
    if isinstance(val, float):
        if math.isnan(val):
            return ""
        if val.is_integer():
            return str(int(val))
        return str(val)
    return str(val).strip()


def extract_po_key(po_number: str) -> str:
    """
    For values like '162945-297239' return '297239' (last digit chunk).
    If the string is already '297239', returns '297239'.
    """
    s = coerce_str(po_number)
    chunks = re.findall(r"\d+", s)
    return chunks[-1] if chunks else s


def wait_ready(driver, timeout=WAIT_MED):
    WebDriverWait(driver, timeout).until(lambda d: d.execute_script("return document.readyState") == "complete")


# Re-entrancy guard: handle_availability_cancel_date_popup() clicks Save via
# safe_click(); without this flag a blocked Save would call the handler again.
_IN_AVAIL_MODAL_HANDLER = False


def safe_click(driver, el):
    """Click el.  If something is on top of it, first resolve the one overlay
    that blocks checkout in practice — the 'Product Availability Issue'
    cancel-date modal — and retry the real click.  Only then fall back to a JS
    click, and commit the focused field first (see _blur_active): a JS click
    alone leaves a just-typed value out of the form."""
    try:
        el.click()
        return
    except (ElementClickInterceptedException, ElementNotInteractableException):
        pass
    if not _IN_AVAIL_MODAL_HANDLER:
        try:
            if handle_availability_cancel_date_popup(driver, timeout=0):
                try:
                    el.click()
                    return
                except (ElementClickInterceptedException, ElementNotInteractableException):
                    pass
        except Exception as e:
            _reraise_hold(e)
            if tc.is_browser_dead(e):
                raise
            print(f"[WARN] Could not resolve a blocking modal before retrying the click: {_short_err(e)}")
    _blur_active(driver)
    driver.execute_script("arguments[0].click();", el)


def wait_and_click(driver, by, sel, timeout=WAIT_MED):
    el = WebDriverWait(driver, timeout).until(EC.element_to_be_clickable((by, sel)))
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
    safe_click(driver, el)
    return el


def wait_visible(driver, by, sel, timeout=WAIT_MED):
    return WebDriverWait(driver, timeout).until(EC.visibility_of_element_located((by, sel)))


def wait_present(driver, by, sel, timeout=WAIT_MED):
    return WebDriverWait(driver, timeout).until(EC.presence_of_element_located((by, sel)))


def click_button_by_text(driver, text, timeout=WAIT_MED):
    xpath = f"//button[normalize-space()='{text}' or .//div[normalize-space()='{text}'] or contains(normalize-space(.), '{text}')]"
    return wait_and_click(driver, By.XPATH, xpath, timeout=timeout)


# ─── DIJIT BUTTON HELPERS (for Save) ───────────────────────────────────────────
def click_dijit_button_by_label(driver, label_text: str, timeout=WAIT_LONG, prefer_id: str | None = None):
    """Kept for older call sites — see click_dijit_button.  prefer_id is ignored:
    Dojo regenerates the numeric widget ids, so they were never reliable."""
    return click_dijit_button(driver, str(label_text).strip(), timeout=timeout)


# ─── DOJO MAIN MENU (CRITICAL) ──────────────────────────────────────────────
MAIN_MENU_TRIGGER_ID = "dijit__WidgetsInTemplateMixin_1"
# NOTE: The popup container ID is read dynamically from the trigger's
# aria-owns attribute (typically 'dijit_DropDownMenu_<n>').  Dojo regenerates
# the numeric suffix on re-render, so a hardcoded constant becomes wrong
# over time — that mismatch was the actual cause of the long-standing
# "struggles to select the Import a File menu" bug: the trigger was firing
# correctly, but is_main_menu_open() looked up a non-existent ID and always
# returned False, so open_main_menu()'s retry loop kept JS-clicking the
# trigger and toggling the menu closed again.
# Same lesson as the menu items: do NOT pin to dijit_*_NN IDs.
IMPORT_MENU_LABEL_TD_ID = None  # deprecated; kept for reference only


def _resolve_main_menu_popup_id(driver):
    """Read the live popup container ID from the trigger's aria-owns.

    Returns the ID string, or None if the trigger isn't on the page yet.
    """
    try:
        trig = driver.find_element(By.ID, MAIN_MENU_TRIGGER_ID)
        owns = trig.get_attribute("aria-owns") or trig.get_attribute("aria-controls")
        return owns.strip() if owns else None
    except Exception:
        return None


def is_main_menu_open(driver) -> bool:
    """Truthful detection of the Dojo main menu's open state.

    Three independent signals — ANY ONE is sufficient:
      1. trigger element carries popupactive='true'  (authoritative, set by Dojo)
      2. the popup container referenced by aria-owns is visible
      3. a known menu row (tr.import_csv) is visible in the DOM

    Multiple signals exist because Dojo's ARIA bookkeeping isn't always
    consistent (e.g. popupactive='true' alongside aria-expanded='false').
    """
    # 1) any visible menu-item label — the only signal that cannot lie.
    #    (The old first signal trusted the trigger's popupactive attribute,
    #    but Dojo leaves it stuck on 'true' after the menu has been used once,
    #    so open_main_menu() no-opped on every later call in the same shell.)
    try:
        if any(e.is_displayed() for e in driver.find_elements(By.CSS_SELECTOR, "td.dijitMenuItemLabel")):
            return True
    except Exception:
        pass

    # 2) popup container resolved via aria-owns
    popup_id = _resolve_main_menu_popup_id(driver)
    if popup_id:
        try:
            popup = driver.find_element(By.ID, popup_id)
            style = (popup.get_attribute("style") or "").lower()
            if popup.is_displayed() or "visibility: visible" in style:
                return True
        except Exception:
            pass

    # 3) the menu item we ultimately want is already visible
    try:
        item = driver.find_element(By.CSS_SELECTOR, "tr.import_csv")
        if item.is_displayed():
            return True
    except Exception:
        pass

    return False


def _find_main_menu_trigger(driver, timeout=5):
    """Locate the Menu-button trigger with resilient fallbacks.

    Dijit regenerates the widget ID suffix on re-render.  Try the expected
    ID first, then fall back to stable class/widgetid selectors.
    Returns the outer wrapper element (the div.mainMenu) or None.
    """
    selectors = [
        (By.ID, MAIN_MENU_TRIGGER_ID),
        (By.CSS_SELECTOR, f"*[widgetid='{MAIN_MENU_TRIGGER_ID}']"),
        (By.CSS_SELECTOR, "div.mainMenu.main-menu"),
        (By.CSS_SELECTOR, "div.mainMenu.dijitDownArrowButton"),
        (By.CSS_SELECTOR, "div.mainMenu"),
    ]
    for by, sel in selectors:
        try:
            el = WebDriverWait(driver, timeout).until(
                EC.presence_of_element_located((by, sel))
            )
            return el
        except TimeoutException:
            continue
    return None


def open_main_menu(driver, timeout=WAIT_LONG):
    """
    Opens the Ariat Dojo main menu (the top-right "Menu" dropdown button).

    This is a dijit click-to-open dropdown (class contains
    'dijitDownArrowButton'), NOT a hover menu — so click strategies come
    first, using methods that fire a real native click event and propagate
    it through Dojo's ondijitclick handler on the dijitButtonNode.

    Strategies (in order), each followed by a short wait for the popup:
      1. Native Selenium .click() on the inner role=button span
      2. Native Selenium .click() on the dijitButtonNode parent (where
         the ondijitclick listener actually lives)
      3. ActionChains real mouse click at the button's center
      4. Keyboard activation: focus the inner button + press Enter/Space
      5. JS click on the inner role=button span
      6. JS click on the offscreen <input> helper (onclick:_onClick)
      7. Synthetic MouseEvent dispatch (mousedown + mouseup + click)
      8. Hover fallbacks (for the rare case the widget behaves as hover)
    """
    end = time.time() + timeout
    last_err = None
    attempt = 0

    while time.time() < end:
        if is_main_menu_open(driver):
            return
        attempt += 1
        print(f"[INFO] open_main_menu: cycle {attempt}")

        trigger_outer = _find_main_menu_trigger(driver, timeout=5)
        if trigger_outer is None:
            last_err = TimeoutException("Could not locate main menu trigger wrapper.")
            print("[WARN] open_main_menu: trigger wrapper not found, retrying...")
            time.sleep(0.5)
            continue

        try:
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", trigger_outer)
        except Exception:
            pass

        # Inner clickable elements
        trigger_inner = None       # inner <span role="button">
        trigger_button_node = None # <span class="dijitButtonNode"> (has ondijitclick)
        trigger_offscreen = None   # <input class="dijitOffScreen">
        try:
            trigger_inner = trigger_outer.find_element(By.CSS_SELECTOR, "span[role='button']")
        except Exception:
            pass
        try:
            trigger_button_node = trigger_outer.find_element(
                By.CSS_SELECTOR, "span.dijitButtonNode"
            )
        except Exception:
            pass
        try:
            trigger_offscreen = trigger_outer.find_element(
                By.CSS_SELECTOR, "input.dijitOffScreen"
            )
        except Exception:
            pass

        def _wait_open(sec=2.0):
            """Poll is_main_menu_open for up to `sec` seconds."""
            deadline = time.time() + sec
            while time.time() < deadline:
                if is_main_menu_open(driver):
                    return True
                time.sleep(0.1)
            return False

        strategies = []
        if trigger_inner is not None:
            strategies.append(("native click inner[role=button]", lambda: trigger_inner.click()))
        if trigger_button_node is not None:
            strategies.append(("native click dijitButtonNode",    lambda: trigger_button_node.click()))
        if trigger_inner is not None:
            strategies.append((
                "ActionChains click inner",
                lambda: ActionChains(driver).move_to_element(trigger_inner).pause(0.1).click().perform()
            ))
            strategies.append((
                "keyboard Enter on inner",
                lambda: trigger_inner.send_keys(Keys.ENTER)
            ))
            strategies.append((
                "JS click inner",
                lambda: driver.execute_script("arguments[0].click();", trigger_inner)
            ))
        if trigger_offscreen is not None:
            strategies.append((
                "JS click offscreen input",
                lambda: driver.execute_script("arguments[0].click();", trigger_offscreen)
            ))
        if trigger_inner is not None:
            strategies.append((
                "dispatch MouseEvent sequence",
                lambda: driver.execute_script(
                    "var el=arguments[0];"
                    "['mousedown','mouseup','click'].forEach(function(t){"
                    "  el.dispatchEvent(new MouseEvent(t,{bubbles:true,cancelable:true,view:window}));"
                    "});",
                    trigger_inner,
                )
            ))
        # Hovers last — included only in case the widget behaves as hover-trigger.
        if trigger_outer is not None:
            strategies.append((
                "hover outer (fallback)",
                lambda: ActionChains(driver).move_to_element(trigger_outer).perform()
            ))
        if trigger_inner is not None:
            strategies.append((
                "hover inner (fallback)",
                lambda: ActionChains(driver).move_to_element(trigger_inner).perform()
            ))

        for name, action in strategies:
            try:
                action()
            except Exception as e:
                last_err = e
                print(f"[WARN] open_main_menu: strategy '{name}' raised: {_short_err(e)}")
                continue

            if _wait_open(sec=2.0):
                print(f"[INFO] open_main_menu: opened via '{name}'")
                return
            else:
                print(f"[WARN] open_main_menu: '{name}' did not open popup within 2s")

        time.sleep(0.5)

    resolved = _resolve_main_menu_popup_id(driver) or "unresolved"
    raise TimeoutException(
        f"Timed out opening main menu popup (trigger={MAIN_MENU_TRIGGER_ID}, "
        f"aria-owns={resolved}). Last error: {last_err}"
    )


def wait_for_import_menu_item(driver, timeout=WAIT_LONG):
    """Wait until the 'Import a File' menu item is present in the DOM (menu is open)."""
    open_main_menu(driver, timeout=timeout)
    # Use the stable import_csv class; fall back to text-content match
    for by, sel in [
        (By.CSS_SELECTOR, "tr.import_csv"),
        (By.XPATH, "//td[normalize-space()='Import a File']/ancestor::tr[1]"),
    ]:
        try:
            return WebDriverWait(driver, timeout).until(
                EC.presence_of_element_located((by, sel))
            )
        except TimeoutException:
            continue
    raise TimeoutException("Could not confirm 'Import a File' menu item is present.")


def click_import_a_file(driver, timeout=WAIT_LONG):
    """Activate the 'Import a File' menu item.

    Dijit menu items use event delegation on their parent menu widget —
    a plain JS click on the <tr> is often ignored.  The reliable click
    targets, in order, are:
        - the inner <td class="dijitMenuItemLabel"> (real <td> with text)
        - the <tr role="menuitem"> itself via native/ActionChains click
    We try each with several click methods and detect success by waiting
    for the import dialog's "Paste From Clipboard" control to appear.
    """
    _DIALOG_SIGNAL_XPATH = (
        "//*[contains(@class,'singleValue') and normalize-space()='Paste From Clipboard']"
    )

    def _dialog_open_now() -> bool:
        try:
            return any(e.is_displayed() for e in driver.find_elements(By.XPATH, _DIALOG_SIGNAL_XPATH))
        except Exception:
            return False

    # ── FAST PATH (2026-08-31) ────────────────────────────────────────────────
    # Open the menu via Dojo's own dropdown API and JS-click the visible label:
    # the exact combination that succeeded on every observed run.  The legacy
    # ladder below fired native clicks while the menu was still animating,
    # which double-toggled it closed and burned 10-15s of per-strategy waits
    # (plus stacktrace spam) on every single order.
    for attempt in (1, 2):
        try:
            open_main_menu_v2(driver, timeout=WAIT_MED)
            label = _find_displayed(
                driver, By.XPATH,
                "//tr[contains(@class,'import_csv')]//td[contains(@class,'dijitMenuItemLabel')]"
                " | //td[contains(@class,'dijitMenuItemLabel') and normalize-space()='Import a File']",
                timeout=8, context="(Import a File label)")
            driver.execute_script("arguments[0].click();", label)
        except Exception as e:
            print(f"[WARN] click_import_a_file: fast path attempt {attempt} raised: {_short_err(e)}")
            continue
        deadline = time.time() + 6
        while time.time() < deadline:
            if _dialog_open_now():
                print("[INFO] click_import_a_file: dialog opened (fast path)")
                return
            time.sleep(0.15)
        print(f"[WARN] click_import_a_file: fast path attempt {attempt} did not open the dialog")

    print("[WARN] click_import_a_file: falling back to the legacy click ladder")
    # ── LEGACY LADDER (fallback) ──────────────────────────────────────────────
    open_main_menu(driver, timeout=timeout)
    time.sleep(0.4)  # let menu items finish rendering after popup opens
    _ROW_SELECTORS = [
        (By.CSS_SELECTOR, "tr.import_csv"),
        (By.XPATH,        "//tr[contains(@class,'import_csv')]"),
        (By.XPATH,        "//td[normalize-space()='Import a File']/ancestor::tr[1]"),
    ]

    def _dialog_opened() -> bool:
        try:
            els = driver.find_elements(By.XPATH, _DIALOG_SIGNAL_XPATH)
            return any(e.is_displayed() for e in els)
        except Exception:
            return False

    def _locate_row_and_label():
        row = None
        for by, sel in _ROW_SELECTORS:
            try:
                row = WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((by, sel))
                )
                break
            except TimeoutException:
                continue
        if row is None:
            return None, None
        label = None
        try:
            label = row.find_element(By.CSS_SELECTOR, "td.dijitMenuItemLabel")
        except Exception:
            try:
                label = row.find_element(
                    By.XPATH, ".//td[normalize-space()='Import a File']"
                )
            except Exception:
                label = None
        return row, label

    row, label = _locate_row_and_label()
    if row is None:
        raise TimeoutException(
            "Could not locate 'Import a File' menu row using any selector."
        )
    print(f"[INFO] Located 'Import a File' row (label-td: {'yes' if label else 'no'})")

    # (strategy_name, target_kind, action)
    click_actions = [
        ("native click label",       "label",
            lambda el: el.click()),
        ("ActionChains click label", "label",
            lambda el: ActionChains(driver).move_to_element(el).pause(0.08).click().perform()),
        ("JS click label",           "label",
            lambda el: driver.execute_script("arguments[0].click();", el)),
        ("native click row",         "row",
            lambda el: el.click()),
        ("ActionChains click row",   "row",
            lambda el: ActionChains(driver).move_to_element(el).pause(0.08).click().perform()),
        ("JS click row",             "row",
            lambda el: driver.execute_script("arguments[0].click();", el)),
        ("MouseEvent seq on label",  "label",
            lambda el: driver.execute_script(
                "var el=arguments[0];"
                "['mousedown','mouseup','click'].forEach(function(t){"
                "  el.dispatchEvent(new MouseEvent(t,{bubbles:true,cancelable:true,view:window}));"
                "});",
                el,
            )),
    ]

    for name, target_kind, action in click_actions:
        # If the menu closed between attempts (a failed click can dismiss
        # it), re-open before retrying.
        if not is_main_menu_open(driver):
            print(f"[INFO] click_import_a_file: menu closed, re-opening before '{name}'")
            open_main_menu(driver, timeout=timeout)
            time.sleep(0.3)

        # Re-locate fresh each attempt — Dojo may rebuild the DOM.
        row, label = _locate_row_and_label()
        if row is None:
            print(f"[WARN] click_import_a_file: row not found before '{name}', skipping")
            continue

        target = label if (target_kind == "label" and label is not None) else row
        if target is None:
            continue

        try:
            action(target)
        except Exception as e:
            print(f"[WARN] click_import_a_file: '{name}' raised: {_short_err(e)}")
            continue

        # Give the dialog up to 4s to appear after the click
        deadline = time.time() + 4.0
        while time.time() < deadline:
            if _dialog_opened():
                print(f"[INFO] click_import_a_file: dialog opened via '{name}'")
                return row
            time.sleep(0.15)
        print(f"[WARN] click_import_a_file: '{name}' did not open dialog within 4s")

    raise TimeoutException(
        "Could not activate 'Import a File' menu item — all click strategies failed."
    )
# ────────────────────────────────────────────────────────────────────────────────


def wait_for_clipboard_dropdown(driver, timeout=WAIT_LONG):
    xpath = (
        "//div[contains(@class,'css-13483rh-control') and "
        ".//div[contains(@class,'css-1uccc91-singleValue') and normalize-space()='Paste From Clipboard']]"
    )
    return WebDriverWait(driver, timeout).until(EC.presence_of_element_located((By.XPATH, xpath)))


def _react_control_by_display(driver, display_text: str, timeout=WAIT_MED):
    """
    Find the react-select control whose visible label (singleValue or placeholder)
    matches display_text.  Does NOT depend on auto-incremented react-select-N IDs.
    """
    xpath = (
        f"//div[contains(@class,'css-13483rh-control') and "
        f"(.//*[contains(@class,'singleValue') and normalize-space()='{display_text}'] or "
        f"  .//*[contains(@class,'placeholder') and normalize-space()='{display_text}'])]"
    )
    return WebDriverWait(driver, timeout).until(EC.presence_of_element_located((By.XPATH, xpath)))


def _set_react_select_by_display(driver, display_text: str, value_text: str, timeout=WAIT_LONG):
    """
    Set a React Select dropdown by finding it via its current visible label.
    Uses the same send_keys fallback strategy as the original set_react_select_by_input_id
    which is what actually works in this app — click to open, try clicking the option,
    fall back to typing the value + Enter into the hidden input.
    """
    value_text = str(value_text).strip()

    def open_menu():
        ctrl = _react_control_by_display(driver, display_text, timeout=timeout)
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", ctrl)
        safe_click(driver, ctrl)
        time.sleep(0.15)
        # Find the actual text input inside the control for send_keys fallback
        try:
            inp = ctrl.find_element(By.XPATH, ".//input")
            try:
                safe_click(driver, inp)
            except Exception:
                pass
        except Exception:
            inp = None
        return inp, ctrl

    def pick_option(inp, ctrl):
        # Strategy 1: click a visible [role=option] element
        for opt_xpath in [
            f"//*[@role='option' and normalize-space()='{value_text}']",
            f"//div[contains(@class,'option') and normalize-space()='{value_text}']",
            f"//*[normalize-space()='{value_text}' and (self::div or self::span) and contains(@class,'option')]",
        ]:
            try:
                opt = WebDriverWait(driver, 3).until(
                    EC.element_to_be_clickable((By.XPATH, opt_xpath))
                )
                safe_click(driver, opt)
                return True
            except TimeoutException:
                continue

        # Strategy 2: type the value into the input and press Enter
        if inp is not None:
            try:
                inp.send_keys(Keys.CONTROL, "a")
                inp.send_keys(value_text)
                inp.send_keys(Keys.ENTER)
                return True
            except Exception:
                pass

        return False

    for attempt in range(1, 4):
        inp, ctrl = open_menu()
        pick_option(inp, ctrl)

        # Verify the selection took — check singleValue text inside the control
        try:
            WebDriverWait(driver, 8).until(
                lambda d: (
                    bool(ctrl.find_elements(By.XPATH,
                        f".//*[contains(@class,'singleValue') and normalize-space()='{value_text}']"
                    )) or
                    bool(ctrl.find_elements(By.XPATH,
                        f".//*[normalize-space()='{value_text}']"
                    ))
                )
            )
            print(f"[INFO] React-select set: '{display_text}' → '{value_text}'")
            return
        except TimeoutException:
            if attempt == 3:
                current = ctrl.text.strip()
                raise TimeoutException(
                    f"Failed to set '{display_text}' → '{value_text}'. Control text now: '{current}'"
                )
            time.sleep(0.6)


# react-select options are plain <div id="react-select-N-option-K"> with NO
# role attribute.  The old setter waited 3s for a role='option' that never
# exists before trying the selector that works — three dropdowns per import,
# so ~9s of every order went into a wait that could not succeed (plus another
# 3s "is it already set?" probe).  This goes straight to the option.
_RS_CONTROL_CSS = "[class*='-control']"
_RS_OPTION_CSS = "[id^='react-select-'][id*='-option-']"


def _rs_text(el) -> str:
    return " ".join((el.text or "").split())


def _rs_control(driver, shown_text: str):
    """The visible react-select currently showing shown_text (its value or its
    placeholder), or None."""
    for c in driver.find_elements(By.CSS_SELECTOR, _RS_CONTROL_CSS):
        try:
            if c.is_displayed() and _rs_text(c) == shown_text:
                return c
        except StaleElementReferenceException:
            continue
    return None


def set_react_select(driver, shown_text: str, value: str, timeout=WAIT_MED) -> None:
    """Pick `value` in the react-select that currently shows `shown_text`, and
    confirm the control now shows it."""
    end = time.time() + timeout
    while time.time() < end:
        ctrl = _rs_control(driver, shown_text)
        if ctrl is None:
            if _rs_control(driver, value) is not None:
                return                      # already set (retry, or done by hand)
            time.sleep(0.2)
            continue
        try:
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", ctrl)
            ctrl.click()
        except (ElementClickInterceptedException, ElementNotInteractableException,
                StaleElementReferenceException):
            time.sleep(0.3)
            continue
        opt = None
        opt_end = time.time() + 4
        while opt is None and time.time() < opt_end:
            for o in driver.find_elements(By.CSS_SELECTOR, _RS_OPTION_CSS):
                try:
                    if o.is_displayed() and _rs_text(o) == value:
                        opt = o
                        break
                except StaleElementReferenceException:
                    continue
            if opt is None:
                time.sleep(0.1)
        if opt is None:
            try:
                ActionChains(driver).send_keys(Keys.ESCAPE).perform()
            except Exception:
                pass
            time.sleep(0.3)
            continue
        _plain_click(driver, opt)
        ok_end = time.time() + 3
        while time.time() < ok_end:
            try:
                if _rs_text(ctrl) == value:
                    print(f"[INFO] React-select set: '{shown_text}' -> '{value}'")
                    return
            except StaleElementReferenceException:
                if _rs_control(driver, value) is not None:
                    return
            time.sleep(0.1)
    # Last resort: the historical setter (slower, but a different technique).
    print(f"[WARN] Fast react-select path could not set '{shown_text}' -> '{value}'; trying the legacy setter.")
    _set_react_select_by_display(driver, shown_text, value, timeout=WAIT_MED)


def ensure_custom_file_selected(driver, timeout=WAIT_LONG):
    """Switch the import-mode dropdown from 'Paste From Clipboard' to 'Custom File'."""
    # Short-circuit if already set
    try:
        _react_control_by_display(driver, "Custom File", timeout=3)
        print("[INFO] Import mode already set to 'Custom File'")
        return
    except TimeoutException:
        pass

    # Use the combined display-text finder + send_keys setter
    _set_react_select_by_display(driver, "Paste From Clipboard", "Custom File", timeout=timeout)


def _react_control_for_input(driver, input_id: str):
    inp = WebDriverWait(driver, WAIT_LONG).until(EC.presence_of_element_located((By.ID, input_id)))
    ctrl = inp.find_element(By.XPATH, "./ancestor::div[contains(@class,'css-13483rh-control')][1]")
    return inp, ctrl


def _react_control_text(ctrl) -> str:
    txt = (ctrl.text or "").strip()
    txt = re.sub(r"\s+", " ", txt)
    return txt


def set_react_select_by_input_id(driver, input_id: str, value_text: str, timeout=WAIT_LONG):
    value_text = str(value_text).strip()

    def open_menu():
        inp, ctrl = _react_control_for_input(driver, input_id)
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", ctrl)
        safe_click(driver, ctrl)
        time.sleep(0.15)
        try:
            safe_click(driver, inp)
        except Exception:
            pass
        return inp, ctrl

    def pick_option(inp, ctrl):
        try:
            opt = WebDriverWait(driver, 3).until(
                EC.element_to_be_clickable((By.XPATH, f"//*[@role='option' and normalize-space()='{value_text}']"))
            )
            safe_click(driver, opt)
            return True
        except TimeoutException:
            pass

        try:
            inp.send_keys(Keys.CONTROL, "a")
            inp.send_keys(value_text)
            inp.send_keys(Keys.ENTER)
            return True
        except Exception:
            return False

    for attempt in range(1, 4):
        inp, ctrl = open_menu()
        _ = pick_option(inp, ctrl)

        try:
            WebDriverWait(driver, 8).until(
                lambda d: (
                    value_text == _react_control_text(ctrl) or
                    f" {value_text} " in f" {_react_control_text(ctrl)} " or
                    bool(ctrl.find_elements(By.XPATH, f".//div[contains(@class,'singleValue') and normalize-space()='{value_text}']")) or
                    bool(ctrl.find_elements(By.XPATH, f".//*[normalize-space()='{value_text}']"))
                )
            )
            return
        except TimeoutException:
            if attempt == 3:
                final_txt = _react_control_text(ctrl)
                raise TimeoutException(
                    f"Failed to set {input_id} to '{value_text}'. Control text now: '{final_txt}'"
                )
            time.sleep(0.6)
# ────────────────────────────────────────────────────────────────────────────────


def find_latest_matching_file(order_no: str) -> str:
    # For Ariat uploads, ONLY look for files containing "ariat" or "carhartt"
    # This prevents accidentally selecting wrangler or other vendor files
    patterns = [
        os.path.join(DOWNLOAD_FOLDER, f"*{order_no}*ariat*carhartt*.*"),
        os.path.join(DOWNLOAD_FOLDER, f"*{order_no}*ariat*.*"),
        os.path.join(DOWNLOAD_FOLDER, f"*{order_no}*carhartt*.*"),
    ]
    candidates = []
    for pat in patterns:
        for f in glob.glob(pat):
            # whole-number match only: order 2454 must not pick up order 24544's file
            if (f.lower().endswith((".xlsx", ".xls", ".xlsm", ".xlsb", ".ods", ".csv", ".txt"))
                    and tc.names_number(f, order_no)):
                candidates.append(f)

    if not candidates:
        available = os.listdir(DOWNLOAD_FOLDER)
        raise FileNotFoundError(
            f"No Ariat upload file found for order {order_no} in {DOWNLOAD_FOLDER}.\n"
            f"Looked for files matching: *{order_no}*ariat* or *{order_no}*carhartt*\n"
            f"Folder contains (first 80): {available[:80]}"
        )

    candidates.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    return candidates[0]


def _read_shipto_from_csv(csv_path: str) -> dict:
    df = pd.read_csv(csv_path, dtype=str)
    if df.empty:
        raise ValueError(f"PO CSV {csv_path} has no rows.")
    row = df.iloc[0].to_dict()

    def get(*keys):
        for k in keys:
            if k in row and pd.notna(row[k]):
                return coerce_str(row[k])
        return ""

    company   = get("shipToCompany", "K")
    attention = get("shipToAttention", "L")
    street    = get("shipToStreet", "M")
    city      = get("shipToCity", "N")
    state     = get("shipToState", "O")
    zipc      = get("shipToZip", "P")

    name_line = (company + (attention or "")).strip()  # no separator requested

    return {
        "name_line": name_line,
        "street": street,
        "city": city,
        "state_abbr": state.upper().strip(),
        "zip": zipc,
        "csv_path": csv_path,
    }


def load_shipto_from_po_csv(po_number: str) -> dict:
    """
    Handles naming mismatch:
      - orders sheet might have '162945-297239'
      - CSV is named '297239.csv' and PO column is '297239'
    """
    po_raw = coerce_str(po_number)
    po_key = extract_po_key(po_raw)

    pats = [
        os.path.join(PDF_DIR, f"{po_raw}.csv"),
        os.path.join(PDF_DIR, f"{po_key}.csv"),
        os.path.join(PDF_DIR, f"*{po_key}*.csv"),
        os.path.join(PDF_DIR, f"*{po_raw}*.csv"),
    ]

    matches = []
    for pat in pats:
        # whole-number match only: PO 31654 must not pick up 316542.csv (another order's address)
        matches.extend(m for m in glob.glob(pat)
                       if tc.names_number(m, po_key) or os.path.basename(m).lower() == f"{po_raw}.csv".lower())

    # If we found matches, prefer exact po_key.csv, then exact po_raw.csv, then most recent
    if matches:
        # De-dupe while preserving order
        seen = set()
        uniq = []
        for m in matches:
            if m not in seen:
                uniq.append(m)
                seen.add(m)

        exact_key = os.path.join(PDF_DIR, f"{po_key}.csv")
        exact_raw = os.path.join(PDF_DIR, f"{po_raw}.csv")

        if exact_key in uniq:
            return _read_shipto_from_csv(exact_key)
        if exact_raw in uniq:
            return _read_shipto_from_csv(exact_raw)

        uniq.sort(key=lambda p: os.path.getmtime(p), reverse=True)
        return _read_shipto_from_csv(uniq[0])

    # Fallback: scan CSVs and match their PO column
    all_csvs = glob.glob(os.path.join(PDF_DIR, "*.csv"))
    for csv_path in all_csvs:
        try:
            df = pd.read_csv(csv_path, dtype=str, nrows=1)
            if df.empty:
                continue
            if "PO" in df.columns:
                po_val = extract_po_key(coerce_str(df.iloc[0].get("PO", "")))
                if po_val == po_key:
                    return _read_shipto_from_csv(csv_path)
        except Exception:
            continue

    raise FileNotFoundError(
        f"Could not find PO CSV for '{po_raw}' (PO key '{po_key}') in {PDF_DIR}.\n"
        f"Tried patterns: {pats}"
    )


def wait_for_shipto_data(po_number: str):
    """Return ship-to data for po_number, pausing when the address CSV is missing.

    If no CSV with a usable ship-to address is found, emit an '[ADDRESS_MISSING]'
    marker line (the TSG app watches for it and shows a Try Again / Skip popup)
    and wait for the decision:
      - 'retry <po>' -> look for the CSV again
      - 'skip <po>'  -> return None so the caller skips this order
    Replies tagged with a different PO (stale popup answers) are ignored, and so
    is anything typed before the prompt appeared.
    """
    po_key = extract_po_key(po_number)
    while True:
        try:
            addr = load_shipto_from_po_csv(po_number)
        except Exception as e:
            print(f"[WARN] Could not load address CSV for PO {po_number}: {_short_err(e)}")
            addr = None
        if addr and addr.get("street"):
            return addr

        decision = tc.ask_address_decision(po_key, [
            "",
            f"[WARN] No usable address CSV for PO {po_number} in {PDF_DIR}",
            f"[ADDRESS_MISSING] {po_key}",
            "[ACTION REQUIRED] Missing ship-to address — choose Try Again or Skip in the TSG app.",
            f"(Running standalone? Type 'retry {po_key}' or 'skip {po_key}' and press Enter.)",
        ])
        if decision == "skip":
            print(f"[INFO] Skipping PO {po_number} — no ship-to address.")
            return None
        print(f"[INFO] Checking again for the address CSV of PO {po_number}...")


def _shell_is_ready(driver) -> bool:
    """True once the Dojo order-builder shell is present (the Menu widget).

    Detected via the stable '.mainMenu' class rather than the auto-incrementing
    dijit widget id — Dojo regenerates the numeric suffix on re-render.
    """
    try:
        return any(e.is_displayed() for e in driver.find_elements(By.CSS_SELECTOR, "div.mainMenu"))
    except Exception:
        return False


_CATALOG_TILE_CSS = "[data-testid^='card-carousel-image']"


def _displayed_catalog_tiles(driver) -> list:
    """Catalog tiles actually on screen, tile 0 first.  A hidden tile does not
    count: after a real submit the page keeps hidden copies around."""
    out = []
    for e in driver.find_elements(By.CSS_SELECTOR, _CATALOG_TILE_CSS):
        try:
            if e.is_displayed():
                out.append(e)
        except Exception as ex:
            if tc.is_browser_dead(ex):
                raise
            continue
    out.sort(key=lambda e: 0 if (e.get_attribute("data-testid") or "") == "card-carousel-image-0" else 1)
    return out


def _on_catalog_list(driver) -> bool:
    """True when we've reached the catalog-selection list (post 'Shop Now'):
    the catalog-list route, or a DISPLAYED catalog tile.

    It used to accept any tile in the DOM.  After a real submit the marketing
    page still holds hidden tiles, so this said 'on the catalog list' while the
    page was on #explore, and Shop Now was never clicked (2026-12-03)."""
    try:
        if "cataloglist" in (driver.current_url or "").lower():
            return True
        return bool(_displayed_catalog_tiles(driver))
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return False


def _click_shop_now(driver, timeout=60) -> bool:
    """Click the post-login 'Shop Now' button reliably.

    The marketing landing page renders 'Shop Now' as a <button> gated by a
    '.not-allowed-wrapper' overlay until catalog data loads, so it is NOT
    immediately interactable after login.  The old one-shot 15s attempt missed
    it on slow loads.  Here we poll for it (up to `timeout`s), JS-click it
    (bypasses the overlay), and confirm we advanced to the catalog list.
    Returns True once we've advanced past the marketing page.
    """
    end = time.time() + timeout
    while time.time() < end:
        if _shell_is_ready(driver) or _on_catalog_list(driver):
            return True

        btn = None
        for e in driver.find_elements(By.XPATH, "//button[normalize-space()='Shop Now']"):
            try:
                if e.is_displayed():
                    btn = e
                    break
            except Exception:
                continue

        if btn is not None:
            try:
                driver.execute_script("arguments[0].click();", btn)
                print("[INFO] Clicked 'Shop Now'")
            except Exception as e:
                print(f"[WARN] 'Shop Now' click raised: {e}")
            # Wait briefly for the click to register / page to advance
            adv_end = time.time() + 8
            while time.time() < adv_end:
                if _shell_is_ready(driver) or _on_catalog_list(driver):
                    return True
                time.sleep(0.4)
        else:
            print("[INFO] 'Shop Now' not present yet — waiting for marketing page to render...")
        time.sleep(0.8)

    return _shell_is_ready(driver) or _on_catalog_list(driver)


def _click_catalog_tile(driver, timeout=30) -> bool:
    """Click the first DISPLAYED catalog tile on the catalog-list view to enter
    the order builder; re-checks shell readiness.

    Only catalog tiles ([data-testid^='card-carousel-image']) are ever
    clicked.  The old fallback to '.slick-slide.slick-current' clicked the
    marketing page's hero banner when no tile was showing (2026-12-03: ~2 min
    lost and one order attempt burned).  If the marketing page's 'Shop Now' is
    showing instead of tiles, that is clicked to get to the catalog list."""
    end = time.time() + timeout
    while time.time() < end:
        if _shell_is_ready(driver):
            return True
        clicked = False
        for e in _displayed_catalog_tiles(driver):
            try:
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", e)
                driver.execute_script("arguments[0].click();", e)
                print(f"[INFO] Clicked catalog tile ({e.get_attribute('data-testid')})")
                clicked = True
                break
            except Exception as ex:
                if tc.is_browser_dead(ex):
                    raise
                continue
        if not clicked:
            shop = _react_button(driver, "Shop Now")
            if shop is not None:
                try:
                    driver.execute_script("arguments[0].click();", shop)
                    print("[INFO] No catalog tile showing — clicked 'Shop Now' again.")
                except Exception as ex:
                    if tc.is_browser_dead(ex):
                        raise
        # Give the navigation up to 5s to bring up the Dojo shell, else retry
        wait_end = min(end, time.time() + 5)
        while time.time() < wait_end:
            if _shell_is_ready(driver):
                return True
            time.sleep(0.4)
        time.sleep(0.5)
    return _shell_is_ready(driver)


def enter_order_builder(driver, timeout=WAIT_LONG):
    """Drive the post-login  marketing -> catalog -> Dojo order-builder  hops.

    This sequence is the historical cause of the 'works less than it works'
    flakiness.  The old code fired a single 15s 'Shop Now' click immediately
    after login and, if the page had not finished rendering, silently fell
    through and then waited (in vain) for the Dojo menu that only exists once
    the order builder loads.  We now poll/verify each hop instead.
    """
    if _shell_is_ready(driver):
        print("[INFO] Order-builder shell already present.")
        return

    if not _click_shop_now(driver, timeout=max(timeout, 60)):
        print("[WARN] Could not confirm 'Shop Now'/catalog list — continuing to look for shell anyway.")
    _click_catalog_tile(driver, timeout=30)

    # Wait for the Dojo order-builder shell (Menu widget) — resilient to the
    # auto-incrementing dijit id; match on the stable '.mainMenu' class.
    print("[INFO] Waiting for Dojo order-builder shell (.mainMenu)...")
    end = time.time() + max(timeout, 60)
    while time.time() < end:
        if _shell_is_ready(driver):
            print("[INFO] Order-builder shell is ready.")
            return
        time.sleep(0.5)
    raise TimeoutException(
        f"Order-builder shell (.mainMenu) never appeared. URL={driver.current_url}"
    )


def _warn_credential_whitespace():
    """Tell the operator (without echoing secrets) when the profile's Ariat
    credentials carried leading/trailing whitespace or a newline."""
    for name, raw, clean in (("ARIAT_USERNAME", _RAW_ARIAT_USERNAME, ARIAT_USERNAME),
                             ("ARIAT_PASSWORD", _RAW_ARIAT_PASSWORD, ARIAT_PASSWORD)):
        if raw != clean:
            kind = "a newline" if ("\n" in raw or "\r" in raw) else "whitespace"
            print(f"[WARN] {name} from the profile had leading/trailing {kind}; it was "
                  f"stripped before typing. Fix the value in Manage Profiles.")


def _login_form_present(driver) -> bool:
    """True while the Ariat login form (password input) is on screen."""
    try:
        return any(e.is_displayed()
                   for e in driver.find_elements(By.CSS_SELECTOR, "input[name='password']"))
    except Exception:
        return False


_LOGIN_TEXT_XPATH = ("//button[normalize-space()='Login' or .//div[normalize-space()='Login']"
                     " or contains(normalize-space(.), 'Login')]")


def click_login_button(driver, pwd_el, timeout=WAIT_LONG):
    """
    Submit the Ariat login form without depending on the button's label.

    Polls for up to `timeout` seconds.  On every pass it first checks whether
    the login form is still on screen — if it has already gone (the form was
    submitted some other way, e.g. an ENTER produced by the typed password, or
    the credentials check is complete), that IS success and we return.  While
    the form is present it tries, in order, the stable test id, any submit
    button in the form, and the English text match; the button is disabled
    while the site shows "Checking Credentials...", so a disabled button just
    means wait.  Only if nothing was clickable for the whole window does it
    fall back to pressing ENTER in the password field.
    """
    selectors = [
        ("button[data-testid='login-submit-btn']", By.CSS_SELECTOR, "button[data-testid='login-submit-btn']"),
        ("form button[type='submit']",             By.CSS_SELECTOR, "form button[type='submit']"),
        ("button text 'Login'",                    By.XPATH,        _LOGIN_TEXT_XPATH),
    ]
    end = time.time() + timeout
    while time.time() < end:
        if not _login_form_present(driver):
            print("[INFO] Login form already gone after typing credentials — login was submitted without a click.")
            return None
        for label, by, sel in selectors:
            for el in driver.find_elements(by, sel):
                try:
                    if el.is_displayed() and el.is_enabled():
                        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
                        safe_click(driver, el)
                        print(f"[INFO] Login button clicked via {label}.")
                        return el
                except StaleElementReferenceException:
                    continue
        time.sleep(0.5)

    print("[WARN] Login button not found by any selector; sending ENTER to the password field.")
    try:
        pwd_el.send_keys(Keys.ENTER)
    except StaleElementReferenceException:
        if not _login_form_present(driver):
            print("[INFO] Login form is gone — treating login as submitted.")
            return None
        driver.find_element(By.NAME, "password").send_keys(Keys.ENTER)
    return None


def _home_or_builder(driver):
    """Where the page is once the site has loaded: 'login', 'builder', 'home'
    (marketing / catalog list — already signed in) or None (still loading)."""
    if _login_form_present(driver):
        return "login"
    if _shell_is_ready(driver):
        return "builder"
    if _on_catalog_list(driver):
        return "home"
    try:
        if any(e.is_displayed() for e in driver.find_elements(By.XPATH, "//button[normalize-space()='Shop Now']")):
            return "home"
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
    return None


def login_and_land(driver, navigate: bool = True):
    """Sign in (only if the login form is actually showing) and end up inside
    the order builder.  Safe to call again mid-run: an expired session logs in
    again, a live one goes straight back to the builder."""
    _warn_credential_whitespace()
    require_credentials()
    if navigate:
        driver.get(ARIAT_URL)
        wait_ready(driver)

    where = tc.wait_until(lambda: _home_or_builder(driver), timeout=WAIT_LONG,
                          desc="the Ariat site to load")
    if where == "login":
        wait = WebDriverWait(driver, WAIT_LONG)
        user = wait.until(EC.visibility_of_element_located((By.NAME, "username")))
        user.clear()
        user.send_keys(ARIAT_USERNAME)
        pwd = wait.until(EC.visibility_of_element_located((By.NAME, "password")))
        pwd.clear()
        pwd.send_keys(ARIAT_PASSWORD)
        click_login_button(driver, pwd, timeout=WAIT_LONG)
        # The site can sit on "Checking Credentials…" for ~50s — that is normal.
        try:
            tc.wait_until(lambda: not _login_form_present(driver), timeout=WAIT_LONG + 30,
                          desc="Ariat to accept the login")
        except TimeoutException:
            snippet = " ".join((driver.execute_script("return document.body.innerText") or "").split())[:240]
            raise RuntimeError(
                "The Ariat login form is still showing — the username/password was probably "
                "rejected. Check the Ariat fields in Manage Profiles. Page says: " + snippet)
    else:
        print(f"[INFO] Already signed in to Ariat (landed on the {where} page).")

    # Drive the post-login  marketing -> catalog -> Dojo order-builder  hops.
    enter_order_builder(driver, timeout=WAIT_LONG)
    wait_ready(driver)
    time.sleep(1.0)   # let Dojo finish widget registration before we interact

    # NOTE (2026-08-31): the old code opened the Menu here just to verify the
    # 'Import a File' item exists, then the first order re-opened it — a
    # redundant open (and ladder run) that also left the menu dangling.  The
    # shell-ready check above plus the import step's own menu handling cover it.


def _import_view_open(driver) -> bool:
    """True while the full-screen 'Import Products' view is showing."""
    try:
        return bool(driver.execute_script(
            "return [...document.querySelectorAll('div,h1,h2,h3,span,p')].some(function(e){"
            "  return e.children.length===0 && (e.textContent||'').trim()==='Import Products'"
            "         && !!(e.offsetParent || e.getClientRects().length); });"))
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return False


def _import_problem_text(driver) -> str:
    """Text of the 'Uh-Oh! We've encountered some problems during import' page
    ('' when the import went through cleanly)."""
    try:
        return driver.execute_script("""
            var hit = [...document.querySelectorAll('div,p,span,h1,h2,h3')].filter(function(e){
                return e.children.length === 0 && /problems during import/i.test(e.textContent || '')
                       && !!(e.offsetParent || e.getClientRects().length); })[0];
            if (!hit) return '';
            var p = hit;
            for (var i = 0; i < 8 && p.parentElement; i++) {
                p = p.parentElement;
                if (/Action Taken/i.test(p.innerText || '')) break;
            }
            return (p.innerText || '').trim();
        """) or ""
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return ""


def _summarise_import_problems(text: str) -> str:
    """Boil the import-error page down to one line for the run report."""
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    skip = re.compile(r"^(Import Products|Close|Export|Next|Uh-Oh.*|Please, review.*|"
                      r"UPC/SKU/EAN|Quantity|Action Taken)$", re.I)
    kept = [ln for ln in lines if not skip.match(ln)]
    return " | ".join(kept)[:320] or "the site reported import problems"


def import_file_flow(driver, upload_path: str, expected_units: int = -1):
    """Menu -> Import a File -> Custom File -> map columns -> import.

    Returns once the import view has CLOSED.  If Ariat rejects any line
    (unknown / discontinued UPC — it shows an error page listing them and
    would import the rest), the order is aborted: a partial order is never
    placed.  The caller still checks the cart total against the file."""
    if not _import_view_open(driver):
        click_import_a_file(driver, timeout=WAIT_LONG)
        tc.wait_until(lambda: _import_view_open(driver)
                      or _rs_control(driver, "Paste From Clipboard") is not None
                      or _rs_control(driver, "Custom File") is not None,
                      timeout=WAIT_MED, desc="the Import Products view")

    # 1) import method -> Custom File
    if _rs_control(driver, "Custom File") is None:
        set_react_select(driver, "Paste From Clipboard", "Custom File", timeout=WAIT_MED)

    # 2) choose the file — the Next button enables once the site has parsed it
    file_input = wait_present(driver, By.CSS_SELECTOR, "input[type='file']", timeout=WAIT_MED)
    file_input.send_keys(upload_path)
    _click_react_button(driver, "Next", timeout=WAIT_MED)

    # 3) column mapping: UPC/EAN/SKU -> column A, Quantity -> column B
    tc.wait_until(lambda: _rs_control(driver, "UPC/EAN/SKU") is not None
                  or _rs_control(driver, "A") is not None,
                  timeout=WAIT_MED, desc="the column-mapping step of the import")
    set_react_select(driver, "UPC/EAN/SKU", "A", timeout=WAIT_MED)
    set_react_select(driver, "Quantity", "B", timeout=WAIT_MED)
    _click_react_button(driver, "Next", timeout=WAIT_MED)

    # 4) outcome: the view closes (clean import) or shows its problem page
    end = time.time() + WAIT_LONG
    while time.time() < end:
        problems = _import_problem_text(driver)
        if problems:
            detail = _summarise_import_problems(problems)
            print(f"[IMPORT_ERROR] Ariat rejected item(s) in {os.path.basename(upload_path)}: {detail}")
            debug_dump(driver, "import_rejected_items")
            # Leave the view WITHOUT importing: its Next would put the lines that
            # were fine into the cart, and a part-order must never survive.
            b = _react_button(driver, "Close")
            if b is not None:
                _plain_click(driver, b)
            else:
                try:
                    _click_react_button(driver, "Next", timeout=5)
                except TimeoutException:
                    pass
            # Whatever did get into the cart is thrown away here and now — this
            # order is not retried, so nobody else would.
            try:
                tc.wait_until(lambda: not _import_view_open(driver), timeout=8, desc="the import view to close")
                discard_ariat_order(driver)
            except Exception as e:
                if tc.is_browser_dead(e):
                    raise
                print(f"[WARN] Could not empty the cart after the rejected import ({_short_err(e)}); "
                      "the next order starts by discarding it.")
            raise tc.OrderAbort(f"Ariat rejected item(s) in the upload file: {detail}")
        if not _import_view_open(driver):
            return
        time.sleep(0.3)
    raise TimeoutException("The Import Products view never closed after the final Next.")


# ─── SALES-PROGRAMS UPSELL MODAL ─────────────────────────────────────────────
# After 'Proceed to Checkout' on the cart page, Ariat sometimes pops a React
# 'Apply Sales Programs' modal (a volume-discount upsell).  It appears for some
# carts and not others depending on the items/quantities — which is exactly why
# the script "worked less than it worked": orders that triggered the modal hung
# at checkout (the modal blocked the drop-ship button), while orders that did
# not sailed through.  We dismiss it by clicking its 'Proceed' button, which
# continues at standard pricing with no program applied (the historical, money-
# neutral behaviour for this unattended automation).  The button classes are
# hashed styled-components, so we match on the modal text + button text.
_SALES_MODAL_XPATH = (
    "//div[contains(@class,'ReactModal__Content')]"
    "[.//*[normalize-space()='Apply Sales Programs']]"
)


def _sales_programs_modal_present(driver) -> bool:
    try:
        return any(e.is_displayed() for e in driver.find_elements(By.XPATH, _SALES_MODAL_XPATH))
    except Exception:
        return False


def _dismiss_sales_programs_modal(driver, timeout=WAIT_SHORT) -> bool:
    """If the 'Apply Sales Programs' upsell modal is showing, click its
    'Proceed' button (continue without applying a program).  Returns True if a
    modal was dismissed."""
    try:
        WebDriverWait(driver, timeout).until(
            EC.visibility_of_element_located((By.XPATH, _SALES_MODAL_XPATH))
        )
    except TimeoutException:
        return False

    print("[INFO] 'Apply Sales Programs' modal detected — proceeding without applying a program.")
    for xp in (
        _SALES_MODAL_XPATH + "//button[normalize-space()='Proceed']",
        "//div[contains(@class,'ReactModal__Content')]//button[normalize-space()='Proceed']",
    ):
        try:
            btn = WebDriverWait(driver, WAIT_SHORT).until(EC.element_to_be_clickable((By.XPATH, xp)))
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
            safe_click(driver, btn)
            print("[INFO] Clicked 'Proceed' on the Sales Programs modal.")
            try:
                WebDriverWait(driver, WAIT_MED).until(
                    EC.invisibility_of_element_located((By.XPATH, _SALES_MODAL_XPATH))
                )
            except TimeoutException:
                pass
            return True
        except TimeoutException:
            continue
    print("[WARN] Sales Programs modal present but its 'Proceed' button was not clickable.")
    return False


# ─── 'PRODUCT AVAILABILITY ISSUE' (CANCEL DATE) POPUP ─────────────────────────
# On back-orders, some items become available only AFTER the shipment's cancel
# date; Ariat then pops this modal at checkout, which blocks everything under
# it (this froze/killed the 2026-08-31 back-order run for PO 168818-310482).
# Policy (per MY): always choose the FURTHER-OUT cancel date, then Save.
#
# BACK-ORDER GUARD (2026-12-04).  This popup means not everything in the cart
# is on hand: the order would be a BACK ORDER at Ariat.  TSG orders are placed
# as back orders only after the customer approves, and on 2026-12-03 one (PO
# 316821) was submitted as a back order with no warning.  So by default the
# popup now ENDS the order as not placed (BackOrderHeld -> 'skipped', cart
# discarded, nothing in the ledger, column M untouched).  Only with the opt-in
# TSG_ARIAT_ALLOW_BACKORDER=1 is the further-out date chosen as before — and
# then the review carries a warning and auto-submit is refused for the order.
ALLOW_BACKORDER_ENV = "TSG_ARIAT_ALLOW_BACKORDER"


# The order being worked on (column-G text and client PO), so the opt-in can
# name single POs: approved back orders and a new batch can share one run.
_CURRENT_ORDER_POS = set()
_REVIEW_LINES = []      # the upload file's lines for the order in hand (shown in the review window)


def _backorder_allowed_pos() -> set:
    """'1' = every order of the run; otherwise the client POs (or column-G
    texts) listed, comma / space separated ('TSG 316830' works too)."""
    raw = os.environ.get(ALLOW_BACKORDER_ENV, "").strip()
    out = set()
    for tok in re.split(r"[,;\s]+", raw):
        tok = tok.strip()
        if tok and tok.upper() != "TSG":
            out.add(tok)
    return out


def _backorder_allowed() -> bool:
    """The opt-in, read at the moment it matters (default: off).  With a PO
    list, only for the order being worked on."""
    allowed = _backorder_allowed_pos()
    if allowed == {"1"}:
        return True
    return bool(_CURRENT_ORDER_POS & allowed)


class BackOrderHeld(tc.OrderAbort):
    """Ariat offered only a back order and the opt-in is off: the order is NOT
    placed.  An OrderAbort so tc.run_step never retries it; process_order
    reports it as 'skipped' (the outcome of a 'skip <po>' review answer)."""


# What the popup offered this order: shipment name -> [ISO dates].  Set the
# moment the popup is seen, before anything is chosen; cleared per order.
_BACKORDER_OFFER = {}


def _latest_offered_iso() -> str:
    return max((d for ds in _BACKORDER_OFFER.values() for d in ds), default="")


def backorder_hold_reason() -> str:
    """The not-placed reason for a held back order."""
    latest = _latest_offered_iso()
    when = f" (latest cancel date offered {_iso_to_us(latest)})" if latest else ""
    return (f"back order at Ariat{when} — needs customer approval before placing "
            f"(name this PO in {ALLOW_BACKORDER_ENV} only once the customer has approved)")


def backorder_warning() -> str:
    """The reviewer's warning for a back order placed under the opt-in ('' if none)."""
    if not _BACKORDER_OFFER:
        return ""
    offered = "; ".join(f"{name}: {', '.join(_iso_to_us(d) for d in sorted(ds))}"
                        for name, ds in sorted(_BACKORDER_OFFER.items()))
    latest = _latest_offered_iso()
    return (f"BACK ORDER at Ariat: not everything is on hand (offered cancel dates {offered}); "
            f"the latest, {_iso_to_us(latest)}, was chosen because {ALLOW_BACKORDER_ENV} allows it for this PO."
            "Submit only if the customer approved this back order.")


def _reraise_hold(e) -> None:
    """For the generic `except Exception` handlers on the way: a held back
    order must never be swallowed as an ordinary, retryable problem."""
    if isinstance(e, BackOrderHeld):
        raise e


_AVAIL_MODAL_XPATH = (
    "//div[contains(@class,'ReactModal__Content')]"
    "[.//*[contains(normalize-space(.),'Product Availability Issue')]]"
)


def handle_availability_cancel_date_popup(driver, timeout=WAIT_SHORT) -> bool:
    """If the cancel-date modal is showing (or appears within `timeout`),
    select the LATEST date in every shipment's radio group and Save.

    Radio values are ISO dates ('2026-12-14'), grouped per shipment via the
    radio name ('Shipment 1', ...), so a lexicographic max is the latest date.
    Returns True if a modal was handled."""
    global _IN_AVAIL_MODAL_HANDLER
    end = time.time() + timeout
    modal = None
    while True:   # check at least once, so timeout=0 is a cheap "is it up now?"
        for m in driver.find_elements(By.XPATH, _AVAIL_MODAL_XPATH):
            try:
                if m.is_displayed():
                    modal = m
                    break
            except Exception:
                continue
        if modal is not None or time.time() >= end:
            break
        time.sleep(0.3)
    if modal is None:
        return False
    if _IN_AVAIL_MODAL_HANDLER:
        return False   # already being handled higher up the stack
    _IN_AVAIL_MODAL_HANDLER = True
    try:
        return _resolve_availability_cancel_date_popup(driver, modal)
    finally:
        _IN_AVAIL_MODAL_HANDLER = False


# What the cancel-date popup was last told, per shipment name -> ISO date.
# Checked against the checkout page afterwards (see cancel_date_problem).
_LAST_CANCEL_CHOICE = {}


def _avail_state(driver):
    """Radio groups of the visible 'Product Availability Issue' popup as
    {shipment: [{'v': iso_date, 'c': checked}, ...]}, or None when it is not up."""
    try:
        return driver.execute_script("""
            var m = [...document.querySelectorAll('.ReactModal__Content')].filter(function(x){
                return (x.offsetParent || x.getClientRects().length)
                       && /Product Availability Issue/.test(x.innerText || ''); })[0];
            if (!m) return null;
            var groups = {};
            m.querySelectorAll('input[type=radio]').forEach(function(r){
                (groups[r.name] = groups[r.name] || []).push({v: String(r.value || ''), c: !!r.checked});
            });
            return groups;
        """)
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return None


def _avail_wait_stable(driver, want=None, stable_for: float = 1.0, timeout: float = 15):
    """Wait until the popup has shown the SAME radio state for stable_for
    seconds (and, if given, want(state) holds).  Returns that state, or None."""
    end = time.time() + timeout
    last, since = None, None
    while time.time() < end:
        cur = _avail_state(driver)
        if cur and cur == last and (want is None or want(cur)):
            if time.time() - since >= stable_for:
                return cur
        else:
            last, since = cur, time.time()
        time.sleep(0.15)
    return None


def _resolve_availability_cancel_date_popup(driver, modal) -> bool:
    """Pick the LATEST cancel date for every shipment, then Save.

    Traced live 2026-12-01: choosing a date makes the popup DISAPPEAR for about
    a second and come back with the choice applied.  The old code clicked Save
    the instant the popup came back, which closed it without applying
    anything — the log said the later date was chosen while the order kept the
    earlier one.  Here each choice is confirmed on the re-opened popup, the
    popup must then sit unchanged for a moment, and only then is Save clicked.
    """
    print("[INFO] 'Product Availability Issue' popup detected — this order would be a BACK ORDER at Ariat.")

    def latest(radios):
        return max(radios, key=lambda r: r["v"])

    state = _avail_wait_stable(driver, stable_for=0.6, timeout=12)
    # Record what Ariat offered before anything is chosen.
    for name, radios in (state or _avail_state(driver) or {}).items():
        dates = sorted({r["v"] for r in radios if r.get("v")})
        if dates:
            _BACKORDER_OFFER[name] = sorted(set(_BACKORDER_OFFER.get(name, [])) | set(dates))
    if _BACKORDER_OFFER:
        print("[BACK_ORDER] Ariat offered cancel dates: " + "; ".join(
            f"{n}: {', '.join(_iso_to_us(d) for d in ds)}" for n, ds in sorted(_BACKORDER_OFFER.items())))
    if not _backorder_allowed():
        reason = backorder_hold_reason()
        print(f"[BACK_ORDER] Not placing this order: {reason}.")
        raise BackOrderHeld(reason)
    print(f"[WARN] {ALLOW_BACKORDER_ENV} allows a back order for this PO — choosing the further-out cancel date(s); "
          "the review will carry a back-order warning and auto-submit is off for this order.")
    if not state:
        raise RuntimeError("The cancel-date popup did not settle (no date options to choose from).")

    for _ in range(8):
        pending = [name for name, radios in state.items() if radios and not latest(radios)["c"]]
        if not pending:
            break
        name = pending[0]
        target = latest(state[name])["v"]
        driver.execute_script("""
            var name = arguments[0], val = arguments[1];
            var m = [...document.querySelectorAll('.ReactModal__Content')].filter(function(x){
                return (x.offsetParent || x.getClientRects().length)
                       && /Product Availability Issue/.test(x.innerText || ''); })[0];
            if (!m) return;
            var r = [...m.querySelectorAll('input[type=radio]')].filter(function(x){
                return x.name === name && String(x.value) === val; })[0];
            if (r && !r.checked) { r.click(); }
        """, name, target)
        # The popup now closes and re-opens with the choice applied.
        state = _avail_wait_stable(
            driver, want=lambda s, n=name, t=target: any(r["v"] == t and r["c"] for r in s.get(n, [])),
            stable_for=0.8, timeout=15)
        if not state:
            debug_dump(driver, "cancel_date_choice_not_applied")
            raise RuntimeError(f"The cancel-date popup did not accept {target} for {name}.")
    else:
        raise RuntimeError("Could not select the latest cancel date for every shipment.")

    # Everything is selected; require the popup to sit still before saving.
    state = _avail_wait_stable(
        driver, want=lambda s: all(latest(rs)["c"] for rs in s.values() if rs),
        stable_for=1.2, timeout=12)
    if not state:
        raise RuntimeError("The cancel-date popup kept changing — not saving it blind.")
    for name, radios in state.items():
        if radios:
            _LAST_CANCEL_CHOICE[name] = latest(radios)["v"]
            print(f"[INFO] Cancel date choice: {name} -> {latest(radios)['v']}")

    try:
        save_btn = _find_displayed(
            driver, By.XPATH, _AVAIL_MODAL_XPATH + "//button[normalize-space()='Save']",
            timeout=WAIT_SHORT, context="(cancel-date Save button)")
        _plain_click(driver, save_btn)
        print("[INFO] Clicked Save on the cancel-date popup.")
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        debug_dump(driver, "cancel_date_save_missing")
        raise RuntimeError(f"Cancel-date popup shown but its Save button was not clickable: {_short_err(e)}")

    if _wait_none_displayed(driver, By.XPATH, _AVAIL_MODAL_XPATH, timeout=WAIT_MED):
        print("[INFO] Cancel-date popup closed.")
    else:
        print("[WARN] Cancel-date popup still visible after Save.")
    return True


def _iso_to_us(iso: str) -> str:
    """'2027-01-31' -> '1/31/2027' (how the checkout shows dates)."""
    try:
        y, m, d = iso.split("-")
        return f"{int(m)}/{int(d)}/{int(y)}"
    except Exception:
        return iso


def cancel_date_problem(driver) -> str:
    """'' when the checkout's Cancel Date matches what the popup was told (or
    the popup never came up); otherwise a sentence for the reviewer."""
    if not _LAST_CANCEL_CHOICE:
        return ""
    try:
        shown = driver.execute_script(
            "var e=[...document.querySelectorAll(\"[data-testid='checkout-cancel-date-input']\")]"
            ".filter(function(x){return x.offsetParent;})[0]; return e ? e.value : '';") or ""
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return ""
    wanted = sorted({_iso_to_us(v) for v in _LAST_CANCEL_CHOICE.values()})
    if not shown or shown.strip() in wanted:
        return ""
    return (f"the order's cancel date shows {shown.strip()} but the later date "
            f"{' / '.join(wanted)} was chosen for the back-ordered item(s)")


# ─── SHIPPING ADDRESS (checkout) ─────────────────────────────────────────────
# Ariat's checkout shows the 'Drop Ship' controls only once a Shipping Address
# is selected (client config dropShip.alwaysEnabled = false).  The internal3
# login always arrived with its default ship-to pre-selected, so the script
# never had to pick one; Erin's login (TSG PC, 2026-10-16) lands on
# 'select...' and the Drop Ship button stays hidden — the run then timed out
# waiting for it.  The drop-ship address entered afterwards overrides the
# shipment destination, but the business wants the Broberry Manufacturing
# entry as the base on every account.  Erin's account lists three:
#   Precision Marketing & Sales Inc. (2000010702), Broberry DECO (2000016054),
#   Broberry Manufacturing Inc. (20005756, 130 Howard Ln, Fayetteville GA)
# so a loose 'broberry' match would land on DECO — match Manufacturing (or its
# account number) and, if neither is listed, do NOT guess: fall through to the
# operator hand-off below.
_SHIP_DD_CSS = "[data-testid='checkout-shipping-address-dropdown']"
_PREFERRED_SHIP_TO_KEYS = ("broberry manufacturing", "20005756")


def _shipping_address_unselected(driver) -> bool:
    """True when the checkout's Shipping Address dropdown is visible and still
    showing its placeholder (no ship-to chosen)."""
    try:
        for dd in driver.find_elements(By.CSS_SELECTOR, _SHIP_DD_CSS):
            if dd.is_displayed() and dd.find_elements(By.CSS_SELECTOR, "[class*='placeholder']"):
                return True
    except Exception:
        pass
    return False


def _select_shipping_address(driver, prefer_keys=_PREFERRED_SHIP_TO_KEYS) -> bool:
    """Open the Shipping Address react-select and pick the entry whose text
    contains one of `prefer_keys` (checked in order, case-insensitive).  If
    none matches, close the menu and return False — never pick an arbitrary
    ship-to.  Returns True if an option was clicked."""
    dds = [d for d in driver.find_elements(By.CSS_SELECTOR, _SHIP_DD_CSS) if d.is_displayed()]
    if not dds:
        return False
    dd = dds[0]
    ctrl = dd.find_element(By.CSS_SELECTOR, "[class*='-control']")
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", ctrl)
    safe_click(driver, ctrl)

    # react-select renders its menu (possibly in a portal) with role=option rows
    end = time.time() + 6
    opts = []
    while time.time() < end:
        seen, opts = set(), []
        for o in driver.find_elements(By.CSS_SELECTOR, "[role='option'], [id^='react-select-'][id*='-option-']"):
            try:
                if o.is_displayed() and o.id not in seen:
                    seen.add(o.id)
                    opts.append(o)
            except Exception:
                continue
        if opts:
            break
        time.sleep(0.25)
    if not opts:
        print("[WARN] Shipping Address dropdown opened but listed no options.")
        try:
            dd.find_element(By.CSS_SELECTOR, "input").send_keys(Keys.ESCAPE)
        except Exception:
            pass
        return False

    texts = [" ".join((o.text or "").split()) for o in opts]
    print(f"[INFO] Shipping Address options ({len(opts)}): {texts[:8]}")
    pick = None
    for key in prefer_keys:
        pick = next((o for o, t in zip(opts, texts) if key in t.lower()), None)
        if pick is not None:
            break
    if pick is None:
        print("[WARN] No 'Broberry Manufacturing' entry in the Shipping Address list — "
              "not guessing; the operator will be asked to pick one.")
        try:
            dd.find_element(By.CSS_SELECTOR, "input").send_keys(Keys.ESCAPE)
        except Exception:
            pass
        return False
    print(f"[INFO] Selecting Shipping Address: {' '.join((pick.text or '').split())!r}")
    safe_click(driver, pick)
    time.sleep(1.0)
    return True


def resolve_blocking_modals(driver) -> bool:
    """Clear the modals that can land on top of any checkout page:
      * 'Product Availability Issue' (back-orders) -> latest cancel date, Save
      * the legacy 'Apply Sales Programs' modal    -> Proceed (no program)
    Returns True if something was handled."""
    handled = False
    if handle_availability_cancel_date_popup(driver, timeout=0):
        handled = True
    if _sales_programs_modal_present(driver):
        handled = _dismiss_sales_programs_modal(driver, timeout=2) or handled
    return handled


def _dropship_button(driver):
    """The visible drop-ship Add or Edit button (never Remove)."""
    for b in driver.find_elements(By.CSS_SELECTOR, "span.btnDropShip"):
        try:
            if b.is_displayed() and (b.text or "").replace("●", "").strip() in ("Add", "Edit"):
                return b
        except StaleElementReferenceException:
            continue
    return None


def _checkout_ready(driver) -> bool:
    """On the checkout route with the drop-ship control showing."""
    return page_hash(driver) == HASH_CHECKOUT and _dropship_button(driver) is not None


def _shipment_count(driver) -> int:
    try:
        return int(driver.execute_script(
            "return [...document.querySelectorAll(\"[data-testid^='checkout-shipment-section-']\")]"
            ".filter(function(e){return e.offsetParent;}).length;") or 0)
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return 0


def _click_next_checkout_hop(driver, h: str) -> bool:
    """Click whatever moves one page closer to checkout from route h."""
    if h.startswith(HASH_CART_PREFIX):
        for css in ("[data-testid='overview-proceed-to-checkout-btn']",
                    "[data-testid='sales-programs-proceed-to-checkout-btn']"):
            for b in driver.find_elements(By.CSS_SELECTOR, css):
                try:
                    if b.is_displayed() and b.is_enabled():
                        safe_click(driver, b)
                        return True
                except StaleElementReferenceException:
                    continue
        b = _react_button(driver, "Proceed to Checkout")
        if b is not None:
            safe_click(driver, b)
            return True
        return False
    # The order page: Dojo's own Proceed button.
    for b in driver.find_elements(By.CSS_SELECTOR, "span.proceedBtn"):
        try:
            if b.is_displayed():
                safe_click(driver, b)
                return True
        except StaleElementReferenceException:
            continue
    return False


def proceed_to_checkout_flow(driver, timeout: int = 150):
    """order -> cart -> sales programs -> checkout, driven by the page route.

    The old version clicked 'Proceed to Checkout' a few times and returned as
    soon as it glimpsed the Drop Ship button.  Caught live 2026-12-01: on a
    back-ordered item the availability modal was answered AFTER that glimpse,
    and saving it bounced the page back to Sales Programs — the script carried
    on believing it was at checkout, then hung 90s and killed the run.

    Here every pass re-reads where the page actually is, clears any modal,
    takes one hop, and only returns once checkout has stayed put (no modal,
    Drop Ship control showing) for a moment."""
    end = time.time() + timeout
    last_click = 0.0
    last_hash = None
    settle_since = None
    address_attempts = 0
    asked_human = False
    while time.time() < end:
        if resolve_blocking_modals(driver):
            settle_since = None
            last_click = time.time() - 1.0      # let the page react before the next hop
            continue
        h = page_hash(driver)
        if h != last_hash:
            print(f"[INFO] Checkout navigation: now at {h or '(no route)'}")
            last_hash = h
            settle_since = None

        if h == HASH_CHECKOUT:
            if _dropship_button(driver) is not None:
                # The availability modal can arrive ~1.5s after the page does.
                if settle_since is None:
                    settle_since = time.time()
                elif time.time() - settle_since >= 1.6:
                    return
                time.sleep(0.3)
                continue
            settle_since = None
            if _shipping_address_unselected(driver):
                if address_attempts < 2:
                    address_attempts += 1
                    print("[INFO] Checkout reached with no Shipping Address selected — the Drop Ship "
                          "button stays hidden until one is. Selecting Broberry Manufacturing...")
                    if not _select_shipping_address(driver):
                        address_attempts = 2
                    continue
                if not asked_human:
                    asked_human = True
                    res = need_human(driver, "shipping_address", [
                        "The 'Drop Ship' button is not showing on the Ariat checkout page.",
                        "In the browser, pick an entry in the 'Shipping Address' dropdown so the",
                        "'Drop Ship' button appears, then click 'Verification Complete' in the TSG app",
                        "(running standalone: press Enter).",
                    ], condition=lambda: _checkout_ready(driver))
                    if res == "eof":
                        raise RuntimeError("No Shipping Address is selected at checkout and nobody "
                                           "was available to pick one.")
                    end = max(end, time.time() + 30)
                    continue
            time.sleep(0.4)
            continue

        settle_since = None
        if not h.startswith("#builder"):
            raise RuntimeError(f"Left the order builder while heading to checkout (now at {h!r}).")
        if time.time() - last_click >= 2.5:
            if _click_next_checkout_hop(driver, h):
                last_click = time.time()
        time.sleep(0.4)

    debug_dump(driver, "checkout_not_reached")
    raise TimeoutException(
        f"Could not reach the checkout page within {timeout}s (stuck at {page_hash(driver)!r}).")



_DROPSHIP_DLG_CSS = ".dijitDialog.modalDropShip"
_CONFIRM_ADDR_CSS = ".ReactModal__Content[aria-label='Confirm Address']"


def format_zip(raw: str) -> str:
    """'275919260' -> '27591-9260'; a 5-digit ZIP is returned unchanged."""
    s = coerce_str(raw)
    digits = re.sub(r"\D", "", s)
    if len(digits) == 8:                # ZIP+4 whose leading zero was lost upstream
        digits = digits.zfill(9)
    if len(digits) == 9:
        return f"{digits[:5]}-{digits[5:]}"
    if len(digits) == 5:
        return digits
    if len(digits) in (3, 4):           # 5-digit ZIP whose leading zero was lost upstream
        return digits.zfill(5)
    return s


def _norm(v) -> str:
    return " ".join(str(v or "").split()).lower()


def _dropship_dialog(driver):
    """The drop-ship address form that is actually on screen (Dojo keeps the
    previous orders' copies hidden in the page), or None."""
    for dlg in driver.find_elements(By.CSS_SELECTOR, _DROPSHIP_DLG_CSS):
        try:
            if dlg.is_displayed():
                return dlg
        except StaleElementReferenceException:
            continue
    return None


def _dropship_form_values(driver, dlg) -> dict:
    """The form exactly as Dojo will submit it (dijit.form.Form 'value')."""
    try:
        return driver.execute_script("""
            var dlg = arguments[0];
            if (!window.dijit || !dijit.registry) return null;
            var inp = dlg.querySelector("input[name='address1']");
            if (!inp) return null;
            var node = inp.closest('form');
            var w = node ? dijit.registry.byNode(node) : null;
            if (w && w.get) { try { return w.get('value'); } catch (e) {} }
            var out = {};
            dlg.querySelectorAll('input[name]').forEach(function(i){
                var ww = dijit.registry.getEnclosingWidget(i);
                out[i.name] = (ww && ww.get) ? ww.get('value') : i.value;
            });
            return out;
        """, dlg) or {}
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return {}


def _type_dojo_text(driver, inp, value: str) -> None:
    """Type into a Dojo text box and COMMIT it — Tab moves focus on, which is
    what pushes the value into the form (see _blur_active)."""
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", inp)
    try:
        inp.click()
    except (ElementClickInterceptedException, ElementNotInteractableException):
        driver.execute_script("arguments[0].focus();", inp)
    inp.send_keys(Keys.CONTROL, "a")
    inp.send_keys(Keys.DELETE)
    if value:
        inp.send_keys(value)
    inp.send_keys(Keys.TAB)


def _fill_dropship_form(driver, dlg, addr: dict, po_number: str = "") -> dict:
    """Enter every field, then read the form back and require it to match."""
    want = {
        "name": addr["name_line"],
        "address1": addr["street"],
        "address2": "",
        "city": addr["city"],
        "zip": format_zip(addr["zip"]),
    }
    for name, value in want.items():
        field = None
        for e in dlg.find_elements(By.CSS_SELECTOR, f"input[name='{name}']"):
            if e.is_displayed():
                field = e
                break
        if field is None:
            if name == "address2":
                continue
            raise RuntimeError(f"The drop-ship form has no visible '{name}' field.")
        _type_dojo_text(driver, field, value)

    state_ab = addr["state_abbr"]
    if state_ab not in US_STATE_ABBR_TO_NAME:
        raise tc.OrderAbort(
            f"State '{state_ab}' in the address CSV for PO {po_number} is not a US state Ariat "
            "ships to (domestic only, no APO/FPO). Fix the CSV or place this order by hand.")
    # Set the state through Dojo's own widget API (dijit.form.Select
    # .set('value','KY')) — opening the dropdown by clicking is unreliable.
    set_ok = driver.execute_script("""
        var dlg = arguments[0], val = arguments[1];
        if (!window.dijit || !dijit.registry) return false;
        var node = [...dlg.querySelectorAll('span.dijitSelect.state')].filter(function(x){return x.offsetParent;})[0];
        if (!node) return false;
        var w = dijit.registry.getEnclosingWidget(node);
        if (!w || !w.set) return false;
        w.set('value', val);
        return !!(w.get && String(w.get('value')) === val);
    """, dlg, state_ab)
    if set_ok:
        print(f"[INFO] State set via widget API: {state_ab} ({US_STATE_ABBR_TO_NAME[state_ab]})")
    else:
        print("[WARN] Widget API could not set the state — falling back to dropdown clicks.")
        st = _find_displayed(driver, By.CSS_SELECTOR, "span.dijitSelect.state",
                             timeout=WAIT_MED, context="(state dropdown)")
        safe_click(driver, st)
        item = _find_displayed(
            driver, By.XPATH,
            "//td[contains(@class,'dijitMenuItemLabel') and normalize-space()="
            f"'{US_STATE_ABBR_TO_NAME[state_ab]}']",
            timeout=WAIT_MED, context=f"(state menu item '{US_STATE_ABBR_TO_NAME[state_ab]}')")
        safe_click(driver, item)
        time.sleep(0.4)

    # Read the form back the way Dojo will submit it.
    model = _dropship_form_values(driver, dlg)
    bad = []
    notes = []
    for key, value in want.items():
        if key not in model:
            # A field the form does not report cannot be verified — that is a
            # failure, not a pass (address2 is optional on the form).
            if key != "address2":
                bad.append(f"{key}: the form did not report this field")
            continue
        got, exp = _norm(model.get(key)), _norm(value)
        if got == exp:
            continue
        # The site caps some fields (name line).  A clean truncation is saved,
        # but a person must see it before the order goes out.
        if key in ("name", "address1") and got and exp.startswith(got) and len(got) >= 12:
            print(f"[WARN] The site shortened the {key} field to {len(got)} characters: {model.get(key)!r}")
            notes.append(f"the site shortened the {'name' if key == 'name' else 'street'} line to "
                         f"{model.get(key)!r}")
            continue
        bad.append(f"{key}: wanted {value!r}, form holds {model.get(key)!r}")
    model["_warnings"] = notes
    if _norm(model.get("state")) != _norm(state_ab):
        bad.append(f"state: wanted {state_ab!r}, form holds {model.get('state')!r}")
    if bad:
        raise RuntimeError("The drop-ship form did not take the address — " + "; ".join(bad))
    print(f"[INFO] Drop-ship form verified: {model.get('name')} | {model.get('address1')} | "
          f"{model.get('city')}, {model.get('state')} {model.get('zip')}")
    return model


# Things about the address a reviewer must see, collected while the form is
# being handled and merged into the order's warnings (cleared per order).
_ADDRESS_NOTES = []


def _accept_suggested_address(driver) -> None:
    """'Confirm Address' modal: keep the Suggested Address (policy) and continue."""
    modal = _find_displayed(driver, By.CSS_SELECTOR, _CONFIRM_ADDR_CSS,
                            timeout=WAIT_SHORT, context="(Confirm Address modal)")
    try:
        text = " | ".join(ln.strip() for ln in (modal.text or "").splitlines() if ln.strip())
        print(f"[INFO] Confirm Address popup: {text[:320]}")
    except StaleElementReferenceException:
        pass
    # The radios are styled opacity:0, so Selenium reports them "not displayed"
    # — the old element_to_be_clickable wait burned 5s here on every order.
    picked = driver.execute_script("""
        var m = arguments[0];
        var r = m.querySelector("input[name='selectedAddress'][value='addressFromSmarty']");
        if (!r) return 'missing';
        if (!r.checked) { (r.closest('label') || r).click(); }
        if (!r.checked) { r.click(); }
        return r.checked ? 'suggested' : 'unchecked';
    """, modal)
    if picked == "suggested":
        print("[INFO] 'Suggested Address' is selected.")
    else:
        print(f"[WARN] Could not confirm the 'Suggested Address' option ({picked}) — "
              "using the popup's current selection.")
        _ADDRESS_NOTES.append("the 'Suggested Address' option could not be confirmed in Ariat's address "
                              "popup — check the saved address")
    btn = None
    for b in modal.find_elements(By.XPATH, ".//button[contains(normalize-space(.), 'Use Selected Address')]"):
        if b.is_displayed():
            btn = b
            break
    if btn is None:
        raise RuntimeError("The Confirm Address popup has no 'Use Selected Address' button.")
    safe_click(driver, btn)
    if not _wait_none_displayed(driver, By.CSS_SELECTOR, _CONFIRM_ADDR_CSS, timeout=WAIT_MED):
        raise RuntimeError("The Confirm Address popup did not close.")
    print("[INFO] Address confirmation popup closed.")


def _dropship_display_text(driver) -> str:
    """The drop-ship address the checkout page is SHOWING as saved ('' if none)."""
    try:
        return driver.execute_script("""
            var box = [...document.querySelectorAll('.dropShipDisplay')].filter(function(e){ return e.offsetParent; })[0];
            if (!box) return '';
            var edit = box.querySelector("[data-testid='checkout-drop-ship-edit-btn']");
            var hasEdit = !!(edit && (edit.offsetParent || edit.getClientRects().length));
            if (!hasEdit) return '';
            var info = box.querySelector('.dropShipInfo');
            var text = info ? (info.innerText || '') : '';
            if (!text.trim()) {
                text = (box.innerText || '').split('\\n').filter(function(l){
                    l = l.replace(/\\u25cf/g, '').trim();
                    return l && !/^(Drop Ship Address|Add|Edit|Remove)$/i.test(l); }).join('\\n');
            }
            return text.trim();
        """) or ""
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return ""


def _compare_address(display: str, addr: dict, strict: bool = False):
    """Compare what the page shows with the PO's address.

    Returns (problems, warnings): a problem means the order must not be
    submitted; a warning is something the reviewer must see first (an order
    with a warning is never auto-submitted).

    The ZIP that counts is the one printed right after the state
    ('…, GA 30215'): a 5-digit house, store or PO-box number is not a ZIP, and
    'CO' inside 'WIDGET CO' is not the state.  strict=True is for an address
    saved exactly as entered — nothing had a reason to change its ZIP or street
    number, so a difference is a problem; otherwise (Ariat's address check
    rewrote it) the same difference is a warning."""
    shown = " ".join(display.upper().split())
    problems, warnings = [], []
    want_zip5 = re.sub(r"\D", "", addr.get("zip", ""))[:5]
    st = (addr.get("state_abbr", "") or "").upper()
    if st:
        pair = re.search(r"\b" + re.escape(st) + r"\b[\s,.]+(\d{5})(?:-\d{4})?(?!\d)", shown)
        if not pair:
            if re.search(r"\b" + re.escape(st) + r"\b", shown):
                problems.append(f"the saved address shows no ZIP code after the state {st}")
            else:
                problems.append(f"state {st} is not on the saved address")
        elif want_zip5 and pair.group(1) != want_zip5:
            (problems if strict else warnings).append(
                f"ZIP differs from the PO (PO says {want_zip5}, saved address has {pair.group(1)})")
    elif not re.search(r"(?<!\d)\d{5}(?:-\d{4})?(?!\d)", shown):
        problems.append("the saved address has no ZIP code")
    if not want_zip5:
        warnings.append("the PO's address has no ZIP code")
    num = re.match(r"\s*(\d+)", addr.get("street", ""))
    if num and not re.search(r"(?<!\d)" + num.group(1) + r"(?!\d)", shown):
        (problems if strict else warnings).append(
            f"street number {num.group(1)} is not in the saved address")
    first = (addr.get("name_line", "").upper().split() or [""])[0]
    if first and first not in shown:
        warnings.append("the recipient name differs from the PO")
    return problems, warnings


def _cancel_dropship_form(driver) -> None:
    dlg = _dropship_dialog(driver)
    if dlg is not None:
        try:
            click_dijit_button(driver, "Cancel", scope=dlg, timeout=2)
            _wait_none_displayed(driver, By.CSS_SELECTOR, _DROPSHIP_DLG_CSS, timeout=WAIT_SHORT)
        except Exception as e:
            if tc.is_browser_dead(e):
                raise
            print(f"[WARN] Could not cancel the drop-ship form: {_short_err(e)}")


def fill_drop_ship_address(driver, po_number: str, addr: dict = None) -> dict:
    """Open the drop-ship form, enter the address, save it and PROVE the
    checkout page now shows it.

    Returns {'display': <address as saved>, 'validated': bool, 'warnings': [...]}.
    'validated' is False when Ariat could not match the address and it was
    saved exactly as entered — the reviewer should look at those."""
    if addr is None:
        addr = load_shipto_from_po_csv(po_number)
    info = {"display": "", "validated": True, "warnings": []}
    del _ADDRESS_NOTES[:]

    resolve_blocking_modals(driver)
    dlg = _dropship_dialog(driver)
    if dlg is None:
        btn = tc.wait_until(lambda: _dropship_button(driver), timeout=WAIT_MED,
                            desc="the drop-ship Add/Edit button")
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
        safe_click(driver, btn)
        dlg = tc.wait_until(lambda: _dropship_dialog(driver), timeout=WAIT_MED,
                            desc="the drop-ship address form")
    tc.wait_until(lambda: any(e.is_displayed() for e in
                              dlg.find_elements(By.CSS_SELECTOR, "input[name='address1']")),
                  timeout=WAIT_SHORT, desc="the drop-ship form fields")
    time.sleep(0.4)     # dialog fade-in

    model = _fill_dropship_form(driver, dlg, addr, po_number)
    info["warnings"] += list(model.get("_warnings", []))
    click_dijit_button(driver, "Save", scope=dlg, timeout=WAIT_SHORT)

    # After Save, whichever comes first:
    #   (a) React 'Confirm Address' popup      -> keep the suggested address
    #   (b) back-order availability modal      -> latest date, Save
    #   (c) 'could not find a match' warning   -> Save again = keep as entered
    #   (d) the form simply closes             -> accepted as-is
    second_save_at = None
    end = time.time() + WAIT_LONG
    closed = False
    while time.time() < end:
        if _any_displayed(driver, By.CSS_SELECTOR, _CONFIRM_ADDR_CSS):
            _accept_suggested_address(driver)
            continue
        if handle_availability_cancel_date_popup(driver, timeout=0):
            continue
        cur = _dropship_dialog(driver)
        if cur is None:
            closed = True
            break
        try:
            text = (cur.text or "").lower()
        except StaleElementReferenceException:
            time.sleep(0.2)
            continue
        if "could not find a match" in text:
            if second_save_at is None:
                print("[WARN] Ariat could not match this address — confirming it exactly as entered.")
                info["validated"] = False
                info["warnings"].append("Ariat could not verify this address; it was saved exactly as entered")
                held = _dropship_form_values(driver, cur)
                print(f"[INFO] Address being confirmed as entered: {held}")
                click_dijit_button(driver, "Save", scope=cur, timeout=WAIT_SHORT)
                second_save_at = time.time()
                time.sleep(0.8)
                continue
            if time.time() - second_save_at > 25:
                break
        time.sleep(0.3)
    if not closed:
        debug_dump(driver, "dropship_form_stuck")
        stuck = _dropship_dialog(driver)
        said = " ".join((stuck.text or "").split())[:240] if stuck is not None else ""
        raise RuntimeError("The drop-ship address form did not close after Save. It says: " + said)

    _wait_none_displayed(driver, By.CSS_SELECTOR, _DROPSHIP_DLG_CSS, timeout=WAIT_SHORT)
    # Changing the ship-to makes Ariat recompute availability; the cancel-date
    # modal can land a beat later.
    handle_availability_cancel_date_popup(driver, timeout=1)

    display = tc.wait_until(lambda: _dropship_display_text(driver), timeout=WAIT_SHORT,
                            desc="the saved drop-ship address to show on the checkout page")
    info["display"] = display
    # Saved exactly as entered (Ariat could not verify it)?  Then the page must
    # show exactly our ZIP and street number — nothing had a reason to change them.
    problems, warnings = _compare_address(display, addr, strict=not info["validated"])
    info["warnings"] += warnings + list(_ADDRESS_NOTES)
    one_line = " | ".join(ln.strip() for ln in display.splitlines() if ln.strip())
    if problems:
        debug_dump(driver, "dropship_address_wrong")
        raise RuntimeError("The drop-ship address saved on the page is wrong — "
                           + "; ".join(problems) + f". Page shows: {one_line}")
    print(f"[INFO] Drop-ship address saved and verified on the page: {one_line}")
    for w in info["warnings"]:
        print(f"[WARN] Address note: {w}")
    return info

_PO_INPUT_CSS = "[data-testid='checkout-po-number-input']"


def _po_input(driver):
    """The visible PO# field.  (After the first order a stale hidden copy
    lingers, and the dijit id suffix changes per render — never match on it.)"""
    for by, sel in ((By.CSS_SELECTOR, _PO_INPUT_CSS),
                    (By.XPATH, "//input[contains(@id,'poNumber') and @type='text']")):
        for e in driver.find_elements(by, sel):
            try:
                if e.is_displayed():
                    return e
            except StaleElementReferenceException:
                continue
    return None


def po_field_value(driver) -> str:
    try:
        el = _po_input(driver)
        return (el.get_attribute("value") or "").strip() if el is not None else ""
    except StaleElementReferenceException:
        return ""


def place_order_enabled(driver) -> bool:
    """True when the site itself considers the order submittable (its Place
    Order button is enabled — it stays disabled until every required field,
    the PO# included, has been committed)."""
    try:
        return bool(driver.execute_script("""
            if (!window.dijit || !dijit.registry) return false;
            var w = dijit.registry.byId('finalSubmitButton');
            if (!w || !w.domNode || !w.domNode.offsetParent) return false;
            return !w.get('disabled');
        """))
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return False


def fill_po_number_field(driver, po_number: str):
    """Type the PO#, commit it (Tab) and confirm the field kept it."""
    po = coerce_str(po_number)
    inp = tc.wait_until(lambda: _po_input(driver), timeout=WAIT_MED, desc="the PO# field")
    _type_dojo_text(driver, inp, po)
    tc.wait_until(lambda: po_field_value(driver) == po, timeout=5,
                  desc="the PO# field to hold the PO number")



def _order_confirm_dialog(driver):
    """The visible 'submit this order?' dialog: a Dojo dialog with a Submit
    button.  (The drop-ship form shares its 'modal-confirm' class, so the old
    class-only lookup could bind to the wrong dialog.)"""
    for dlg in _visible_dijit_dialogs(driver):
        try:
            cls = dlg.get_attribute("class") or ""
            if "modalDropShip" in cls or "submitOkModal" in cls:
                continue
            if dlg.find_elements(
                    By.XPATH, ".//span[contains(@class,'dijitButtonText') and normalize-space()='Submit']"):
                return dlg
        except StaleElementReferenceException:
            continue
    return None


def _success_dialog(driver):
    """The visible 'Order NNNN submitted' popup, or None."""
    for dlg in driver.find_elements(By.CSS_SELECTOR, ".dijitDialog.submitOkModal"):
        try:
            if dlg.is_displayed():
                return dlg
        except StaleElementReferenceException:
            continue
    return None


_SUBMITTED_RE = re.compile(r"Order\s+(\d+)\s+submitted", re.IGNORECASE)


def _success_popup_text(dlg, wait: float = 0.0) -> str:
    """The popup's message ('' while it has not rendered yet)."""
    text = ""
    end = time.time() + wait
    while True:
        try:
            parts = dlg.find_elements(
                By.CSS_SELECTOR, ".submitOkModalContents p[data-dojo-attach-point='description']")
            for p in (parts or [dlg]):
                text = (p.text or "").strip()
                if text:
                    break
        except StaleElementReferenceException:
            return ""
        if text or time.time() >= end:
            return text
        time.sleep(0.3)


def _read_success_dialog(driver, dlg) -> str:
    """Vendor order id from the success popup ('' if the popup does not say
    'Order NNNN submitted' — the popup's CSS class alone proves nothing)."""
    text = _success_popup_text(dlg, wait=10)
    if not text:
        dlg2 = _success_dialog(driver)
        text = _success_popup_text(dlg2, wait=3) if dlg2 is not None else ""
    print(f"[INFO] Success message: {text}")
    m = _SUBMITTED_RE.search(text)
    return m.group(1) if m else ""


def _recorded_for_other_po(order_id: str, po: str) -> str:
    """The PO this Ariat order number is already recorded for ('' if none) — a
    popup showing a number we already hold belongs to an EARLIER order."""
    if not order_id:
        return ""
    mine = f"{coerce_str(po)}|ariat"
    for key, entry in tsg_runlog.load_ledger(WORKSPACE_DIR).items():
        if key.endswith("|ariat") and key != mine and str(entry.get("order_id") or "") == order_id:
            return key.split("|", 1)[0]
    return ""


def _submitted_popup_order_id(driver, po: str) -> str:
    """Order number from a visible popup that SAYS this order was submitted
    ('' otherwise).  Used to notice an order placed by hand during review."""
    try:
        dlg = _success_dialog(driver)
        if dlg is None:
            return ""
        m = _SUBMITTED_RE.search(_success_popup_text(dlg))
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return ""
    if not m or _recorded_for_other_po(m.group(1), po):
        return ""
    return m.group(1)


def _close_success_dialog(driver) -> None:
    dlg = _success_dialog(driver)
    if dlg is None:
        return
    try:
        said = " ".join(_success_popup_text(dlg).split())
        if said:
            print(f"[INFO] Closing the popup that says: {said[:160]}")
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
    try:
        click_dijit_button(driver, "Okay", scope=dlg, timeout=5)
        print("[INFO] Clicked 'Okay' to close the success popup.")
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        print(f"[WARN] Could not click 'Okay' on the success popup: {_short_err(e)}")
    if not _wait_none_displayed(driver, By.CSS_SELECTOR, ".dijitDialog.submitOkModal", timeout=WAIT_MED):
        print("[WARN] Success popup still visible — the next order will close it.")


def _visible_alert_text(driver) -> str:
    """Text of any Dojo alert dialog on screen (used to explain a failed submit)."""
    out = []
    for dlg in _visible_dijit_dialogs(driver):
        try:
            cls = dlg.get_attribute("class") or ""
            if "modalDropShip" in cls or "submitOkModal" in cls:
                continue
            out.append(" ".join((dlg.text or "").split())[:240])
        except StaleElementReferenceException:
            continue
    return " || ".join(t for t in out if t)


def draft_order_number(driver) -> str:
    """The order number Ariat shows in the header for the working draft
    ('Elastic Order • 10939686').  Recorded with an unconfirmed submit so the
    order can be looked up on the site."""
    try:
        txt = driver.execute_script("return (document.body.innerText || '').slice(0, 400)") or ""
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return ""
    m = re.search(r"Elastic Order\s*[•·]\s*(\d{6,})", txt)
    return m.group(1) if m else ""


def submit_order(driver, po_number: str) -> str:
    """Place Order -> confirm -> success popup.  Returns the vendor order id
    ('' if the success popup showed but its number could not be read).

    Raises RuntimeError while the order is provably NOT submitted (the
    confirmation dialog never opened / its Submit was never clicked) — safe to
    fix and retry.  Raises tc.SubmitUncertain once the confirming click has
    gone out without a success popup — that is never retried automatically.

    The old flow logged a warning when the confirmation dialog did not appear,
    waited 90s for a success popup that could not come, and then recorded the
    order as UNCONFIRMED — so an order that was never sent was skipped on
    every later run."""
    draft_no = draft_order_number(driver)
    # A popup left over from an earlier order must never be read as this one's.
    if _success_dialog(driver) is not None:
        _close_success_dialog(driver)
        if _success_dialog(driver) is not None:
            raise RuntimeError("An earlier order's success popup is still open and will not close — "
                               "the order was NOT submitted.")

    # 1) Place Order -> confirmation dialog.  On this site Place Order only OPENS
    #    the dialog; the order is sent by the dialog's Submit.
    dlg = None
    for attempt in (1, 2, 3):
        btn = _find_displayed(driver, By.CSS_SELECTOR, "*[widgetid='finalSubmitButton']",
                              timeout=WAIT_MED, context="(Place Order button)")
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
        time.sleep(0.3)
        safe_click(driver, btn)
        print("[INFO] 'Place Order' clicked — waiting for the confirmation dialog...")
        try:
            dlg = tc.wait_until(lambda: _order_confirm_dialog(driver), timeout=15,
                                desc="the order confirmation dialog")
            break
        except TimeoutException:
            print(f"[WARN] No confirmation dialog after Place Order (attempt {attempt}/3).")
            offered_before = {n: list(ds) for n, ds in _BACKORDER_OFFER.items()}
            resolve_blocking_modals(driver)     # a back order without the opt-in raises BackOrderHeld here
            if _BACKORDER_OFFER != offered_before:
                # Opt-in on, but the reviewer approved an order that was not a
                # back order then (or offered other dates).  Nothing was sent.
                raise RuntimeError("Ariat turned this order into a back order at Place Order — "
                                   "the order was NOT submitted; it goes back through review.")
            # Click again ONLY while it is provable that nothing happened: same
            # page, no popup of any kind, the button still there and enabled.
            # Anything else may mean the site took the order without a confirm
            # step — never click again or retry on a guess.
            if (_success_dialog(driver) is not None or page_hash(driver) != HASH_CHECKOUT
                    or not place_order_enabled(driver)):
                tsg_runlog.record_submitting(WORKSPACE_DIR, po_number, "ariat")
                debug_dump(driver, "place_order_no_dialog")
                raise tc.SubmitUncertain(
                    "Place Order was clicked, no confirmation dialog appeared and the page changed "
                    f"(now at {page_hash(driver) or 'no route'})"
                    + (f"; draft/order no. shown before: {draft_no}" if draft_no else ""))
    if dlg is None:
        debug_dump(driver, "no_confirm_dialog")
        raise RuntimeError("Place Order never opened the confirmation dialog (the page did not change) — "
                           "the order was NOT submitted.")

    # 2) Point of no return.  Find the button first, so "no Submit button" can
    #    never be mistaken for "the click may have gone out".
    time.sleep(0.5)     # let the dialog finish rendering
    try:
        submit_btn = _visible_dijit_button(dlg, "Submit", timeout=WAIT_SHORT)
    except TimeoutException:
        raise RuntimeError("The confirmation dialog has no Submit button — the order was NOT submitted.")
    # Checkpoint FIRST: if the run dies between this click and the success
    # popup, the next run must not place the order again.
    if not tsg_runlog.record_submitting(WORKSPACE_DIR, po_number, "ariat"):
        raise RuntimeError("The placed-orders record could not be written, so the order was NOT "
                           "submitted (close anything that has placed_orders.json open).")
    try:
        try:
            _click_dijit_node(driver, submit_btn)
        except StaleElementReferenceException:
            # The dialog re-rendered before the click went out — nothing was clicked.
            dlg = _order_confirm_dialog(driver)
            submit_btn = _visible_dijit_button(dlg, "Submit", timeout=3) if dlg is not None else None
            if submit_btn is None:
                raise TimeoutException("the confirmation dialog went away")
            _click_dijit_node(driver, submit_btn)
    except (StaleElementReferenceException, TimeoutException) as e:
        if tc.is_browser_dead(e) or "renderer" in str(e).lower() or "timed out receiving" in str(e).lower():
            raise tc.SubmitUncertain(f"the Submit click may not have completed: {_short_err(e)}")
        tsg_runlog.clear_entry(WORKSPACE_DIR, po_number, "ariat")
        raise RuntimeError("Could not click Submit in the confirmation dialog — the order was "
                           f"NOT submitted: {_short_err(e)}")
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        # Any other failure may have happened AFTER the click reached the page.
        raise tc.SubmitUncertain(f"the Submit click may not have completed: {_short_err(e)}")
    print("[INFO] Clicked 'Submit' in the confirmation dialog.")

    # 3) Proof.  The popup must SAY the order was submitted, with a number that
    #    is not already another order's.
    try:
        ok = tc.wait_until(lambda: _success_dialog(driver), timeout=120,
                           desc="the 'order submitted' popup")
    except TimeoutException:
        debug_dump(driver, "no_success_popup")
        said = _visible_alert_text(driver)
        raise tc.SubmitUncertain(
            "Submit was clicked but no success popup appeared"
            + (f" (draft/order no. shown before submitting: {draft_no})" if draft_no else "")
            + (f"; the site says: {said}" if said else ""))
    order_id = _read_success_dialog(driver, ok)
    if not order_id:
        debug_dump(driver, "success_popup_unreadable")
        said = " ".join(_success_popup_text(_success_dialog(driver) or ok).split())
        raise tc.SubmitUncertain(
            "a popup appeared after Submit but it does not say the order was submitted"
            + (f" (it says: {said[:160]})" if said else "")
            + (f"; draft/order no. shown before submitting: {draft_no}" if draft_no else ""))
    other = _recorded_for_other_po(order_id, po_number)
    if other:
        raise tc.SubmitUncertain(f"the popup shows order {order_id}, which is already recorded for PO {other}")
    try:
        _close_success_dialog(driver)
    except Exception as e:      # the number is already in hand — never lose it over the Okay click
        print(f"[WARN] Could not close the success popup ({_short_err(e)}); the order number was read.")
    return order_id


def js_text(driver, css: str) -> str:
    """Trimmed text (or input value) of the first VISIBLE element matching css."""
    try:
        return driver.execute_script("""
            var e = [...document.querySelectorAll(arguments[0])].filter(function(x){ return x.offsetParent; })[0];
            if (!e) return '';
            return ((e.tagName === 'INPUT' ? e.value : e.innerText) || '').replace(/\\s+/g, ' ').trim();
        """, css) or ""
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return ""


def checkout_snapshot(driver) -> dict:
    """What the checkout page says right now — for the review summary."""
    try:
        data = driver.execute_script("""
            function txt(sel){
                var e = [...document.querySelectorAll(sel)].filter(function(x){ return x.offsetParent; })[0];
                if (!e) return '';
                return ((e.tagName === 'INPUT' ? e.value : e.innerText) || '').replace(/\\s+/g, ' ').trim();
            }
            return {
                route: location.hash,
                units: txt("[data-testid^='checkout-shipment-units-']"),
                cart_total: txt("[data-testid^='checkout-shipment-cart-total-']"),
                total: txt("[data-testid^='checkout-shipment-total-']"),
                po: txt("[data-testid='checkout-po-number-input']"),
                start_ship: txt("[data-testid='checkout-start-ship-date-input']"),
                cancel_date: txt("[data-testid='checkout-cancel-date-input']"),
                ship_via: txt("[data-testid='checkout-ship-via-dropdown']")
            };
        """) or {}
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        data = {}
    data["drop_ship"] = " | ".join(
        ln.strip() for ln in _dropship_display_text(driver).splitlines() if ln.strip())
    # Totals hidden behind 'Fetch totals'?  Fall back to the header cart badge
    # ('5 Units / $152.50 / $299.75 Total').
    if not data.get("units") or not data.get("total"):
        badge = js_text(driver, "[data-testid='nav-cart-btn']")
        m = re.search(r"(\d+)\s*Units\s*/\s*(\$[\d,.]+)", badge)
        if m:
            data.setdefault("units", "")
            data["units"] = data["units"] or m.group(1)
            data["total"] = data.get("total") or m.group(2)
    return data


def pre_submit_verify(driver, po_number: str, expected_units: int, addr: dict,
                      strict_address: bool = False) -> None:
    """Everything that must be true the instant before Place Order.  Raises
    RuntimeError naming the first thing that is off.  strict_address: the
    address was saved as entered, so ZIP and street number must match exactly."""
    resolve_blocking_modals(driver)
    h = page_hash(driver)
    if h != HASH_CHECKOUT:
        raise RuntimeError(f"the page is not on checkout any more (it is at {h or 'no route'})")
    if _dropship_dialog(driver) is not None:
        raise RuntimeError("the drop-ship address form is open")
    shipments = _shipment_count(driver)
    if shipments > 1:
        raise RuntimeError(f"the order has {shipments} shipments (this script fills in one)")
    try:
        tc.wait_until(lambda: ariat_cart_units(driver) == expected_units, timeout=8,
                      desc="the cart to match the upload file")
    except TimeoutException:
        raise RuntimeError(f"the cart shows {ariat_cart_units(driver)} unit(s) but the upload "
                           f"file has {expected_units}")
    display = _dropship_display_text(driver)
    if not display:
        raise RuntimeError("no drop-ship address is saved on the checkout page")
    problems, _ = _compare_address(display, addr, strict=strict_address)
    if problems:
        raise RuntimeError("drop-ship address: " + "; ".join(problems))
    po = coerce_str(po_number)
    held = po_field_value(driver)
    if held != po:
        raise RuntimeError(f"the PO# field holds {held!r} instead of {po!r}")
    if not place_order_enabled(driver):
        raise RuntimeError("the Place Order button is disabled — the site still wants something filled in")


def review_and_submit(driver, po_number: str, client_po: str, expected_units: int,
                      addr: dict, addr_info: dict):
    """The review pause and the submit.  Returns (status, order_id, detail)
    with status 'placed', 'skipped' or 'dry_run_ok'.

    The pause tolerates what people actually do during it:
      * placing the order by hand in the browser -> noticed, id recorded;
      * changing something so the order no longer checks out -> the prompt
        comes back saying exactly what is off, instead of a crash;
      * clicking Finalize early or twice -> ignored (see tc.StdinGate)."""
    po = coerce_str(po_number)
    first_pass = True
    while True:
        # Heal the one thing that is safe to heal silently: the PO field can
        # lose its value when the page re-renders.
        try:
            if (page_hash(driver) == HASH_CHECKOUT and _dropship_dialog(driver) is None
                    and _po_input(driver) is not None and po_field_value(driver) != po):
                print("[INFO] PO# field is not holding the PO — re-entering it.")
                fill_po_number_field(driver, po)
        except Exception as e:
            if tc.is_browser_dead(e):
                raise

        strict_address = not addr_info.get("validated", False)
        try:
            pre_submit_verify(driver, po, expected_units, addr, strict_address=strict_address)
            blocked = ""
        except Exception as e:
            _reraise_hold(e)
            if tc.is_browser_dead(e):
                raise
            blocked = _short_err(e)
        # Back-order guard: a popup answered by any route without the opt-in
        # (even one whose BackOrderHeld got swallowed) never reaches a submit.
        if _BACKORDER_OFFER and not _backorder_allowed():
            raise BackOrderHeld(backorder_hold_reason())

        if tc.DRY_RUN:
            if blocked:
                raise RuntimeError(f"not ready to submit: {blocked}")
            shot = tc.review_screenshot(driver, WORKSPACE_DIR, "ariat", po, _shipment_section(driver))
            snap = checkout_snapshot(driver)
            print(f"[DRY_RUN] PO {po}: every pre-submit check passed — {snap.get('units')} unit(s), "
                  f"total {snap.get('total')}, ship to {snap.get('drop_ship')}. Submit skipped.")
            if shot:
                print(f"[DRY_RUN] Review screenshot: {shot}")
            return ("dry_run_ok", "", "all checks passed; submit skipped (dry run)")

        snap = checkout_snapshot(driver)
        warnings = list(addr_info.get("warnings", []))
        backorder = backorder_warning()      # opt-in back order: never auto-submitted
        if backorder and backorder not in warnings:
            warnings.insert(0, backorder)
        summary = {
            "client_po": client_po,
            "expected_units": expected_units,
            "units": snap.get("units", ""),
            "total": snap.get("total", ""),
            "ship_to": snap.get("drop_ship", ""),
            "po_field": snap.get("po", ""),
            "cancel_date": snap.get("cancel_date", ""),
            "ship_via": snap.get("ship_via", ""),
            "lines": list(_REVIEW_LINES),
            "warnings": warnings,
            "blocked": blocked,
            "browser_mode": tc.BROWSER_MODE,
        }

        if tc.AUTO_SUBMIT and first_pass and not blocked and not warnings and not backorder:
            print(f"[AUTO_SUBMIT] PO {po}: every check passed — submitting without a review pause "
                  f"({snap.get('units')} unit(s), total {snap.get('total')}, ship to {snap.get('drop_ship')}).")
            decision, value = "submit", None
        else:
            if tc.AUTO_SUBMIT and first_pass:
                why = blocked or "; ".join(warnings)
                print(f"[AUTO_SUBMIT] PO {po} needs a person to look at it first: {why}")
            if blocked:
                print(f"[REVIEW_BLOCKED] PO {po} is not ready to submit: {blocked}.")
                print("[REVIEW_BLOCKED] Fix it in the browser and click Finalize again, or Skip this order.")
            summary["screenshot"] = tc.review_screenshot(
                driver, WORKSPACE_DIR, "ariat", po, _shipment_section(driver))
            print(f"[REVIEW] PO {po}: {snap.get('units')} unit(s) (file has {expected_units}), "
                  f"total {snap.get('total')}, ship to {snap.get('drop_ship')}, "
                  f"cancel date {snap.get('cancel_date')}")
            for w in warnings:
                print(f"[REVIEW] note: {w}")
            if backorder:
                summary["back_order"] = {"offered": {n: list(ds) for n, ds in _BACKORDER_OFFER.items()},
                                         "chosen": _latest_offered_iso()}
            # A popup still open from an EARLIER order must not be read as "this
            # one was just placed by hand".
            if _success_dialog(driver) is not None:
                _close_success_dialog(driver)
            was_hidden = tc.window_is_hidden(driver)
            if was_hidden:
                tc.show_window(driver)
            try:
                decision, value = tc.ask_review(
                    "ariat", po, summary,
                    condition=lambda: _submitted_popup_order_id(driver, po) or None)
            finally:
                if was_hidden:
                    tc.hide_window(driver)
        first_pass = False

        if decision == "condition":
            print(f"[INFO] PO {po} was submitted by hand in the browser (order {value}) — recording it.")
            tsg_runlog.record_submitting(WORKSPACE_DIR, po, "ariat")    # in case closing the popup fails
            try:
                _close_success_dialog(driver)
            except Exception as e:
                print(f"[WARN] Could not close the success popup ({_short_err(e)}); the order number was read.")
            return ("placed", value, "submitted by hand in the browser")
        if decision in ("skip", "eof"):
            # Placing the order by hand and clicking Okay before this script
            # looked would leave no popup to see — but a real submit also takes
            # the page off checkout.  Away from checkout, "skipped" is a guess.
            try:
                away = page_hash(driver) != HASH_CHECKOUT
            except Exception as e:
                if tc.is_browser_dead(e):
                    raise
                away = False
            if away:
                tsg_runlog.record_submitting(WORKSPACE_DIR, po, "ariat")
                raise tc.SubmitUncertain(
                    "the review ended with the page no longer on checkout — the order may have been "
                    "submitted by hand in the browser")
            if decision == "skip":
                return ("skipped", "", "skipped at review")
            return ("skipped", "", "nobody answered the review prompt (no input attached)")

        try:
            pre_submit_verify(driver, po, expected_units, addr, strict_address=strict_address)
        except Exception as e:
            _reraise_hold(e)
            if tc.is_browser_dead(e):
                raise
            print(f"[REVIEW_BLOCKED] Not submitting PO {po}: {_short_err(e)}.")
            continue        # back to the prompt, now showing what is off
        if _BACKORDER_OFFER and not _backorder_allowed():
            raise BackOrderHeld(backorder_hold_reason())
        if backorder_warning() != backorder:
            # The popup came up AFTER the reviewer looked: show it to them first.
            print(f"[REVIEW_BLOCKED] Not submitting PO {po}: Ariat turned it into a back order "
                  "after the review was shown — reviewing again.")
            continue
        order_id = submit_order(driver, po)
        return ("placed", order_id, backorder_warning())


def _shipment_section(driver):
    """The checkout's shipment panel (units, totals, ship-to, PO#) — the part
    worth showing a reviewer."""
    try:
        for e in driver.find_elements(By.CSS_SELECTOR, "[data-testid^='checkout-shipment-section-']"):
            if e.is_displayed():
                return e
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
    return None


def update_order_id_in_excel(excel_path: str, row_index: int, order_id: str):
    """
    Update the Order ID in column M (index 12) of the Excel file.
    If there's already a value in column M, append the new order ID with a space separator.
    
    Args:
        excel_path: Path to the Excel file
        row_index: The pandas DataFrame index (row number)
        order_id: The order ID to add
    """
    last_err = None
    for attempt in range(1, 4):
        try:
            print(f"[INFO] Updating Excel file with Order ID: {order_id} (attempt {attempt})")

            # Targeted openpyxl write: only touch the one column-M cell so the
            # rest of the workbook (values, fonts, date formatting) is preserved.
            # A full pandas read/to_excel round-trip would reset all formatting.
            wb = load_workbook(excel_path)
            ws = wb.active
            cell = ws.cell(row=row_index + 2, column=13)  # +2: header row, 1-based

            existing_value = coerce_str(cell.value)

            if str(order_id) in [t for t in re.split(r"[\s,;/]+", existing_value) if t]:
                print(f"[INFO] Order ID {order_id} is already in column M.")
                return True
            # Append or set the order ID
            if existing_value:
                new_value = f"{existing_value} {order_id}"
                print(f"[INFO] Appending to existing value: '{existing_value}' → '{new_value}'")
            else:
                new_value = order_id
                print(f"[INFO] Setting new Order ID: '{new_value}'")

            cell.value = new_value
            tsg_runlog.save_workbook(wb, excel_path)    # whole file or nothing — never half a workbook
            print(f"[SUCCESS] Excel file updated: {excel_path}")

            return True

        except Exception as e:
            # Most common cause: the workbook is open in Excel (PermissionError
            # on save).  Retry a couple of times, then record the ID in a
            # fallback file so a placed order's ID is never lost.
            last_err = e
            print(f"[ERROR] Failed to update Excel file (attempt {attempt}): {e}")
            time.sleep(2)

    try:
        fallback = os.path.join(WORKSPACE_DIR, "order_ids_fallback.txt")
        with open(fallback, "a", encoding="utf-8") as f:
            f.write(f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S}  row={row_index + 2}  order_id={order_id}\n")
        print(f"[WARN] Excel locked/unwritable — Order ID saved to {fallback}")
        print("[WARN] Close Processed_orders.xlsx in Excel and copy the ID into column M.")
    except Exception as e2:
        print(f"[ERROR] Could not write fallback order-id file either: {e2} (original error: {last_err})")
    return False


def recover_ariat(session, why: str = "") -> None:
    """Get back to a usable order builder after a failed attempt, whatever
    state the page was left in: closed/crashed browser -> new browser + login;
    expired session -> log in again; stray dialogs -> closed; anything else ->
    reload the site.  The next attempt's cart guard empties the cart."""
    if not session.alive():
        session.restart(why or "the browser window is gone")
        return
    driver = session.driver
    try:
        dismiss_overlays(driver)
        if _login_form_present(driver):
            print("[RECOVER] The Ariat session expired — signing in again.")
            login_and_land(driver, navigate=False)
            return
        if not _shell_is_ready(driver):
            enter_order_builder(driver, timeout=WAIT_LONG)
        return
    except Exception as e:
        if not session.alive():
            session.restart("the browser died during recovery")
            return
        print(f"[RECOVER] Soft recovery failed ({_short_err(e)}) — reloading the site.")
    try:
        login_and_land(driver, navigate=True)
    except Exception as e:
        print(f"[RECOVER] Reload did not help ({_short_err(e)}).")
        session.restart("page reload did not recover the session")


def prepare_order(driver, po_number: str, addr: dict, upload_path: str, expected_units: int) -> dict:
    """Everything up to 'ready for review'.  Each step is skipped if its result
    is already on the page, and must show its result before the next begins.
    Returns the address info used by the review."""
    po = coerce_str(po_number)
    _LAST_CANCEL_CHOICE.clear()
    _BACKORDER_OFFER.clear()
    _reload_if_stale(driver)
    dismiss_overlays(driver)
    if not _shell_is_ready(driver):
        print("[INFO] Order-builder shell not present — re-entering the order builder...")
        enter_order_builder(driver, timeout=WAIT_LONG)
        wait_ready(driver)
        time.sleep(1.0)

    # CART GUARD: every order starts from a discarded draft and its own import.
    # A cart that merely has the right NUMBER of units is never adopted — a
    # leftover from another order can have the same count (a failed order's
    # surviving lines, yesterday's unconfirmed draft), and the unit count is
    # the only thing the later checks compare.
    tc.run_step(driver, "start from an empty cart", lambda: ensure_fresh_ariat_order(driver),
                done=lambda: ariat_cart_units(driver) == 0 and page_hash(driver).startswith(HASH_ORDER),
                attempts=2, skip_if_done=False, verify_timeout=10)

    tc.run_step(driver, "import the upload file",
                lambda: import_file_flow(driver, upload_path, expected_units),
                done=lambda: ariat_cart_units(driver) == expected_units and not _import_view_open(driver),
                attempts=2, skip_if_done=False, verify_timeout=30,
                recover=lambda: discard_ariat_order(driver))

    tc.run_step(driver, "go to checkout", lambda: proceed_to_checkout_flow(driver),
                done=lambda: _checkout_ready(driver)
                and not _any_displayed(driver, By.XPATH, _AVAIL_MODAL_XPATH),
                attempts=2, verify_timeout=5)

    shipments = _shipment_count(driver)
    if shipments > 1:
        raise tc.OrderAbort(
            f"Ariat split this order into {shipments} shipments; each needs its own PO and "
            "drop-ship entry. Place this order by hand.")
    verify_ariat_cart(driver, expected_units, "at checkout", settle_timeout=15)

    info = {}

    def _address_done():
        if _dropship_dialog(driver) is not None:
            return False
        shown = _dropship_display_text(driver)
        return bool(shown) and not _compare_address(shown, addr, strict=not info.get("validated", False))[0]

    # Always typed by this run (skip_if_done=False): an address already on the
    # page is not proof it is THIS order's — the draft was just created, so one
    # showing here would be a leftover.
    tc.run_step(driver, "drop-ship address",
                lambda: info.update(fill_drop_ship_address(driver, po, addr=addr)),
                done=_address_done, attempts=2, skip_if_done=False, verify_timeout=10,
                recover=lambda: _cancel_dropship_form(driver))
    print(f"[INFO] Address loaded from: {addr['csv_path']}")

    tc.run_step(driver, "PO number", lambda: fill_po_number_field(driver, po),
                done=lambda: po_field_value(driver) == po and place_order_enabled(driver),
                attempts=3, verify_timeout=6)

    resolve_blocking_modals(driver)
    verify_ariat_cart(driver, expected_units, "pre-review", settle_timeout=15)
    late = cancel_date_problem(driver)
    if late:
        print(f"[WARN] {late}")
        info.setdefault("warnings", []).append(late)
    return info


def load_ariat_orders() -> list:
    """Ariat rows of Processed_orders.xlsx as dicts (sheet order preserved)."""
    df = pd.read_excel(EXCEL_PATH, engine="openpyxl", dtype=str)
    # D(3)=Client PO, G(6)=PO number, J(9)=upload identifier, K(10)=Vendor, M(12)=Order ID
    cols = df.columns
    out = []
    for idx, row in df.iterrows():
        vendor = coerce_str(row[cols[10]])
        if "ariat" not in vendor.lower():
            continue
        out.append({
            "idx": idx,
            "po": coerce_str(row[cols[6]]),
            "client_po": coerce_str(row[cols[3]]),
            "order_field": coerce_str(row[cols[9]]),
            "vendor": vendor,
            "existing_id": coerce_str(row[cols[12]]) if len(cols) > 12 else "",
        })
    return out


def process_order(session, order: dict, report) -> None:
    """One order, start to finish, with retries.  Never raises for an
    order-level problem — the outcome goes into the report and the run moves on."""
    t0 = time.time()
    po, client_po = order["po"], order["client_po"]
    print(f"\n=== ARIAT ORDER START: PO={po}  UploadID={order['order_no']} ===")
    _CURRENT_ORDER_POS.clear()
    _CURRENT_ORDER_POS.update(x for x in (coerce_str(po).strip(), coerce_str(client_po).strip()) if x)
    del _REVIEW_LINES[:]

    # Look at the record again at the moment of placing: the pre-flight read it
    # once, but the sheet can list the same PO on two rows, and an earlier row
    # of THIS run may have placed it since.
    prior = tsg_runlog.already_placed(WORKSPACE_DIR, po, "ariat")
    if prior:
        state = tsg_runlog.entry_status(prior)
        if state == tsg_runlog.STATUS_PLACED:
            print(f"[SKIP] PO {po} was placed with Ariat earlier in this run "
                  f"(Order ID: {prior.get('order_id') or 'n/a'}) — the sheet lists it more than once.")
            report.add(po, client_po, "already_placed", "listed more than once in the sheet",
                       prior.get("order_id", ""), seconds=time.time() - t0)
        else:
            print(f"[NEEDS_CHECK] PO {po}: an earlier submit of this PO was never confirmed — not placing it again.")
            report.add(po, client_po, "unconfirmed", "earlier submit never confirmed — check the Ariat site",
                       seconds=time.time() - t0)
        return
    # ...and for the same customer PO under another column-G text (an earlier
    # row of this run, or an earlier batch).
    held = tc.order_hold("ariat", WORKSPACE_DIR, po, client_po)
    if held:
        report.add(po, client_po, "held", held, seconds=time.time() - t0)
        return

    # Require a usable ship-to address BEFORE touching the site so a missing
    # CSV can be fixed (Try Again) or the order skipped cleanly.
    addr = wait_for_shipto_data(po)
    if addr is None:
        report.add(po, client_po, "skipped", "no ship-to address CSV (skipped)", seconds=time.time() - t0)
        return

    try:
        upload_path = find_latest_matching_file(order["order_no"])
        expected_units = expected_units_from_upload(upload_path)
    except Exception as e:
        print(f"[ORDER_ERROR] PO={po}: {_short_err(e)}")
        report.add(po, client_po, "failed", f"upload file problem: {_short_err(e)}", seconds=time.time() - t0)
        return
    if expected_units <= 0:
        report.add(po, client_po, "failed",
                   f"upload file {os.path.basename(upload_path)} has no quantities", seconds=time.time() - t0)
        return
    print(f"[INFO] Using upload file: {upload_path}")
    _REVIEW_LINES.extend(tc.upload_lines(upload_path))
    print(f"[INFO] Upload file contains {expected_units} unit(s).")

    last_err = None
    for attempt in range(1, tc.ORDER_ATTEMPTS + 1):
        if attempt > 1:
            print(f"[RECOVER] Retrying PO {po} from a clean cart (attempt {attempt}/{tc.ORDER_ATTEMPTS})...")
        try:
            if not session.alive():
                session.restart("the browser window is gone")
            driver = session.driver
            info = prepare_order(driver, po, addr, upload_path, expected_units)
            status, order_id, detail = review_and_submit(driver, po, client_po, expected_units, addr, info)
            bo = backorder_warning()        # opt-in back order: say so in the result too
            if bo and bo not in (detail or ""):
                detail = bo + ("; " + detail if detail else "")

            if status == "placed":
                tsg_runlog.record_placed(WORKSPACE_DIR, po, "ariat", order_id)
                _backorder_list_placed(client_po or po, order_id)
                if order_id:
                    update_order_id_in_excel(EXCEL_PATH, order["idx"], order_id)
                    print(f"[SUCCESS] Order submitted successfully! Order ID: {order_id}")
                else:
                    detail = (detail + "; " if detail else "") + "placed, but the order number could not be read"
                    print("[WARNING] Order placed, but its number could not be read — look it up on the Ariat site.")
                report.add(po, client_po, "placed", detail, order_id, seconds=time.time() - t0)
                # After a REAL submit Ariat drops back to its marketing page with
                # the old order's Dojo DOM hidden in it; re-entering from there
                # clicked the hero banner for ~2 min (2026-12-03).  Start the next
                # order from a freshly loaded site instead.
                _fresh_site_after_submit(session)
            else:
                # dry run / skipped at review: leave the cart empty for the next order
                try:
                    discard_ariat_order(driver)
                except Exception as e:
                    if tc.is_browser_dead(e):
                        raise
                    print(f"[WARN] Could not empty the cart after this order: {_short_err(e)} "
                          "(the next order's cart guard will).")
                report.add(po, client_po, status, detail, seconds=time.time() - t0)
            print(f"=== ARIAT ORDER DONE: PO={po} ({status}, {time.time() - t0:.0f}s) ===")
            return

        except tc.SubmitUncertain as e:
            note = str(e)
            print(f"[ORDER_ERROR] PO={po}: {note}")
            # One last look before giving up: the confirmation can arrive late,
            # and recovery would otherwise click it away unread.
            late = ""
            try:
                if session.alive():
                    late = tc.wait_until(lambda: _submitted_popup_order_id(session.driver, po) or None,
                                         timeout=20, poll=0.5, desc="a late confirmation")
            except Exception:
                late = ""
            if late:
                print(f"[INFO] The confirmation arrived after all: Ariat order {late}.")
                tsg_runlog.record_placed(WORKSPACE_DIR, po, "ariat", late)
                _backorder_list_placed(client_po or po, late)
                update_order_id_in_excel(EXCEL_PATH, order["idx"], late)
                report.add(po, client_po, "placed", "the confirmation arrived late", late,
                           seconds=time.time() - t0)
                _fresh_site_after_submit(session)
                return
            tsg_runlog.record_unconfirmed(WORKSPACE_DIR, po, "ariat", note)
            print("[WARNING] Recorded as NEEDS CHECK — look for this PO on the Ariat site. It will not be")
            print("[WARNING] placed again automatically. The TSG app asks you about it the next time you run")
            print("[WARNING] Ariat: answer 'it was placed' or 'place it again'.")
            report.add(po, client_po, "unconfirmed", note, seconds=time.time() - t0)
            _safe_recover(session, note)
            return

        except BackOrderHeld as e:
            _hold_backorder(session, po, client_po, str(e), report, t0)
            return

        except tc.OrderAbort as e:
            print(f"[ORDER_ERROR] PO={po}: {e}")
            try:
                debug_dump(session.driver, f"order_{extract_po_key(po)}")
            except Exception:
                pass
            report.add(po, client_po, "failed", str(e), seconds=time.time() - t0)
            _safe_recover(session, str(e))
            _discard_quietly(session)
            return

        except Exception as e:
            last_err = e
            print(f"[ORDER_ERROR] PO={po} (attempt {attempt}/{tc.ORDER_ATTEMPTS}): {_short_err(e)}")
            if not tc.is_browser_dead(e):
                traceback.print_exc()
                try:
                    debug_dump(session.driver, f"order_{extract_po_key(po)}")
                except Exception:
                    pass
            # If the submit click had already gone out, this is NOT retryable.
            entry = tsg_runlog.already_placed(WORKSPACE_DIR, po, "ariat")
            if tsg_runlog.entry_status(entry) == tsg_runlog.STATUS_SUBMITTING:
                note = f"the run failed right after the submit click: {_short_err(e)}"
                tsg_runlog.record_unconfirmed(WORKSPACE_DIR, po, "ariat", note)
                print("[WARNING] The submit click had already been sent — recorded as NEEDS CHECK, not retrying.")
                report.add(po, client_po, "unconfirmed", note, seconds=time.time() - t0)
                _safe_recover(session, note)
                return
            if _BACKORDER_OFFER and not _backorder_allowed():
                # The popup was seen but its BackOrderHeld got lost on the way
                # (e.g. inside a polled wait): still a held back order, not a retry.
                _hold_backorder(session, po, client_po, backorder_hold_reason(), report, t0)
                return
            if tc.DEBUG and session.alive():
                if debug_hold(session.driver, f"Order PO={po} failed mid-flow: {_short_err(e)}") == "abort":
                    raise KeyboardInterrupt("aborted from the debug hold")
            _safe_recover(session, _short_err(e))

    report.add(po, client_po, "failed",
               f"{_short_err(last_err)} (after {tc.ORDER_ATTEMPTS} attempt(s))", seconds=time.time() - t0)
    _discard_quietly(session)
    print(f"=== ARIAT ORDER FAILED: PO={po} ===")


def _backorder_list_placed(client_po: str, order_id: str) -> None:
    """Tell the stored back-order list an approved PO went through (others are left alone)."""
    if _bo is None:
        return
    try:
        _bo.mark_placed(WORKSPACE_DIR, client_po, "ariat", order_id)
    except Exception:
        pass


def _hold_backorder(session, po: str, client_po: str, reason: str, report, t0: float) -> None:
    """End an order Ariat could only take as a back order: NOT placed, no
    ledger entry, column M untouched, the draft thrown away exactly like a
    'skip' answered at review.  Reported as 'skipped' (exit code 3)."""
    print(f"[BACK_ORDER] PO={po}: NOT placed — {reason}.")
    try:
        if session.alive():
            discard_ariat_order(session.driver)
    except Exception as e:
        print(f"[WARN] Could not empty the cart after this order: {_short_err(e)} "
              "(the next order's cart guard will).")
    report.add(po, client_po, "skipped", reason, seconds=time.time() - t0)
    if _bo is not None and not tc.DRY_RUN:
        try:
            # Ariat's latest cancel date is its restock date for the quantity + 60 days.
            restock = ""
            latest = _latest_offered_iso()
            if latest:
                import datetime as _dt
                restock = (_dt.date.fromisoformat(latest[:10]) - _dt.timedelta(days=60)).strftime("%m/%d/%Y")
            lines = [{"item": ln.get("item", ""), "size": ln.get("size", ""), "qty": ln.get("qty", ""),
                      "restock": restock, "kind": "backorder"} for ln in _REVIEW_LINES]
            if _bo.record_skip(WORKSPACE_DIR, client_po or po, lines, "ariat",
                               note="held at Ariat's checkout; the shop order and PM number exist"):
                print(f"[BACK_ORDER_LIST] PO {client_po or po} is on the back-order list (Back Orders in the app).")
        except Exception as e:
            print(f"[WARN] PO {po} could not be added to the back-order list: {_short_err(e)}")
    print(f"=== ARIAT ORDER DONE: PO={po} (skipped: back order, {time.time() - t0:.0f}s) ===")


# Set once an order was really submitted: Ariat then sits on its marketing page
# with the submitted order's Dojo DOM hidden in it, so the next order reloads
# the site first (see _reload_if_stale).  A 'skip' leaves it alone.
_SITE_STALE_AFTER_SUBMIT = False


def _fresh_site_after_submit(session) -> None:
    global _SITE_STALE_AFTER_SUBMIT
    _SITE_STALE_AFTER_SUBMIT = True


def _reload_if_stale(driver) -> bool:
    """Before an order: reload the site root if the previous order was
    submitted.  Returns True if it reloaded."""
    global _SITE_STALE_AFTER_SUBMIT
    if not _SITE_STALE_AFTER_SUBMIT:
        return False
    _SITE_STALE_AFTER_SUBMIT = False
    print("[INFO] The previous order was submitted — reloading the Ariat site so this order "
          "starts from a fresh page (no hidden leftovers of the old order).")
    login_and_land(driver, navigate=True)
    return True


def _safe_recover(session, why: str) -> None:
    try:
        recover_ariat(session, why)
    except Exception as e:
        print(f"[RECOVER] Recovery raised ({_short_err(e)}) — the next order will try again.")


def _discard_quietly(session) -> None:
    """After an order that will not be retried: leave no part-built cart (and no
    stray draft with another order's items) behind.  Best effort — the next
    order starts by discarding whatever is there anyway."""
    try:
        if session.alive() and _shell_is_ready(session.driver) and ariat_cart_units(session.driver) != 0:
            discard_ariat_order(session.driver)
    except Exception as e:
        print(f"[RECOVER] Could not empty the cart ({_short_err(e)}); the next order starts by discarding it.")


def main() -> int:
    tc.mode_banner("ariat")
    tc.prune_debug(WORKSPACE_DIR)
    report = tc.RunReport("ariat", WORKSPACE_DIR)

    if not os.path.isfile(EXCEL_PATH):
        return tc.fatal("ariat", f"Processed_orders.xlsx not found at {EXCEL_PATH}")
    if tc.preflight_stop("ariat", WORKSPACE_DIR, EXCEL_PATH):
        return tc.EXIT_FATAL
    try:
        orders = load_ariat_orders()
    except Exception as e:
        return tc.fatal("ariat", f"Could not read {EXCEL_PATH}", e)

    # ── Pre-flight: decide what there is to do BEFORE opening a browser ──────
    todo = []
    for o in orders:
        po = o["po"]
        if not po:
            # Reported (not silently passed over): otherwise a batch whose PM
            # numbers were never entered ended as "every order placed".
            print(f"[SKIP] Row {o['idx'] + 2}: blank PO in column G (PM number not entered yet).")
            report.add(f"(row {o['idx'] + 2})", o["client_po"], "failed", "no PM number in column G yet")
            continue
        # CHECKPOINT: never place an order twice.  The ledger is vendor-aware
        # (safe for split rows); the column-M check is a backstop for
        # single-vendor rows only — on a split row column M may hold the
        # OTHER vendor's ID.
        prior = tsg_runlog.already_placed(WORKSPACE_DIR, po, "ariat")
        state = tsg_runlog.entry_status(prior)
        if state == tsg_runlog.STATUS_PLACED:
            print(f"[SKIP] PO {po} already placed with Ariat on {prior.get('when', '?')} "
                  f"(Order ID: {prior.get('order_id') or 'n/a'}).")
            # A run that died between recording the order and saving the
            # sheet left column M empty: put the number in now.
            owed = tc.backfill_due(prior, o["existing_id"])
            if owed:
                print(f"[RECOVER] PO {po}: Ariat order {owed} is in the record but not in column M — writing it now.")
                update_order_id_in_excel(EXCEL_PATH, o["idx"], owed)
            report.add(po, o["client_po"], "already_placed", order_id=prior.get("order_id", ""))
            continue
        if state in (tsg_runlog.STATUS_SUBMITTING, tsg_runlog.STATUS_UNCONFIRMED):
            print(f"[NEEDS_CHECK] PO {po}: a submit was sent on {prior.get('when', '?')} but never "
                  f"confirmed ({prior.get('note', 'no detail')}). NOT placing it again — check the Ariat site.")
            report.add(po, o["client_po"], "unconfirmed",
                       "earlier submit never confirmed — check the Ariat site")
            continue
        verdict, in_sheet = tc.sheet_says_placed(o["vendor"], o["existing_id"], WORKSPACE_DIR)
        if verdict == "placed":
            print(f"[SKIP] PO {po}: already placed (Order ID '{in_sheet}' in column M). "
                  "(Empty column M on this row if it really has to be placed.)")
            report.add(po, o["client_po"], "already_placed",
                       "column M already has an order number", order_id=in_sheet)
            continue
        if verdict == "unknown":
            print(f"[NEEDS_CHECK] PO {po}: column M shows '{in_sheet}' on a row shared with another vendor, "
                  "and there is no placed-orders record to say whose number it is. NOT placing it — "
                  "check the Ariat site (Order History) first.")
            report.add(po, o["client_po"], "failed",
                       "column M has an order number but the placed-orders record is missing — check before placing")
            continue
        # Third: the same CUSTOMER PO already with Ariat under another
        # column-G text, or a PM number the Broberry admin does not confirm.
        held = tc.order_hold("ariat", WORKSPACE_DIR, po, o["client_po"])
        if held:
            report.add(po, o["client_po"], "held", held)
            continue
        m = re.search(r"\d+", o["order_field"])
        if not m:
            print(f"[ORDER_ERROR] PO {po}: cannot read the upload number from column J ('{o['order_field']}').")
            report.add(po, o["client_po"], "failed",
                       f"column J has no order number ('{o['order_field']}')")
            continue
        o["order_no"] = m.group()
        todo.append(o)

    todo = tc.apply_order_limit(todo, report)      # may leave nothing (every pending order held back)
    if not todo:
        print("[INFO] No Ariat orders left to place — not opening a browser.")
        return report.finish()

    print(f"[INFO] {len(todo)} Ariat order(s) to place.")
    for o in todo:
        try:
            f = os.path.basename(find_latest_matching_file(o["order_no"]))
        except Exception:
            f = "MISSING upload file"
        print(f"  - PO {o['po']} (client {o['client_po']}): {f}")

    try:
        require_credentials()
    except SystemExit as e:
        print(str(e))
        return tc.EXIT_FATAL

    session = tc.Session("ariat", login_and_land, debug_port=DEBUG_PORT)
    try:
        started = False
        for attempt in (1, 2):
            try:
                if attempt == 1:
                    session.start()
                else:
                    session.restart("the first login attempt failed")
                started = True
                break
            except Exception as e:
                print(f"[ERROR] Ariat login / landing failed (attempt {attempt}/2): {_short_err(e)}")
                if session.driver is not None and not tc.is_browser_dead(e):
                    traceback.print_exc()
                    debug_dump(session.driver, "login_failed")
                    if tc.DEBUG:
                        debug_hold(session.driver, f"Login/landing failed: {_short_err(e)}")
        if not started:
            for o in todo:
                report.add(o["po"], o["client_po"], "failed", "could not sign in to Ariat")
            return report.finish(tc.EXIT_FATAL)

        for o in todo:
            if report.stop_if_app_gone(todo):
                break
            process_order(session, o, report)
    except KeyboardInterrupt:
        print("[INFO] Run stopped.")
        report.mark_unreached(todo, "the run was stopped before this order was finished")
    finally:
        session.quit()

    return report.finish()


if __name__ == "__main__":
    try:
        sys.exit(main())
    except tsg_runlog.LedgerError as e:     # unreadable placed-orders record: place nothing
        print("")
        print(f"[FATAL] {e}")
        sys.exit(1)
