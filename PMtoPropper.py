#!/usr/bin/env python3
# PMtoPropper.py
# ──────────────────────────────────────────────────────────────────────────────
# Automates order placement on retailer.propper.com
#
# Flow per order (rows in Processed_orders.xlsx where col K contains "Propper"):
#   1. Pre-flight  : Find & re-save the Propper upload CSV from the download folder
#   2. Login       : https://retailer.propper.com/customer/account/login/
#   3. Quick Order : Upload CSV → Add to Cart
#   4. Cart        : Verify cart → Proceed to Checkout
#   5. Shipping    : Click New Address → fill form → uncheck Save → Ship Here
#   6. Method      : Select FedEx Ground + account number → Next
#                    (retries automatically if an error popup kicks us back)
#   7. Payment     : Select Purchase Order → enter PO number from col G
#   8. PAUSE       : Wait for user review in app (Verification Complete / Enter)
#   9. Place Order : Submit
#
# Credentials come from the tsg_automate_app profile (env vars):
#   PROPPER_USERNAME  /  PROPPER_EMAIL
#   PROPPER_PASSWORD
# Paths come from:
#   TSG_WORKSPACE_DIR  (workspace folder – same dir as Processed_orders.xlsx)
#   TSG_DOWNLOAD_DIR   (folder where the browser saves downloads)
# ──────────────────────────────────────────────────────────────────────────────

import os
import sys
import re
import csv
import glob
import math
import time
import datetime
import traceback

import pandas as pd
from openpyxl import load_workbook

import tsg_runlog
import tsg_common as tc

tc.setup_console()

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    NoSuchElementException,
    TimeoutException,
    ElementClickInterceptedException,
    StaleElementReferenceException,
)

# ═══════════════════════════════════════════════════════════════════════════════
#  CONFIG
# ═══════════════════════════════════════════════════════════════════════════════

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

# Workbook, pdfs/, the placement ledger and debug dumps all live in the
# workspace (TSG_WORKSPACE_DIR from the app; the script folder standalone).
WORKSPACE_DIR   = tc.workspace_dir(__file__)
DOWNLOAD_FOLDER = os.getenv("TSG_DOWNLOAD_DIR",
                             os.path.join(os.path.expanduser("~"), "Downloads"))
PDFS_DIR        = os.path.join(WORKSPACE_DIR, "pdfs")
EXCEL_PATH      = os.path.join(WORKSPACE_DIR, "Processed_orders.xlsx")

LOGIN_URL     = "https://retailer.propper.com/customer/account/login/"
QUICKORDER_URL = "https://retailer.propper.com/quickorder/"
CART_URL      = "https://retailer.propper.com/checkout/cart/"
CHECKOUT_URL  = "https://retailer.propper.com/checkout/"

USERNAME = (
    os.getenv("PROPPER_USERNAME")
    or os.getenv("PROPPER_EMAIL")
    or ""
)
PASSWORD = os.getenv("PROPPER_PASSWORD") or ""

PHONE_NUMBER    = "3309950736"
ACCOUNT_NUMBER  = "955617339"
SHIPPING_METHOD = "FXG"   # FedEx Ground option value in the carrier dropdown

WAIT_SHORT = 10
WAIT_LONG  = 25
WAIT_XLONG = 45

# Debug mode: set TSG_DEBUG=1 to (a) expose Chrome DevTools on port 9223 so an
# external tool can attach and inspect the live page, (b) dump a screenshot +
# HTML on any failure, and (c) HOLD the browser open on errors instead of
# crashing out.
TSG_DEBUG = tc.DEBUG
DEBUG_PORT = 9223

# ── Propper region_id values (matches the <select name="region_id"> in checkout) ─
STATE_TO_REGION_ID = {
    "AL": "1",   "AK": "2",   "AZ": "4",   "AR": "5",
    "CA": "12",  "CO": "13",  "CT": "14",  "DE": "15",  "DC": "16",
    "FL": "18",  "GA": "19",  "HI": "21",  "ID": "22",
    "IL": "23",  "IN": "24",  "IA": "25",  "KS": "26",
    "KY": "27",  "LA": "28",  "ME": "29",  "MD": "31",
    "MA": "32",  "MI": "33",  "MN": "34",  "MS": "35",
    "MO": "36",  "MT": "37",  "NE": "38",  "NV": "39",
    "NH": "40",  "NJ": "41",  "NM": "42",  "NY": "43",
    "NC": "44",  "ND": "45",  "OH": "47",  "OK": "48",
    "OR": "49",  "PA": "51",  "RI": "53",  "SC": "54",
    "SD": "55",  "TN": "56",  "TX": "57",  "UT": "58",
    "VT": "59",  "VA": "61",  "WA": "62",  "WV": "63",
    "WI": "64",  "WY": "65",
    # Territories
    "PR": "52",  "VI": "60",  "GU": "20",
}

# ═══════════════════════════════════════════════════════════════════════════════
#  UTILITY HELPERS
# ═══════════════════════════════════════════════════════════════════════════════

def log(msg: str) -> None:
    print(msg, flush=True)


def debug_dump(driver, error_name="error"):
    """Save a screenshot + page HTML + URL so a failure can be diagnosed later.
    Dumps go to <workspace>/debug/ (pruned by age)."""
    return tc.debug_dump(driver, WORKSPACE_DIR, "propper", error_name)


def debug_hold(driver, context=""):
    """TSG_DEBUG only: hold the browser open for inspection ('continue'/'abort').
    Outside debug mode this returns 'continue' — one failed order no longer
    ends the run; the cart guard makes moving on to the next order safe."""
    return tc.debug_hold(driver, DEBUG_PORT, context)


def _payment_step_active(driver) -> bool:
    """True when the checkout is SHOWING the payment step.

    Magento resumes checkout server-side, so /checkout/ can open straight on
    payment.  Judged by what is on screen — the old URL-only shortcut
    ('#payment' in the address bar) fired while the page was still loading."""
    try:
        return bool(driver.execute_script(r"""
            function vis(e){ return !!(e && (e.offsetParent || e.getClientRects().length)); }
            var po = document.getElementById('purchaseorder');
            if (vis(po)) return true;
            return [...document.querySelectorAll('.checkout-payment-method .payment-method, li#payment .payment-method')]
                   .some(vis);
        """))
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return False


def coerce_str(val) -> str:
    """Convert any pandas/Excel value to a clean string."""
    if val is None:
        return ""
    if isinstance(val, float):
        if math.isnan(val):
            return ""
        if val.is_integer():
            return str(int(val))
        return str(val)
    if isinstance(val, int):
        return str(val)
    return str(val).strip()


def safe_click(driver, el) -> None:
    """Click an element, falling back to JS click if intercepted."""
    try:
        el.click()
    except (ElementClickInterceptedException, StaleElementReferenceException):
        driver.execute_script("arguments[0].click();", el)


def wait_for_url_change(driver, original_url: str, timeout: int = WAIT_LONG) -> None:
    end = time.time() + timeout
    while time.time() < end:
        if driver.current_url != original_url:
            return
        time.sleep(0.4)


# ─── PAGE STATE HELPERS (added 2026-12-01) ────────────────────────────────────

def zip5(raw) -> str:
    """'275919260' / '27591-9260' -> '27591'."""
    digits = re.sub(r"\D", "", coerce_str(raw))
    if len(digits) in (3, 4):           # leading zero lost upstream (e.g. a CSV re-saved by Excel)
        return digits.zfill(5)
    if len(digits) == 8:                # same, on a ZIP+4
        return digits.zfill(9)[:5]
    return digits[:5] if len(digits) >= 5 else digits


def po_text_for(po_number: str) -> str:
    """How the PO is entered on Propper's payment page ('171800-316559' ->
    '171800 316559')."""
    return coerce_str(po_number).replace("-", " ")


def _logged_in(driver) -> bool:
    """Signed-in pages carry a Sign Out link."""
    try:
        return bool(driver.execute_script(
            "return [...document.querySelectorAll('a')].some(function(a){"
            "  return (a.getAttribute('href') || '').indexOf('customer/account/logout') >= 0; });"))
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return False


def _on_login_page(driver) -> bool:
    try:
        return "/customer/account/login" in (driver.current_url or "")
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return False


# ═══════════════════════════════════════════════════════════════════════════════
#  SITE PROTECTION (Webscale) — added 2026-12-01
# ═══════════════════════════════════════════════════════════════════════════════
# retailer.propper.com sits behind Webscale.  Seen live 2026-12-01 after six
# orders had been placed about 23 seconds apart: first a bare "Forbidden" page
# on /checkout/ addresses (the order-confirmation page included), then — for
# every address — a "Please confirm your humanity" reCAPTCHA page.  Only a
# person may answer that check.  So:
#   * orders are paced (ORDER_GAP seconds between order starts);
#   * a "Forbidden" page means stay away for a while, then go slower;
#   * the humanity check is handed to the operator in a real browser window,
#     and the run carries on by itself once it has cleared;
#   * if the site keeps refusing, the run STOPS trying instead of hammering it.

ORDER_GAP = tc._int_env("TSG_PROPPER_ORDER_GAP", 90, 0, 900)   # seconds between order starts
# 90 s is the spacing that placed 12 orders in a row on 2026-12-02 without a
# refusal (the day after ~23 s spacing got the PC blocked); 60 s is untried.
# Headless is never used here: a human check needs a window, and the proven
# runs were in a real window parked off-screen.
PROPPER_BROWSER_MODE = "background" if tc.BROWSER_MODE in ("background", "headless") else "visible"
FORBIDDEN_WAIT = 180            # seconds to stay away after a bare "Forbidden"
HUMAN_CHECK_TIMEOUT = 45 * 60   # how long to wait for the person
_LAST_ORDER_START = 0.0
_SITE_REFUSING = ""             # set once the site cannot be reached any more this run


SiteBlocked = tc.SiteBlocked    # kind: 'captcha' or 'forbidden'


def _site_block_state(driver) -> str:
    """'' = a normal page, 'captcha' = the humanity check, 'forbidden' = a bare refusal page."""
    try:
        return driver.execute_script(r"""
            if (document.querySelector("#protection-mode-captcha, #protection-mode-captcha-render, "
                                       + "form[action*='i-am-a-human']")) return 'captcha';
            var t = ((document.body && document.body.innerText) || '').trim();
            if (/confirm your humanity/i.test(t.slice(0, 400))) return 'captcha';
            if (t.length < 80 && /^(forbidden|access denied|too many requests|unauthorized)\b/i.test(t))
                return 'forbidden';
            return '';
        """) or ""
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return ""


def handle_site_block(driver) -> bool:
    """Deal with Webscale's protection pages.  Returns True if one was showing
    and has cleared; raises SiteBlocked when it cannot be cleared here."""
    global ORDER_GAP
    state = _site_block_state(driver)
    if not state:
        return False
    if state == "forbidden":
        ORDER_GAP = min(180, max(60, int(ORDER_GAP * 1.5)))
        log(f"[RATE_LIMIT] Propper answered 'Forbidden' — it is throttling this PC. Staying away for "
            f"{FORBIDDEN_WAIT}s, then continuing more slowly ({ORDER_GAP}s between orders).")
        time.sleep(FORBIDDEN_WAIT)
        driver.get(LOGIN_URL)           # a neutral page (signed in: redirects to the account)
        _wait_page_loaded(driver)
        state = _site_block_state(driver)
        if not state:
            log("[RATE_LIMIT] Propper is answering again.")
            return True
        if state == "forbidden":
            raise SiteBlocked("forbidden", "Propper keeps answering 'Forbidden' — it is refusing this PC "
                                           "for now. Try again later.")
    # The humanity check: a person has to answer it, in a window they can see.
    if getattr(driver, "_tsg_mode", tc.BROWSER_MODE) == "headless":
        raise SiteBlocked("captcha", "Propper is asking to confirm that a person is present; that needs "
                                     "a visible browser window.")
    log("[WARN] Propper is showing its 'Please confirm your humanity' check.")
    was_hidden = tc.window_is_hidden(driver)
    if was_hidden:
        tc.show_window(driver)
    try:
        res = tc.ask_human("propper", "captcha", [
            "Propper is asking to confirm you are human.",
            "Tick the box in the Propper browser window — the run continues by itself once it clears",
            "(or click 'Verification Complete' in the TSG app when you are done).",
        ], condition=lambda: _site_block_state(driver) != "captcha", timeout=HUMAN_CHECK_TIMEOUT)
        if res in ("eof", "timeout"):
            raise SiteBlocked("captcha", "Propper's human check was not completed"
                              + (" in time." if res == "timeout" else " (nobody was available)."))
        tc.wait_until(lambda: _site_block_state(driver) != "captcha", timeout=180, poll=0.5,
                      desc="Propper's human check to clear")
        time.sleep(1.5)
    finally:
        if was_hidden:
            tc.hide_window(driver)
    log("[INFO] Human check cleared — continuing.")
    return True


def _goto(driver, url: str) -> None:
    """Open a page.  If Webscale's protection page comes back instead, deal
    with it and open the page again."""
    driver.get(url)
    _wait_page_loaded(driver)
    if handle_site_block(driver):
        driver.get(url)
        _wait_page_loaded(driver)
        state = _site_block_state(driver)
        if state:
            raise SiteBlocked(state, "Propper is still refusing this PC after the check.")


def _pace_before_order() -> None:
    """Keep ORDER_GAP seconds between order starts (see the note above)."""
    global _LAST_ORDER_START
    wait = _LAST_ORDER_START + ORDER_GAP - time.time()
    if _LAST_ORDER_START and wait > 0.5:
        log(f"[PACE] Waiting {wait:.0f}s before the next order (Propper throttles rapid orders; "
            f"{ORDER_GAP}s between orders).")
        time.sleep(wait)
    _LAST_ORDER_START = time.time()


def _page_errors(driver) -> str:
    """Visible Magento error messages on the page ('' if none)."""
    return " | ".join(_page_error_list(driver))


def _page_error_list(driver) -> list:
    """Visible Magento error messages on the page, de-duplicated."""
    try:
        found = driver.execute_script(r"""
            var sel = ".message-error, .message.error, [data-ui-id='message-error'], "
                    + "[data-ui-id='checkout-cart-validationmessages-message-error'], div.mage-error";
            return [...document.querySelectorAll(sel)].filter(function(e){
                return (e.offsetParent || e.getClientRects().length) && (e.innerText || '').trim(); })
                .map(function(e){ return (e.innerText || '').replace(/\s+/g, ' ').trim().slice(0, 200); })
                .filter(function(t, i, a){ return a.indexOf(t) === i; }).slice(0, 4);
        """) or []
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return []
    return list(found)


def reset_checkout_state(driver) -> None:
    """Forget the previous checkout's client-side state.

    Magento keeps a 'new address' typed at checkout in the browser's
    localStorage (mage-cache-storage -> checkout-data) until an order is
    actually placed.  Probed live 2026-12-01: after ANY abandoned checkout the
    next order's shipping step opens with the PREVIOUS order's address still
    selected and the 'New Address' button hidden.  The old script then timed
    out on every remaining order — and on its "checkout resumed on payment"
    shortcut it skipped the address step entirely, which would ship to that
    previous address.  Clearing the key gives every order a clean shipping
    step; the ship-to is verified again on the payment page regardless."""
    try:
        driver.execute_script(r"""
            try {
                var s = JSON.parse(localStorage.getItem('mage-cache-storage') || '{}');
                if (s && s['checkout-data']) {
                    delete s['checkout-data'];
                    localStorage.setItem('mage-cache-storage', JSON.stringify(s));
                }
            } catch (e) {}
        """)
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        log(f"[WARN] Could not reset the stored checkout state: {tc.short_err(e)}")


def _wait_page_loaded(driver, timeout=WAIT_LONG) -> None:
    WebDriverWait(driver, timeout).until(
        lambda d: d.execute_script("return document.readyState") == "complete")


def _magento_settled(driver, timeout: float = 8.0) -> None:
    """Give Magento's scripts a moment to attach their click handlers.

    The page's HTML is there (and readable) well before requirejs has wired up
    'Remove', 'Proceed to Checkout' and friends — a click in that gap is simply
    lost.  Measured live 2026-12-01: an instant click on Remove did nothing
    for 16s.  Wait for the document to be complete and jQuery to be idle, plus
    a short beat."""
    end = time.time() + timeout
    while time.time() < end:
        try:
            idle = driver.execute_script(
                "return document.readyState === 'complete' && "
                "(!window.jQuery || jQuery.active === 0) && "
                "!!(window.require && require.s && require.s.contexts && require.s.contexts._);")
        except Exception as e:
            if tc.is_browser_dead(e):
                raise
            idle = False
        if idle:
            break
        time.sleep(0.25)
    time.sleep(0.8)


# ═══════════════════════════════════════════════════════════════════════════════
#  CART VERIFICATION & SELF-HEALING (added 2026-08-31)
# ═══════════════════════════════════════════════════════════════════════════════
# Magento keeps the cart server-side: a run that dies between Add-to-Cart and
# checkout leaves its items in the cart, and the next run's upload stacks on
# top — that is how double-quantity orders happened.  Every order now starts
# from a verified-empty cart and must match the upload CSV exactly to proceed.

def expected_items_from_csv(csv_path: str) -> dict:
    """Parse the (re-saved) upload CSV into {SKU: qty}."""
    out = {}
    with open(csv_path, "r", encoding="utf-8-sig", newline="") as fh:
        for row in csv.DictReader(fh):
            sku = (row.get("sku") or row.get("SKU") or "").strip().strip('"')
            qty = (row.get("qty") or row.get("QTY") or "0").strip().strip('"')
            if sku:
                out[sku.upper()] = out.get(sku.upper(), 0) + (int(qty) if qty.isdigit() else 0)
    return out


_CART_JS = r"""
    var body = document.body.innerText || '';
    if (/no items in your shopping cart/i.test(body)) return {state: 'empty', items: [], attention: false};
    var items = [];
    [...document.querySelectorAll("input[name^='qty']")].forEach(function(inp){
        if (!inp.offsetParent) return;
        var row = inp.closest('tr') || inp.closest('div');
        var hops = 0;
        while (row && hops < 6 && !/SKU:/i.test(row.innerText || '')) { row = row.parentElement; hops++; }
        var m = row ? (row.innerText || '').match(/SKU:\s*([A-Za-z0-9_.-]+)/i) : null;
        items.push({sku: m ? m[1] : '?', qty: parseInt(inp.value || '0', 10)});
    });
    if (!items.length) return {state: null};
    return {state: 'items', items: items, attention: /products? require your attention/i.test(body)};
"""


def _cart_page_state(driver):
    """Parsed cart page, or None while it is still rendering."""
    try:
        data = driver.execute_script(_CART_JS)
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return None
    return data if data and data.get("state") else None


def propper_cart_items(driver, navigate: bool = True) -> dict:
    """Read the live cart as {SKU: qty}.

    navigate=False reads the cart page the browser is already on (it lands
    there right after Add to Cart) instead of loading it a second time.
    Row layout (verified 2026-08-31): each item block shows 'SKU: <sku>' text
    and a qty <input name='qty<itemId>'>.  An empty cart shows
    'You have no items in your shopping cart.'"""
    if navigate or "/checkout/cart" not in (driver.current_url or ""):
        _goto(driver, CART_URL)
    else:
        _wait_page_loaded(driver)
        if handle_site_block(driver):       # the cart page came back as a protection page
            _goto(driver, CART_URL)
    data = tc.wait_until(lambda: _cart_page_state(driver), timeout=WAIT_LONG, poll=0.3,
                         desc="the Propper cart page")
    if data.get("attention"):
        log("[CART_VERIFY] WARNING: site banner says products require attention!")
    out = {}
    for it in data.get("items", []):
        out[str(it["sku"]).upper()] = out.get(str(it["sku"]).upper(), 0) + int(it["qty"] or 0)
    return out


def propper_clear_cart(driver, max_items: int = 40) -> None:
    """Remove every line from the cart (per-row 'Remove' link, no confirm).

    Each removal is confirmed by the row count dropping; if a click is lost
    (see _magento_settled) it is repeated rather than assumed."""
    log("[CART_GUARD] Clearing the Propper cart...")
    for _ in range(max_items):
        if not propper_cart_items(driver, navigate=True):
            break
        _magento_settled(driver)
        n_before = len(driver.find_elements(By.CSS_SELECTOR, "input[name^='qty']"))
        gone = False
        end = time.time() + 40
        next_click = 0.0
        while time.time() < end:
            if time.time() >= next_click:
                clicked = driver.execute_script(r"""
                    var r = [...document.querySelectorAll('a,button')].filter(function(e){
                        return e.offsetParent && (e.title === 'Remove' || /^Remove/.test((e.textContent||'').trim()));
                    })[0];
                    if (r) { r.click(); return true; }
                    return false;
                """)
                if not clicked:
                    break
                next_click = time.time() + 5.0
            time.sleep(0.4)
            st = _cart_page_state(driver)
            if st and (st["state"] == "empty" or len(st["items"]) < n_before):
                gone = True
                break
        if not gone:
            break
    if propper_cart_items(driver, navigate=True):
        debug_dump(driver, "cart_clear_failed")
        raise RuntimeError("Could not empty the Propper cart — refusing to continue.")
    log("[CART_GUARD] Propper cart is now empty.")


def ensure_fresh_propper_cart(driver) -> None:
    """Guarantee an empty cart before uploading an order."""
    items = propper_cart_items(driver, navigate=True)
    if not items:
        log("[INFO] Cart check: Propper cart is empty — OK to upload.")
        return
    log(f"[CART_GUARD] Propper cart has leftover items from a previous run: {items}")
    propper_clear_cart(driver)


def verify_propper_cart(driver, expected: dict, context: str, navigate: bool = True) -> None:
    """Hard gate: cart contents must EXACTLY equal the upload CSV."""
    actual = propper_cart_items(driver, navigate=navigate)
    exp = {k.upper(): v for k, v in expected.items()}
    if actual == exp:
        log(f"[CART_VERIFY] OK ({context}): cart matches upload exactly: {actual}")
        return
    debug_dump(driver, f"cart_mismatch_{context.replace(' ', '_')}")
    raise RuntimeError(
        f"CART MISMATCH ({context}): cart contains {actual} but the upload file says {exp}. "
        "NOT proceeding — a dirty cart would place a wrong-quantity order."
    )


def _quickorder_errors(driver) -> list:
    """Row errors on /quickorder/ after a file is parsed (bad SKU, etc.)."""
    try:
        return driver.execute_script(r"""
            return [...document.querySelectorAll('div,p,span')]
              .filter(function(e){ return e.offsetParent && e.children.length === 0
                      && /not found in the catalog|require your attention|out of stock|not available/i.test(e.textContent||''); })
              .map(function(e){ return (e.textContent||'').trim().slice(0,120); })
              .filter(function(t, i, a){ return a.indexOf(t) === i; })
              .slice(0, 6);
        """) or []
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return []


def verify_propper_checkout_summary(driver, expected: dict, context: str) -> None:
    """Pre-submit gate that reads the checkout page's own order summary
    (never navigates away mid-checkout).

    Verified live 2026-08-31: the summary is Magento's items-in-cart block —
    `.opc-block-summary .items-in-cart` with `.active` when EXPANDED and a
    `.title[role=tab]` tab that toggles it.  Its rendered innerText has NO
    colons/spaces after the labels ('SKUF52944X25044X36 Qty2' — the colons on
    screen are CSS-injected), so labels are matched colon-optional."""
    state = {}
    for _ in range(4):
        state = driver.execute_script("""
            var blk = document.querySelector('.opc-block-summary .items-in-cart');
            if (!blk) return {found: false, expanded: false, text: ''};
            if (!/\\bactive\\b/.test(blk.className)) {
                var t = blk.querySelector('.title');
                if (t) t.click();
                return {found: true, expanded: false, text: ''};
            }
            var c = blk.querySelector('.content') || blk;
            return {found: true, expanded: true, text: (c.innerText || '')};
        """) or {}
        if state.get("expanded") and (state.get("text") or "").strip():
            break
        time.sleep(1.2)

    text = state.get("text") or ""
    if not state.get("found"):
        # Summary block absent on this page — fall back to a whole-body scan.
        text = driver.execute_script("return document.body.innerText") or ""

    pairs = re.findall(r"SKU:?\s*([A-Za-z0-9_.-]+)[\s\S]{0,200}?Qty:?\s*(\d+)", text)
    actual = {}
    for sku, qty in pairs:
        actual[str(sku).upper()] = actual.get(str(sku).upper(), 0) + int(qty)
    exp = {k.upper(): v for k, v in expected.items()}
    if actual == exp:
        log(f"[CART_VERIFY] OK ({context}): checkout summary matches upload exactly: {actual}")
        return
    debug_dump(driver, f"summary_mismatch_{context.replace(' ', '_')}")
    raise RuntimeError(
        f"CHECKOUT SUMMARY MISMATCH ({context}): page shows {actual}, upload file says {exp}. "
        "NOT submitting."
    )


# ═══════════════════════════════════════════════════════════════════════════════
#  CSV HELPERS
# ═══════════════════════════════════════════════════════════════════════════════

def resave_csv(path: str) -> None:
    """Re-open and re-save a CSV file with clean UTF-8 / QUOTE_MINIMAL formatting.

    Propper's quick-order uploader can choke on extra quoting that Excel or
    some download tools add.  This strips that and writes a clean copy.
    """
    log(f"[INFO] Re-saving CSV: {path}")
    rows = []
    for enc in ("utf-8-sig", "utf-8", "latin-1", "cp1252"):
        try:
            with open(path, "r", encoding=enc, newline="") as fh:
                reader = csv.reader(fh)
                rows = list(reader)
            break
        except Exception:
            continue

    if not rows:
        log(f"[WARN] Could not read CSV for re-save — leaving as-is: {path}")
        return

    with open(path, "w", encoding="utf-8", newline="") as fh:
        writer = csv.writer(fh, quoting=csv.QUOTE_MINIMAL)
        for row in rows:
            writer.writerow(row)

    log(f"[OK] CSV re-saved: {path}")


def find_propper_csv(order_no: str) -> str:
    """Find the Propper upload CSV (sku/qty) for a given order number.

    Looks in DOWNLOAD_FOLDER for files matching patterns like:
      Order_No_<order_no>_propper.csv
      *<order_no>*propper*.csv
    Returns the most recently modified match, or "" if nothing found.
    """
    search_patterns = [
        os.path.join(DOWNLOAD_FOLDER, f"*{order_no}*propper*.csv"),
        os.path.join(DOWNLOAD_FOLDER, f"*propper*{order_no}*.csv"),
        os.path.join(DOWNLOAD_FOLDER, f"Order_No_{order_no}*.csv"),
        os.path.join(DOWNLOAD_FOLDER, f"*{order_no}*.csv"),
    ]

    for pattern in search_patterns:
        # whole-number match only: order 2454 must not pick up order 24544's file
        candidates = [c for c in glob.glob(pattern) if tc.names_number(c, order_no)]
        if candidates:
            # For the broad last pattern, require "propper" in the filename
            if pattern.endswith(f"*{order_no}*.csv"):
                candidates = [c for c in candidates
                              if "propper" in os.path.basename(c).lower()]
            if candidates:
                candidates.sort(key=lambda x: os.path.getmtime(x), reverse=True)
                return candidates[0]

    return ""


def load_address_from_csv(client_po: str) -> dict:
    """Load ship-to address from the PO CSV in PDFS_DIR.

    The CSV is named after the CLIENT PO number (column D in Processed_orders.xlsx),
    e.g. 301500.csv — NOT the order number from column J.

    Columns: email, PO, shipTo, productId, size1, size2, qty, unitCost, lineCost,
             orderCost, shipToCompany (K), shipToAttention (L), shipToStreet (M),
             shipToCity (N), shipToState (O), shipToZip (P)

    Returns a dict with keys: company, attention, street, city, state, zip
    """
    csv_path = os.path.join(PDFS_DIR, f"{client_po}.csv")
    if not os.path.isfile(csv_path):
        # Wildcard fallback — the PO must appear in the name as a whole number
        # (PO 31654 must not pick up 316542.csv: another order's address).
        matches = [m for m in glob.glob(os.path.join(PDFS_DIR, f"*{client_po}*.csv"))
                   if tc.names_number(m, client_po)]
        if matches:
            matches.sort(key=lambda x: os.path.getmtime(x), reverse=True)
            csv_path = matches[0]
        else:
            log(f"[WARN] No address CSV found for PO {client_po} in: {PDFS_DIR}")
            return {}

    log(f"[INFO] Loading address from: {csv_path}")
    for enc in ("utf-8-sig", "utf-8", "latin-1", "cp1252"):
        try:
            with open(csv_path, "r", encoding=enc, newline="") as fh:
                reader = csv.DictReader(fh)
                for row in reader:
                    return {
                        "company":   row.get("shipToCompany",   "").strip(),
                        "attention": row.get("shipToAttention", "").strip(),
                        "street":    row.get("shipToStreet",    "").strip(),
                        "city":      row.get("shipToCity",      "").strip(),
                        "state":     row.get("shipToState",     "").strip().upper(),
                        "zip":       row.get("shipToZip",       "").strip(),
                    }
        except Exception as e:
            log(f"[WARN] Could not read {csv_path} ({enc}): {e}")

    log(f"[WARN] Address CSV appears empty: {csv_path}")
    return {}


def wait_for_address_data(client_po: str):
    """Return ship-to data for client_po, pausing when the address CSV is missing.

    If no CSV with a usable ship-to address is found, emit an '[ADDRESS_MISSING]'
    marker line (the TSG app watches for it and shows a Try Again / Skip popup)
    and wait for the decision:
      - 'retry <po>' -> look for the CSV again
      - 'skip <po>'  -> return None so the caller skips this order
    Replies tagged with a different PO are ignored, and so is anything typed
    before the prompt appeared.  Never proceeds with a blank address form.
    """
    while True:
        addr = load_address_from_csv(client_po)
        if addr and addr.get("street"):
            return addr
        decision = tc.ask_address_decision(client_po, [
            "",
            f"[WARN] No usable address CSV found for Client PO {client_po} in {PDFS_DIR}",
            f"[ADDRESS_MISSING] {client_po}",
            "[ACTION REQUIRED] Missing ship-to address — choose Try Again or Skip in the TSG app.",
            f"(Running standalone? Type 'retry {client_po}' or 'skip {client_po}' and press Enter.)",
        ])
        if decision == "skip":
            log(f"[INFO] Skipping Client PO {client_po} — no ship-to address.")
            return None
        log(f"[INFO] Checking again for the address CSV of Client PO {client_po}...")


# ═══════════════════════════════════════════════════════════════════════════════
#  BROWSER STEPS
# ═══════════════════════════════════════════════════════════════════════════════

def login(driver) -> None:
    """Sign in (only if needed) and confirm it worked.  Safe to call again
    mid-run when the session has expired."""
    log("[INFO] Navigating to Propper login page...")
    for round_no in (1, 2):
        _goto(driver, LOGIN_URL)        # answers Webscale's human check first, if it is up
        if not _on_login_page(driver) and _logged_in(driver):
            log("[OK] Already signed in to Propper.")
            return
        wait = WebDriverWait(driver, WAIT_LONG)

        email_el = wait.until(EC.presence_of_element_located((By.NAME, "login[username]")))
        email_el.clear()
        email_el.send_keys(USERNAME)

        pass_el = driver.find_element(By.NAME, "login[password]")
        pass_el.clear()
        pass_el.send_keys(PASSWORD)

        # Sign In button: <button name="send">…</button>
        sign_in = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "button[name='send']")))
        safe_click(driver, sign_in)

        # Either we leave the login page, Magento re-shows it with an error, or
        # the protection layer answers instead of the site.
        def outcome():
            if _site_block_state(driver):
                return "blocked"
            if not _on_login_page(driver) and _logged_in(driver):
                return "ok"
            err = _page_errors(driver)
            return ("err:" + err) if (err and _on_login_page(driver)) else None

        res = tc.wait_until(outcome, timeout=WAIT_XLONG, poll=0.4, desc="Propper to accept the login")
        if res == "blocked" and round_no == 1:
            handle_site_block(driver)   # raises SiteBlocked if it cannot be cleared
            continue
        if res == "blocked":
            raise SiteBlocked(_site_block_state(driver) or "forbidden",
                              "Propper's protection page keeps answering instead of the login.")
        if res != "ok":
            raise RuntimeError("Propper rejected the login — check the Propper email/password in "
                               f"Manage Profiles. The site said: {res[4:]}")
        log("[OK] Logged in to Propper.")
        return


def upload_and_add_to_cart(driver, csv_path: str) -> None:
    """Quick Order page: upload the CSV, wait for the site to resolve every
    row, Add to Cart, and land on the cart page."""
    log("[INFO] Navigating to Quick Order page...")
    _goto(driver, QUICKORDER_URL)
    wait = WebDriverWait(driver, WAIT_LONG)

    # Locate the hidden file input and send the file path directly
    file_input = wait.until(
        EC.presence_of_element_located((By.CSS_SELECTOR, "input#customer_sku_csv[type='file']")))
    driver.execute_script(
        "arguments[0].style.cssText = 'opacity:1; display:block; visibility:visible;';", file_input)
    file_input.send_keys(os.path.abspath(csv_path))
    log(f"[INFO] CSV file sent to input: {csv_path}")

    # The Add to Cart button enables once every row resolved; a bad row shows
    # its error and keeps the button disabled (so an order with a rejected SKU
    # is reported for what it is instead of timing out).
    def parsed():
        errs = _quickorder_errors(driver)
        if errs:
            return ("errors", errs)
        btns = driver.find_elements(By.CSS_SELECTOR, "button.tocart[title='Add to Cart']")
        if btns and btns[0].is_displayed() and not btns[0].get_attribute("disabled"):
            return ("ready", btns[0])
        return None

    kind, value = tc.wait_until(parsed, timeout=60, poll=0.4,
                                desc="Quick Order to read the upload file")
    if kind == "errors":
        debug_dump(driver, "quickorder_row_errors")
        raise tc.OrderAbort(f"Propper's Quick Order rejected line(s) of the upload file: {value}")

    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", value)
    safe_click(driver, value)
    log("[INFO] Clicked Add to Cart.")
    WebDriverWait(driver, WAIT_XLONG).until(EC.url_contains("checkout/cart"))
    _wait_page_loaded(driver)
    log("[OK] On cart page.")


def _checkout_step(driver):
    """'payment', 'shipping', or None while the checkout page is still loading."""
    try:
        url = driver.current_url or ""
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return None
    if "/checkout/" not in url or "/checkout/cart" in url:
        return None
    if _payment_step_active(driver):
        return "payment"
    if tc.js_visible(driver, ".shipping-address-item, button.action-show-popup, #co-shipping-form"):
        return "shipping"
    return None


def proceed_to_checkout(driver) -> None:
    """Cart page -> checkout, and wait until the checkout has actually rendered
    one of its steps.  The button is re-found on every try (the cart page
    re-renders it) and clicked again if the page did not move."""
    if "/checkout/cart" not in (driver.current_url or ""):
        _goto(driver, CART_URL)
    _magento_settled(driver)

    def find_button():
        for e in driver.find_elements(By.CSS_SELECTOR, "a[title='Proceed to Checkout'], "
                                                       "button[title='Proceed to Checkout']"):
            try:
                if e.is_displayed():
                    return e
            except StaleElementReferenceException:
                continue
        return None

    left_cart = False
    for attempt in range(1, 5):
        try:
            link = tc.wait_until(find_button, timeout=WAIT_LONG, poll=0.3,
                                 desc="the Proceed to Checkout button")
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", link)
            safe_click(driver, link)
        except StaleElementReferenceException:
            time.sleep(0.5)
            continue
        log("[INFO] Clicked Proceed to Checkout.")
        try:
            tc.wait_until(lambda: "/checkout/cart" not in (driver.current_url or "")
                          and "/checkout" in (driver.current_url or ""),
                          timeout=10, poll=0.3, desc="the browser to leave the cart page")
            left_cart = True
            break
        except TimeoutException:
            log(f"[WARN] Still on the cart page after clicking Proceed to Checkout (try {attempt}/4).")
    if not left_cart:
        raise RuntimeError("Proceed to Checkout did not leave the cart page.")
    step = tc.wait_until(lambda: _checkout_step(driver), timeout=WAIT_XLONG, poll=0.4,
                         desc="the checkout page to finish loading")
    _wait_for_overlay_gone(driver, timeout=20)
    log(f"[OK] On checkout page ({step} step).")


def _ko_set_value(driver, el, value: str) -> None:
    """Type a value into a Knockout-bound input so the KO observable updates.

    Knockout uses valueUpdate:'keyup' — it reads el.value on every keyup event
    and stores it in the observable.  Setting el.value via JS + synthetic events
    does NOT update the observable; KO then overwrites the DOM back to empty the
    moment focus moves away.  The only reliable fix is real send_keys() which
    fires genuine keyboard events that update the KO observable directly.
    """
    from selenium.webdriver.common.action_chains import ActionChains
    from selenium.webdriver.common.keys import Keys

    # Focus the element
    try:
        driver.execute_script("arguments[0].focus();", el)
    except Exception:
        pass
    try:
        el.click()
    except Exception:
        pass

    # Select-all + Delete to clear existing content without el.clear()
    # (el.clear() can trigger KO to re-write empty string into the observable)
    try:
        ActionChains(driver).key_down(Keys.CONTROL).send_keys("a").key_up(Keys.CONTROL).perform()
        ActionChains(driver).send_keys(Keys.DELETE).perform()
    except Exception:
        try:
            el.clear()
        except Exception:
            pass

    # Type character by character — each keystroke fires a real keyup event
    # that Knockout's valueUpdate:'keyup' listener picks up and saves
    if value:
        el.send_keys(value)


def _wait_for_address_form(driver, timeout: int = WAIT_XLONG) -> None:
    """Wait until #opc-new-shipping-address is visible and firstname is interactive.

    Knockout controls visibility via isFormPopUpVisible() which toggles the
    element's inline style.  When visible the div has style="" (empty); when
    hidden it has style="display:none;".
    """
    log("[INFO] Waiting for address form to become visible...")
    end = time.time() + timeout

    while time.time() < end:
        try:
            container = driver.find_element(By.ID, "opc-new-shipping-address")
            style = container.get_attribute("style") or ""
            if "display:none" in style.replace(" ", "") or \
               "display: none" in style:
                time.sleep(0.4)
                continue

            # Container is visible — confirm firstname is usable
            try:
                fn = container.find_element(By.NAME, "firstname")
                if fn.is_displayed() and fn.is_enabled():
                    log("[INFO] Address form is open and ready.")
                    return
            except NoSuchElementException:
                pass
        except NoSuchElementException:
            pass

        time.sleep(0.4)

    raise TimeoutException(
        f"Address form (#opc-new-shipping-address) did not become interactive "
        f"within {timeout}s after clicking New Address."
    )


def _selected_address_text(driver) -> str:
    """Text of the address the shipping step shows as selected ('' if none)."""
    try:
        return driver.execute_script(r"""
            var e = [...document.querySelectorAll('.shipping-address-item.selected-item')]
                    .filter(function(x){ return x.offsetParent; })[0];
            return e ? (e.innerText || '') : '';
        """) or ""
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return ""


def _payment_block_text(driver, which: str) -> str:
    """'ship-to' / 'ship-via' block of the payment page's summary ('' if absent)."""
    try:
        return driver.execute_script(
            "var e = document.querySelector('.opc-block-shipping-information .' + arguments[0]);"
            "return e ? (e.innerText || '') : '';", which) or ""
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return ""


def _address_problems(shown: str, addr: dict) -> list:
    """What is wrong with the address the page shows, versus the PO's ([] = fine).
    Magento shows the address exactly as typed, so this is a strict check."""
    t = " ".join((shown or "").upper().replace(",", " ").split())
    if not t:
        return ["no ship-to address is shown"]
    problems = []
    z = zip5(addr.get("zip", ""))
    if z and z not in t:
        problems.append(f"ZIP {z} is missing")
    street = " ".join(str(addr.get("street", "")).upper().replace(",", " ").split())
    if street and street not in t:
        problems.append(f"street '{addr.get('street')}' is missing")
    city = " ".join(str(addr.get("city", "")).upper().split())
    if city and city not in t:
        problems.append(f"city '{addr.get('city')}' is missing")
    company = " ".join(str(addr.get("company", "")).upper().replace(",", " ").split())
    if company and company not in t:
        problems.append(f"name '{addr.get('company')}' is missing")
    return problems


def _address_form_open(driver) -> bool:
    try:
        return bool(driver.execute_script(r"""
            var c = document.getElementById('opc-new-shipping-address');
            if (!c || !c.offsetParent) return false;
            var f = c.querySelector("[name='firstname']");
            return !!(f && f.offsetParent);
        """))
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return False


def _close_address_form(driver) -> None:
    """Close the New Address popup if it was left open (recovery)."""
    if not _address_form_open(driver):
        return
    try:
        driver.execute_script(r"""
            var b = [...document.querySelectorAll(".new-shipping-address-modal button.action-close, "
                    + ".new-shipping-address-modal button.action-hide-popup")]
                    .filter(function(e){ return e.offsetParent; })[0];
            if (b) b.click();
        """)
        time.sleep(0.8)
    except Exception as e:
        if tc.is_browser_dead(e):
            raise


def shipping_address_done(driver, addr: dict) -> bool:
    """True when the checkout already carries THIS order's ship-to."""
    if _address_form_open(driver):
        return False
    step = _checkout_step(driver)
    if step == "payment":
        return not _address_problems(_payment_block_text(driver, "ship-to"), addr)
    if step == "shipping":
        return not _address_problems(_selected_address_text(driver), addr)
    return False


def _type_ko_field(driver, el, value: str, label: str) -> None:
    """Type into a Knockout-bound field and confirm the field kept the value."""
    for attempt in (1, 2):
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
        _ko_set_value(driver, el, value)
        got = (el.get_attribute("value") or "").strip()
        if got == (value or "").strip():
            log(f"[INFO] {label}: {value}")
            return
        log(f"[WARN] {label} shows {got!r} after typing {value!r} (attempt {attempt}/2).")
    raise RuntimeError(f"The {label} field would not take {value!r}.")


def fill_shipping_address(driver, addr: dict, client_po: str = "") -> None:
    """Make the checkout ship to THIS order's address and prove it.

    Handles every way the shipping step can present itself:
      * fresh step with a 'New Address' button          -> click it, fill, Ship Here
      * a new address was already added (button hidden) -> click its 'Edit', refill
      * checkout resumed on the PAYMENT step            -> accepted only if the
        ship-to shown there is this order's; otherwise back to the shipping step
    """
    step = tc.wait_until(lambda: _checkout_step(driver), timeout=WAIT_XLONG, poll=0.4,
                         desc="the checkout page")
    if step == "payment":
        shown = _payment_block_text(driver, "ship-to")
        problems = _address_problems(shown, addr)
        if not problems:
            log("[INFO] Checkout resumed on the PAYMENT step and already ships to this order's address.")
            return
        log("[WARN] Checkout resumed on the PAYMENT step with a different ship-to "
            f"({'; '.join(problems)}) — going back to fix the shipping address.")
        _goto(driver, CHECKOUT_URL + "#shipping")
        tc.wait_until(lambda: _checkout_step(driver) == "shipping", timeout=WAIT_XLONG, poll=0.4,
                      desc="the shipping step")
    _wait_for_overlay_gone(driver, timeout=20)

    if not _address_form_open(driver):
        if not _address_problems(_selected_address_text(driver), addr):
            log("[INFO] The shipping step already has this order's address selected.")
            return

        def opener():
            for css in ("button.action-show-popup",                         # New Address
                        ".shipping-address-item.selected-item button.edit-address-link",
                        "button.edit-address-link"):                        # Edit (address already added)
                for e in driver.find_elements(By.CSS_SELECTOR, css):
                    try:
                        if e.is_displayed():
                            return e
                    except StaleElementReferenceException:
                        continue
            return None

        btn = tc.wait_until(opener, timeout=WAIT_LONG, poll=0.4,
                            desc="the New Address / Edit button on the shipping step")
        label = (btn.text or "").strip() or "New Address"
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
        safe_click(driver, btn)
        log(f"[INFO] Clicked '{label}'.")
    _wait_for_address_form(driver, timeout=WAIT_XLONG)

    # ── Scope all field lookups to #co-shipping-form ──────────────────────────
    def get_field(name_attr: str):
        """Return a visible, enabled input/select inside #co-shipping-form."""
        try:
            form = driver.find_element(By.ID, "co-shipping-form")
            for el in form.find_elements(By.NAME, name_attr):
                if el.is_displayed() and el.is_enabled():
                    return el
        except NoSuchElementException:
            pass
        for el in driver.find_elements(By.NAME, name_attr):
            if el.is_displayed() and el.is_enabled():
                return el
        raise NoSuchElementException(
            f"Could not find a visible+enabled field with name='{name_attr}' "
            "inside the shipping address form.")

    # First name -> Company; Last name -> Attention (Client PO if blank)
    attention_val = addr.get("attention", "")
    if not attention_val.strip():
        attention_val = client_po
        log(f"[INFO] Attention is blank — using Client PO as lastname: {attention_val}")
    _type_ko_field(driver, get_field("firstname"), addr.get("company", ""), "firstname (Company)")
    _type_ko_field(driver, get_field("lastname"), attention_val, "lastname (Attention)")
    _type_ko_field(driver, get_field("street[0]"), addr.get("street", ""), "street")
    # Editing an earlier address: make sure old extra street lines do not survive.
    for extra in ("street[1]", "street[2]"):
        try:
            el = get_field(extra)
            if (el.get_attribute("value") or "").strip():
                _type_ko_field(driver, el, "", extra)
        except NoSuchElementException:
            pass

    # Country — United States must be selected before the state list renders
    country_el = get_field("country_id")
    Select(country_el).select_by_value("US")
    driver.execute_script(
        "arguments[0].dispatchEvent(new Event('change', {bubbles:true}));", country_el)
    log("[INFO] country_id set to US")

    state_abbrev = addr.get("state", "").upper()
    region_val = STATE_TO_REGION_ID.get(state_abbrev, "")
    if not region_val:
        raise tc.OrderAbort(f"State '{state_abbrev}' in the address CSV is not one Propper's "
                            "checkout lists. Fix the CSV or place this order by hand.")
    st_select = tc.wait_until(lambda: get_field("region_id"), timeout=WAIT_SHORT, poll=0.3,
                              desc="the state dropdown")
    Select(st_select).select_by_value(region_val)
    driver.execute_script(
        "arguments[0].dispatchEvent(new Event('change', {bubbles:true}));", st_select)
    if (st_select.get_attribute("value") or "") != region_val:
        raise RuntimeError(f"The state dropdown would not take {state_abbrev}.")
    log(f"[INFO] region_id: {state_abbrev} -> {region_val}")

    _type_ko_field(driver, get_field("city"), addr.get("city", ""), "city")
    _type_ko_field(driver, get_field("postcode"), zip5(addr.get("zip", "")) or addr.get("zip", ""), "postcode")
    _type_ko_field(driver, get_field("telephone"), PHONE_NUMBER, "telephone")

    # "Save in address book" must be OFF — customer addresses do not belong in
    # the account's address book.
    try:
        save_cb = driver.find_element(By.ID, "shipping-save-in-address-book")
        if save_cb.is_displayed() and save_cb.is_selected():
            safe_click(driver, save_cb)
            if save_cb.is_selected():
                driver.execute_script("arguments[0].click();", save_cb)
            if save_cb.is_selected():
                raise RuntimeError("Could not untick 'Save in address book'.")
            log("[INFO] Unchecked 'Save in address book'.")
    except NoSuchElementException:
        pass

    log("[INFO] Clicking Ship Here...")
    ship_here_btn = None
    for css in ("button.action.primary.action-save-address", "button.action-save-address"):
        for el in driver.find_elements(By.CSS_SELECTOR, css):
            try:
                if el.is_displayed() and el.is_enabled():
                    ship_here_btn = el
                    break
            except StaleElementReferenceException:
                continue
        if ship_here_btn:
            break
    if not ship_here_btn:
        raise NoSuchElementException("Could not locate the Ship Here button.")
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", ship_here_btn)
    safe_click(driver, ship_here_btn)
    log("[INFO] Clicked Ship Here.")

    # Proof: the popup closes and the selected address is this order's.
    def accepted():
        if _address_form_open(driver):
            return False
        return not _address_problems(_selected_address_text(driver), addr)

    try:
        tc.wait_until(accepted, timeout=WAIT_LONG, poll=0.4,
                      desc="the shipping step to show this order's address as selected")
    except TimeoutException:
        said = _page_errors(driver)
        shown = " | ".join(x.strip() for x in _selected_address_text(driver).splitlines() if x.strip())
        debug_dump(driver, "ship_here_not_accepted")
        raise RuntimeError(
            "Ship Here did not take the address"
            + (f" — the form says: {said}" if said else "")
            + (f". Selected address is still: {shown}" if shown else "."))
    shown = " | ".join(x.strip() for x in _selected_address_text(driver).splitlines() if x.strip())
    log(f"[OK] Shipping address selected and verified: {shown}")


def _wait_for_overlay_gone(driver, timeout: int = 20) -> None:
    """Wait for Magento's loading overlays to disappear.

    Checked in the page with one script call: the old version held element
    handles while the checkout was re-rendering and intermittently died with a
    stale-element error (seen in the 2026-12-01 dry run)."""
    end = time.time() + timeout
    while time.time() < end:
        try:
            busy = driver.execute_script(r"""
                return [...document.querySelectorAll(
                        ".loading-mask, ._block-content-loading, [data-role='loader'], .loader")]
                    .some(function(e){
                        return !!(e.offsetParent || e.getClientRects().length)
                               && getComputedStyle(e).visibility !== 'hidden'; });
            """)
        except Exception as e:
            if tc.is_browser_dead(e):
                raise
            busy = True
        if not busy:
            return
        time.sleep(0.3)


_SHIPPER_ENTERED = {"number": ""}    # read back from the field on the shipping step, for the review


def _do_fill_shipping_method(driver) -> None:
    """Select FedEx Ground and enter the account number; confirm both stuck."""
    wait = WebDriverWait(driver, WAIT_LONG)
    _wait_for_overlay_gone(driver, timeout=20)

    carrier_select_el = wait.until(EC.element_to_be_clickable((By.ID, "shippingnumber")))
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", carrier_select_el)
    Select(carrier_select_el).select_by_value(SHIPPING_METHOD)
    if (carrier_select_el.get_attribute("value") or "") != SHIPPING_METHOD:
        raise RuntimeError("The carrier dropdown would not take FedEx Ground.")
    log(f"[INFO] Selected carrier: FedEx Ground ({SHIPPING_METHOD})")

    acct_input = wait.until(
        EC.element_to_be_clickable((By.ID, "propper_shippingnumber_shipping_number")))
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", acct_input)
    driver.execute_script("arguments[0].focus();", acct_input)
    driver.execute_script("arguments[0].value = '';", acct_input)
    acct_input.send_keys(ACCOUNT_NUMBER)
    if (acct_input.get_attribute("value") or "").strip() != ACCOUNT_NUMBER:
        raise RuntimeError("The shipper account number field did not keep the number.")
    _SHIPPER_ENTERED["number"] = (acct_input.get_attribute("value") or "").strip()
    log(f"[INFO] Entered account number: {ACCOUNT_NUMBER}")


def fill_shipping_method_and_next(driver) -> None:
    """Carrier + account number, then Next — and wait for the PAYMENT step.

    The old version looked 3-7s after clicking Next for whether the carrier
    dropdown was still visible; Magento keeps it on screen while it loads the
    payment step, so a normal slow transition was read as "kicked back", and
    the retry then waited out a 25s timeout.  ~25s was lost on EVERY order.
    Now the only success signal is the payment step itself."""
    if _payment_step_active(driver):
        log("[INFO] Checkout is already on the PAYMENT step — shipping method already chosen.")
        return

    last = ""
    for attempt in range(1, 4):
        log(f"[INFO] Shipping method fill — attempt {attempt}...")
        try:
            _do_fill_shipping_method(driver)
        except Exception as e:
            if tc.is_browser_dead(e):
                raise
            if _payment_step_active(driver):
                log("[INFO] Payment step appeared while setting the shipping method.")
                return
            last = tc.short_err(e)
            log(f"[WARN] Could not fill the shipping method (attempt {attempt}): {last}")
            time.sleep(1.5)
            continue

        next_btn = None
        for e in driver.find_elements(By.CSS_SELECTOR, "button[data-role='opc-continue']"):
            if e.is_displayed() and e.is_enabled():
                next_btn = e
                break
        if next_btn is None:
            if _payment_step_active(driver):
                return
            last = "the Next button is not available"
            time.sleep(1.5)
            continue
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", next_btn)
        safe_click(driver, next_btn)
        log("[INFO] Clicked Next.")

        def outcome():
            if _payment_step_active(driver):
                return "payment"
            err = _page_errors(driver)
            return ("err:" + err) if err else None
        try:
            res = tc.wait_until(outcome, timeout=WAIT_XLONG, poll=0.4,
                                desc="the payment step to load")
        except TimeoutException:
            last = "still on the shipping step 45s after clicking Next"
            log(f"[WARN] {last} — retrying.")
            continue
        if res == "payment":
            log("[OK] Moved past shipping step.")
            return
        last = res[4:]
        log(f"[WARN] The site reported: {last} — retrying.")
        time.sleep(1.0)

    debug_dump(driver, "shipping_step_stuck")
    raise RuntimeError(f"Could not get past the shipping-method step: {last}")


_PO_INPUT_CSS = "input#po_number, input[name='payment[po_number]']"


def _po_input(driver):
    for e in driver.find_elements(By.CSS_SELECTOR, _PO_INPUT_CSS):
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


def _po_radio_selected(driver) -> bool:
    try:
        els = driver.find_elements(By.ID, "purchaseorder")
        return bool(els) and els[0].is_selected()
    except StaleElementReferenceException:
        return False


def payment_ready(driver, po_number: str) -> bool:
    return (_payment_step_active(driver) and _po_radio_selected(driver)
            and po_field_value(driver) == po_text_for(po_number))


def fill_payment(driver, po_number: str) -> None:
    """Select Purchase Order and enter the PO number; confirm both stuck."""
    wait = WebDriverWait(driver, WAIT_LONG)
    log("[INFO] Waiting for Purchase Order radio button...")
    po_radio = wait.until(EC.element_to_be_clickable((By.ID, "purchaseorder")))
    if not po_radio.is_selected():
        safe_click(driver, po_radio)
        log("[INFO] Selected Purchase Order payment method.")
    tc.wait_until(lambda: _po_radio_selected(driver), timeout=WAIT_SHORT, poll=0.3,
                  desc="the Purchase Order option to be selected")

    po_text = po_text_for(po_number)
    log(f"[INFO] Entering PO number: '{po_text}'")
    po_input = tc.wait_until(lambda: _po_input(driver), timeout=WAIT_LONG, poll=0.3,
                             desc="the PO number field")
    # Real keystrokes: the field is Knockout-bound and drops values set by JS.
    _ko_set_value(driver, po_input, po_text)
    tc.wait_until(lambda: po_field_value(driver) == po_text, timeout=5, poll=0.3,
                  desc="the PO number field to hold the PO")
    log(f"[OK] PO number entered: '{po_text}'")


def _on_success_page(driver) -> bool:
    """Propper's order-confirmation page — recognised by its address, by the
    order-number link the old script read, or by its wording, so a change to
    any one of them cannot make a placed order look unplaced."""
    try:
        if "/checkout/onepage/success" in (driver.current_url or ""):
            return True
        return bool(driver.execute_script(r"""
            if (document.querySelector('a.order-number strong, .checkout-success .order-number')) return true;
            var t = (document.body && document.body.innerText) || '';
            return /thank you for your (purchase|order)/i.test(t) || /your order (number|#) is/i.test(t);
        """))
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        return False


def _read_success_order_number(driver, timeout: float = 20) -> str:
    """Order number from Magento's success page ('' if it cannot be read)."""
    end = time.time() + timeout
    while time.time() < end:
        if _site_block_state(driver):
            # Seen live 2026-12-01: the order was created, the browser was sent to
            # the confirmation address, and Webscale answered it with "Forbidden".
            log("[WARN] Propper's protection page came back instead of the order confirmation — "
                "the order number cannot be read from this page.")
            return ""
        try:
            num = driver.execute_script(r"""
                var a = document.querySelector('a.order-number strong, .checkout-success .order-number strong, '
                                               + '.checkout-success p span');
                var t = a ? (a.innerText || '').trim() : '';
                if (/^\d{5,}$/.test(t)) return t;
                var m = (document.body.innerText || '').match(/order\s*(?:number|#)\s*(?:is)?\s*:?\s*#?\s*(\d{5,})/i);
                return m ? m[1] : '';
            """) or ""
        except Exception as e:
            if tc.is_browser_dead(e):
                raise
            num = ""
        if num:
            return num
        time.sleep(0.5)
    return ""


def _place_order_button(driver):
    for e in driver.find_elements(By.CSS_SELECTOR, "button[data-role='review-save'][title='Place Order']"):
        try:
            if e.is_displayed():
                return e
        except StaleElementReferenceException:
            continue
    return None


def checkout_snapshot(driver) -> dict:
    """What the payment page says right now — for the review summary."""
    def flat(t):
        return " | ".join(x.strip() for x in (t or "").splitlines() if x.strip())
    try:
        totals = driver.execute_script(r"""
            return [...document.querySelectorAll('.opc-block-summary tr')].map(function(e){
                return (e.innerText || '').replace(/\s+/g, ' ').trim(); }).filter(Boolean);
        """) or []
    except Exception as e:
        if tc.is_browser_dead(e):
            raise
        totals = []
    grand = next((t for t in totals if t.lower().startswith("order total")), "")
    return {
        "ship_to": flat(_payment_block_text(driver, "ship-to")).replace("Ship To: | edit | ", ""),
        "ship_via": flat(_payment_block_text(driver, "ship-via")).replace("Shipping Method: | edit | ", ""),
        "total": grand.replace("Order Total", "").strip(),
        "po_field": po_field_value(driver),
    }


def pre_submit_verify(driver, po_number: str, expected_items: dict, addr: dict) -> None:
    """Everything that must be true the instant before Place Order.  Raises
    RuntimeError naming the first thing that is off."""
    if not _payment_step_active(driver):
        raise RuntimeError("the checkout is not on the payment step")
    verify_propper_checkout_summary(driver, expected_items, "pre-submit")
    problems = _address_problems(_payment_block_text(driver, "ship-to"), addr)
    if problems:
        raise RuntimeError("ship-to on the payment page: " + "; ".join(problems))
    via = " ".join(_payment_block_text(driver, "ship-via").split())
    if "fedex ground" not in via.lower():
        raise RuntimeError(f"shipping method is not FedEx Ground on our account (page shows: {via!r})")
    if not _po_radio_selected(driver):
        raise RuntimeError("the Purchase Order payment option is not selected")
    want = po_text_for(po_number)
    held = po_field_value(driver)
    if held != want:
        raise RuntimeError(f"the PO field holds {held!r} instead of {want!r}")
    btn = _place_order_button(driver)
    if btn is None or not btn.is_enabled():
        raise RuntimeError("the Place Order button is not available")


def place_order(driver, po_number: str = "", expected_items: dict = None) -> str:
    """Click Place Order and return Propper's order number ('' if the success
    page showed but its number could not be read).

    Raises RuntimeError while the order is provably NOT placed (the site
    refused it and the items are still in the cart) — safe to retry.  Raises
    tc.SubmitUncertain when the click went out and neither the success page
    nor a clear refusal followed — never retried automatically.

    The old version slept 5s, looked for one specific error, then logged
    "[OK] Order placed" and recorded it — whether or not a confirmation page
    ever appeared."""
    for attempt in (1, 2):
        btn = tc.wait_until(lambda: _place_order_button(driver), timeout=WAIT_LONG, poll=0.3,
                            desc="the Place Order button")
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
        # Checkpoint FIRST: if the run dies between this click and the success
        # page, the next run must not place the order again.
        if not tsg_runlog.record_submitting(WORKSPACE_DIR, po_number, "propper"):
            raise RuntimeError("The placed-orders record could not be written, so the order was NOT "
                               "placed (close anything that has placed_orders.json open).")
        # Only messages that appear AFTER the click count as the site's answer.
        already_showing = set(_page_error_list(driver))
        log("[INFO] Clicking Place Order...")
        safe_click(driver, btn)

        def outcome():
            if _on_success_page(driver):
                return "success"
            fresh = [m for m in _page_error_list(driver) if m not in already_showing]
            return ("err:" + " | ".join(fresh)) if fresh else None
        try:
            res = tc.wait_until(outcome, timeout=90, poll=0.5, desc="Propper's order confirmation")
        except TimeoutException:
            debug_dump(driver, "no_confirmation_page")
            raise tc.SubmitUncertain("Place Order was clicked but neither the confirmation page "
                                     "nor an error appeared within 90s")
        if res != "success":
            # A message can flash while the order is still going through — give
            # the confirmation page a few more seconds before believing it.
            try:
                tc.wait_until(lambda: _on_success_page(driver), timeout=8, poll=0.5,
                              desc="the confirmation page")
                res = "success"
            except TimeoutException:
                pass

        if res == "success":
            order_id = _read_success_order_number(driver)
            if order_id:
                log(f"[OK] Propper order number: {order_id}")
            else:
                log("[WARN] Confirmation page reached but the order number could not be read.")
                debug_dump(driver, "no_confirmation_number")
            return order_id

        err = res[4:]
        log(f"[WARN] Propper answered Place Order with an error: {err}")
        if re.search(r"purchase order number is a required field", err, re.I) and attempt == 1 and po_number:
            # Known: the Knockout-bound PO field can drop its value if the page
            # sat idle.  Nothing was placed — re-enter and try once more.
            tsg_runlog.clear_entry(WORKSPACE_DIR, po_number, "propper")
            log("[WARN] PO field lost its value — re-entering and retrying...")
            fill_payment(driver, po_number)
            continue

        # Any other refusal: prove nothing was placed by checking the cart
        # (placing an order empties it).  Checked after a pause, and it must
        # still hold exactly this order.
        debug_dump(driver, "place_order_refused")
        time.sleep(4)
        still_there = None
        try:
            still_there = propper_cart_items(driver, navigate=True)
        except Exception as ce:
            if tc.is_browser_dead(ce):
                raise
        want = {k.upper(): v for k, v in (expected_items or {}).items()}
        if still_there and (not want or still_there == want):
            tsg_runlog.clear_entry(WORKSPACE_DIR, po_number, "propper")
            raise RuntimeError(f"Propper refused the order ({err}); the items are still in the "
                               "cart, so nothing was placed.")
        raise tc.SubmitUncertain(f"Propper showed an error after Place Order ({err}) but the cart "
                                 "is now empty — the order may have gone through")
    raise tc.SubmitUncertain("Place Order kept failing on the PO field")


def review_and_submit(driver, po_number: str, client_po: str, expected_items: dict, addr: dict):
    """The review pause and the submit.  Returns (status, order_id, detail)
    with status 'placed', 'skipped' or 'dry_run_ok'.  See the Ariat script's
    function of the same name — the pause tolerates an early/double click, an
    order placed by hand in the browser, and a page that no longer checks out."""
    first_pass = True
    while True:
        # Heal the PO field silently: it is known to empty itself when idle.
        try:
            if _payment_step_active(driver) and _po_input(driver) is not None \
                    and po_field_value(driver) != po_text_for(po_number):
                log("[INFO] PO field is not holding the PO — re-entering it.")
                fill_payment(driver, po_number)
        except Exception as e:
            if tc.is_browser_dead(e):
                raise

        try:
            pre_submit_verify(driver, po_number, expected_items, addr)
            blocked = ""
        except Exception as e:
            if tc.is_browser_dead(e):
                raise
            blocked = tc.short_err(e)

        snap = checkout_snapshot(driver)
        units = sum(expected_items.values())
        if tc.DRY_RUN:
            if blocked:
                raise RuntimeError(f"not ready to submit: {blocked}")
            shot = tc.review_screenshot(driver, WORKSPACE_DIR, "propper", po_number)
            log(f"[DRY_RUN] PO {po_number}: every pre-submit check passed — {expected_items}, "
                f"total {snap['total']}, ship to {snap['ship_to']}, via {snap['ship_via']}. Submit skipped.")
            if shot:
                log(f"[DRY_RUN] Review screenshot: {shot}")
            return ("dry_run_ok", "", "all checks passed; submit skipped (dry run)")

        summary = {
            "client_po": client_po,
            "expected_units": units,
            "units": str(units) if not blocked else "",
            "items": ", ".join(f"{k} x{v}" for k, v in expected_items.items()),
            "lines": [{"item": k, "size": "", "qty": v} for k, v in expected_items.items()],
            "total": snap["total"],
            "ship_to": snap["ship_to"],
            "ship_via": snap["ship_via"],
            "shipper_number": _SHIPPER_ENTERED["number"],
            "po_field": snap["po_field"],
            "warnings": [],
            "blocked": blocked,
            "browser_mode": tc.BROWSER_MODE,
        }

        if tc.AUTO_SUBMIT and first_pass and not blocked:
            log(f"[AUTO_SUBMIT] PO {po_number}: every check passed — submitting without a review pause "
                f"({summary['items']}, total {snap['total']}, ship to {snap['ship_to']}).")
            decision, value = "submit", None
        else:
            if tc.AUTO_SUBMIT and first_pass:
                log(f"[AUTO_SUBMIT] PO {po_number} needs a person to look at it first: {blocked}")
            if blocked:
                log(f"[REVIEW_BLOCKED] PO {po_number} is not ready to submit: {blocked}.")
                log("[REVIEW_BLOCKED] Fix it in the browser and click Finalize again, or Skip this order.")
            summary["screenshot"] = tc.review_screenshot(driver, WORKSPACE_DIR, "propper", po_number)
            log("")
            log("╔" + "═" * 56 + "╗")
            log("║  ⏸  REVIEW REQUIRED — PROPPER ORDER                     ║")
            log("╠" + "═" * 56 + "╣")
            log(f"║  PO Number : {po_number:<42} ║")
            log(f"║  Ship To   : {addr.get('company', '?'):<42} ║")
            log(f"║  City/St   : {(addr.get('city', '?') + ', ' + addr.get('state', '?')):<42} ║")
            log("╚" + "═" * 56 + "╝")
            log(f"[REVIEW] {summary['items']} | total {snap['total']} | via {snap['ship_via']}")
            log(f"[REVIEW] ship to: {snap['ship_to']}")
            was_hidden = tc.window_is_hidden(driver)
            if was_hidden:
                tc.show_window(driver)
            try:
                decision, value = tc.ask_review("propper", po_number, summary,
                                                condition=lambda: _on_success_page(driver))
            finally:
                if was_hidden:
                    tc.hide_window(driver)
        first_pass = False

        if decision == "condition":
            log(f"[INFO] PO {po_number} was placed by hand in the browser — recording it.")
            return ("placed", _read_success_order_number(driver), "placed by hand in the browser")
        if decision == "skip":
            return ("skipped", "", "skipped at review")
        if decision == "eof":
            return ("skipped", "", "nobody answered the review prompt (no input attached)")

        try:
            pre_submit_verify(driver, po_number, expected_items, addr)
        except Exception as e:
            if tc.is_browser_dead(e):
                raise
            log(f"[REVIEW_BLOCKED] Not submitting PO {po_number}: {tc.short_err(e)}.")
            continue
        log("[INFO] Confirmed — placing order...")
        order_id = place_order(driver, po_number=po_number, expected_items=expected_items)
        return ("placed", order_id, "")


def update_order_id_in_excel(excel_path: str, row_index: int, order_id: str) -> bool:
    """Write the vendor order ID into column M (index 12) of the Excel file.
    If the cell already has a value, append with ', ' as separator."""
    last_err = None
    for attempt in range(1, 4):
        try:
            log(f"[INFO] Updating Excel with Order ID: {order_id} (attempt {attempt})")

            # Targeted openpyxl write: only touch the one column-M cell so the
            # rest of the workbook (values, fonts, date formatting) is preserved.
            # A full pandas read/to_excel round-trip would reset all formatting.
            wb = load_workbook(excel_path)
            ws = wb.active
            cell = ws.cell(row=row_index + 2, column=13)  # +2: header row, 1-based

            existing = coerce_str(cell.value)

            if order_id in [t for t in re.split(r"[\s,;/]+", existing) if t]:
                log(f"[INFO] Order ID {order_id} is already in column M.")
                return True
            if existing:
                new_val = f"{existing}, {order_id}"
                log(f"[INFO] Appending: '{existing}' → '{new_val}'")
            else:
                new_val = order_id
                log(f"[INFO] Setting Order ID: '{new_val}'")

            cell.value = new_val
            tsg_runlog.save_workbook(wb, excel_path)    # whole file or nothing — never half a workbook
            log(f"[OK] Excel updated: {excel_path}")
            return True
        except Exception as e:
            # Most common cause: the workbook is open in Excel (PermissionError
            # on save).  Retry, then record the ID in a fallback file so a
            # placed order's ID is never lost.
            last_err = e
            log(f"[ERROR] Failed to update Excel (attempt {attempt}): {e}")
            time.sleep(2)

    try:
        fallback = os.path.join(WORKSPACE_DIR, "order_ids_fallback.txt")
        with open(fallback, "a", encoding="utf-8") as f:
            f.write(f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S}  row={row_index + 2}  order_id={order_id}\n")
        log(f"[WARN] Excel locked/unwritable — Order ID saved to {fallback}")
        log("[WARN] Close Processed_orders.xlsx in Excel and copy the ID into column M.")
    except Exception as e2:
        log(f"[ERROR] Could not write fallback order-id file either: {e2} (original error: {last_err})")
    return False


# ═══════════════════════════════════════════════════════════════════════════════
#  MAIN
# ═══════════════════════════════════════════════════════════════════════════════

def recover_propper(session, why: str = "") -> None:
    """Get back to a usable, signed-in session after a failed attempt:
    dead browser -> new browser + login; expired session -> log in again.
    The next attempt's cart guard and checkout reset clean up the rest."""
    if not session.alive():
        session.restart(why or "the browser window is gone")
        return
    driver = session.driver
    try:
        driver.get(CART_URL)
        _wait_page_loaded(driver)
        if _site_block_state(driver) == "captcha" and session.mode == "headless":
            _reopen_visible(session)
            return
        handle_site_block(driver)       # waits out a 'Forbidden', hands over a human check
        if _on_login_page(driver) or not _logged_in(driver):
            log("[RECOVER] The Propper session expired — signing in again.")
            login(driver)
        reset_checkout_state(driver)
    except SiteBlocked:
        raise                           # restarting the browser would only knock again
    except Exception as e:
        if not session.alive():
            session.restart("the browser died during recovery")
            return
        log(f"[RECOVER] Recovery hit a problem ({tc.short_err(e)}) — restarting the browser.")
        session.restart("soft recovery failed")


def _reopen_visible(session) -> None:
    """Propper wants a person and this run is headless: carry on in a real
    window (parked off-screen again once the check has been answered)."""
    log("[RECOVER] Propper is asking to confirm a person is present — reopening the browser as a "
        "real window so you can answer it.")
    session.mode = "background"
    session.start_hidden = False
    session.restart("the human check needs a visible window")   # login() hands the check over
    tc.hide_window(session.driver)


def _clear_site_block(session, err) -> None:
    """Get past Webscale's protection page, or raise SiteBlocked."""
    if not session.alive():
        session.restart("the browser window is gone")       # login() deals with the page
        return
    if getattr(err, "kind", "") == "captcha" and session.mode == "headless":
        _reopen_visible(session)
        return
    recover_propper(session, str(err))


def _safe_recover(session, why: str) -> None:
    global _SITE_REFUSING
    try:
        recover_propper(session, why)
    except tc.SiteBlocked as e:
        _SITE_REFUSING = f"Propper is refusing this PC ({e}). Nothing more was sent; run Propper again later."
        log(f"[SITE_BLOCK] {_SITE_REFUSING}")
    except Exception as e:
        log(f"[RECOVER] Recovery raised ({tc.short_err(e)}) — the next order will try again.")


def prepare_order(driver, po_number: str, client_po: str, addr: dict, csv_path: str,
                  expected_items: dict) -> None:
    """Everything up to 'ready for review'.  Each step is skipped if its result
    is already on the page, and must show its result before the next begins."""
    # CART GUARD — start from a verified-empty cart (leftovers from a crashed
    # run are what doubled orders).  Kept as-is only when it already holds
    # exactly this order (a step done by hand).
    current = propper_cart_items(driver, navigate=True)
    exp = {k.upper(): v for k, v in expected_items.items()}
    if current == exp:
        log("[INFO] The cart already holds exactly this order — keeping it.")
    else:
        if current:
            log(f"[CART_GUARD] Propper cart has leftover items from a previous run: {current}")
            propper_clear_cart(driver)
        else:
            log("[INFO] Cart check: Propper cart is empty — OK to upload.")
        reset_checkout_state(driver)
        tc.run_step(driver, "upload the order file", lambda: upload_and_add_to_cart(driver, csv_path),
                    attempts=2, recover=lambda: ensure_fresh_propper_cart(driver))
        verify_propper_cart(driver, expected_items, "after upload", navigate=False)

    tc.run_step(driver, "proceed to checkout", lambda: proceed_to_checkout(driver),
                done=lambda: _checkout_step(driver) is not None, attempts=2, verify_timeout=10)

    tc.run_step(driver, "shipping address",
                lambda: fill_shipping_address(driver, addr, client_po=client_po),
                done=lambda: shipping_address_done(driver, addr), attempts=2, verify_timeout=15,
                recover=lambda: _close_address_form(driver))

    def _method_done():
        return (_payment_step_active(driver)
                and "fedex ground" in _payment_block_text(driver, "ship-via").lower())

    def _method_action():
        if _payment_step_active(driver) and not _method_done():
            # resumed on payment with some other shipping method: go back
            _goto(driver, CHECKOUT_URL + "#shipping")
            tc.wait_until(lambda: _checkout_step(driver) == "shipping", timeout=WAIT_XLONG, poll=0.4,
                          desc="the shipping step")
        fill_shipping_method_and_next(driver)

    tc.run_step(driver, "shipping method (FedEx Ground on our account)", _method_action,
                done=_method_done, attempts=2, verify_timeout=15)

    tc.run_step(driver, "payment (Purchase Order + PO number)",
                lambda: fill_payment(driver, po_number),
                done=lambda: payment_ready(driver, po_number), attempts=3, verify_timeout=6)

    # Final quantity gate on the checkout's own summary.
    verify_propper_checkout_summary(driver, expected_items, "pre-review")


def process_order(session, order: dict, report) -> None:
    """One order, start to finish, with retries.  Never raises for an
    order-level problem — the outcome goes into the report and the run moves on."""
    t0 = time.time()
    po_number, client_po = order["po"], order["client_po"]
    csv_path = order["csv_path"]
    log("")
    log("─" * 60)
    log(f"[{order['n']}/{order['total']}] Processing order:")
    log(f"  PO number : {po_number}")
    log(f"  Client PO : {client_po}")
    log(f"  Order No  : {order['order_no']}")
    log(f"  CSV       : {os.path.basename(csv_path)}")
    log("─" * 60)

    # Look at the record again at the moment of placing: the pre-flight read it
    # once, but the sheet can list the same PO on two rows, and an earlier row
    # of THIS run may have placed it since.
    prior = tsg_runlog.already_placed(WORKSPACE_DIR, po_number, "propper")
    if prior:
        if tsg_runlog.entry_status(prior) == tsg_runlog.STATUS_PLACED:
            log(f"[SKIP] PO {po_number} was placed with Propper earlier in this run "
                f"(Order ID: {prior.get('order_id') or 'n/a'}) — the sheet lists it more than once.")
            report.add(po_number, client_po, "already_placed", "listed more than once in the sheet",
                       prior.get("order_id", ""), seconds=time.time() - t0)
        else:
            log(f"[NEEDS_CHECK] PO {po_number}: an earlier submit of this PO was never confirmed — "
                "not placing it again.")
            report.add(po_number, client_po, "unconfirmed",
                       "earlier submit never confirmed — check Propper's site", seconds=time.time() - t0)
        return
    # ...and for the same customer PO under another column-G text (an earlier
    # row of this run, or an earlier batch).
    held = tc.order_hold("propper", WORKSPACE_DIR, po_number, client_po)
    if held:
        report.add(po_number, client_po, "held", held, seconds=time.time() - t0)
        return

    # Ship-to address first: pauses (Try Again / Skip in the app) if the CSV is
    # missing, so we never proceed with a blank address form.
    addr = wait_for_address_data(client_po)
    if addr is None:
        report.add(po_number, client_po, "skipped", "no ship-to address CSV (skipped)",
                   seconds=time.time() - t0)
        return
    log(f"[INFO] Ship to: {addr.get('company', '?')} | "
        f"{addr.get('city', '?')}, {addr.get('state', '?')} {addr.get('zip', '?')}")

    try:
        expected_items = expected_items_from_csv(csv_path)
    except Exception as e:
        report.add(po_number, client_po, "failed", f"could not read the upload CSV: {tc.short_err(e)}",
                   seconds=time.time() - t0)
        return
    if not expected_items or sum(expected_items.values()) <= 0:
        report.add(po_number, client_po, "failed",
                   f"upload file {os.path.basename(csv_path)} has no quantities", seconds=time.time() - t0)
        return
    log(f"[INFO] Upload file expects: {expected_items}")

    global _SITE_REFUSING
    if _SITE_REFUSING:
        # Propper turned this PC away earlier in the run: do not keep knocking.
        report.add(po_number, client_po, "failed", f"not attempted — {_SITE_REFUSING}",
                   seconds=time.time() - t0)
        return
    _pace_before_order()

    last_err = None
    attempt = 0
    block_rounds = 0
    while attempt < tc.ORDER_ATTEMPTS:
        if _SITE_REFUSING:              # set by a recovery that hit the protection page
            report.add(po_number, client_po, "failed", f"not placed — {_SITE_REFUSING}",
                       seconds=time.time() - t0)
            return
        attempt += 1
        if attempt > 1:
            log(f"[RECOVER] Retrying PO {po_number} from a clean cart (attempt {attempt}/{tc.ORDER_ATTEMPTS})...")
        try:
            if not session.alive():
                session.restart("the browser window is gone")
            driver = session.driver
            prepare_order(driver, po_number, client_po, addr, csv_path, expected_items)
            status, order_id, detail = review_and_submit(driver, po_number, client_po, expected_items, addr)

            if status == "placed":
                tsg_runlog.record_placed(WORKSPACE_DIR, po_number, "propper", order_id)
                if order_id:
                    update_order_id_in_excel(EXCEL_PATH, order["idx"], order_id)
                    log(f"[OK] Order placed for PO '{po_number}' — Propper order {order_id}.")
                else:
                    detail = (detail + "; " if detail else "") + "placed, but the order number could not be read"
                    log("[WARN] Order placed, but its number could not be read — look it up on Propper's site.")
                report.add(po_number, client_po, "placed", detail, order_id, seconds=time.time() - t0)
            else:
                # dry run / skipped at review: leave nothing behind for the next order
                try:
                    if propper_cart_items(driver, navigate=True):
                        propper_clear_cart(driver)
                    reset_checkout_state(driver)
                except Exception as e:
                    if tc.is_browser_dead(e):
                        raise
                    log(f"[WARN] Could not empty the cart after this order: {tc.short_err(e)} "
                        "(the next order's cart guard will).")
                report.add(po_number, client_po, status, detail, seconds=time.time() - t0)
            return

        except tc.SubmitUncertain as e:
            note = str(e)
            log(f"[ORDER_ERROR] PO={po_number}: {note}")
            tsg_runlog.record_unconfirmed(WORKSPACE_DIR, po_number, "propper", note)
            log("[WARNING] Recorded as NEEDS CHECK — look for this PO on Propper's site. It will not be")
            log("[WARNING] placed again automatically. The TSG app asks you about it the next time you run")
            log("[WARNING] Propper: answer 'it was placed' or 'place it again'.")
            report.add(po_number, client_po, "unconfirmed", note, seconds=time.time() - t0)
            _safe_recover(session, note)
            return

        except tc.OrderAbort as e:
            log(f"[ORDER_ERROR] PO={po_number} (Client PO {client_po}): {e}")
            report.add(po_number, client_po, "failed", str(e), seconds=time.time() - t0)
            _safe_recover(session, str(e))
            return

        except tc.SiteBlocked as e:
            # Propper's protection layer, not this order.  If Place Order had
            # already been clicked the outcome is unknown; otherwise clear the
            # block (wait, or hand the human check over) and try again — and if
            # it cannot be cleared, stop the whole run instead of knocking.
            last_err = e
            log(f"[SITE_BLOCK] PO={po_number}: {e}")
            entry = tsg_runlog.already_placed(WORKSPACE_DIR, po_number, "propper")
            if tsg_runlog.entry_status(entry) == tsg_runlog.STATUS_SUBMITTING:
                note = f"Propper's protection page appeared right after Place Order was clicked: {e}"
                tsg_runlog.record_unconfirmed(WORKSPACE_DIR, po_number, "propper", note)
                log("[WARNING] Place Order had already been clicked — recorded as NEEDS CHECK, not retrying.")
                report.add(po_number, client_po, "unconfirmed", note, seconds=time.time() - t0)
                return
            block_rounds += 1
            try:
                if block_rounds > 2:
                    raise tc.SiteBlocked(e.kind, f"Propper's protection page keeps coming back ({e})")
                _clear_site_block(session, e)
                attempt -= 1            # the block was not this order's attempt
                continue
            except Exception as e2:
                if not isinstance(e2, tc.SiteBlocked) and not tc.is_browser_dead(e2):
                    traceback.print_exc()
                _SITE_REFUSING = (f"Propper is refusing this PC ({tc.short_err(e2)}). Nothing more was sent; "
                                  "run Propper again later.")
                log(f"[SITE_BLOCK] {_SITE_REFUSING}")
                report.add(po_number, client_po, "failed", f"not placed — {_SITE_REFUSING}",
                           seconds=time.time() - t0)
                return

        except Exception as e:
            last_err = e
            log(f"[ORDER_ERROR] PO={po_number} (Client PO {client_po}) attempt {attempt}/{tc.ORDER_ATTEMPTS}: "
                f"{tc.short_err(e)}")
            if not tc.is_browser_dead(e):
                traceback.print_exc()
                try:
                    debug_dump(session.driver, f"order_{client_po}")
                except Exception:
                    pass
            # If Place Order had already been clicked, this is NOT retryable.
            entry = tsg_runlog.already_placed(WORKSPACE_DIR, po_number, "propper")
            if tsg_runlog.entry_status(entry) == tsg_runlog.STATUS_SUBMITTING:
                note = f"the run failed right after Place Order was clicked: {tc.short_err(e)}"
                tsg_runlog.record_unconfirmed(WORKSPACE_DIR, po_number, "propper", note)
                log("[WARNING] Place Order had already been clicked — recorded as NEEDS CHECK, not retrying.")
                report.add(po_number, client_po, "unconfirmed", note, seconds=time.time() - t0)
                _safe_recover(session, note)
                return
            if tc.DEBUG and session.alive():
                if debug_hold(session.driver, f"Order PO={po_number} failed mid-flow: {tc.short_err(e)}") == "abort":
                    raise KeyboardInterrupt("aborted from the debug hold")
            _safe_recover(session, tc.short_err(e))

    report.add(po_number, client_po, "failed",
               f"{tc.short_err(last_err)} (after {tc.ORDER_ATTEMPTS} attempt(s))", seconds=time.time() - t0)


def main() -> int:
    log("")
    log("=" * 60)
    log("*** PROPPER B2B ORDER AUTOMATION SCRIPT ***")
    log("=" * 60)
    log(f"Started:        {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    log(f"Workspace:      {WORKSPACE_DIR}")
    log(f"Excel:          {EXCEL_PATH}")
    log(f"Download dir:   {DOWNLOAD_FOLDER}")
    log(f"PDFs/CSV dir:   {PDFS_DIR}")
    log("=" * 60)
    tc.mode_banner("propper")
    if tc.BROWSER_MODE == "headless":
        log("[MODE] Propper can ask for a human check, which needs a real window — using Background mode "
            "(window parked off-screen; it comes forward only if you are needed) instead of headless.")
    tc.prune_debug(WORKSPACE_DIR)
    report = tc.RunReport("propper", WORKSPACE_DIR)

    if not USERNAME or not PASSWORD:
        log("[ERROR] Propper credentials not set.")
        log("[ERROR] Go to Manage Profiles and fill in the Propper Email / Password fields.")
        return tc.EXIT_FATAL
    log(f"[INFO] Using Propper account: {USERNAME}")

    if not os.path.isfile(EXCEL_PATH):
        return tc.fatal("propper", f"Processed_orders.xlsx not found at: {EXCEL_PATH}")
    try:
        log("[INFO] Loading Processed_orders.xlsx...")
        df = pd.read_excel(EXCEL_PATH, engine="openpyxl", dtype=str)
    except Exception as e:
        return tc.fatal("propper", f"Could not read {EXCEL_PATH}", e)

    # Column indices (0-based):
    #   D = 3  -> Client PO number (address CSV in pdfs/, e.g. 301500.csv)
    #   G = 6  -> PO number        (purchase-order reference at checkout)
    #   J = 9  -> order number     (upload CSV in the downloads folder)
    #   K = 10 -> vendor name      (filter: must contain "Propper")
    COL_D, COL_G, COL_J, COL_K = df.columns[3], df.columns[6], df.columns[9], df.columns[10]
    COL_M = df.columns[12] if len(df.columns) > 12 else None    # order number(s) in the vendor's system

    # A repeated PM number means the list is off from that row on: send nothing.
    if tc.preflight_stop("propper", WORKSPACE_DIR, EXCEL_PATH):
        return tc.EXIT_FATAL

    # ── Pre-flight: decide what there is to do BEFORE opening a browser ──────
    todo = []
    for idx, row in df.iterrows():
        if "propper" not in coerce_str(row[COL_K]).lower():
            continue
        po_number = coerce_str(row[COL_G])
        client_po = coerce_str(row[COL_D])
        if not po_number:
            log(f"[SKIP] Row {idx + 2}: blank PO in column G (PM number not entered yet).")
            report.add(f"(row {idx + 2})", client_po, "failed", "no PM number in column G yet")
            continue
        # CHECKPOINT: never place an order twice (vendor-aware, so split
        # Propper/Wrangler rows are safe on re-runs after crashes).
        prior = tsg_runlog.already_placed(WORKSPACE_DIR, po_number, "propper")
        state = tsg_runlog.entry_status(prior)
        if state == tsg_runlog.STATUS_PLACED:
            log(f"[SKIP] PO {po_number} already placed with Propper on {prior.get('when', '?')} "
                f"(Order ID: {prior.get('order_id') or 'n/a'}).")
            # A run that died between recording the order and saving the
            # sheet left column M empty: put the number in now.
            owed = tc.backfill_due(prior, coerce_str(row[COL_M]) if COL_M is not None else "")
            if owed:
                log(f"[RECOVER] PO {po_number}: Propper order {owed} is in the record but not in column M — "
                    "writing it now.")
                update_order_id_in_excel(EXCEL_PATH, idx, owed)
            report.add(po_number, client_po, "already_placed", order_id=prior.get("order_id", ""))
            continue
        if state in (tsg_runlog.STATUS_SUBMITTING, tsg_runlog.STATUS_UNCONFIRMED):
            log(f"[NEEDS_CHECK] PO {po_number}: Place Order was clicked on {prior.get('when', '?')} but never "
                f"confirmed ({prior.get('note', 'no detail')}). NOT placing it again — check Propper's site.")
            report.add(po_number, client_po, "unconfirmed",
                       "earlier submit never confirmed — check Propper's site")
            continue
        # Second line of defence: the record knows nothing about this order,
        # but the sheet may (record lost, or column G changed after placing).
        verdict, in_sheet = tc.sheet_says_placed(
            coerce_str(row[COL_K]), coerce_str(row[COL_M]) if COL_M is not None else "", WORKSPACE_DIR)
        if verdict == "placed":
            log(f"[SKIP] PO {po_number}: column M already shows '{in_sheet}' — not placing it again. "
                "(Empty column M on this row if it really has to be placed.)")
            report.add(po_number, client_po, "already_placed",
                       "column M already has an order number", order_id=in_sheet)
            continue
        if verdict == "unknown":
            log(f"[NEEDS_CHECK] PO {po_number}: column M shows '{in_sheet}' on a row shared with another vendor, "
                "and there is no placed-orders record to say whose number it is. NOT placing it — check "
                "Propper's order e-mails, or run 'Check Orders vs Vendor E-mails' to rebuild the record.")
            report.add(po_number, client_po, "failed",
                       "column M has an order number but the placed-orders record is missing — check before placing")
            continue
        # Third: the same CUSTOMER PO already with Propper under another
        # column-G text, or a PM number the Broberry admin does not confirm.
        held = tc.order_hold("propper", WORKSPACE_DIR, po_number, client_po)
        if held:
            report.add(po_number, client_po, "held", held)
            continue
        m = re.search(r"\d+", coerce_str(row[COL_J]))
        if not m:
            log(f"[ORDER_ERROR] PO {po_number}: cannot read the order number from column J "
                f"('{coerce_str(row[COL_J])}').")
            report.add(po_number, client_po, "failed", "column J has no order number")
            continue
        order_no = m.group()
        csv_path = find_propper_csv(order_no)
        if not csv_path:
            log(f"[ORDER_ERROR] PO {po_number}: no Propper upload CSV for order {order_no} in {DOWNLOAD_FOLDER}.")
            report.add(po_number, client_po, "failed",
                       f"no Propper upload CSV for order {order_no} in the download folder")
            continue
        resave_csv(csv_path)
        todo.append({"idx": idx, "po": po_number, "client_po": client_po,
                     "order_no": order_no, "csv_path": csv_path})

    todo = tc.apply_order_limit(todo, report)      # may leave nothing (every pending order held back)
    if not todo:
        log("[INFO] No Propper orders left to place — not opening a browser.")
        return report.finish()
    for n, o in enumerate(todo, 1):
        o["n"], o["total"] = n, len(todo)
    log(f"[INFO] Pre-flight complete — {len(todo)} Propper order(s) to place.")

    tc.set_blocker_check(handle_site_block)
    session = tc.Session("propper", login, debug_port=DEBUG_PORT, mode=PROPPER_BROWSER_MODE)
    try:
        started, why = False, "could not sign in to Propper"
        for attempt in (1, 2, 3):
            try:
                if attempt == 1:
                    session.start()
                else:
                    session.restart("the previous sign-in attempt failed")
                started = True
                break
            except tc.SiteBlocked as e:
                why = f"Propper is refusing this PC ({e})"
                log(f"[SITE_BLOCK] {e}")
                if e.kind == "captcha" and session.mode == "headless":
                    # A person has to answer it: carry on in a real window.
                    log("[INFO] Reopening the browser as a real window for the human check...")
                    session.mode, session.start_hidden = "background", False
                    continue
                break                   # refused outright: do not keep knocking
            except Exception as e:
                log(f"[ERROR] Propper login failed (attempt {attempt}): {tc.short_err(e)}")
                if session.driver is not None and not tc.is_browser_dead(e):
                    debug_dump(session.driver, "login_failed")
                    if tc.DEBUG:
                        debug_hold(session.driver, f"Login failed: {tc.short_err(e)}")
                if attempt >= 2:
                    break
        if not started:
            for o in todo:
                report.add(o["po"], o["client_po"], "failed", why)
            return report.finish(tc.EXIT_FATAL)
        if session.mode == "background":
            tc.hide_window(session.driver)      # no-op if it is already parked

        for o in todo:
            if report.stop_if_app_gone(todo):
                break
            process_order(session, o, report)
    except KeyboardInterrupt:
        log("[INFO] Run stopped.")
        report.mark_unreached(todo, "the run was stopped before this order was finished")
    finally:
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
