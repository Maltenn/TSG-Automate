"""Fetch Wrangler Order IDs for the orders in Processed_orders.xlsx.

PMtoWRG captures the Order ID at placement.  This script is the safety net: it
looks up, in Wrangler's Order History, the Wrangler orders that were SENT but
have no confirmed ID yet — including orders the placement run left as NEEDS
CHECK (submitted, but no receipt seen).  Finding the PO in Order History is the
proof that settles those; it is recorded in the placement ledger as well as
column M.

    python GetOrderId.py          only orders a placement run sent (no login when there are none)
    python GetOrderId.py --all    also orders the record knows nothing about (placed by hand)

Exit code 0 = every order that was looked up now has an ID; 3 = some are still missing.
"""
import datetime
import os
import sys

import pandas as pd
from openpyxl import load_workbook

import tsg_runlog
import tsg_common as tc

tc.setup_console()

# Login (bot check included) and the Order History lookup live in PMtoWRG so
# there is exactly one implementation of each.
import PMtoWRG as W  # noqa: E402

WORKSPACE_DIR = tc.workspace_dir(__file__)
EXCEL_PATH = os.path.join(WORKSPACE_DIR, 'Processed_orders.xlsx')


def write_ids_to_excel(found: dict) -> None:
    """found: {pandas row index: order id}.  Targeted openpyxl writes so the
    rest of the workbook (values, fonts, date formatting) is left untouched.
    APPENDS, never overwrites: on split orders (Propper / Wrangler in one row)
    column M may already hold the other vendor's ID."""
    if not found:
        return
    wb = load_workbook(EXCEL_PATH)
    ws = wb.active
    headers = [c.value for c in ws[1]]
    oid_col = headers.index("Order ID") + 1 if "Order ID" in headers else 13
    for idx, oid in found.items():
        cell = ws.cell(row=idx + 2, column=oid_col)      # +2: header row + 1-based
        existing = str(cell.value).strip() if cell.value is not None else ""
        if oid in existing.replace(",", " ").split():
            continue
        cell.value = f"{existing} {oid}".strip()
    tsg_runlog.save_workbook(wb, EXCEL_PATH)        # whole file or nothing — never half a workbook
    print(f"[OK] Saved {len(found)} Order ID(s) to {EXCEL_PATH}")


def main() -> int:
    print("")
    print("=" * 60)
    print("*** GET ORDER IDs FROM WRANGLER B2B ***")
    print("=" * 60)
    print(f"Script started at: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"Excel file: {EXCEL_PATH}")
    print("=" * 60)
    print("")

    if not os.path.isfile(EXCEL_PATH):
        return tc.fatal("wrangler", f"Processed_orders.xlsx not found at {EXCEL_PATH}")
    # Load the Excel FIRST so the Wrangler login is skipped entirely when there
    # is nothing to look up (e.g. Ariat/Propper-only batches).
    print("[INFO] Loading Excel file...")
    df = pd.read_excel(EXCEL_PATH, engine="openpyxl", dtype=str)
    col_g = df.columns[6]   # PO column
    col_k = df.columns[10]  # Vendor column

    # Default: look up only orders a placement run actually SENT (submitted,
    # no ID or no confirmation yet).  An order that was never sent cannot be
    # in Order History, and looking for it cost a Wrangler login — human check
    # included — after every test run or stopped Wrangler step.
    # --all also looks for orders the record knows nothing about (e.g. placed
    # by hand on the site); the app's own "Get Order IDs" button uses it.
    look_for_unsent = "--all" in sys.argv[1:]
    todo = []
    already = 0
    never_sent = []
    for idx, po in df[col_g].items():
        if not isinstance(po, str) or not po.strip():
            continue
        vendor_cell = df.at[idx, col_k]
        if not isinstance(vendor_cell, str) or "wrangler" not in vendor_cell.lower():
            continue
        prior = tsg_runlog.already_placed(WORKSPACE_DIR, po, "wrangler")
        if tsg_runlog.is_confirmed(prior) and prior.get("order_id"):
            already += 1
            continue
        state = tsg_runlog.entry_status(prior)
        if not state and not look_for_unsent:
            never_sent.append(po.strip())
            continue
        todo.append((idx, po.strip(), state))

    if never_sent:
        print(f"[INFO] {len(never_sent)} Wrangler order(s) have not been sent to Wrangler yet — "
              "nothing to look up for them: " + ", ".join(never_sent[:12])
              + (" …" if len(never_sent) > 12 else ""))
    if not todo:
        print("")
        if already:
            print(f"[INFO] All {already} Wrangler Order ID(s) placed so far were captured at placement — nothing to fetch.")
        elif not never_sent:
            print("[INFO] No Wrangler orders found in Processed_orders.xlsx (column K).")
        print("[INFO] Skipping Wrangler login entirely (no browser needed).")
        return tc.EXIT_OK

    print(f"[INFO] {len(todo)} Wrangler order(s) need an Order ID ({already} already captured).")
    if not tc.acquire_run_lock("wrangler", WORKSPACE_DIR):
        return tc.fatal("wrangler", "a Wrangler ordering run is working in this folder right now — "
                                    "run Get Order IDs when it has finished")
    try:
        W.require_credentials()
    except SystemExit as e:
        print(str(e))
        return tc.EXIT_FATAL
    tc.set_blocker_check(W.handle_bot_check)

    found, missing = {}, []
    session = tc.Session("wrangler", W.login_then_park, mode=W.WRG_BROWSER_MODE, start_hidden=False)
    try:
        try:
            print("[INFO] Logging in to Wrangler B2B...")
            session.start()
            print("[OK] Login successful!")
        except Exception as e:
            print(f"[ERROR] Wrangler login failed: {tc.short_err(e)}")
            return tc.EXIT_FATAL

        for n, (idx, po, state) in enumerate(todo, 1):
            if W.site_refused():
                # Wrangler's site turned the connection away (a VPN): the reason
                # was printed once; nothing else is asked of the site.
                missing.append((po, state))
                continue
            print(f"[{n}/{len(todo)}] Looking up Order ID for PO: {po}")
            try:
                if not session.alive():
                    session.restart("the browser window is gone")
                oid = W.lookup_order_id_in_history(session.driver, po)
            except Exception as e:
                print(f"[WARN] Lookup failed for PO {po}: {tc.short_err(e)}")
                oid = None
            if oid:
                found[idx] = oid
                tsg_runlog.record_placed(WORKSPACE_DIR, po, "wrangler", oid)
                extra = " (settles the earlier unconfirmed submit)" if state in (
                    tsg_runlog.STATUS_UNCONFIRMED, tsg_runlog.STATUS_SUBMITTING) else ""
                print(f"[OK] PO {po} -> Order ID: {oid}{extra}")
            elif oid is None:
                # Not the same as "not there": the list itself could not be read.
                missing.append((po, state))
                print(f"[WARNING] Order History could not be read for PO {po} — try again later.")
            else:
                missing.append((po, state))
                print(f"[WARNING] PO {po} is not in Wrangler's Order History (first pages).")
    finally:
        print("[INFO] Closing browser...")
        session.quit()
        print("[INFO] Browser closed.")

    try:
        write_ids_to_excel(found)
    except Exception as e:
        print(f"[ERROR] Could not write the Order IDs to Excel ({tc.short_err(e)}). "
              "They are recorded in placed_orders.json; close the workbook and run this again.")

    print("")
    print("=" * 60)
    print("*** ORDER ID FETCH COMPLETE ***")
    print(f"Found: {len(found)}    Still missing: {len(missing)}")
    if W.site_refused():
        # Nothing below was looked up to the end — "missing" here says nothing
        # about whether Wrangler has the order.
        print(f"  {W.site_refused()}")
        for po, state in missing:
            print(f"  - PO {po}: not looked up")
    else:
        for po, state in missing:
            why = ("a submit was sent but Wrangler does not list it — check the site before re-placing"
                   if state in (tsg_runlog.STATUS_UNCONFIRMED, tsg_runlog.STATUS_SUBMITTING)
                   else "not placed with Wrangler yet" if not state else "placed, ID not listed yet")
            print(f"  - PO {po}: {why}")
    print("=" * 60)
    return tc.EXIT_OK if not missing else tc.EXIT_INCOMPLETE


if __name__ == "__main__":
    try:
        sys.exit(main())
    except tsg_runlog.LedgerError as e:     # unreadable placed-orders record
        print("")
        print(f"[FATAL] {e}")
        sys.exit(1)
