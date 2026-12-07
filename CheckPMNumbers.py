#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Check the PM numbers in column G against the Broberry admin (added 2026-12-02).

Column G of Processed_orders.xlsx holds '<PM number>-<customer PO>' as a person
typed or pasted it.  The Broberry admin's order list shows, for every shop
order, the "BROBERRY PO" — the PM number that order was entered under.  This
step looks every customer PO of the sheet up in the admin and compares the two
BEFORE anything is sent to a vendor under that number:

    same        confirmed
    different   MISMATCH — the vendor scripts will not place that row
    not there   cannot be confirmed (the admin has no PM number for the order
                yet, or no order with that customer PO): reported, not blocked

It also compares the shop order number in column J with the admin's.

(2026-12-01: a repeated PM number shifted ten rows and six vendor orders went
out under the previous order's PM number.  The admin already knew the right
number for every one of them.)

Read-only on the admin — it only opens the order list; nothing is downloaded,
clicked or changed.  It needs no window and always runs without one.  The
verdicts go to pm_check.json in the workspace.

Exit code: 0 = no mismatch, 3 = at least one mismatch, 1 = the check could not run.

    python CheckPMNumbers.py
"""
import json
import os
import sys
import time

import tsg_common as tc
import tsg_runlog

tc.setup_console()

WORKSPACE_DIR = tc.workspace_dir(__file__)
EXCEL_PATH = os.path.join(WORKSPACE_DIR, "Processed_orders.xlsx")
PAUSE_BETWEEN_LOOKUPS = 0.4     # seconds — the admin is ours, but there is no need to hammer it
M = None                        # ShoptoPM — imported only when the admin is needed (it brings Selenium along)


def _text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def read_rows(excel_path: str) -> list:
    """[{row, client_po, po, order_no}] for every order row of the sheet."""
    from openpyxl import load_workbook
    wb = load_workbook(excel_path, data_only=True, read_only=True)
    try:
        out = []
        for i, r in enumerate(wb.active.iter_rows(min_row=2, max_col=10, values_only=True), start=2):
            cells = list(r) + [None] * 10
            client_po = _text(cells[3])
            if not client_po:
                continue
            digits = "".join(ch for ch in _text(cells[9]) if ch.isdigit())
            out.append({"row": i, "client_po": client_po, "po": _text(cells[6]), "order_no": digits})
        return out
    finally:
        wb.close()


def judge(client_po: str, po: str, sheet_order_no: str, found: list) -> dict:
    """The verdict for one row.  found = ShoptoPM.admin_orders_for_po()'s
    result: [{'order', 'broberry_po', 'status'}].  Returns
    {'status': 'ok' | 'mismatch' | 'unknown', 'detail', 'admin_pm', 'admin_order'}."""
    def verdict(status, detail, o=None):
        return {"status": status, "detail": detail, "client_po": client_po,
                "admin_pm": (o or {}).get("broberry_po", ""), "admin_order": (o or {}).get("order", "")}

    if not po:
        return verdict("unknown", "no PM number in column G yet")
    pm, rest = tsg_runlog.split_po(po)
    if not pm:
        return verdict("unknown", f"column G ('{po}') is not '<PM number>-<customer PO>'")
    if rest.casefold() != str(client_po).strip().casefold():
        return verdict("mismatch", f"column G names customer PO {rest}, but the row is customer PO {client_po}")
    live = [o for o in found if not any(w in str(o.get("status") or "").lower()
                                        for w in ("cancel", "void", "delete"))] or list(found)
    if not live:
        return verdict("unknown", "no order with this customer PO in the Broberry admin")
    if len(live) > 1:
        return verdict("unknown", f"{len(live)} orders with this customer PO in the Broberry admin "
                                  f"(#{', #'.join(o['order'] for o in live)}) — a duplicate shop order?")
    o = live[0]
    admin_pm = str(o.get("broberry_po") or "").strip()
    if not admin_pm:
        return verdict("unknown", f"the Broberry admin has no PM number for shop order #{o['order']} yet", o)
    if admin_pm.casefold() != pm.casefold():
        return verdict("mismatch", f"the sheet says {pm}, the Broberry admin says {admin_pm} "
                                   f"(shop order #{o['order']})", o)
    if sheet_order_no and sheet_order_no != o["order"]:
        return verdict("mismatch", f"the sheet's row is shop order #{sheet_order_no}, but customer PO "
                                   f"{client_po} is shop order #{o['order']} in the Broberry admin", o)
    return verdict("ok", f"PM number {pm} confirmed (shop order #{o['order']})", o)


def run_check(rows: list, lookup, previous: dict = None, pause: float = 0.0) -> tuple:
    """Judge every row.  lookup(client_po) -> admin orders (may raise).
    previous: the last check's {'rows': {...}} — a row it confirmed under the
    same column-G text is not looked up again.
    Returns (verdicts by column-G text, counts, lookups that failed)."""
    earlier = (previous or {}).get("rows", {}) if isinstance(previous, dict) else {}
    verdicts, failed = {}, 0
    counts = {"ok": 0, "mismatch": 0, "unknown": 0}
    for r in rows:
        po, cpo = r["po"], r["client_po"]
        key = po or f"(row {r['row']})"
        old = earlier.get(po) if po else None
        if isinstance(old, dict) and old.get("status") == "ok" and old.get("client_po") == cpo:
            v = dict(old)
            v["detail"] = (old.get("detail") or "confirmed") + " — checked earlier"
        elif not po:
            v = judge(cpo, po, r["order_no"], [])
        else:
            try:
                v = judge(cpo, po, r["order_no"], lookup(cpo))
            except Exception as e:      # noqa: BLE001
                failed += 1
                v = {"status": "unknown", "client_po": cpo, "admin_pm": "", "admin_order": "",
                     "detail": f"could not be looked up: {tc.short_err(e)}"}
            if pause:
                time.sleep(pause)
        counts[v["status"]] += 1
        verdicts[key] = v
        tag = {"ok": "OK      ", "mismatch": "MISMATCH", "unknown": "?       "}[v["status"]]
        tc.log(f"[PM_CHECK] {tag} row {r['row']:<3} PO {po or '(no PM number)'} (customer PO {cpo}): {v['detail']}")
    return verdicts, counts, failed


def main() -> int:
    tc.log("=== Check PM numbers against the Broberry admin ===")
    if not os.path.isfile(EXCEL_PATH):
        tc.log(f"[PM_CHECK] Could not run: Processed_orders.xlsx not found at {EXCEL_PATH}")
        return tc.EXIT_FATAL
    try:
        rows = read_rows(EXCEL_PATH)
    except Exception as e:              # noqa: BLE001
        tc.log(f"[PM_CHECK] Could not run: Processed_orders.xlsx cannot be read ({tc.short_err(e)})")
        return tc.EXIT_FATAL
    pairs = [(r["row"], r["client_po"], r["po"]) for r in rows]
    if not any(r["po"] for r in rows):
        tc.log("[PM_CHECK] Nothing to check — no row has a PM number in column G yet.")
        return tc.EXIT_OK
    if not tc.acquire_run_lock("pmcheck", WORKSPACE_DIR):
        tc.log("[PM_CHECK] Could not run: another PM-number check is already working in this folder.")
        return tc.EXIT_FATAL

    previous = tsg_runlog.load_pm_check(WORKSPACE_DIR)
    need_admin = [r for r in rows if r["po"] and not (
        isinstance(previous.get("rows", {}).get(r["po"]), dict)
        and previous["rows"][r["po"]].get("status") == "ok"
        and previous["rows"][r["po"]].get("client_po") == r["client_po"])]

    driver = None

    def lookup(cpo):
        """Signed in below when at least one row needs the admin."""
        try:
            return M.admin_orders_for_po(driver, M.ORDERS_URL, cpo)
        except M.AdminPageError:
            # signed out / the list did not load: sign in again, once
            M.login(driver, M.ADMIN_LOGIN_URL, M.ADMIN_EMAIL, M.ADMIN_PASSWORD)
            return M.admin_orders_for_po(driver, M.ORDERS_URL, cpo)

    try:
        if need_admin:
            # No window is ever needed for this, whatever the Run Options say.
            os.environ["TSG_BROWSER_MODE"] = "headless"
            global M
            import ShoptoPM as M
            if not (M.ADMIN_EMAIL and M.ADMIN_PASSWORD):
                tc.log("[PM_CHECK] Could not run: the profile has no Broberry admin e-mail / password.")
                return tc.EXIT_FATAL
            if tc._truthy("TSG_NO_BROWSER"):
                tc.log("[PM_CHECK] Could not run: TSG_NO_BROWSER is set.")
                return tc.EXIT_FATAL
            tc.log(f"[PM_CHECK] Looking up {len(need_admin)} order(s) in the Broberry admin (no window)...")
            try:
                driver = M.setup_driver(M.DOWNLOAD_FOLDER)
                M.login(driver, M.ADMIN_LOGIN_URL, M.ADMIN_EMAIL, M.ADMIN_PASSWORD)
            except Exception as e:      # noqa: BLE001
                tc.log(f"[PM_CHECK] Could not run: could not sign in to the Broberry admin ({tc.short_err(e)})")
                return tc.EXIT_FATAL

        verdicts, counts, failed = run_check(rows, lookup, previous, pause=PAUSE_BETWEEN_LOOKUPS)
    finally:
        if driver is not None:
            try:
                driver.quit()
            except Exception:           # noqa: BLE001
                pass

    if need_admin and failed >= len(need_admin):
        tc.log("[PM_CHECK] Could not run: none of the orders could be looked up in the Broberry admin.")
        return tc.EXIT_FATAL
    tsg_runlog.save_pm_check(WORKSPACE_DIR, pairs, verdicts)
    tc.log("")
    tc.log(f"PM numbers confirmed: {counts['ok']}   could not be confirmed: {counts['unknown']}   "
           f"MISMATCH: {counts['mismatch']}")
    if counts["mismatch"]:
        tc.log("")
        tc.log("  The rows marked MISMATCH will NOT be sent to a vendor. Check them against PM,")
        tc.log("  enter the PM numbers again (Enter PM Numbers), then start the vendor step again.")
    tc.log("[PM_CHECK_SUMMARY] " + json.dumps(counts))
    return tc.EXIT_INCOMPLETE if counts["mismatch"] else tc.EXIT_OK


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        sys.exit(tc.EXIT_FATAL)
