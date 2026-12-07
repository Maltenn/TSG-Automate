"""Confirm placed orders against the vendors' own acknowledgment e-mails.

Wrangler and Propper e-mail an acknowledgment for every order (order number, PO,
ship-to, items).  This script reads those e-mails from classic Outlook — it never
touches a vendor website — and compares them with Processed_orders.xlsx, the
placed-orders record, the upload files and the ship-to CSVs.  It answers the
question the vendor scripts cannot answer about themselves: "did the vendor
really get this order, once, with the right PO, quantities and address?"

For every Wrangler / Propper row of the sheet it reports one of:

  ok      the vendor's e-mail confirms the order (number, PO, quantities, ZIP)
  fixed   the record was completed from the e-mail: a missing order number, an
          order whose submit was never confirmed, or an order the vendor has
          but the record did not know about (so it can never be placed twice)
  CHECK   something a person must look at: no e-mail for an order recorded as
          placed, a different order number, PO, quantity or ship-to, or two
          vendor orders for the same customer PO
  pending not placed yet

Mailbox access is read-only.  If Outlook (or pywin32) is not available the check
is skipped — that is reported, not treated as a failure.

Exit code 0 = nothing to look at; 3 = at least one CHECK line.

    python VerifyOrders.py [--report-only]
"""
import datetime
import glob
import json
import os
import re
import subprocess
import sys

import tsg_common as tc
import tsg_runlog

WORKSPACE_DIR = tc.workspace_dir(__file__)
DOWNLOAD_FOLDER = os.getenv("TSG_DOWNLOAD_DIR", os.path.join(os.path.expanduser("~"), "Downloads"))
PDFS_DIR = os.path.join(WORKSPACE_DIR, "pdfs")
EXCEL_PATH = os.path.join(WORKSPACE_DIR, "Processed_orders.xlsx")

LOOKBACK_DAYS = tc._int_env("TSG_VERIFY_DAYS", 5, 1, 30)
SETTLE_MINUTES = 20         # an acknowledgment normally arrives within a minute or two

# Who sends the acknowledgments, and how their subject lines look (2026-12).
# "subject" is an Outlook LIKE filter — only a leading/trailing % works there
# (a % in the middle silently matches nothing); "match" then tests it exactly.
VENDOR_MAIL = {
    "wrangler": {"domain": "wranglerb2b.com", "name": "Wrangler",
                 "subject": "%Kontoor Brands B2B order%",
                 "match": r"^\s*PO#\s*\S.*Thank you for your Kontoor Brands B2B order"},
    "propper": {"domain": "propper.com", "name": "Propper",
                "subject": "Propper: New Order #%",
                "match": r"^\s*Propper: New Order\s*#\s*\d+"},
}


# ─── Small helpers ────────────────────────────────────────────────────────────

def norm_po(text) -> str:
    """'171774-316542' and '171774 316542' are the same PO."""
    return re.sub(r"[\s\-]+", " ", str(text or "")).strip().upper()


def client_po_of(po_text) -> str:
    """The customer's PO inside '<PM number>-<customer PO>' ('' if not in that shape)."""
    m = re.match(r"^\s*\d+[\s\-]+(.+?)\s*$", str(po_text or ""))
    return m.group(1).strip().upper() if m else ""


def last_zip(text) -> str:
    """The last 5-digit ZIP in a line (a street number can be 5 digits too)."""
    found = re.findall(r"(?<!\d)(\d{5})(?:-\d{4})?(?!\d)", str(text or ""))
    return found[-1] if found else ""


def _alnum(text) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(text or "").upper())


def _upc(text) -> str:
    return re.sub(r"\D", "", str(text or "")).lstrip("0")


# ─── Parsing the acknowledgment e-mails (pure functions) ──────────────────────

def parse_wrangler_ack(subject: str, body: str):
    """Kontoor/Wrangler 'Thank you for your Kontoor Brands B2B order' e-mail."""
    def field(label):
        m = re.search(r"^\s*" + re.escape(label) + r"[ \t]*(.*?)[ \t]*$", body, re.M)
        return m.group(1).strip() if m else ""

    order_id = field("Order Id:")
    po = field("Purchase Order No:") or field("Order Name:")
    if not po:
        m = re.match(r"\s*PO#\s*(.+?)\s*:", subject or "")
        po = m.group(1).strip() if m else ""
    if not order_id or not po:
        return None
    ship_line = ""
    for m in re.finditer(r"^\s*Ship To:[ \t]*(.*?)[ \t]*$", body, re.M):
        ship_line = m.group(1).strip()          # the address line (not 'Ship To Account ...')
    name = re.sub(r"^\s*Dropship:\s*", "", field("Ship To Account Name:"), flags=re.I)
    items = {}
    for m in re.finditer(r"(\d+)[ \t]+\$[\d.,]+[ \t]+\$[\d.,]+[ \t]+(\d{11,14})\b", body):
        items[_upc(m.group(2))] = items.get(_upc(m.group(2)), 0) + int(m.group(1))
    m = re.search(r"Total Units:\s*(\d+)", body)
    units = int(m.group(1)) if m else (sum(items.values()) if items else None)
    return {"vendor": "wrangler", "order_id": order_id, "po": po, "ship_name": name,
            "ship_text": ship_line, "ship_zip": last_zip(ship_line), "units": units, "items": items,
            "total": ""}


def parse_propper_ack(subject: str, body: str):
    """Propper 'New Order # NNNN' e-mail (Magento order confirmation)."""
    m = re.search(r"New Order\s*#\s*(\d+)", subject or "") or re.search(r"Your Order\s*#\s*(\d+)", body)
    if not m:
        return None
    order_id = m.group(1)
    m = re.search(r"^\s*Purchase Order Number[ \t]+(.+?)[ \t]*$", body, re.M)
    po = m.group(1).strip() if m else ""
    if not po:
        return None
    lines = [ln.strip() for ln in body.splitlines()]
    ship = []
    if "Shipping Info" in lines:
        i = lines.index("Shipping Info") + 1
        while i < len(lines) and lines[i] not in ("Payment Method", "Shipping Method", "Billing Info"):
            if lines[i]:
                ship.append(lines[i])
            i += 1
    place = next((ln for ln in ship if last_zip(ln) and "," in ln), "")
    items = {}
    for m in re.finditer(r"SKU:\s*(\S+)\s*[\r\n]+\s*(\d+)[ \t]+\$", body):
        items[m.group(1).upper()] = items.get(m.group(1).upper(), 0) + int(m.group(2))
    m = re.search(r"Grand Total[ \t]+\$\s*([\d,]+\.\d{2})", body)
    return {"vendor": "propper", "order_id": order_id, "po": po, "ship_name": ship[0] if ship else "",
            "ship_text": " | ".join(ship[:3]), "ship_zip": last_zip(place), "items": items,
            "units": sum(items.values()) if items else None, "total": m.group(1) if m else ""}


PARSERS = {"wrangler": parse_wrangler_ack, "propper": parse_propper_ack}


# ─── Reading the mailbox (read-only) ──────────────────────────────────────────

def outlook_problem() -> str:
    """'' when the mailbox can be read; otherwise the reason it cannot."""
    try:
        import win32com.client     # noqa: F401
    except Exception:
        return "the Outlook connector (pywin32) is not installed on this PC"
    try:
        out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq OUTLOOK.EXE", "/NH"],
                             capture_output=True, text=True, timeout=30).stdout
    except Exception as e:      # noqa: BLE001
        return f"could not check whether Outlook is running ({tc.short_err(e)})"
    if "OUTLOOK.EXE" not in out.upper():
        return "classic Outlook is not open on this PC"
    return ""


_SKIP_FOLDERS = {"sent items", "sent", "drafts", "outbox", "deleted items", "junk email", "junk e-mail"}


def read_acks(since: datetime.datetime, vendors=("wrangler", "propper")) -> list:
    """Every vendor acknowledgment received since `since`, parsed, one per
    (vendor, order number).  Forwarded copies and messages that do not come from
    the vendor's own domain are ignored."""
    import win32com.client
    ns = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")

    def walk(folder, depth=0):
        yield folder
        if depth < 3:
            for sub in folder.Folders:
                yield from walk(sub, depth + 1)

    stamp = since.strftime("%m/%d/%Y %I:%M %p")
    acks = {}
    for store in ns.Folders:
        for folder in walk(store):
            try:
                if folder.DefaultItemType != 0 or str(folder.Name).strip().lower() in _SKIP_FOLDERS:
                    continue
                recent = folder.Items.Restrict(f"[ReceivedTime] >= '{stamp}'")
            except Exception:
                continue
            for vendor in vendors:
                spec = VENDOR_MAIL[vendor]
                try:
                    hits = recent.Restrict("@SQL=\"urn:schemas:httpmail:subject\" LIKE '" + spec["subject"] + "'")
                except Exception:
                    continue
                for it in hits:
                    try:
                        subject = str(it.Subject or "")
                        if not re.match(spec["match"], subject, re.I):
                            continue        # also drops FW:/RE: copies
                        sender = str(getattr(it, "SenderEmailAddress", "") or "").lower()
                        if not sender.endswith("@" + spec["domain"]) and not sender.endswith("." + spec["domain"]):
                            continue
                        ack = PARSERS[vendor](subject, str(it.Body or ""))
                        if not ack:
                            continue
                        ack["received"] = it.ReceivedTime.strftime("%Y-%m-%d %H:%M")
                        acks.setdefault((vendor, ack["order_id"].upper()), ack)
                    except Exception:
                        continue
    return list(acks.values())


# ─── What we expected to send ─────────────────────────────────────────────────

def _order_no(order_field) -> str:
    m = re.search(r"\d+", str(order_field or ""))
    return m.group() if m else ""


def expected_items(vendor: str, order_field):
    """{key: qty} from the upload file (UPC for Wrangler, SKU for Propper);
    None when the file is no longer there."""
    no = _order_no(order_field)
    if not no:
        return None
    try:
        import pandas as pd
        if vendor == "wrangler":
            files = sorted(glob.glob(os.path.join(DOWNLOAD_FOLDER, f"Order_No_{no}_wrangler*.xlsx")))
            if not files:
                return None
            df = pd.read_excel(files[-1], dtype=str)
            cols = {str(c).strip().lower(): c for c in df.columns}
            if "upc" not in cols or "units" not in cols:
                return None
            out = {}
            for _, r in df.iterrows():
                key = _upc(r[cols["upc"]])
                qty = pd.to_numeric(r[cols["units"]], errors="coerce")
                if key and qty == qty and int(qty) > 0:
                    out[key] = out.get(key, 0) + int(qty)
            return out or None
        files = sorted(glob.glob(os.path.join(DOWNLOAD_FOLDER, f"Order_No_{no}_propper*.csv")))
        if not files:
            return None
        df = pd.read_csv(files[-1], dtype=str)
        cols = {str(c).strip().strip('"').lower(): c for c in df.columns}
        if "sku" not in cols or "qty" not in cols:
            return None
        out = {}
        for _, r in df.iterrows():
            key = str(r[cols["sku"]] or "").strip().strip('"').upper()
            qty = pd.to_numeric(str(r[cols["qty"]]).strip().strip('"'), errors="coerce")
            if key and key != "NAN" and qty == qty and int(qty) > 0:
                out[key] = out.get(key, 0) + int(qty)
        return out or None
    except Exception:
        return None


def expected_address(client_po: str):
    """Ship-to from pdfs/<client PO>.csv; None when the file is no longer there."""
    path = os.path.join(PDFS_DIR, f"{client_po}.csv")
    if not os.path.isfile(path):
        return None
    try:
        import pandas as pd
        row = pd.read_csv(path, dtype=str).iloc[0]

        def g(name):
            v = row.get(name)
            return "" if v is None or str(v).lower() == "nan" else str(v).strip()
        z = re.sub(r"\D", "", g("shipToZip").split("-")[0])
        return {"company": g("shipToCompany"), "street": g("shipToStreet"),
                "zip": z.zfill(5)[:5] if z else ""}
    except Exception:
        return None


def differences(vendor: str, ack: dict, po: str, order_field, client_po: str) -> list:
    """What the vendor's e-mail says differently from what we meant to send."""
    out = []
    if norm_po(ack["po"]) != norm_po(po):
        out.append(f"the vendor has it under PO '{ack['po']}' (the sheet says '{po}')")
    want = expected_items(vendor, order_field)
    if want is not None and ack.get("items"):
        if want != ack["items"]:
            out.append(f"QUANTITIES differ — upload file {want}, vendor's e-mail {ack['items']}")
    elif want is not None and ack.get("units") is not None and sum(want.values()) != ack["units"]:
        out.append(f"QUANTITY differs — upload file {sum(want.values())} unit(s), vendor's e-mail {ack['units']}")
    addr = expected_address(client_po)
    if addr:
        if addr["zip"] and ack.get("ship_zip") and addr["zip"] != ack["ship_zip"]:
            out.append(f"ship-to ZIP differs — ours {addr['zip']}, vendor's e-mail {ack['ship_zip']}")
        num = re.match(r"\s*(\d+)", addr["street"])
        if num and ack.get("ship_text") and not re.search(r"(?<!\d)" + num.group(1) + r"(?!\d)", ack["ship_text"]):
            out.append(f"ship-to street differs — ours '{addr['street']}', vendor's e-mail '{ack['ship_text']}'")
        first = _alnum(addr["company"])[:8]
        if first and ack.get("ship_text") is not None and first not in _alnum(ack.get("ship_name", "") + ack["ship_text"]):
            out.append(f"ship-to name differs — ours '{addr['company']}', vendor's e-mail '{ack.get('ship_name', '')}'")
    return out


# ─── The check ────────────────────────────────────────────────────────────────

def sheet_rows(excel_path: str) -> list:
    from openpyxl import load_workbook
    wb = load_workbook(excel_path, data_only=True, read_only=True)
    try:
        out = []
        for i, r in enumerate(wb.active.iter_rows(min_row=2, values_only=True), start=2):
            cells = list(r) + [None] * 13

            def t(k):
                v = cells[k]
                if v is None:
                    return ""
                if isinstance(v, float) and v.is_integer():
                    return str(int(v))
                return str(v).strip()
            if t(3) or t(6):
                out.append({"row": i, "client_po": t(3), "po": t(6), "order_field": t(9), "vendor_cell": t(10)})
        return out
    finally:
        wb.close()


def append_order_id(excel_path: str, sheet_row: int, order_id: str) -> None:
    """Add an order number to column M of one row (targeted write, appends)."""
    from openpyxl import load_workbook
    wb = load_workbook(excel_path)
    cell = wb.active.cell(row=sheet_row, column=13)
    existing = str(cell.value).strip() if cell.value is not None else ""
    if order_id in [x.strip() for x in existing.split(",")]:
        return
    cell.value = f"{existing}, {order_id}" if existing else order_id
    tsg_runlog.save_workbook(wb, excel_path)        # whole file or nothing — never half a workbook


def check_batch(acks: list, write: bool = True, now=None, log=tc.log) -> dict:
    """Compare the sheet + record with the acknowledgments.  Returns counts and
    the CHECK lines; with write=True also completes the record ('fixed')."""
    now = now or datetime.datetime.now()
    counts = {"ok": 0, "fixed": 0, "check": 0, "pending": 0, "waiting": 0}
    checks = []
    by_client = {}
    for a in acks:
        by_client.setdefault((a["vendor"], client_po_of(a["po"]) or norm_po(a["po"])), []).append(a)

    def flag(vendor, po, text):
        counts["check"] += 1
        line = f"{VENDOR_MAIL[vendor]['name']} PO {po}: {text}"
        checks.append(line)
        log(f"[VERIFY] CHECK   {line}")

    ariat_rows = 0
    for row in sheet_rows(EXCEL_PATH):
        cell = row["vendor_cell"].lower()
        if "ariat" in cell or "carhartt" in cell:
            ariat_rows += 1
        for vendor, spec in VENDOR_MAIL.items():
            if vendor not in cell:
                continue
            po, client = row["po"], row["client_po"].upper()
            label = po or f"(row {row['row']}, client PO {row['client_po']}, no PM number yet)"
            found = by_client.get((vendor, client), [])
            entry = tsg_runlog.already_placed(WORKSPACE_DIR, po, vendor) if po else None
            state = tsg_runlog.entry_status(entry)
            rec_id = str((entry or {}).get("order_id") or "").strip()

            if len(found) > 1:
                ids = ", ".join(f"{a['order_id']} (PO {a['po']}, {a['received']})" for a in found)
                flag(vendor, label, f"POSSIBLE DUPLICATE — {spec['name']} acknowledged {len(found)} orders for "
                                    f"customer PO {row['client_po']}: {ids}")
                continue

            if not found:
                if state == tsg_runlog.STATUS_PLACED:
                    try:
                        age = (now - datetime.datetime.strptime(entry.get("when", ""), "%Y-%m-%d %H:%M:%S")
                               ).total_seconds() / 60
                    except Exception:
                        age = SETTLE_MINUTES + 1
                    if age < SETTLE_MINUTES:
                        counts["waiting"] += 1
                        log(f"[VERIFY] wait    {spec['name']} PO {label}: placed {age:.0f} min ago — "
                            "the acknowledgment may still be on its way.")
                    else:
                        flag(vendor, label, f"recorded as placed (order {rec_id or 'number unknown'}) but there is "
                                            f"NO acknowledgment e-mail from {spec['name']} for customer PO "
                                            f"{row['client_po']}")
                elif state in (tsg_runlog.STATUS_SUBMITTING, tsg_runlog.STATUS_UNCONFIRMED):
                    flag(vendor, label, f"the submit was never confirmed and {spec['name']} has sent no "
                                        "acknowledgment — it was most likely NOT placed (the app asks you "
                                        "about it before the next run)")
                else:
                    counts["pending"] += 1
                    log(f"[VERIFY] pending {spec['name']} PO {label}: not placed yet.")
                continue

            ack = found[0]
            fixed = ""
            if state == tsg_runlog.STATUS_PLACED and rec_id and rec_id.upper() != ack["order_id"].upper():
                flag(vendor, label, f"the record says order {rec_id} but {spec['name']}'s e-mail for this "
                                    f"customer PO says order {ack['order_id']} (PO {ack['po']})")
                continue
            if state != tsg_runlog.STATUS_PLACED or not rec_id:
                why = {"": "the vendor already has this order but the record did not know it",
                       tsg_runlog.STATUS_PLACED: "its order number was missing",
                       tsg_runlog.STATUS_SUBMITTING: "its submit had never been confirmed",
                       tsg_runlog.STATUS_UNCONFIRMED: "its submit had never been confirmed"}[state]
                if not po:
                    flag(vendor, label, f"{spec['name']} acknowledged order {ack['order_id']} (PO {ack['po']}) "
                                        "for this customer PO, but the row has no PM number")
                    continue
                if write:
                    tsg_runlog.record_placed(WORKSPACE_DIR, po, vendor, ack["order_id"])
                    try:
                        append_order_id(EXCEL_PATH, row["row"], ack["order_id"])
                    except Exception as e:      # noqa: BLE001
                        log(f"[WARN] Could not write order {ack['order_id']} to column M ({tc.short_err(e)}) — "
                            "add it by hand.")
                fixed = f"{why} — taken from the vendor's e-mail" + ("" if write else " (report only: not written)")

            diffs = differences(vendor, ack, po, row["order_field"], row["client_po"])
            units = f"{ack['units']} unit(s)" if ack.get("units") is not None else "units not listed"
            if fixed:
                counts["fixed"] += 1
                log(f"[VERIFY] fixed   {spec['name']} PO {label}: order {ack['order_id']} recorded — {fixed}.")
            if diffs:
                flag(vendor, label, f"order {ack['order_id']} exists, but " + "; ".join(diffs))
            elif not fixed:
                counts["ok"] += 1
                log(f"[VERIFY] ok      {spec['name']} PO {label}: order {ack['order_id']} confirmed by "
                    f"{spec['name']}'s e-mail ({units}, ship-to ZIP {ack.get('ship_zip') or '?'}).")
    if ariat_rows:
        log(f"[VERIFY] note    {ariat_rows} Ariat row(s): Ariat sends no acknowledgment e-mail to this mailbox — "
            "check those on the Ariat portal.")
    return {"counts": counts, "checks": checks}


def main() -> int:
    tc.setup_console()
    report_only = "--report-only" in sys.argv
    tc.log("")
    tc.log("=" * 60)
    tc.log("*** VERIFY ORDERS AGAINST VENDOR E-MAILS ***")
    tc.log("=" * 60)
    if not os.path.isfile(EXCEL_PATH):
        return tc.fatal("verify", f"Processed_orders.xlsx not found at {EXCEL_PATH}")
    why = outlook_problem()
    if why:
        tc.log(f"[VERIFY] skipped — {why}. Nothing was checked.")
        tc.log('[VERIFY_SUMMARY] {"skipped": true}')
        return tc.EXIT_OK
    since = datetime.datetime.now() - datetime.timedelta(days=LOOKBACK_DAYS)
    tc.log(f"[INFO] Reading vendor acknowledgments received since {since:%Y-%m-%d %H:%M} (read-only)...")
    try:
        acks = read_acks(since)
    except Exception as e:      # noqa: BLE001
        tc.log(f"[VERIFY] skipped — could not read the mailbox ({tc.short_err(e)}). Nothing was checked.")
        tc.log('[VERIFY_SUMMARY] {"skipped": true}')
        return tc.EXIT_OK
    n = {v: sum(1 for a in acks if a["vendor"] == v) for v in VENDOR_MAIL}
    tc.log(f"[INFO] Found {n['wrangler']} Wrangler and {n['propper']} Propper acknowledgment(s).")
    result = check_batch(acks, write=not report_only)
    c = result["counts"]
    tc.log("")
    tc.log("=" * 60)
    tc.log(f"*** VERIFY SUMMARY — confirmed {c['ok']}, completed from e-mail {c['fixed']}, "
           f"to check {c['check']}, not placed yet {c['pending']}, too recent {c['waiting']} ***")
    for line in result["checks"]:
        tc.log(f"  CHECK: {line}")
    tc.log("=" * 60)
    tc.log("[VERIFY_SUMMARY] " + json.dumps(c))
    return tc.EXIT_OK if not c["check"] else tc.EXIT_INCOMPLETE


if __name__ == "__main__":
    try:
        sys.exit(main())
    except tsg_runlog.LedgerError as e:
        print("")
        print(f"[FATAL] {e}")
        sys.exit(1)
