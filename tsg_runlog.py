"""Shared placement ledger + batch bookkeeping for the TSG vendor scripts.

The ledger (placed_orders.json in the workspace) records what happened to every
order per vendor as  "<PO>|<vendor>": {status, order_id, when, note}.  It is the
checkpoint the scripts consult on start-up so a re-run after a crash skips
exactly the orders that were already placed — including split orders (one sheet
row, several vendors), which a plain column-M check cannot distinguish.

Statuses (added 2026-12-01; older entries have no "status" and are read as
"placed", or "unconfirmed" when their order_id is the literal UNCONFIRMED):

  placed       the vendor confirmed the order (order id captured, or the vendor
               showed its own success page)
  submitting   written JUST BEFORE the final submit click.  If a run dies
               between the click and the confirmation, this is what is left
               behind — the next run must NOT place the order again blindly.
  unconfirmed  the submit click went out but no confirmation was seen.  Needs a
               human (or an order-history lookup) to settle.

Column M in Processed_orders.xlsx remains the human-facing record; this file is
the machine-facing one.  A ledger that was never written is treated as empty.

Several programs write it (a vendor script, Get Order IDs, the e-mail check, the
app), so every change is made under a file lock and saved through a private
temp file — two writers at once used to be able to damage the file.  Each
successful save also refreshes placed_orders.json.bak; a ledger that is missing
or unreadable while that copy exists stops the scripts instead of making every
order look unplaced.

The batch helpers at the bottom answer "is this batch completely done?" from
the workbook + ledger, and move ONLY the finished orders' PDFs/CSVs into an
archive folder — nothing is ever deleted outright.
"""
import datetime
import json
import os
import re
import shutil
import threading
import time

STATUS_PLACED = "placed"
STATUS_SUBMITTING = "submitting"
STATUS_UNCONFIRMED = "unconfirmed"

VENDORS = ("wrangler", "ariat", "propper")

ARCHIVE_DIRNAME = "archive"
ARCHIVE_KEEP_DAYS = 90


# ─── Ledger ───────────────────────────────────────────────────────────────────

def _ledger_path(workspace: str) -> str:
    return os.path.join(workspace, "placed_orders.json")


def _key(po, vendor) -> str:
    return f"{str(po).strip()}|{str(vendor).strip().lower()}"


def _backup_path(workspace: str) -> str:
    return _ledger_path(workspace) + ".bak"


class LedgerError(RuntimeError):
    """The placed-orders record cannot be trusted right now: the file is
    unreadable, or it is missing while its backup copy is still there.

    Deliberately NOT treated as an empty ledger: that used to make every order
    look unplaced, so the next vendor run would have placed the whole batch a
    second time (and the next write would have replaced the file with a
    one-entry ledger).  Scripts stop instead."""


def _read_json_dict(path: str, tries: int = 5):
    """(dict, None) or (None, why).  Rides out a save in progress elsewhere."""
    last = "unknown error"
    for _ in range(tries):
        try:
            with open(path, "r", encoding="utf-8") as fh:
                data = json.load(fh)
            if isinstance(data, dict):
                return data, None
            return None, "it does not hold a list of orders"
        except FileNotFoundError as e:
            return None, e
        except Exception as e:          # noqa: BLE001
            last = e
            time.sleep(0.2)
    return None, last


def backup_info(workspace: str):
    """{'entries', 'when', 'path'} for a readable placed_orders.json.bak, else None."""
    path = _backup_path(workspace)
    if not os.path.isfile(path):
        return None
    data, _why = _read_json_dict(path, tries=2)
    if data is None:
        return None
    try:
        when = datetime.datetime.fromtimestamp(os.path.getmtime(path)).strftime("%Y-%m-%d %H:%M")
    except OSError:
        when = "?"
    return {"entries": len(data), "when": when, "path": path}


def _backup_hint(workspace: str) -> str:
    info = backup_info(workspace)
    if not info:
        return ("No backup copy is available — put back the placed_orders.json from the newest "
                "'archive' folder, or fix the file by hand.")
    return (f"A backup copy from the last successful save exists ({os.path.basename(info['path'])}: "
            f"{info['entries']} order(s), saved {info['when']}). The TSG app offers to restore it when "
            "you start the step again; by hand, copy it over placed_orders.json.")


def load_ledger(workspace: str) -> dict:
    """The ledger as a dict.

    Never written (no file, no backup copy)  -> {}.
    Unreadable, or missing while placed_orders.json.bak exists -> LedgerError:
    the orders in it would otherwise all look unplaced."""
    path = _ledger_path(workspace)
    if not os.path.exists(path):
        if os.path.isfile(_backup_path(workspace)):
            raise LedgerError(
                f"The placed-orders record is missing ({path}), but its backup copy is still there. "
                "Nothing will be placed until this is settled, because every order would look "
                "unplaced. " + _backup_hint(workspace)
                + " (To really start with an empty record, delete placed_orders.json.bak as well.)")
        return {}
    data, why = _read_json_dict(path)
    if data is not None:
        return data
    raise LedgerError(
        f"The placed-orders record cannot be read ({path}): {why}. "
        "Nothing will be placed until it is repaired. " + _backup_hint(workspace))


# One writer at a time, across processes.  An OS file lock: it is released by
# Windows itself when its holder exits or is killed, so it can never be left
# behind the way a "lock file exists" flag can.
LOCK_WAIT_SECS = 20.0


class _LedgerLock:
    def __init__(self, workspace: str, wait: float = None):
        self.path = _ledger_path(workspace) + ".lock"
        self.wait = LOCK_WAIT_SECS if wait is None else wait
        self.fh = None

    def _try(self) -> bool:
        fh = open(self.path, "a+b")
        try:
            fh.seek(0)
            if os.name == "nt":
                import msvcrt
                msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
            else:                                   # pragma: no cover (tests on other systems)
                import fcntl
                fcntl.flock(fh.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError:
            fh.close()
            return False
        self.fh = fh
        return True

    def __enter__(self):
        end = time.time() + self.wait
        while True:
            try:
                if self._try():
                    return self
            except OSError as e:                    # cannot even open the lock file
                if time.time() >= end:
                    raise LedgerError(f"The placed-orders record cannot be locked for writing: {e}")
            if time.time() >= end:
                raise LedgerError(
                    "The placed-orders record is in use by another TSG program and did not become "
                    f"free within {self.wait:g} seconds.")
            time.sleep(0.03)

    def __exit__(self, *exc):
        fh, self.fh = self.fh, None
        if fh is None:
            return False
        try:
            fh.seek(0)
            if os.name == "nt":
                import msvcrt
                msvcrt.locking(fh.fileno(), msvcrt.LK_UNLCK, 1)
            else:                                   # pragma: no cover
                import fcntl
                fcntl.flock(fh.fileno(), fcntl.LOCK_UN)
        except OSError:
            pass
        finally:
            fh.close()
        return False


def _replace_with_retry(tmp: str, dest: str) -> None:
    last = None
    for _ in range(8):                  # a virus scanner / a reader can hold the file for a moment
        try:
            os.replace(tmp, dest)
            return
        except PermissionError as e:
            last = e
            time.sleep(0.2)
    raise last


def _save_ledger(workspace: str, led: dict) -> None:
    """Write the ledger (call with the lock held).  A private temp file per
    writer, swapped in whole — a reader sees the old file or the new one, never
    half of either.  Then refresh the backup copy."""
    path = _ledger_path(workspace)
    tmp = f"{path}.{os.getpid()}.{threading.get_ident()}.tmp"
    sweep_stale_temps(path)             # what a run killed in mid-save left behind
    try:
        with open(tmp, "w", encoding="utf-8") as fh:
            json.dump(led, fh, indent=2)
            fh.flush()
            try:
                os.fsync(fh.fileno())
            except OSError:
                pass
        _replace_with_retry(tmp, path)
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
    try:
        bak_tmp = f"{_backup_path(workspace)}.{os.getpid()}.{threading.get_ident()}.tmp"
        with open(bak_tmp, "w", encoding="utf-8") as fh:
            json.dump(led, fh, indent=2)
        _replace_with_retry(bak_tmp, _backup_path(workspace))
    except Exception as e:              # noqa: BLE001 — the record itself IS saved
        print(f"[WARN] The placed-orders record was saved, but its backup copy was not: {e}")


def _update_ledger(workspace: str, change) -> dict:
    """Read-modify-write under the lock.  change(ledger) edits the dict in
    place and returns True if it changed anything.  Returns the ledger."""
    with _LedgerLock(workspace):
        led = load_ledger(workspace)
        if change(led):
            _save_ledger(workspace, led)
        return led


def restore_backup(workspace: str) -> int:
    """Put placed_orders.json.bak back as the ledger (the damaged file, if any,
    is kept as placed_orders.json.damaged_<time>).  Returns the entry count."""
    with _LedgerLock(workspace):
        data, why = _read_json_dict(_backup_path(workspace), tries=2)
        if data is None:
            raise LedgerError(f"The backup copy of the placed-orders record cannot be read: {why}")
        path = _ledger_path(workspace)
        if os.path.exists(path):
            stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            _replace_with_retry(path, f"{path}.damaged_{stamp}")
        _save_ledger(workspace, data)
        return len(data)


def _write(workspace, po, vendor, status, order_id="", note="") -> bool:
    """Never raises — a ledger hiccup must not fail an already-placed order.
    If the ledger cannot be updated the entry goes to a side file instead of
    being lost (and the damaged ledger is left untouched).  Returns True only
    when the entry is in placed_orders.json."""
    entry = {
        "status": status,
        "order_id": str(order_id or ""),
        "when": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    if note:
        entry["note"] = str(note)[:300]
    try:
        def change(led):
            led[_key(po, vendor)] = entry
            return True
        _update_ledger(workspace, change)
        return True
    except Exception as e:
        print(f"[WARN] Could not update the placed-orders record: {e}")
        try:
            side = os.path.join(workspace, "placed_orders_NOT_SAVED.txt")
            with open(side, "a", encoding="utf-8") as fh:
                fh.write(json.dumps({_key(po, vendor): entry}) + "\n")
            print(f"[WARN] The entry for {_key(po, vendor)} was written to {side} instead — "
                  "it must be added to placed_orders.json by hand.")
        except Exception as e2:
            print(f"[ERROR] ...and the side file could not be written either: {e2}")
        return False


def record_placed(workspace: str, po: str, vendor: str, order_id: str = "") -> bool:
    """Mark PO as placed with this vendor.  True when it is on disk.

    Backward compatible: the literal order_id 'UNCONFIRMED' (the old way of
    flagging an uncertain submission) is stored as an unconfirmed entry."""
    if str(order_id or "").strip().upper() == "UNCONFIRMED":
        return record_unconfirmed(workspace, po, vendor, "order id could not be read after submitting")
    return _write(workspace, po, vendor, STATUS_PLACED, order_id)


def record_submitting(workspace: str, po: str, vendor: str) -> bool:
    """Write-ahead marker: call IMMEDIATELY before the final submit click.

    Returns True only when the marker is on disk.  A caller must NOT click the
    final submit when this returns False: without the marker a crash right
    after the click would let the next run place the order a second time."""
    return _write(workspace, po, vendor, STATUS_SUBMITTING, "",
                  "submit click was about to be sent — no confirmation recorded yet")


def record_unconfirmed(workspace: str, po: str, vendor: str, note: str = "") -> bool:
    return _write(workspace, po, vendor, STATUS_UNCONFIRMED, "", note)


def clear_entry(workspace: str, po: str, vendor: str) -> bool:
    """Forget an entry (used once a human/lookup proves it was NOT placed).
    True when the entry is gone from the file (also when it was never there)."""
    try:
        def change(led):
            return led.pop(_key(po, vendor), None) is not None
        _update_ledger(workspace, change)
        return True
    except Exception as e:
        print(f"[WARN] Could not update the placed-orders record: {e}")
        return False


def rekey_po(workspace: str, old_po: str, new_po: str) -> list:
    """Column G of a row changed from old_po to new_po (a corrected PM number).

    Everything recorded for the old value is ALSO recorded under the new one,
    so an order that is already with a vendor is not placed a second time under
    its corrected number.  The old entries stay (the vendor still knows the
    order by the old PO).  Returns the vendors carried over; raises LedgerError
    when the record cannot be read or written — the caller must then leave
    column G alone."""
    old_po, new_po = str(old_po or "").strip(), str(new_po or "").strip()
    if not old_po or not new_po or old_po == new_po:
        return []
    carried = []

    def change(led):
        for vendor in VENDORS:
            entry = led.get(_key(old_po, vendor))
            if not entry or _key(new_po, vendor) in led:
                continue
            copy = dict(entry)
            copy.pop("superseded_by", None)
            was = f"sent to {vendor} as PO {old_po}; column G was changed to {new_po} afterwards"
            copy["note"] = (was + (" — " + str(entry["note"]) if entry.get("note") else ""))[:300]
            led[_key(new_po, vendor)] = copy
            # The old text is history now: its PM number no longer "belongs"
            # to this customer PO (see pm_number_conflicts).
            entry["superseded_by"] = new_po
            carried.append(vendor)
        return bool(carried)

    try:
        _update_ledger(workspace, change)
    except LedgerError:
        raise
    except Exception as e:              # noqa: BLE001
        raise LedgerError(f"The placed-orders record could not be updated: {e}")
    return carried


def already_placed(workspace: str, po: str, vendor: str):
    """Return the ledger entry if this PO must NOT be placed again with vendor.

    That is ANY entry: placed, submitting or unconfirmed.  Use entry_status()
    to tell them apart when reporting."""
    return load_ledger(workspace).get(_key(po, vendor))


def entry_status(entry) -> str:
    """Normalised status of a ledger entry ('' when there is none)."""
    if not entry:
        return ""
    st = str(entry.get("status") or "").strip().lower()
    if st in (STATUS_PLACED, STATUS_SUBMITTING, STATUS_UNCONFIRMED):
        return st
    # Legacy entry (no status field)
    if str(entry.get("order_id") or "").strip().upper() == "UNCONFIRMED":
        return STATUS_UNCONFIRMED
    return STATUS_PLACED


def is_confirmed(entry) -> bool:
    return entry_status(entry) == STATUS_PLACED


# ─── The same customer PO under another column-G text ─────────────────────────
#
# The record is kept under column G ("<PM number>-<customer PO>").  That alone
# cannot see an order coming round a second time under a DIFFERENT text: column
# G retyped by hand after the order went out, or the same PDF processed again
# in a later batch and given a new PM number.  So before anything is placed the
# scripts also ask: is this CUSTOMER PO already with this vendor under another
# column-G text?  If so the order is held for a person to decide — it is never
# placed on a guess, and never silently treated as placed either.

REPEATS_ALLOWED_NAME = "repeat_orders_allowed.json"


def split_po(po) -> tuple:
    """('171784', '316570') for '171784-316570'; ('', '') when the text is not
    '<PM number>-<customer PO>'."""
    text = str(po or "").strip()
    if "-" not in text:
        return ("", "")
    pm, rest = text.split("-", 1)
    return (pm.strip(), rest.strip())


def _norm(s) -> str:
    return str(s or "").strip().casefold()


def _vendor_entries(led: dict, vendor: str):
    """(column-G text, entry) for every entry of this vendor."""
    suffix = "|" + str(vendor).strip().lower()
    for key, entry in led.items():
        if isinstance(entry, dict) and str(key).endswith(suffix):
            yield str(key)[:-len(suffix)], entry


def other_entries_for_client_po(workspace: str, po, client_po, vendor: str, ledger: dict = None) -> list:
    """Everything recorded for this vendor under the same CUSTOMER PO but a
    different column-G text: [(that text, its entry), ...], oldest first.
    Empty when there is no customer PO to go by."""
    cpo = _norm(client_po)
    if not cpo:
        return []
    led = load_ledger(workspace) if ledger is None else ledger
    mine = str(po or "").strip()
    out = []
    for other, entry in _vendor_entries(led, vendor):
        if other == mine:
            continue
        if _norm(entry.get("client_po") or split_po(other)[1]) == cpo:
            out.append((other, entry))
    out.sort(key=lambda t: str(t[1].get("when", "")))
    return out


def _repeats_path(workspace: str) -> str:
    return os.path.join(workspace, REPEATS_ALLOWED_NAME)


def repeat_allowed(workspace: str, po, vendor: str) -> bool:
    """True when a person has said this PO is a separate order that may be
    placed although the same customer PO is already with the vendor.  A file
    that cannot be read means no."""
    data, _why = _read_json_dict(_repeats_path(workspace), tries=2)
    return bool(data) and _key(po, vendor) in data


def allow_repeat(workspace: str, po, vendor: str, note: str = "") -> bool:
    """Record that decision.  True when it is on disk."""
    path = _repeats_path(workspace)
    try:
        with _LedgerLock(workspace):
            data, why = _read_json_dict(path, tries=2)
            if data is None:
                if os.path.exists(path):
                    raise LedgerError(f"{REPEATS_ALLOWED_NAME} cannot be read: {why}")
                data = {}
            data[_key(po, vendor)] = {
                "when": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "note": str(note or "")[:300],
            }
            tmp = f"{path}.{os.getpid()}.{threading.get_ident()}.tmp"
            try:
                with open(tmp, "w", encoding="utf-8") as fh:
                    json.dump(data, fh, indent=2)
                _replace_with_retry(tmp, path)
            finally:
                if os.path.exists(tmp):
                    try:
                        os.remove(tmp)
                    except OSError:
                        pass
        return True
    except Exception as e:              # noqa: BLE001
        print(f"[WARN] Could not record that PO {po} may be placed again: {e}")
        return False


def repeat_candidates(workspace: str, vendor: str) -> list:
    """The sheet rows a vendor run will HOLD as a possible repeat (what the app
    asks about before it starts the run):

        [{row, po, client_po, earlier_po, earlier}]     earlier = that entry

    A row counts when nothing is recorded under its own column-G text, the
    same customer PO is already with this vendor under another text, and
    nobody has allowed it yet."""
    led = load_ledger(workspace)
    out = []
    for r in batch_rows(workspace):
        if vendor not in r["vendors"] or not r["po"] or r["vendors"][vendor]:
            continue
        if r.get("col_m") and len(r["vendors"]) == 1:
            continue        # a filled column M on a one-vendor row already reads as "placed"
        others = other_entries_for_client_po(workspace, r["po"], r["client_po"], vendor, ledger=led)
        if others and not repeat_allowed(workspace, r["po"], vendor):
            out.append({"row": r["row"], "po": r["po"], "client_po": r["client_po"],
                        "earlier_po": others[-1][0], "earlier": others[-1][1]})
    return out


def _superseded_pos(led: dict) -> set:
    """Column-G texts that were later replaced by a corrected one (rekey_po)."""
    out = set()
    for key, entry in led.items():
        if not isinstance(entry, dict):
            continue
        if entry.get("superseded_by"):
            out.add(str(key).rsplit("|", 1)[0])
        m = re.match(r"sent to \w+ as PO (.+?); column G was changed to ", str(entry.get("note") or ""))
        if m:
            out.add(m.group(1).strip())
    return out


def pm_number_conflicts(workspace: str, rows, ledger: dict = None) -> list:
    """rows: iterable of (sheet_row, column G text).  Readable problems for
    rows whose PM number the record already ties to ANOTHER customer PO — the
    sign of a PM-number list from an earlier batch, or of numbers that are one
    order off.

    Not a problem: a row that is in the record itself (it went out under
    exactly this text), and earlier texts that were replaced by a corrected
    number."""
    led = load_ledger(workspace) if ledger is None else ledger
    replaced = _superseded_pos(led)
    have, known = set(), {}         # known: PM number -> {customer PO: (text, vendor, when)}
    for key, entry in led.items():
        if not isinstance(entry, dict) or "|" not in str(key):
            continue
        text, vendor = str(key).rsplit("|", 1)
        have.add(text)
        if text in replaced:
            continue
        pm, cpo = split_po(text)
        if pm and cpo:
            known.setdefault(_norm(pm), {}).setdefault(
                _norm(cpo), (text, vendor, str(entry.get("when", "?"))))
    out = []
    for sheet_row, text in rows:
        text = str(text or "").strip()
        if not text or text in have:
            continue
        pm, cpo = split_po(text)
        if not pm:
            continue
        for other_cpo, (other_text, vendor, when) in known.get(_norm(pm), {}).items():
            if other_cpo != _norm(cpo):
                out.append(f"PM number {pm} on row {sheet_row} (PO {text}) was already used for "
                           f"PO {other_text}, sent to {vendor.title()} on {when}")
                break
    return out


# ─── Batch status (workbook + ledger) ─────────────────────────────────────────

def vendors_in_cell(vendor_cell) -> list:
    """Which vendor scripts will act on a column-K value.

    Mirrors each script's own row filter exactly ('ariat' / 'propper' /
    'wrangler' substring, case-insensitive) so the app and the scripts can
    never disagree about what "done" means for a row."""
    s = str(vendor_cell or "").strip().lower()
    return [v for v in VENDORS if v in s]


def batch_rows(workspace: str) -> list:
    """One dict per order row in Processed_orders.xlsx:

        {row, client_po, po, vendor_cell, vendors: {vendor: status}, done}

    status is '' (nothing recorded), 'placed', 'submitting' or 'unconfirmed'.
    done is True only when EVERY vendor on the row is confirmed placed.
    Rows without a vendor script (blank / unknown vendor) are not included.
    """
    from openpyxl import load_workbook  # lazy: keeps the ledger usable without it

    path = os.path.join(workspace, "Processed_orders.xlsx")
    if not os.path.isfile(path):
        return []
    led = load_ledger(workspace)
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb.active
        out = []
        for r_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            cells = list(row) + [None] * 13

            def text(i):
                v = cells[i]
                if v is None:
                    return ""
                if isinstance(v, float) and v.is_integer():
                    return str(int(v))
                return str(v).strip()

            client_po, po, vendor_cell = text(3), text(6), text(10)
            vendors = vendors_in_cell(vendor_cell)
            if not vendors or not (client_po or po):
                continue
            states = {v: entry_status(led.get(_key(po, v))) if po else "" for v in vendors}
            out.append({
                "row": r_idx,
                "client_po": client_po,
                "po": po,
                "vendor_cell": vendor_cell,
                "col_m": text(12),
                "vendors": states,
                "done": bool(po) and all(s == STATUS_PLACED for s in states.values()),
            })
        return out
    finally:
        wb.close()


def batch_summary(workspace: str) -> dict:
    """{'total', 'done', 'pending': [rows...], 'needs_check': [rows...]}"""
    rows = batch_rows(workspace)
    pending = [r for r in rows if not r["done"]]
    needs_check = [r for r in pending
                   if any(s in (STATUS_SUBMITTING, STATUS_UNCONFIRMED) for s in r["vendors"].values())]
    return {
        "total": len(rows),
        "done": len(rows) - len(pending),
        "pending": pending,
        "needs_check": needs_check,
    }


def describe_row(row: dict) -> str:
    """'PO 171699-316436 (client 316436): wrangler=placed, propper=NOT PLACED'"""
    def nice(s):
        return {"": "NOT PLACED", STATUS_PLACED: "placed",
                STATUS_SUBMITTING: "NEEDS CHECK (interrupted while submitting)",
                STATUS_UNCONFIRMED: "NEEDS CHECK (submitted, not confirmed)"}.get(s, s)
    parts = ", ".join(f"{v}={nice(s)}" for v, s in row["vendors"].items())
    return f"PO {row['po'] or '(no PM number)'} (client {row['client_po']}): {parts}"


# ─── Archiving (never deletes) ────────────────────────────────────────────────

def archive_root(workspace: str) -> str:
    return os.path.join(workspace, ARCHIVE_DIRNAME)


def new_archive_dir(workspace: str, label: str = "") -> str:
    stamp = datetime.datetime.now().strftime("%Y-%m-%d_%H%M%S")
    name = f"{stamp}_{label}" if label else stamp
    path = os.path.join(archive_root(workspace), name)
    os.makedirs(path, exist_ok=True)
    return path


def files_for_client_po(pdfs_dir: str, client_po: str) -> list:
    """PDF/CSV files in pdfs_dir that belong to one client PO.

    CSV : <client_po>.csv
    PDF : any *.pdf whose name contains the PO as a whole number
          ('PO Form Group316542Broberry Manufacturing Inc.pdf' -> 316542).
    """
    cpo = str(client_po or "").strip()
    if not cpo or not os.path.isdir(pdfs_dir):
        return []
    whole = re.compile(r"(?<!\d)" + re.escape(cpo) + r"(?!\d)")
    out = []
    for name in os.listdir(pdfs_dir):
        low = name.lower()
        full = os.path.join(pdfs_dir, name)
        if not os.path.isfile(full):
            continue
        if low == f"{cpo.lower()}.csv":
            out.append(full)
        elif low.endswith(".pdf") and whole.search(name):
            out.append(full)
    return out


def _move_into(dest_dir: str, paths: list, log_fn) -> int:
    moved = 0
    for src in paths:
        try:
            target = os.path.join(dest_dir, os.path.basename(src))
            if os.path.exists(target):
                base, ext = os.path.splitext(os.path.basename(src))
                target = os.path.join(dest_dir, f"{base}_{datetime.datetime.now():%H%M%S%f}{ext}")
            shutil.move(src, target)
            moved += 1
        except Exception as e:
            log_fn(f"[WARN] Could not archive {src}: {e}")
    return moved


def archive_completed_orders(workspace: str, log_fn=print) -> dict:
    """Move the PDFs/CSVs of FULLY PLACED orders out of pdfs/ into the archive.

    An order's files move only when every vendor on its row is confirmed placed
    in the ledger.  Everything else — failed, skipped, unconfirmed, or files
    that match no row at all — stays exactly where it is for the re-run.

    Returns {'archived_orders', 'archived_files', 'kept_rows', 'archive_dir'}.
    """
    pdfs_dir = os.path.join(workspace, "pdfs")
    rows = batch_rows(workspace)
    kept_rows = [r for r in rows if not r["done"]]
    result = {"archived_orders": 0, "archived_files": 0, "kept_rows": kept_rows, "archive_dir": ""}

    # The files belong to a CLIENT PO, and a client PO can sit on more than one
    # row.  They move only when every one of its rows is done — an unfinished
    # row still needs the address CSV.
    unfinished = {r["client_po"] for r in kept_rows}
    todo, seen = [], set()
    for r in rows:
        cpo = r["client_po"]
        if not r["done"] or not cpo or cpo in unfinished or cpo in seen:
            continue
        seen.add(cpo)
        files = files_for_client_po(pdfs_dir, cpo)
        if files:
            todo.append((r, files))
    if not todo:
        return result

    dest = new_archive_dir(workspace, "placed")
    result["archive_dir"] = dest
    # Keep a snapshot of the workbook (and of the placed-orders record)
    # alongside the files they describe.
    try:
        shutil.copy2(os.path.join(workspace, "Processed_orders.xlsx"),
                     os.path.join(dest, "Processed_orders_snapshot.xlsx"))
    except Exception as e:
        log_fn(f"[WARN] Could not snapshot Processed_orders.xlsx into the archive: {e}")
    _copy_ledger_into(workspace, dest, log_fn)
    for r, files in todo:
        n = _move_into(dest, files, log_fn)
        if n:
            result["archived_orders"] += 1
            result["archived_files"] += n
    return result


def _copy_ledger_into(workspace: str, dest_dir: str, log_fn=print) -> None:
    src = _ledger_path(workspace)
    if not os.path.isfile(src):
        return
    try:
        shutil.copy2(src, os.path.join(dest_dir, "placed_orders.json"))
    except Exception as e:
        log_fn(f"[WARN] Could not copy placed_orders.json into the archive: {e}")


def archive_all_pdfs(workspace: str, log_fn=print, label: str = "manual_clear") -> dict:
    """'Clear PDF Folder': move every PDF/CSV in pdfs/ into the archive."""
    pdfs_dir = os.path.join(workspace, "pdfs")
    result = {"archived_files": 0, "archive_dir": ""}
    if not os.path.isdir(pdfs_dir):
        return result
    files = [os.path.join(pdfs_dir, n) for n in os.listdir(pdfs_dir)
             if n.lower().endswith((".pdf", ".csv")) and os.path.isfile(os.path.join(pdfs_dir, n))]
    if not files:
        return result
    dest = new_archive_dir(workspace, label)
    result["archive_dir"] = dest
    result["archived_files"] = _move_into(dest, files, log_fn)
    return result


def snapshot_workbook(workspace: str, log_fn=print, label: str = "before_new_batch") -> str:
    """Copy Processed_orders.xlsx (and the placed-orders record) into the
    archive before the workbook is reset or rebuilt.  Returns the copy's path,
    '' when there was nothing to copy or the copy FAILED — callers that are
    about to overwrite a workbook with orders in it must not go on then."""
    src = os.path.join(workspace, "Processed_orders.xlsx")
    if not os.path.isfile(src):
        return ""
    try:
        dest = new_archive_dir(workspace, label)
        target = os.path.join(dest, "Processed_orders.xlsx")
        shutil.copy2(src, target)
        if os.path.getsize(target) != os.path.getsize(src):
            raise OSError("the copy is not the same size as the workbook")
    except Exception as e:
        log_fn(f"[WARN] Could not back up Processed_orders.xlsx: {e}")
        return ""
    _copy_ledger_into(workspace, dest, log_fn)
    return target


def workbook_order_rows(workspace: str) -> int:
    """How many order rows (a client PO in column D) Processed_orders.xlsx holds.
    0 when there is no workbook; -1 when it exists but cannot be read."""
    path = os.path.join(workspace, "Processed_orders.xlsx")
    if not os.path.isfile(path):
        return 0
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True, read_only=True)
        try:
            n = 0
            for row in wb.active.iter_rows(min_row=2, max_col=4, values_only=True):
                if len(row) > 3 and row[3] is not None and str(row[3]).strip():
                    n += 1
            return n
        finally:
            wb.close()
    except Exception:
        return -1


# ─── A new batch while orders of the last one are still open ──────────────────
#
# A held order (waiting for the customer, a size the vendor does not offer)
# stays in the sheet with its PM number while the next PDFs arrive.  Its files
# stay in the PDF folder too, so the next batch reads it again — and must find
# it under the SAME PM number: that number is the name the order is recorded
# under, and it is already in PM.

def _plain_rows(workspace: str) -> list:
    """Every row of Processed_orders.xlsx that has a client PO, top to bottom:
    [{'row', 'client_po', 'po' (column G), 'col_m'}].  Unlike batch_rows() this
    includes rows without a vendor script.  [] without a sheet; raises when the
    sheet cannot be read."""
    from openpyxl import load_workbook

    path = os.path.join(workspace, "Processed_orders.xlsx")
    if not os.path.isfile(path):
        return []
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        out = []
        for r_idx, row in enumerate(wb.active.iter_rows(min_row=2, max_col=13, values_only=True), start=2):
            cells = list(row) + [None] * 13

            def text(i):
                v = cells[i]
                if v is None:
                    return ""
                if isinstance(v, float) and v.is_integer():
                    return str(int(v))
                return str(v).strip()

            if text(3):
                out.append({"row": r_idx, "client_po": text(3), "po": text(6), "col_m": text(12)})
        return out
    finally:
        wb.close()


def pm_number_of(po, client_po) -> str:
    """The PM number in a column-G text that belongs to this client PO
    ('171800-316567', '316567' -> '171800'); '' when the text is empty or is
    not '<PM number>-<this client PO>'."""
    g, cpo = str(po or "").strip(), str(client_po or "").strip()
    tail = "-" + cpo
    return g[:-len(tail)] if cpo and g.endswith(tail) and len(g) > len(tail) else ""


def pdfs_not_in_sheet(workspace: str) -> list:
    """Names of the PDFs in the PDF folder that belong to NO order in the sheet
    — new orders that were dropped in while a batch is under way, or PDFs that
    never became an order.  A PDF belongs to an order when its name carries
    that order's client PO as a whole number (the rule the archive step uses).
    Raises when the sheet cannot be read."""
    pdfs_dir = os.path.join(workspace, "pdfs")
    if not os.path.isdir(pdfs_dir):
        return []
    whole = [re.compile(r"(?<!\d)" + re.escape(r["client_po"]) + r"(?!\d)") for r in _plain_rows(workspace)]
    out = []
    for name in sorted(os.listdir(pdfs_dir)):
        if not name.lower().endswith(".pdf") or not os.path.isfile(os.path.join(pdfs_dir, name)):
            continue
        if not any(w.search(name) for w in whole):
            out.append(name)
    return out


def orders_to_keep(workspace: str) -> list:
    """Rows of the current sheet that a new batch must not forget: they already
    carry a PM number (column G) or a vendor order number (column M), and their
    files are still in the PDF folder — so the new batch reads them again.

    While there is one, the sheet is NOT reset at the start of a new batch:
    'Download XML' rebuilds it and puts those values back on their rows.
    Raises when the sheet cannot be read."""
    pdfs_dir = os.path.join(workspace, "pdfs")
    return [r for r in _plain_rows(workspace)
            if (r["po"] or r["col_m"]) and files_for_client_po(pdfs_dir, r["client_po"])]


def unfinished_without_files(workspace: str) -> list:
    """Rows (batch_rows) that are not fully placed and whose files are no longer
    in the PDF folder: a new batch cannot read them again, so they would leave
    the sheet.  Raises when the sheet or the placed-orders record cannot be read."""
    pdfs_dir = os.path.join(workspace, "pdfs")
    return [r for r in batch_rows(workspace)
            if not r["done"] and not files_for_client_po(pdfs_dir, r["client_po"])]


# ─── Saving the workbook (never half a file) ──────────────────────────────────
#
# openpyxl's wb.save(path) writes straight over the file.  A run that was
# killed, a PC that lost power or an app that was closed during that moment
# left half a workbook — and with it the whole batch unreadable.  Every script
# saves through save_workbook() instead.

WORKBOOK_NAME = "Processed_orders.xlsx"


def is_workbook_file(path) -> bool:
    """True when the file is a complete .xlsx (a zip whose every part checks out)."""
    import zipfile
    try:
        with zipfile.ZipFile(str(path)) as z:
            return z.testzip() is None and "[Content_Types].xml" in z.namelist()
    except Exception:               # noqa: BLE001
        return False


def workbook_backup_path(path) -> str:
    return str(path) + ".bak"


def _remove_quietly(path: str) -> None:
    try:
        if os.path.exists(path):
            os.remove(path)
    except OSError:
        pass


def run_lock_busy(workspace: str, name: str) -> bool:
    """True when another process holds the '<name> is running in this
    workspace' lock (tsg_common.acquire_run_lock: shop, download, wrangler,
    ariat, propper, pmcheck).  It only looks: the lock is taken for an instant
    and given straight back.  The lock is an OS file lock, so a script that was
    killed never leaves it behind — 'busy' always means a live process."""
    path = os.path.join(workspace, f".tsg_run_{name}.lock")
    if not os.path.isfile(path):
        return False
    try:
        fh = open(path, "a+b")
    except OSError:
        return False
    try:
        fh.seek(0)
        if os.name == "nt":
            import msvcrt
            try:
                msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
            except OSError:
                return True
            try:
                fh.seek(0)
                msvcrt.locking(fh.fileno(), msvcrt.LK_UNLCK, 1)
            except OSError:
                pass
        else:                                       # pragma: no cover
            import fcntl
            try:
                fcntl.flock(fh.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            except OSError:
                return True
            fcntl.flock(fh.fileno(), fcntl.LOCK_UN)
        return False
    finally:
        fh.close()


STALE_TEMP_SECONDS = 600


def sweep_stale_temps(path, older_than: float = None) -> int:
    """Remove the '<name>.<process>.<thread>.tmp' files a run left next to
    <path> when it was stopped in the middle of a save.  Nothing ever reads
    them, but they pile up — and a half-written 'Processed_orders.xlsx.….tmp'
    looks alarming in the folder.  Only files older than ten minutes go: a
    younger one may belong to a save that is under way in another process.
    Returns how many were removed; never raises."""
    older_than = STALE_TEMP_SECONDS if older_than is None else older_than
    folder, name = os.path.split(os.path.abspath(str(path)))
    removed = 0
    try:
        names = os.listdir(folder)
    except OSError:
        return 0
    now = time.time()
    for n in names:
        if not (n.startswith(name + ".") and n.endswith(".tmp")):
            continue
        full = os.path.join(folder, n)
        try:
            if now - os.path.getmtime(full) > older_than:
                os.remove(full)
                removed += 1
        except OSError:
            pass
    return removed


def save_workbook(wb, path, backup: bool = True) -> None:
    """wb.save(path) that can never leave half a file behind.

    The workbook is written to a private temp file next to the target, checked
    (it must be a complete .xlsx) and only then swapped in whole: a crash, a
    kill or a power cut at any moment leaves the previous file exactly as it
    was.  Before the swap the previous file is kept as '<name>.bak' — but only
    when it is itself a complete workbook, so a good backup is never replaced
    by a damaged file.

    Raises like wb.save() when the target cannot be written (open in Excel ->
    PermissionError); nothing has been changed then."""
    path = os.path.abspath(str(path))
    name = os.path.basename(path)
    mark = f"{os.getpid()}.{threading.get_ident()}.tmp"
    tmp = f"{path}.{mark}"
    sweep_stale_temps(path)
    try:
        wb.save(tmp)
        if not is_workbook_file(tmp):
            raise OSError(f"the new copy of {name} did not come out complete — the existing file was left as it is")
        if os.path.isfile(path):
            with open(path, "r+b"):         # open in Excel: fail now, before the backup is touched
                pass
            if backup and is_workbook_file(path):
                bak = workbook_backup_path(path)
                bak_tmp = f"{bak}.{mark}"
                try:
                    shutil.copy2(path, bak_tmp)
                    _replace_with_retry(bak_tmp, bak)
                except Exception as e:      # noqa: BLE001 — the save itself still goes ahead
                    print(f"[WARN] Could not refresh the backup copy of {name}: {e}")
                finally:
                    _remove_quietly(bak_tmp)
        _replace_with_retry(tmp, path)
    finally:
        _remove_quietly(tmp)


def workbook_state(workspace: str) -> str:
    """'ok', 'missing' or 'damaged' for the workspace's Processed_orders.xlsx."""
    path = os.path.join(workspace, WORKBOOK_NAME)
    if not os.path.isfile(path):
        return "missing"
    return "ok" if is_workbook_file(path) else "damaged"


def workbook_backup_info(workspace: str):
    """{'path', 'when', 'rows'} for a usable Processed_orders.xlsx.bak, else None."""
    bak = workbook_backup_path(os.path.join(workspace, WORKBOOK_NAME))
    if not os.path.isfile(bak) or not is_workbook_file(bak):
        return None
    rows = -1
    try:
        from openpyxl import load_workbook
        # By handle, not by name: openpyxl refuses a file NAME that does not end
        # in .xlsx — given the path, this returned None for every backup and
        # the "restore the last good copy" offer never appeared.
        with open(bak, "rb") as fh:
            wb = load_workbook(fh, data_only=True, read_only=True)
            try:
                rows = sum(1 for row in wb.active.iter_rows(min_row=2, max_col=4, values_only=True)
                           if len(row) > 3 and row[3] is not None and str(row[3]).strip())
            finally:
                wb.close()
    except Exception:               # noqa: BLE001
        return None
    try:
        when = datetime.datetime.fromtimestamp(os.path.getmtime(bak)).strftime("%Y-%m-%d %H:%M")
    except OSError:
        when = "?"
    return {"path": bak, "when": when, "rows": rows}


def restore_workbook_backup(workspace: str) -> str:
    """Put Processed_orders.xlsx.bak back as the workbook.  A damaged workbook
    is kept next to it as Processed_orders.xlsx.damaged_<time>.  Returns that
    copy's path ('' when there was no workbook at all); raises OSError when
    there is no usable backup."""
    path = os.path.join(workspace, WORKBOOK_NAME)
    bak = workbook_backup_path(path)
    if not is_workbook_file(bak):
        raise OSError("there is no usable backup copy of Processed_orders.xlsx")
    kept = ""
    if os.path.exists(path):
        kept = f"{path}.damaged_{datetime.datetime.now():%Y%m%d_%H%M%S}"
        _replace_with_retry(path, kept)
    tmp = f"{path}.{os.getpid()}.{threading.get_ident()}.tmp"
    try:
        shutil.copy2(bak, tmp)
        _replace_with_retry(tmp, path)
    finally:
        _remove_quietly(tmp)
    return kept


# ─── PM numbers checked against the Broberry admin (CheckPMNumbers.py) ────────
#
# The admin's order list shows, per shop order, the "BROBERRY PO" — the PM
# number the order was entered under.  CheckPMNumbers.py compares it with
# column G and leaves its verdicts here; the vendor scripts refuse a row whose
# verdict is "mismatch", and the app skips the check while the sheet's
# (customer PO, column G) pairs are the ones that were checked.

PM_CHECK_NAME = "pm_check.json"


def sheet_pairs(workspace: str) -> list:
    """[(sheet row, customer PO, column G text)] for every order row."""
    from openpyxl import load_workbook
    path = os.path.join(workspace, WORKBOOK_NAME)
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        out = []
        for r_idx, row in enumerate(wb.active.iter_rows(min_row=2, max_col=7, values_only=True), start=2):
            cells = list(row) + [None] * 7

            def text(i):
                v = cells[i]
                if v is None:
                    return ""
                if isinstance(v, float) and v.is_integer():
                    return str(int(v))
                return str(v).strip()

            if text(3):
                out.append((r_idx, text(3), text(6)))
        return out
    finally:
        wb.close()


def pairs_fingerprint(pairs) -> str:
    import hashlib
    lines = sorted(f"{cpo}\t{g}" for _row, cpo, g in pairs)
    return hashlib.sha1("\n".join(lines).encode("utf-8")).hexdigest()


def save_pm_check(workspace: str, pairs, verdicts: dict) -> bool:
    """verdicts: {column G text: {status: ok|mismatch|unknown, ...}}."""
    path = os.path.join(workspace, PM_CHECK_NAME)
    tmp = f"{path}.{os.getpid()}.tmp"
    try:
        with open(tmp, "w", encoding="utf-8") as fh:
            json.dump({"when": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                       "fingerprint": pairs_fingerprint(pairs), "rows": verdicts}, fh, indent=2)
        _replace_with_retry(tmp, path)
        return True
    except Exception as e:          # noqa: BLE001
        print(f"[WARN] Could not save the PM-number check result: {e}")
        return False
    finally:
        _remove_quietly(tmp)


def load_pm_check(workspace: str) -> dict:
    """The last check's result ({} when there is none or it cannot be read)."""
    data, _why = _read_json_dict(os.path.join(workspace, PM_CHECK_NAME), tries=2)
    return data if isinstance(data, dict) and isinstance(data.get("rows"), dict) else {}


def pm_check_is_current(workspace: str) -> bool:
    """True when the sheet's (customer PO, column G) pairs are exactly the ones
    the last check looked at."""
    check = load_pm_check(workspace)
    if not check:
        return False
    try:
        return check.get("fingerprint") == pairs_fingerprint(sheet_pairs(workspace))
    except Exception:               # noqa: BLE001
        return False


def pm_check_mismatch(workspace: str, po) -> dict:
    """The check's entry for this column-G text when it found the PM number
    WRONG (and nobody has accepted it since), else {}."""
    entry = load_pm_check(workspace).get("rows", {}).get(str(po or "").strip())
    if isinstance(entry, dict) and entry.get("status") == "mismatch":
        return entry
    return {}


def accept_pm_mismatches(workspace: str, note: str = "") -> int:
    """A person decided to place the orders although the check disagreed:
    mark every 'mismatch' as 'accepted'.  Returns how many."""
    path = os.path.join(workspace, PM_CHECK_NAME)
    check = load_pm_check(workspace)
    n = 0
    for entry in check.get("rows", {}).values():
        if isinstance(entry, dict) and entry.get("status") == "mismatch":
            entry["status"] = "accepted"
            entry["accepted"] = (datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S") + " " + str(note or "")).strip()
            n += 1
    if n:
        tmp = f"{path}.{os.getpid()}.tmp"
        try:
            with open(tmp, "w", encoding="utf-8") as fh:
                json.dump(check, fh, indent=2)
            _replace_with_retry(tmp, path)
        finally:
            _remove_quietly(tmp)
    return n


def prune_archive(workspace: str, keep_days: int = ARCHIVE_KEEP_DAYS, log_fn=print) -> int:
    """Remove archive folders older than keep_days.  Returns folders removed."""
    root = archive_root(workspace)
    if not os.path.isdir(root):
        return 0
    cutoff = datetime.datetime.now() - datetime.timedelta(days=keep_days)
    removed = 0
    for name in os.listdir(root):
        path = os.path.join(root, name)
        if not os.path.isdir(path):
            continue
        m = re.match(r"(\d{4}-\d{2}-\d{2})_(\d{6})", name)
        if not m:
            continue        # not one of ours — leave it alone
        try:
            when = datetime.datetime.strptime(m.group(1) + m.group(2), "%Y-%m-%d%H%M%S")
        except ValueError:
            continue
        if when < cutoff:
            try:
                shutil.rmtree(path)
                removed += 1
            except Exception as e:
                log_fn(f"[WARN] Could not prune old archive folder {path}: {e}")
    return removed
