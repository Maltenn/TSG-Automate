"""The stored back-order list (added 2026-12-07).

An order that is skipped because something on it is on back order — at the
Broberry shop, or held at Ariat's checkout — is written to backorders.json in
the workspace.  The list outlives batches and archiving, so the app can show
what is waiting for the customer, which POs the customer has approved, and a
ready-to-paste notice for each one.

    waiting   skipped, the customer has not answered yet
    approved  the customer said yes: the next run places it as a back order
    placed    placed after approval
    declined  the customer said no (kept for the record, never placed)

Approved POs are handed to the scripts through TSG_SHOP_BACKORDER_POS (shop)
and TSG_ARIAT_ALLOW_BACKORDER (Ariat) — see approved_pos() / ariat_allow_pos().
Every other PO with a back-order line is skipped exactly as before.

Nothing here touches a web site or a mailbox.  Every function is safe to call
from a script in the middle of an order: a list that cannot be read or written
is reported by the return value, never by an exception.
"""
import datetime as _dt
import json
import os
import re

FILE_NAME = "backorders.json"
STATUSES = ("waiting", "approved", "placed", "declined")
# line kinds
BACKORDER, NO_DATE, NOT_OFFERED, UNAVAILABLE = "backorder", "no_date", "not_offered", "unavailable"
ALLOW_DAYS = 45         # how long a placed back order stays on Ariat's allow list (its vendor order may come later)


def path(workspace: str) -> str:
    return os.path.join(workspace, FILE_NAME)


def _now() -> str:
    return _dt.datetime.now().isoformat(timespec="seconds")


def po_key(po) -> str:
    """'TSG 316830', '171955-316830' and 316830 all mean customer PO 316830."""
    text = str(po or "").strip()
    nums = re.findall(r"\d{4,}", text)
    return nums[-1] if nums else text


def load(workspace: str) -> dict:
    """{'orders': {po: record}} — empty when there is no list (or it cannot be read)."""
    try:
        with open(path(workspace), encoding="utf-8") as fh:
            blob = json.load(fh)
        if isinstance(blob, dict) and isinstance(blob.get("orders"), dict):
            return blob
    except (OSError, ValueError):
        pass
    return {"orders": {}}


def save(workspace: str, blob: dict) -> bool:
    try:
        tmp = path(workspace) + ".part"
        with open(tmp, "w", encoding="utf-8") as fh:
            json.dump(blob, fh, indent=1, ensure_ascii=False)
        os.replace(tmp, path(workspace))
        return True
    except OSError:
        return False


# ── dates ─────────────────────────────────────────────────────────────────────
_MONTHS = {m: i for i, m in enumerate(("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct",
                                        "nov", "dec"), 1)}


def parse_date(text):
    """A date out of what a page shows ('12/31/2026', '2026-12-31', 'Dec 31, 2026',
    '12/31/26'); None when there is none."""
    s = str(text or "").strip()
    m = re.search(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    else:
        m = re.search(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})", s)
        if m:
            mo, d, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if y < 100:
                y += 2000
        else:
            m = re.search(r"([A-Za-z]{3})[a-z]*\.?\s+(\d{1,2}),?\s+(\d{4})", s)
            if not m or m.group(1).lower() not in _MONTHS:
                return None
            mo, d, y = _MONTHS[m.group(1).lower()], int(m.group(2)), int(m.group(3))
    try:
        day = _dt.date(y, mo, d)
    except ValueError:
        return None
    # 12/31/9999 and the like are the shop's "no real date" placeholders
    return None if day.year >= 2100 or day.year < 2020 else day


def restock_from_row_text(text: str) -> str:
    """The date after 'Back Order' in a shop summary row, as mm/dd/yyyy ('' when none)."""
    m = re.search(r"Back\s*Order[^0-9A-Za-z]*(.{0,24})", str(text or ""), re.I | re.S)
    day = parse_date(m.group(1)) if m else None
    return day.strftime("%m/%d/%Y") if day else ""


def size_text(waist, inseam=None) -> str:
    w = "" if waist is None else str(waist).strip()
    i = "" if inseam is None else str(inseam).strip()
    return f"{w}x{i}" if w and i else (w or i)


# ── the list ──────────────────────────────────────────────────────────────────
def _clean_lines(lines) -> list:
    out = []
    for ln in lines or []:
        out.append({"item": str(ln.get("item", "")).strip(), "size": str(ln.get("size", "")).strip(),
                    "qty": ln.get("qty", ""), "restock": str(ln.get("restock", "") or "").strip(),
                    "kind": ln.get("kind") or BACKORDER})
    return out


def record_skip(workspace: str, po, lines, source: str = "shop", shop_order: str = "", note: str = "") -> dict:
    """Write (or refresh) a PO that was skipped / held as a back order.  An
    approved, placed or declined PO keeps its status; only what was seen (lines,
    dates) is refreshed.  Returns the record ({} when the list cannot be written)."""
    key = po_key(po)
    if not key:
        return {}
    blob = load(workspace)
    rec = blob["orders"].get(key) or {"po": key, "status": "waiting", "first_seen": _now(), "email_sent": ""}
    new_lines = _clean_lines(lines)
    if rec.get("email_sent") and rec.get("lines") and new_lines != rec.get("lines"):
        rec["changed_since_email"] = True
    rec.update({"lines": new_lines, "source": source, "last_seen": _now()})
    if shop_order:
        rec["shop_order"] = str(shop_order)
    if note:
        rec["note"] = note
    if rec.get("status") not in STATUSES:
        rec["status"] = "waiting"
    blob["orders"][key] = rec
    return rec if save(workspace, blob) else {}


def set_status(workspace: str, po, status: str) -> bool:
    if status not in STATUSES:
        return False
    blob = load(workspace)
    rec = blob["orders"].get(po_key(po))
    if not rec:
        return False
    rec["status"] = status
    rec["status_at"] = _now()
    return save(workspace, blob)


def mark_email(workspace: str, po, sent: bool = True) -> bool:
    blob = load(workspace)
    rec = blob["orders"].get(po_key(po))
    if not rec:
        return False
    rec["email_sent"] = _now() if sent else ""
    rec.pop("changed_since_email", None)
    return save(workspace, blob)


def mark_placed(workspace: str, po, where: str, order_no: str = "") -> bool:
    """An approved PO was placed (where = 'shop' or a vendor).  A PO that is not
    on the list, or not approved, is left alone."""
    blob = load(workspace)
    rec = blob["orders"].get(po_key(po))
    if not rec or rec.get("status") not in ("approved", "placed"):
        return False
    rec["status"] = "placed"
    rec.setdefault("placed", {})[where] = {"order": str(order_no or ""), "at": _now()}
    rec["status_at"] = _now()
    return save(workspace, blob)


def remove(workspace: str, po) -> bool:
    blob = load(workspace)
    if blob["orders"].pop(po_key(po), None) is None:
        return False
    return save(workspace, blob)


def approved_pos(workspace: str) -> list:
    """Customer POs the next shop run places even with lines on back order."""
    return sorted(k for k, r in load(workspace)["orders"].items() if r.get("status") == "approved")


def ariat_allow_pos(workspace: str, today=None) -> list:
    """Customer POs Ariat's availability popup is accepted for: the approved
    ones, and the ones placed after approval in the last ALLOW_DAYS days (their
    vendor order can come a step, or a day, after the shop order)."""
    today = today or _dt.date.today()
    out = []
    for k, r in load(workspace)["orders"].items():
        if r.get("status") == "approved":
            out.append(k)
        elif r.get("status") == "placed":
            try:
                at = _dt.date.fromisoformat(str(r.get("status_at", ""))[:10])
            except ValueError:
                continue
            if (today - at).days <= ALLOW_DAYS:
                out.append(k)
    return sorted(out)


# ── the notice ────────────────────────────────────────────────────────────────
def _join(words) -> str:
    words = list(words)
    if len(words) <= 1:
        return "".join(words)
    return ", ".join(words[:-1]) + " and " + words[-1]


def _same_line(a: dict, b: dict) -> bool:
    def n(t):
        return re.sub(r"[^A-Z0-9]", "", str(t or "").upper())
    return n(a.get("item")) == n(b.get("item")) and n(a.get("size")) == n(b.get("size"))


def email_text(rec: dict, po_lines=None, now=None) -> dict:
    """The notice for one PO, in the office's wording.

    Returns {'subject', 'body', 'checks'}: checks are things a person should
    look at before sending (no date on the shop, a date already past, ...).
    po_lines (the PO's own lines, when known) lets the notice say which sizes
    ARE in stock.  The greeting follows the time of day it is asked for."""
    now = now or _dt.datetime.now()
    today = now.date()
    po = rec.get("po", "")
    checks = []
    lines = rec.get("lines") or []
    dated, undated, missing = {}, [], []
    for ln in lines:
        size = re.sub(r"\s*x\s*", "x", str(ln.get("size", "")), flags=re.I)
        item = str(ln.get("item", ""))
        if ln.get("kind") == NOT_OFFERED:
            missing.append((item, size))
            continue
        day = parse_date(ln.get("restock"))
        if day is None or ln.get("kind") in (NO_DATE, UNAVAILABLE):
            undated.append((item, size))
        else:
            dated.setdefault((item, day), []).append(size)

    sentences = []
    first = [True]

    def subject_of(item, sizes):
        lead = f"For {po}, {item} " if first[0] else (f"The {item} " if len({i for i, _ in dated} | {i for i, _ in undated}) > 1
                                                       else "The ")
        first[0] = False
        return lead + _join(sizes) + (" is" if len(sizes) == 1 else " are")

    for (item, day), sizes in sorted(dated.items(), key=lambda kv: (kv[0][1], kv[0][0])):
        pushed = ", with a possibility of being pushed back" if (day - today).days <= 1 else ""
        if day < today:
            checks.append(f"the restock date {day:%m/%d/%Y} for {item} {_join(sizes)} is already past")
        sentences.append(f"{subject_of(item, sizes)} out of stock with tentative restock date of "
                         f"{day:%m/%d/%Y}{pushed}.")
    by_item = {}
    for item, size in undated:
        by_item.setdefault(item, []).append(size)
    for item, sizes in by_item.items():
        sentences.append(f"{subject_of(item, sizes)} out of stock with no restock date at this time.")
        checks.append(f"no restock date was shown for {item} {_join(sizes)}")
    for item, size in missing:
        lead = f"For {po}, " if first[0] else ""
        first[0] = False
        sentences.append(f"{lead}{item} does not come in size {size}.")
        checks.append(f"{item} is not offered in {size}: say which size could replace it")
    if not sentences:
        sentences.append(f"For {po}, one or more items are out of stock.")
        checks.append("no line details were recorded for this PO")

    in_stock = []
    if po_lines and rec.get("source") == "shop":
        for pl in po_lines:
            if not any(_same_line(pl, ln) for ln in lines):
                size = re.sub(r"\s*x\s*", "x", str(pl.get("size", "")), flags=re.I)
                items = {str(x.get("item", "")) for x in po_lines}
                in_stock.append(size if len(items) == 1 else f"{pl.get('item', '')} {size}".strip())
    bo_sizes = [s for sizes in dated.values() for s in sizes] + [s for _, s in undated]
    if in_stock and bo_sizes and not missing:
        sentences.append(f"The {_join(in_stock)} {'is' if len(in_stock) == 1 else 'are'} in stock.")
        closing = f"Please advise if you would like to place the {_join(bo_sizes)} on backorder to ship as available."
    elif missing and not bo_sizes:
        closing = "Please advise how you would like to proceed."
    else:
        closing = "Please advise if you would like to place these on backorder to ship as available."
    if rec.get("source") == "ariat":
        checks.append("held at Ariat's checkout: the date is Ariat's latest cancel date less 60 days, and Ariat "
                      "does not say which line is short")
    if rec.get("changed_since_email"):
        checks.append("the sizes or dates changed after the e-mail was marked as sent")
    greeting = "Good morning," if now.hour < 12 else "Good afternoon,"
    body = f"{greeting}\n\n{' '.join(sentences)} {closing}"
    return {"subject": f"RE: {po}", "body": body, "checks": checks}
