#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Merge PMNum.xlsx into Processed_orders.xlsx column G as "<PMNum>-<D value>".
Pairs PMNum A1 -> Processed_orders row 2, A2 -> row 3, etc.

Usage: run this file (double-click or `python add_pm_nums.py`).
Place PMNum.xlsx and Processed_orders.xlsx in the same folder as this script.

Re-running it on a sheet that already has PM numbers is allowed (that is how a
wrong number gets corrected).  Column G is also the name every vendor order is
recorded under, so for each row whose value changes, whatever was already
recorded for the old value is recorded under the new one as well — an order
that is already with a vendor is never placed a second time because its PM
number was corrected.
"""

from __future__ import annotations
import os
import sys
from pathlib import Path
from typing import List, Tuple

try:
    from openpyxl import load_workbook
except ImportError:
    print("Missing dependency: openpyxl\nInstall with:  pip install openpyxl")
    sys.exit(1)

# === CONFIG ===
BASE_DIR = Path((os.getenv("TSG_WORKSPACE_DIR") or "").strip() or Path(__file__).resolve().parent)
PMNUM_FILE: Path = BASE_DIR / "PMNum.xlsx"
PROCESSED_FILE: Path = BASE_DIR / "Processed_orders.xlsx"


def read_pmnums(path: Path) -> List[str]:
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb.active
        pmnums: List[str] = []
        row = 1
        while True:
            val = ws.cell(row=row, column=1).value  # Column A
            if val is None or str(val).strip() == "":
                break
            pmnums.append(_text(val))
            row += 1
        if not pmnums:
            raise ValueError("No PM numbers found in PMNum.xlsx column A.")
        return pmnums
    finally:
        wb.close()


def _text(val) -> str:
    """Cell value as text; 171784.0 (a number typed into Excel) -> '171784'."""
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def find_duplicates(pmnums: List[str], client_pos: List[str] | None = None) -> List[str]:
    """PM numbers that appear more than once in the list.

    One PM order holds exactly one customer PO, so a repeat is always a slip -
    and it puts every number after it on the wrong order.  (2026-12-01: a
    repeated number shifted ten rows and six vendor orders went out under the
    previous order's PM number.)

    The one legitimate repeat: the SAME client PO listed on two rows of the
    sheet (client_pos given, and equal on both lines)."""
    first_seen = {}
    problems: List[str] = []
    for line_no, pm in enumerate(pmnums, start=1):
        key = pm.strip().upper()
        cpo = (client_pos[line_no - 1] if client_pos and line_no - 1 < len(client_pos) else None)
        if key in first_seen:
            first_line, first_cpo = first_seen[key]
            if cpo is not None and first_cpo is not None and cpo == first_cpo:
                continue                    # same order listed twice
            problems.append(f"{pm} is on line {first_line} and again on line {line_no}")
        else:
            first_seen[key] = (line_no, cpo)
    return problems


def count_processed_rows_with_d(ws) -> int:
    """Count non-empty D values from row 2 downward until the first blank encountered."""
    count = 0
    row = 2
    while True:
        val = ws.cell(row=row, column=4).value  # Column D
        if val is None or str(val).strip() == "":
            break
        count += 1
        row += 1
    return count


def read_client_pos(processed_path: Path) -> List[str]:
    """Column D (client PO) from row 2 down to the first blank."""
    wb = load_workbook(processed_path, data_only=True)
    try:
        ws = wb.active
        return [_text(ws.cell(row=r, column=4).value)
                for r in range(2, 2 + count_processed_rows_with_d(ws))]
    finally:
        wb.close()


def carry_over_placed(changes: List[Tuple[int, str, str]], workspace: Path) -> int:
    """changes: (sheet row, old column G, new column G).  Records everything
    known under an old value under the new one too.  Returns how many rows had
    placed orders carried over; raises when the record cannot be updated — the
    caller must then leave column G alone."""
    if not changes:
        return 0
    try:
        import tsg_runlog
    except Exception as e:                  # pragma: no cover
        raise RuntimeError(f"tsg_runlog.py is missing ({e}) — cannot keep the placed-orders record in step") from e
    carried_rows = 0
    for row, old, new in changes:
        vendors = tsg_runlog.rekey_po(str(workspace), old, new)
        if vendors:
            carried_rows += 1
            print(f"   Row {row}: column G was {old}, now {new}. It is already with "
                  f"{' and '.join(v.title() for v in vendors)} as {old} - recorded under the new number "
                  "too, so it will NOT be placed again. (The vendor still has it under the old number.)")
        else:
            print(f"   Row {row}: column G was {old}, now {new} (not sent to a vendor yet).")
    return carried_rows


def numbers_of_other_orders(new_values: List[Tuple[int, str]], changes: List[Tuple[int, str, str]],
                            workspace: Path) -> List[str]:
    """PM numbers in the new column G that the placed-orders record already
    ties to ANOTHER customer PO.  One PM order holds one customer PO, so this
    is the PM-number list of an earlier batch entered again, or a list that is
    one order off — written to the sheet, those orders would reach the vendors
    under somebody else's PM number.

    Rows that are being corrected right now do not count against each other:
    the texts they are leaving (changes) are treated as already replaced."""
    try:
        import tsg_runlog
    except Exception as e:                  # pragma: no cover
        print(f"WARNING: tsg_runlog.py is missing ({e}) — the PM numbers were not checked against earlier orders.")
        return []
    ledger = dict(tsg_runlog.load_ledger(str(workspace)))
    leaving = {old for _row, old, _new in changes}
    for key, entry in list(ledger.items()):
        if isinstance(entry, dict) and str(key).rsplit("|", 1)[0] in leaving:
            ledger[key] = dict(entry, superseded_by="(being corrected)")
    return tsg_runlog.pm_number_conflicts(str(workspace), new_values, ledger=ledger)


def _save(wb, path: Path) -> None:
    """Whole file or nothing — never half a workbook (see tsg_runlog.save_workbook)."""
    try:
        import tsg_runlog
    except Exception:                       # pragma: no cover
        wb.save(path)
        return
    tsg_runlog.save_workbook(wb, str(path))


def apply_pairs(pmnums: List[str], processed_path: Path) -> Tuple[int, Path]:
    # The sheet has to be writable BEFORE the placed-orders record is touched:
    # open in Excel, the save at the end fails — and the record would already
    # carry the new numbers for a column G that never changed.
    try:
        with open(processed_path, "r+b"):
            pass
    except OSError as e:
        raise RuntimeError(f"{processed_path.name} cannot be written — is it open in Excel? ({e})") from e
    wb = load_workbook(processed_path, data_only=False)
    try:
        ws = wb.active

        # Validate row count in D against pmnums length
        d_count = count_processed_rows_with_d(ws)
        if d_count != len(pmnums):
            raise ValueError(
                "Row count mismatch:\n"
                f" - PMNum.xlsx non-empty in A: {len(pmnums)}\n"
                f" - Processed_orders.xlsx non-empty in D (from row 2): {d_count}\n"
                "These must match 1-to-1."
            )

        # Work out every new value first; nothing is written until all of it is known.
        new_values: List[Tuple[int, str]] = []
        changes: List[Tuple[int, str, str]] = []
        for i, pm in enumerate(pmnums, start=2):
            d_val = ws.cell(row=i, column=4).value  # Column D
            if d_val is None or str(d_val).strip() == "":
                raise ValueError(f"Missing value in Processed_orders.xlsx D{i}.")
            g_text = f"{pm}-{_text(d_val)}"
            old = _text(ws.cell(row=i, column=7).value)
            new_values.append((i, g_text))
            if old and old != g_text:
                changes.append((i, old, g_text))

        # Before anything is written: none of these numbers may belong to
        # another order already.
        taken = numbers_of_other_orders(new_values, changes, processed_path.parent)
        if taken:
            lines = "\n".join(f"   - {t}" for t in taken)
            if os.getenv("TSG_ALLOW_DUPLICATE_PM", "").strip().lower() in ("", "0", "false", "no", "off"):
                raise ValueError(
                    "These PM numbers already belong to other orders:\n" + lines + "\n"
                    "A PM number is never used for two customer POs. This is usually the PM-number list of an\n"
                    "earlier batch, or a list that is one order off. Check the numbers against PM and enter them again.")
            print("WARNING: these PM numbers already belong to other orders (TSG_ALLOW_DUPLICATE_PM is set, continuing):")
            print(lines)

        if changes:
            print(f"{len(changes)} row(s) already had a PM number that is now different:")
        # Record first, sheet second: if the record cannot be updated the sheet
        # stays as it is (the other way round, a placed order would look unplaced).
        carry_over_placed(changes, processed_path.parent)

        for i, g_text in new_values:
            ws.cell(row=i, column=7).value = g_text  # Column G

        _save(wb, processed_path)
        return len(pmnums), processed_path
    finally:
        wb.close()


def main() -> int:
    print("=== Merge PMNum -> Processed_orders (G column) ===")
    print(f"PMNum file:        {PMNUM_FILE.name}")
    print(f"Processed file:    {PROCESSED_FILE.name}")

    if not PMNUM_FILE.exists():
        print(f"ERROR: PMNum file not found at {PMNUM_FILE}")
        return 2
    if not PROCESSED_FILE.exists():
        print(f"ERROR: Processed_orders file not found at {PROCESSED_FILE}")
        return 2

    pmnums = read_pmnums(PMNUM_FILE)
    print(f"Found {len(pmnums)} PM numbers in PMNum.xlsx (A1..A{len(pmnums)}).")

    try:
        client_pos = read_client_pos(PROCESSED_FILE)
    except Exception as e:
        print(f"ERROR: Could not read {PROCESSED_FILE.name}: {e}")
        return 2
    duplicates = find_duplicates(pmnums, client_pos if len(client_pos) == len(pmnums) else None)
    if duplicates:
        print("ERROR: PMNum.xlsx lists the same PM number more than once:")
        for d in duplicates:
            print(f"   - {d}")
        print("Every order has its own PM number. A repeated number usually means every number")
        print("after it is one order off. Nothing was written - fix the list and run this step again.")
        return 2

    try:
        updated, out_path = apply_pairs(pmnums, PROCESSED_FILE)
    except ValueError as e:
        print(f"ERROR: {e}")
        print("Nothing was written.")
        return 2
    except Exception as e:
        # Includes an unreadable / locked placed-orders record: column G is left alone.
        print(f"ERROR: {e}")
        print("Nothing was written to column G.")
        return 2
    print(f"Wrote {updated} values to column G in {out_path.name} (rows G2..G{updated+1}).")
    print("Done.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
