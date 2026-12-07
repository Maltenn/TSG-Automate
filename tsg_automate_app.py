#!/usr/bin/env python3
# TSG Automate Control App (PySide6)
# ------------------------------------------------------------------
# Buttons:
#   - Extract From PDF         → PDFExtract.py
#   - Place in Broberry Shop   → BroberryShop.py
#   - Download XML             → ShoptoPM.py
#   - Place in PM              → Launch PAD flow, wait for PM_Done.txt, then Add_PM_Nums.py
#   - Place Orders with Vendor        → PMtoWRG.py + PMtoARIAT.py
#   - Get Order IDs            → GetOrderId.py
#   - Next Wrangler Order ↩︎   → Sends Enter to PMtoWRG stdin
#   - Run All Steps ▶          → Extract → Broberry → Download XML → Place in PM → Wrangler
#   - Run to PM (Manual) ▶     → Extract → Broberry → Download XML → (Prompt PMs) → Add_PM_Nums.py
#   - Clear PDF Folder         → MOVES *.pdf/*.csv from the pdfs folder into <workspace>\archive
#                                (nothing is deleted)
#   - Open PDFs Folder, Open Processed Orders.xlsx, Kill Current Task ⛔
#
# Drag/drop: drop PDFs anywhere on the app to copy them to the profile's:
#   <Workspace Folder>\pdfs
# ------------------------------------------------------------------

import os
import sys
import shutil
import time
import queue
import threading
import subprocess
import json
import re
import html as _html
from dataclasses import dataclass

try:
    import tsg_runlog as _runlog        # placement ledger + archive helpers (no Qt)
    _RUNLOG_ERROR = ""
except Exception as _e:                 # the app must still open without it
    _runlog = None
    _RUNLOG_ERROR = f"{type(_e).__name__}: {_e}"
try:
    import tsg_backorders as _backorders    # the stored back-order list (no Qt)
except Exception:                       # the app must still open without it
    _backorders = None

from PySide6 import QtCore, QtWidgets
from PySide6.QtCore import Qt, Signal, QDir

# =============================================================================
#  Visual Theme
# =============================================================================
DARK_STYLESHEET = """
/* ── Base ────────────────────────────────────────────────────────────────── */
QMainWindow, QDialog, QWidget {
    background-color: #0f1117;
    color: #cdd6f4;
    font-family: 'Segoe UI', 'Helvetica Neue', Arial, sans-serif;
    font-size: 10pt;
}

/* ── Group boxes ─────────────────────────────────────────────────────────── */
QGroupBox {
    background-color: #181825;
    border: 1px solid #313244;
    border-radius: 8px;
    margin-top: 14px;
    padding: 10px 8px 8px 8px;
    font-size: 8pt;
    font-weight: 600;
    letter-spacing: 0.08em;
    color: #6c7086;
    text-transform: uppercase;
}
QGroupBox::title {
    subcontrol-origin: margin;
    subcontrol-position: top left;
    padding: 0 8px;
    left: 10px;
    color: #585b70;
}

/* ── Buttons (default) ───────────────────────────────────────────────────── */
QPushButton {
    background-color: #1e1e2e;
    color: #cdd6f4;
    border: 1px solid #313244;
    border-radius: 6px;
    padding: 7px 14px;
    min-height: 28px;
    text-align: left;
    font-size: 10pt;
}
QPushButton:hover {
    background-color: #252535;
    border-color: #45475a;
    color: #ffffff;
}
QPushButton:pressed { background-color: #16161e; }
QPushButton:disabled {
    background-color: #181825;
    color: #45475a;
    border-color: #1e1e2e;
}

/* ── Step buttons ────────────────────────────────────────────────────────── */
QPushButton[btnstyle="step"] {
    background-color: #1c2140;
    color: #89b4fa;
    border: 1px solid #2a3a6a;
}
QPushButton[btnstyle="step"]:hover {
    background-color: #243060;
    border-color: #4a6aaa;
    color: #b8d0ff;
}
QPushButton[btnstyle="step"]:pressed { background-color: #161830; }

/* ── Pipeline (go) buttons ───────────────────────────────────────────────── */
QPushButton[btnstyle="go"] {
    background-color: #162a20;
    color: #a6e3a1;
    border: 1px solid #254a35;
    font-weight: 600;
}
QPushButton[btnstyle="go"]:hover {
    background-color: #1e3a2a;
    border-color: #3a7a55;
    color: #c8f5c3;
}
QPushButton[btnstyle="go"]:pressed { background-color: #0f1e16; }

/* ── Danger button ───────────────────────────────────────────────────────── */
QPushButton[btnstyle="danger"] {
    background-color: #2a1518;
    color: #f38ba8;
    border: 1px solid #5a2530;
    font-weight: 600;
}
QPushButton[btnstyle="danger"]:hover {
    background-color: #3a1e22;
    border-color: #8a3545;
    color: #ffb3c6;
}
QPushButton[btnstyle="danger"]:pressed { background-color: #1a0c10; }

/* ── Verify (amber) button ───────────────────────────────────────────────── */
QPushButton[btnstyle="verify"] {
    background-color: #2a2210;
    color: #f9e2af;
    border: 1px solid #5a4820;
    font-weight: 600;
}
QPushButton[btnstyle="verify"]:hover {
    background-color: #3a3018;
    border-color: #8a6a30;
    color: #ffe8c0;
}
QPushButton[btnstyle="verify"]:disabled {
    background-color: #181610;
    color: #454030;
    border-color: #252010;
}
QPushButton[btnstyle="verify"]:pressed { background-color: #1a1508; }

/* ── Utility buttons ─────────────────────────────────────────────────────── */
QPushButton[btnstyle="util"] {
    background-color: #181825;
    color: #7f849c;
    border: 1px solid #28283a;
    font-size: 9pt;
    padding: 5px 14px;
    min-height: 24px;
}
QPushButton[btnstyle="util"]:hover {
    background-color: #202030;
    border-color: #3a3a55;
    color: #a0a8c0;
}

/* ── Manage button ───────────────────────────────────────────────────────── */
QPushButton[btnstyle="manage"] {
    background-color: #201e35;
    color: #cba6f7;
    border: 1px solid #3a3260;
    padding: 5px 12px;
    min-height: 28px;
    font-size: 9pt;
}
QPushButton[btnstyle="manage"]:hover {
    background-color: #2c2845;
    border-color: #5a4a90;
    color: #e0c8ff;
}

/* ── ComboBox ────────────────────────────────────────────────────────────── */
QComboBox {
    background-color: #1e1e2e;
    color: #cdd6f4;
    border: 1px solid #313244;
    border-radius: 6px;
    padding: 5px 10px;
    min-height: 28px;
}
QComboBox::drop-down {
    border: none;
    width: 22px;
    subcontrol-origin: padding;
    subcontrol-position: center right;
}
QComboBox::down-arrow {
    width: 10px;
    height: 10px;
}
QComboBox QAbstractItemView {
    background-color: #1e1e2e;
    color: #cdd6f4;
    border: 1px solid #313244;
    border-radius: 4px;
    selection-background-color: #313244;
    outline: none;
}

/* ── Line edits ──────────────────────────────────────────────────────────── */
QLineEdit {
    background-color: #13131f;
    color: #cdd6f4;
    border: 1px solid #313244;
    border-radius: 6px;
    padding: 5px 10px;
    selection-background-color: #4a4a8a;
}
QLineEdit:focus { border-color: #89b4fa; }
QLineEdit::placeholder { color: #45475a; }

/* ── List widget ─────────────────────────────────────────────────────────── */
QListWidget {
    background-color: #13131f;
    color: #cdd6f4;
    border: 1px solid #313244;
    border-radius: 6px;
    outline: none;
}
QListWidget::item { padding: 4px 8px; }
QListWidget::item:selected { background-color: #313244; color: #ffffff; border-radius: 3px; }
QListWidget::item:hover { background-color: #1e1e2e; }

/* ── Log (plain text) ────────────────────────────────────────────────────── */
QPlainTextEdit {
    background-color: #0b0b11;
    color: #a6e3a1;
    border: 1px solid #1e1e2e;
    border-radius: 8px;
    font-family: 'Cascadia Code', 'Consolas', 'Fira Code', monospace;
    font-size: 9pt;
    padding: 6px;
    selection-background-color: #313244;
}

/* ── Scrollbars ──────────────────────────────────────────────────────────── */
QScrollBar:vertical {
    background: #13131f;
    width: 8px;
    border-radius: 4px;
    margin: 0;
}
QScrollBar::handle:vertical {
    background: #313244;
    border-radius: 4px;
    min-height: 24px;
}
QScrollBar::handle:vertical:hover { background: #45475a; }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0; }
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical { background: none; }

QScrollBar:horizontal {
    background: #13131f;
    height: 8px;
    border-radius: 4px;
}
QScrollBar::handle:horizontal {
    background: #313244;
    border-radius: 4px;
    min-width: 24px;
}
QScrollBar::handle:horizontal:hover { background: #45475a; }
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal { width: 0; }

/* ── Checkbox ────────────────────────────────────────────────────────────── */
QCheckBox { color: #7f849c; spacing: 6px; }
QCheckBox::indicator {
    width: 15px; height: 15px;
    border: 1px solid #313244;
    border-radius: 3px;
    background: #13131f;
}
QCheckBox::indicator:checked { background: #89b4fa; border-color: #89b4fa; }

/* ── Tab widget ──────────────────────────────────────────────────────────── */
QTabWidget::pane {
    border: 1px solid #313244;
    border-radius: 6px;
    background: #181825;
    top: -1px;
}
QTabBar::tab {
    background: #1e1e2e;
    color: #7f849c;
    border: 1px solid #313244;
    border-bottom: none;
    border-top-left-radius: 6px;
    border-top-right-radius: 6px;
    padding: 5px 10px;
    font-size: 8pt;
    font-weight: 600;
    min-width: 40px;
}
QTabBar::tab:selected {
    background: #181825;
    color: #89b4fa;
    border-bottom: 2px solid #89b4fa;
}
QTabBar::tab:hover:!selected {
    color: #cdd6f4;
    background: #252535;
}

/* ── Dialogs / message boxes ─────────────────────────────────────────────── */
QMessageBox { background-color: #181825; }
QMessageBox QLabel { color: #cdd6f4; font-size: 10pt; }
QDialog { background-color: #0f1117; }

/* ── Form layout labels ──────────────────────────────────────────────────── */
QFormLayout QLabel { color: #7f849c; font-size: 9pt; }

/* ── Splitter ────────────────────────────────────────────────────────────── */
QSplitter::handle { background-color: #313244; }
"""

# --- App base dir -------------------------------------------------------------
APP_DIR = os.path.dirname(os.path.abspath(__file__))
PYTHON_EXE = sys.executable

# --- Auto-updater -------------------------------------------------------------
# Set this to wherever you host the manifest.
#   GitHub:        "https://raw.githubusercontent.com/ORG/REPO/main/update_manifest.json"
#   Network share: r"\\server\share\TSG_Automate\update_manifest.json"
MANIFEST_URL = "https://raw.githubusercontent.com/Maltenn/TSG-Automate/main/update_manifest.json"
# Present in the app folder while it holds script versions newer than the
# published ones; Update App asks before overwriting them.  Delete the file
# once those versions have been pushed (see generate_manifest.py).
UNPUBLISHED_MARKER = "UNPUBLISHED_CHANGES.txt"

# Written by tsg_common (same name there) when a script outlives the app; the
# app mentions it at start-up for this many days.
LOST_OUTPUT_NAME = "output_after_app_closed.log"
LOST_OUTPUT_MENTION_DAYS = 7

try:
    import app_updater as _app_updater
    _UPDATER_AVAILABLE = True
except ImportError:
    _app_updater = None          # type: ignore
    _UPDATER_AVAILABLE = False

# Power Automate flow (Place in PM)
FLOW_URL = r"ms-powerautomate:/console/flow/run?environmentid=Default-52a1c361-41d1-4e3f-bb5a-b47cd9e802d6&workflowid=90caa939-cf29-4681-94e4-e8cde8f340e3&source=Other"
PAD_EXE_CANDIDATES = [
    r"C:\Program Files (x86)\Power Automate Desktop\PAD.Console.Host.exe",
    r"C:\Program Files (x86)\Power Automate Desktop\dotnet\PAD.Console.Host.exe",
]
PM_DONE_TIMEOUT_SECS = 7200
PM_DONE_POLL_SECS = 2.0

# Profiles storage
PROFILES_JSON = os.path.join(APP_DIR, 'profiles.json')
DEFAULT_PROFILES = {
    "Default": {
        "admin_email": "",
        "admin_password": "",
        "initials": "MY",
        "wrg_email": "",
        "wrg_password": "",
        "ariat_email": "",
        "ariat_password": "",
        "propper_email": "",
        "propper_password": "",
        "workspace_dir": APP_DIR,
        "download_dir": "",
        "browser_mode": "visible",
        "auto_submit": False
    }
}

def load_profiles():
    try:
        with open(PROFILES_JSON, 'r', encoding='utf-8') as f:
            data = json.load(f)
            if isinstance(data, dict) and data:
                # Backfill new keys so older JSONs still work
                for v in data.values():
                    v.setdefault("workspace_dir", APP_DIR)
                    v.setdefault("download_dir", "")
                    v.setdefault("wrg_email", "")
                    v.setdefault("wrg_password", "")
                    v.setdefault("initials", "MY")
                    v.setdefault("admin_email", "")
                    v.setdefault("admin_password", "")
                    v.setdefault("ariat_email", "")
                    v.setdefault("ariat_password", "")
                    v.setdefault("propper_email", "")
                    v.setdefault("propper_password", "")
                    v.setdefault("browser_mode", "visible")
                    v.setdefault("auto_submit", False)
                return data
    except Exception:
        pass
    return DEFAULT_PROFILES.copy()

def save_profiles(data: dict):
    try:
        with open(PROFILES_JSON, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=2)
    except Exception:
        pass

# --- Optional: pywin32 (Excel save/close) ------------------------------------
try:
    import win32com.client  # type: ignore
except Exception:  # pragma: no cover
    win32com = None  # type: ignore

def _excel_copy_of(xlsx_path: str, log_fn):
    """(Excel application, workbook) when this file is open in a running
    Excel, else None."""
    if 'win32com' not in globals() or win32com is None:
        log_fn("[INFO] pywin32 not installed → skipping Excel auto-close. (pip install pywin32)")
        return None
    try:
        try:
            xl = win32com.client.GetActiveObject('Excel.Application')
        except Exception:
            return None
        for wb in list(xl.Workbooks):
            try:
                full = os.path.abspath(wb.FullName)
            except Exception:
                continue
            if os.path.abspath(xlsx_path).lower() == full.lower():
                return xl, wb
    except Exception as e:
        log_fn(f"[WARN] Excel auto-close failed: {e}")
    return None


def ensure_processed_orders_closed_path(xlsx_path: str, log_fn, ask=None) -> bool:
    """If Processed_orders.xlsx is open in Excel, close it there so the step
    that is about to start can write to the file.  True = the file is free
    (or was not open at all); False = it was LEFT OPEN and the step must not
    start.

    The app never saves Excel's copy itself: an earlier version did, and
    Excel's view — older than what a script had meanwhile written to the file
    — replaced the script's rows.

    It no longer throws unsaved typing away without a word either (a PM
    number typed into column G and not saved yet was simply gone).  A copy
    with nothing unsaved is closed.  One WITH unsaved changes is closed only
    when ask() answers 'discard'; otherwise it stays open, and the person
    saves it in Excel and clicks again."""
    if not xlsx_path or not os.path.isfile(xlsx_path):
        return True
    found = _excel_copy_of(xlsx_path, log_fn)
    if not found:
        return True
    xl, wb = found
    try:
        unsaved = not bool(wb.Saved)
    except Exception:
        unsaved = True              # cannot tell: treat it as holding something
    if unsaved:
        answer = ""
        if callable(ask):
            try:
                answer = ask()
            except Exception as e:  # noqa: BLE001 — a failed question is a "no"
                log_fn(f"[WARN] Could not ask about the unsaved Excel changes: {e}")
        if answer != "discard":
            log_fn("[WARN] Processed_orders.xlsx is open in Excel with changes that are NOT saved — it was "
                   "left exactly as it is and nothing was started.")
            log_fn("       Save it in Excel (Ctrl+S), then click the button again.")
            return False
    try:
        wb.Close(SaveChanges=False)
    except Exception as e:
        log_fn(f"[WARN] Could not close Processed_orders.xlsx in Excel: {e}")
        return True                 # the step itself reports a sheet it cannot write
    if unsaved:
        log_fn("[WARN] Processed_orders.xlsx was closed in Excel WITHOUT saving, as chosen — what was typed "
               "there since its last save is gone.")
    else:
        log_fn("[INFO] Processed_orders.xlsx was open in Excel (nothing unsaved) — closed it so this step "
               "can write to it.")
    try:
        if xl.Workbooks.Count == 0:
            xl.Quit()
            log_fn("✅ Closed Excel application.")
    except Exception:
        pass
    return True

# Purge helper for PDFs/CSVs
def archive_all_pdfs(workspace_dir: str, log_fn):
    """'Clear PDF Folder': move every PDF/CSV out of pdfs/ into the archive.

    Nothing is deleted — the files sit in <workspace>\\archive\\<date>_manual_clear
    and can be dragged back if they turn out to be needed after all."""
    if _runlog is None:
        log_fn("[WARN] tsg_runlog.py is missing — cannot archive. Nothing was removed.")
        return
    try:
        res = _runlog.archive_all_pdfs(workspace_dir, log_fn)
    except Exception as e:
        log_fn(f"[WARN] Could not archive the PDF folder: {e}. Nothing was removed.")
        return
    if res["archived_files"]:
        log_fn(f"🗄 Moved {res['archived_files']} file(s) out of the PDF folder into: "
               f"{native_path(res['archive_dir'])}")
        log_fn("   (Nothing was deleted — drag files back from there if you need them.)")
    else:
        log_fn("[INFO] PDF folder is already empty.")

# Clear Processed_orders.xlsx by copying the blank Example.xlsx template over it
def _plain_workbook_backup(workspace_dir: str, log_fn) -> str:
    """Backup of last resort (tsg_runlog.py unavailable): a dated copy next to
    the workbook.  Returns its path, '' when the copy could not be made."""
    src = os.path.join(workspace_dir, "Processed_orders.xlsx")
    dest = os.path.join(workspace_dir, f"Processed_orders.backup_{time.strftime('%Y-%m-%d_%H%M%S')}.xlsx")
    try:
        shutil.copy2(src, dest)
        return dest
    except Exception as e:
        log_fn(f"[WARN] Could not back up Processed_orders.xlsx: {e}")
        return ""


def clear_processed_orders(workspace_dir: str, log_fn) -> bool:
    """Reset Processed_orders.xlsx from the blank Example.xlsx template — after
    copying the current workbook into the archive, so a reset can be undone.

    Returns True when the workbook is now the blank template.  It is NOT reset
    (False) when it holds orders and no backup copy could be made: the sheet is
    the only place the PM numbers and vendor order numbers of a batch live."""
    template = os.path.join(workspace_dir, "Example.xlsx")
    target = os.path.join(workspace_dir, "Processed_orders.xlsx")
    if not os.path.isfile(template):
        log_fn("[ERROR] Example.xlsx template not found — cannot start a fresh Processed_orders.xlsx.")
        return False
    if os.path.isfile(target):
        rows = _runlog.workbook_order_rows(workspace_dir) if _runlog is not None else -1
        if rows != 0:               # has orders, or cannot be read: back it up first
            snap = (_runlog.snapshot_workbook(workspace_dir, log_fn) if _runlog is not None
                    else _plain_workbook_backup(workspace_dir, log_fn))
            if not snap:
                log_fn("[ERROR] The current Processed_orders.xlsx could not be backed up, so it was NOT reset. "
                       "Close it in Excel (and check the archive folder is writable), then try again.")
                return False
            log_fn(f"🗄 Previous Processed_orders.xlsx backed up to: {native_path(snap)}")
    tmp = f"{target}.{os.getpid()}.reset.tmp"
    try:
        if os.path.isfile(target):
            with open(target, "r+b"):       # open in Excel: say so before anything is touched
                pass
        # Copy next to the target, then swap it in whole — a reset that is
        # interrupted leaves the old workbook, never half a file.
        shutil.copy2(template, tmp)
        os.replace(tmp, target)
        log_fn("🧹 Cleared Processed_orders.xlsx (reset from template).")
    except Exception as e:
        log_fn(f"[ERROR] Could not reset Processed_orders.xlsx ({e}) — is it open in Excel?")
        return False
    finally:
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except OSError:
            pass
    # The "last good copy" kept next to the sheet belonged to the batch that
    # was just archived: it must not be offered as this new batch's backup.
    try:
        stale = target + ".bak"
        if os.path.exists(stale):
            os.remove(stale)
    except OSError:
        pass
    return True


def start_new_batch_sheet(workspace_dir: str, log_fn) -> bool:
    """Get Processed_orders.xlsx ready for a new batch.  True = go ahead.

    Normally the sheet is reset to the blank template (clear_processed_orders).
    It is NOT reset while it holds orders the new batch reads again — their
    files are still in the PDF folder — that already have a PM number or a
    vendor order number: an order that was held over (waiting for the customer,
    a size the vendor does not offer), or a batch that stopped half-way.
    'Download XML' rebuilds the sheet and puts those values back on their rows.

    Resetting first threw them away: the PM number had to be typed again from
    memory — and it is the name an order is recorded under.  A slip there is
    how an order goes out under another order's number, or twice.

    First of all the files of orders that are FINISHED are filed away (the
    step the vendor run ends with).  They stay behind when that run never
    reached its end — or was made with the old app — and every one of them
    would be read into the new batch again."""
    if _runlog is not None and hasattr(_runlog, "archive_completed_orders"):
        try:
            res = _runlog.archive_completed_orders(workspace_dir, log_fn)
            if res["archived_orders"]:
                log_fn(f"🗄 {res['archived_orders']} finished order(s) of the last batch: {res['archived_files']} "
                       f"PDF/CSV file(s) moved to {native_path(res['archive_dir'])}")
        except Exception as e:
            log_fn(f"[WARN] The finished orders' PDFs/CSVs could not be filed away ({e}). They stay in the PDF "
                   "folder and are read again with this batch; orders that are placed are not placed again.")
    keep = []
    if _runlog is not None and hasattr(_runlog, "orders_to_keep"):
        try:
            keep = _runlog.orders_to_keep(workspace_dir)
        except Exception:
            keep = []       # a sheet that cannot be read: the reset backs it up first, or refuses
    if not keep:
        return clear_processed_orders(workspace_dir, log_fn)
    snap = _runlog.snapshot_workbook(workspace_dir, log_fn)
    if not snap:
        log_fn("[ERROR] The current Processed_orders.xlsx could not be backed up, so the new batch was NOT "
               "started. Close it in Excel (and check the archive folder is writable), then try again.")
        return False
    log_fn(f"🗄 Current Processed_orders.xlsx backed up to: {native_path(snap)}")
    names = ", ".join((r["po"] or r["client_po"]) for r in keep[:8]) + (" …" if len(keep) > 8 else "")
    log_fn(f"📌 {len(keep)} order(s) of the current sheet are still in the PDF folder — they stay in the new "
           f"sheet with their PM number / vendor order number: {names}")
    return True

# --- General helpers ----------------------------------------------------------
_ES_CONTINUOUS, _ES_SYSTEM_REQUIRED = 0x80000000, 0x00000001


def keep_pc_awake(on: bool) -> bool:
    """Ask Windows not to go to sleep (on) / let it sleep again (off).

    A PC that falls asleep in the middle of a run freezes the browser
    mid-order; it wakes up signed out, and that order has to be checked by
    hand.  The screen may still switch off — only sleep is held back.  The
    request belongs to the app: it ends when the app ends, however it ends.
    True when Windows took the request."""
    if os.name != "nt":
        return False
    try:
        import ctypes
        flags = _ES_CONTINUOUS | (_ES_SYSTEM_REQUIRED if on else 0)
        return bool(ctypes.windll.kernel32.SetThreadExecutionState(ctypes.c_uint(flags)))
    except Exception:
        return False


def file_signature(path: str):
    try:
        st = os.stat(path)
        with open(path, 'rb') as f:
            head = f.read(256)
        return (st.st_mtime, st.st_size, head)
    except FileNotFoundError:
        return None

def native_path(p: str) -> str:
    """Return a Windows-native path with backslashes; tolerant of empty/odd input."""
    if not p:
        return ""
    try:
        return QDir.toNativeSeparators(os.path.normpath(p))
    except Exception:
        # Fallback: replace slashes if Qt/QDir isn't available for some reason
        return p.replace("/", "\\")


# --- PM number entry dialog ---------------------------------------------------
class PMNumberEntryDialog(QtWidgets.QDialog):
    """One PM number per order, typed in the order of the sheet.

    client_pos — the sheet's client POs, top to bottom.  With them the dialog
    shows which order every number lands on, refuses a number that was already
    entered, and will not finish with too few or too many.  (2026-12-01: one
    number typed twice shifted ten rows by one, unnoticed, and six vendor
    orders went out under the previous order's PM number.)

    known — the PM number each of those rows ALREADY has in the sheet ('' for
    none), same order as client_pos.  It is put into the box when its row
    comes up, so a number that is already right is kept with Enter instead of
    being typed again from memory — an order held over from the last batch
    keeps the number it is recorded under.  Typing over it changes it, and the
    dialog says so."""

    def __init__(self, parent=None, client_pos=None, known=None):
        super().__init__(parent)
        self.client_pos = [str(p) for p in (client_pos or [])]
        self.known = [str(k or "").strip() for k in (known or [])][:len(self.client_pos)]
        self.known += [""] * (len(self.client_pos) - len(self.known))
        self._numbers: list[str] = []
        self._typed: list[bool] = []    # per entered number: False = kept exactly as the sheet has it
        self._offered = ""              # what the dialog itself put into the box
        self.setWindowTitle("Enter PM Numbers")
        self.resize(560, 460)
        v = QtWidgets.QVBoxLayout(self)
        v.setSpacing(8)
        v.setContentsMargins(14, 14, 14, 14)

        lbl = QtWidgets.QLabel(
            "Type the PM number of each order — in the order of the sheet — and press Enter or Save:"
            if self.client_pos else "Type a PM number and press Enter or Save:")
        lbl.setWordWrap(True)
        lbl.setStyleSheet("color: #7f849c; font-size: 9pt;")
        v.addWidget(lbl)

        self.next_label = QtWidgets.QLabel("")
        self.next_label.setStyleSheet("color: #89b4fa; font-size: 10pt; font-weight: 600;")
        v.addWidget(self.next_label)

        input_row = QtWidgets.QHBoxLayout()
        self.input = QtWidgets.QLineEdit()
        self.input.setPlaceholderText("PM number…")
        self.input.setFixedHeight(32)
        self.btn_save = QtWidgets.QPushButton("Save")
        self.btn_save.setFixedHeight(32)
        self.btn_save.setProperty("btnstyle", "step")
        self.btn_save.setAutoDefault(False)
        input_row.addWidget(self.input, 1)
        input_row.addWidget(self.btn_save)
        v.addLayout(input_row)

        self.note = QtWidgets.QLabel("")
        self.note.setWordWrap(True)
        self.note.setStyleSheet("color: #f9e2af;")
        v.addWidget(self.note)

        self.list = QtWidgets.QListWidget()
        v.addWidget(self.list, 1)

        btns = QtWidgets.QHBoxLayout()
        self.btn_clear = QtWidgets.QPushButton("Clear All")
        self.btn_undo = QtWidgets.QPushButton("Remove Last")
        self.btn_done = QtWidgets.QPushButton("Done ✓")
        self.btn_cancel = QtWidgets.QPushButton("Cancel")
        self.btn_done.setProperty("btnstyle", "go")
        self.btn_clear.setProperty("btnstyle", "util")
        self.btn_undo.setProperty("btnstyle", "util")
        for b in (self.btn_clear, self.btn_undo, self.btn_done, self.btn_cancel):
            b.setAutoDefault(False)     # Enter belongs to the number box, never to a button
        btns.addWidget(self.btn_clear)
        btns.addWidget(self.btn_undo)
        btns.addStretch(1)
        btns.addWidget(self.btn_cancel)
        btns.addWidget(self.btn_done)
        v.addLayout(btns)

        self.btn_save.clicked.connect(self.add_current)
        self.btn_clear.clicked.connect(self.clear_all)
        self.btn_undo.clicked.connect(self.remove_last)
        self.btn_done.clicked.connect(self.finish)
        self.btn_cancel.clicked.connect(self.reject)
        self.input.returnPressed.connect(self.add_current)
        self._refresh()

    # -- what the next number belongs to ---------------------------------------
    def _known_for(self, i: int) -> str:
        """The PM number the sheet already has for row i ('' for none)."""
        return self.known[i] if 0 <= i < len(self.known) else ""

    def _offer_for(self, i: int) -> str:
        """What to put into the box for row i: the number the sheet already has
        — unless that very number was just entered for another order (the list
        is being corrected; offering it again would only be refused)."""
        have = self._known_for(i)
        if have and any(n.strip().upper() == have.upper() for n in self._numbers):
            return ""
        return have

    def _refresh(self):
        n, total = len(self._numbers), len(self.client_pos)
        offer = self._offer_for(n) if n < total else ""
        if not total:
            self.next_label.setText(f"{n} number(s) entered" if n else "")
        elif n < total:
            self.next_label.setText(
                f"Next: order {n + 1} of {total} — client PO {self.client_pos[n]}"
                + (f"   (the sheet already has {offer} — press Enter to keep it)" if offer else ""))
        else:
            self.next_label.setText(f"All {total} orders have a number — click Done.")
        # Offer the number the sheet already has — never over something that was typed.
        if self.input.text().strip() in ("", self._offered):
            self._offered = offer
            self.input.setText(offer)
            if offer:
                self.input.selectAll()

    def problem_with(self, text: str) -> str:
        """Why this number cannot be added ('' when it can)."""
        key = text.strip().upper()
        for i, have in enumerate(self._numbers):
            if have.strip().upper() == key:
                where = f" for client PO {self.client_pos[i]}" if i < len(self.client_pos) else ""
                return (f"{text} is already entered on line {i + 1}{where}. Every order has its own "
                        "PM number — check which order this one really belongs to.")
        if self.client_pos and len(self._numbers) >= len(self.client_pos):
            return (f"All {len(self.client_pos)} orders in the sheet already have a number. "
                    "Use 'Remove Last' if one of them is wrong.")
        return ""

    def soft_warning(self, text: str) -> str:
        """Something worth a second look that does not stop the entry."""
        i = len(self._numbers)
        have = self._known_for(i)
        if have and text.strip().upper() == have.upper():
            return ""                   # kept as the sheet has it: nothing was typed
        notes = []
        if have:
            where = f" for client PO {self.client_pos[i]}" if i < len(self.client_pos) else ""
            notes.append(f"The sheet had {have}{where} — it is now CHANGED to {text}.")
        # Compare with the number that was TYPED last: a number kept from an
        # earlier batch is far from the new ones without anything being wrong.
        prev_text = next((n for n, typed in zip(reversed(self._numbers), reversed(self._typed)) if typed), None)
        try:
            prev, cur = int(prev_text), int(text)
        except (TypeError, ValueError):
            return "  ".join(notes)
        if cur < prev:
            notes.append(f"Check: {text} is LOWER than the number before it ({prev}).")
        elif cur - prev > 50:
            notes.append(f"Check: {text} is {cur - prev} higher than the number before it ({prev}) — typo?")
        return "  ".join(notes)

    def add_current(self):
        t = self.input.text().strip()
        if not t:
            return
        problem = self.problem_with(t)
        if problem:
            self.note.setStyleSheet("color: #f38ba8; font-weight: 600;")
            self.note.setText("⛔  " + problem)
            self.input.selectAll()
            self.input.setFocus()
            QtWidgets.QApplication.beep()
            return
        warn = self.soft_warning(t)
        self.note.setStyleSheet("color: #f9e2af;")
        self.note.setText(("⚠  " + warn) if warn else "")
        i = len(self._numbers)
        have = self._known_for(i)
        kept = bool(have) and t.upper() == have.upper()
        self._numbers.append(t)
        self._typed.append(not kept)
        po = f"   →   client PO {self.client_pos[i]}" if i < len(self.client_pos) else ""
        self.list.addItem(f"{i + 1:>3}.   {t}{po}" + ("   (as in the sheet)" if kept else ""))
        self.list.scrollToBottom()
        self.input.clear()
        self.input.setFocus()
        self._refresh()

    def remove_last(self):
        if not self._numbers:
            return
        self._numbers.pop()
        self._typed.pop()
        self.list.takeItem(self.list.count() - 1)
        self.note.setText("")
        self._refresh()
        self.input.setFocus()

    def clear_all(self):
        self._numbers.clear()
        self._typed.clear()
        self.list.clear()
        self.note.setText("")
        self._refresh()

    def finish(self):
        """Done: a number still in the box counts; the list must match the sheet."""
        if self.input.text().strip():
            before = len(self._numbers)
            self.add_current()
            if len(self._numbers) == before:
                return                  # it was refused — the reason is on screen
        total = len(self.client_pos)
        if total and len(self._numbers) != total:
            self.note.setStyleSheet("color: #f38ba8; font-weight: 600;")
            self.note.setText(
                f"⛔  {len(self._numbers)} number(s) entered, but the sheet has {total} orders. "
                "Each order needs its own PM number — the next one is for client PO "
                f"{self.client_pos[len(self._numbers)]}." if len(self._numbers) < total else
                f"⛔  {len(self._numbers)} number(s) entered, but the sheet has only {total} orders.")
            QtWidgets.QApplication.beep()
            return
        self.accept()

    def values(self):
        return list(self._numbers)


# --- Review dialog (used when the vendor browser is hidden) -------------------
def _review_po_files(pdf_dir: str, client_po: str):
    """(pdf path, csv path) of a client PO in the pdfs folder; '' when missing."""
    po = re.sub(r"\D", "", str(client_po or ""))
    if not po or not pdf_dir or not os.path.isdir(pdf_dir):
        return "", ""
    pdf = csv_path = ""
    try:
        names = sorted(os.listdir(pdf_dir))
    except OSError:
        return "", ""
    for name in names:
        low = name.lower()
        if po not in name:
            continue
        if low.endswith(".pdf") and not pdf:
            pdf = os.path.join(pdf_dir, name)
        elif low == po + ".csv":
            csv_path = os.path.join(pdf_dir, name)
    return pdf, csv_path


def _review_po_data(csv_path: str) -> dict:
    """What the PO itself says, from the extract's CSV: ship-to and lines."""
    out = {"lines": [], "ship": {}}
    if not csv_path or not os.path.isfile(csv_path):
        return out
    import csv
    try:
        with open(csv_path, newline="", encoding="utf-8-sig") as fh:
            rows = list(csv.DictReader(fh))
    except Exception:
        return out
    for r in rows:
        size = " x ".join(s for s in (str(r.get("size1") or "").strip(),
                                      str(r.get("size2") or "").strip()) if s)
        out["lines"].append({"item": str(r.get("productId") or "").strip(), "size": size,
                             "qty": str(r.get("qty") or "").strip()})
    if rows:
        r = rows[0]
        out["ship"] = {k: str(r.get(k) or "").strip() for k in (
            "shipToCompany", "shipToAttention", "shipToStreet", "shipToCity", "shipToState", "shipToZip")}
    return out


def _review_address_checks(ship: dict, vendor_ship_to: str):
    """[(label, ok)] — does the vendor's ship-to carry the PO's ZIP and house number?"""
    checks = []
    text = str(vendor_ship_to or "")
    if not ship or not text.strip():
        return checks
    zip5 = re.sub(r"\D", "", ship.get("shipToZip", ""))[:5]
    if zip5:
        checks.append((f"ZIP {zip5}", zip5 in text))
    m = re.match(r"\s*(\d+)", ship.get("shipToStreet", ""))
    if m:
        checks.append((f"street number {m.group(1)}", re.search(r"\b" + m.group(1) + r"\b", text) is not None))
    return checks


def _review_match_lines(vendor_lines, po_lines):
    """Pair the lines a vendor script is ordering with the lines of the PO.

    Returns (rows, leftover): rows are {'item', 'size', 'qty', 'match', 'note'}
    with match 'yes' (same item and size as a PO line, same quantity), 'qty'
    (same item and size, another quantity), 'guess' (a UPC-only line paired
    with a PO line by quantity) or '' (nothing on the PO to pair it with);
    leftover are the PO lines no vendor line was paired with."""
    alias = {"SML": "S", "SMALL": "S", "MED": "M", "MEDIUM": "M", "LRG": "L", "LARGE": "L", "XLG": "XL",
             "XXL": "2XL", "2X": "2XL", "XXXL": "3XL", "3X": "3XL", "XXXXL": "4XL", "4X": "4XL"}

    def norm(text):
        parts = re.findall(r"[A-Z0-9]+", str(text or "").upper())
        return "".join(alias.get(x, x) for x in parts)

    def qty_of(line):
        try:
            return int(float(str(line.get("qty", "")).strip()))
        except ValueError:
            return None

    free = list(range(len(po_lines)))
    rows = []
    for vl in vendor_lines:
        code, vsize = norm(vl.get("item")), norm(vl.get("size"))
        hit = None
        for i in free:
            pid, psize = norm(po_lines[i].get("item")), norm(po_lines[i].get("size"))
            if not pid or pid not in code:
                continue
            rest = code.split(pid, 1)[1]
            if (vsize and vsize == psize) or (not vsize and rest == psize) or (not vsize and not psize):
                hit = i
                break
        if hit is None:
            rows.append({"item": str(vl.get("item", "")), "size": str(vl.get("size", "")),
                         "qty": vl.get("qty", ""), "match": "", "note": "", "_code": code})
            continue
        free.remove(hit)
        pl = po_lines[hit]
        same = qty_of(vl) is not None and qty_of(vl) == qty_of(pl)
        rows.append({"item": pl.get("item", ""), "size": pl.get("size", ""), "qty": vl.get("qty", ""),
                     "match": "yes" if same else "qty",
                     "note": "✔ on the PO" if same else f"✘ the PO says {pl.get('qty', '?')}"})
    # UPC-only lines (Ariat) cannot be matched by code: pair them with the PO
    # lines that are left when the quantities line up one for one.
    loose = [r for r in rows if not r["match"]]
    if loose and len(loose) == len(free) and all(r["_code"].isdigit() and not r["size"] for r in loose) and \
            sorted(str(qty_of(r)) for r in loose) == sorted(str(qty_of(po_lines[i])) for i in free):
        for r in loose:
            i = next(j for j in free if qty_of(po_lines[j]) == qty_of(r))
            free.remove(i)
            r.update({"note": f"≈ UPC {r['item']}, matched to the PO by quantity", "match": "guess",
                      "item": po_lines[i].get("item", ""), "size": po_lines[i].get("size", "")})
    for r in rows:
        if not r["match"]:
            if r["_code"].isdigit() and len(r["_code"]) >= 11:
                r["item"] = "UPC " + r["item"]
            r["note"] = "not matched to a PO line"
        r.pop("_code", None)
    return rows, [po_lines[i] for i in free]


def _review_pdf_pages(pdf_path: str, width: int, max_pages: int = 6):
    """The PO's pages as QImages, 'width' pixels wide (empty when it cannot be read)."""
    pages = []
    if not pdf_path or not os.path.isfile(pdf_path):
        return pages
    try:
        from PySide6 import QtCore as _qc
        from PySide6.QtPdf import QPdfDocument
        doc = QPdfDocument(None)
        doc.load(pdf_path)
        for i in range(min(doc.pageCount(), max_pages)):
            pt = doc.pagePointSize(i)
            if pt.width() <= 0:
                continue
            size = _qc.QSize(width, int(width * pt.height() / pt.width()))
            img = doc.render(i, size)
            if not img.isNull():
                # the render has a transparent background: put it on white paper
                from PySide6 import QtGui as _qg
                paper = _qg.QImage(img.size(), _qg.QImage.Format_RGB32)
                paper.fill(Qt.white)
                painter = _qg.QPainter(paper)
                painter.drawImage(0, 0, img)
                painter.end()
                pages.append(paper)
        doc.close()
    except Exception:
        pages = []
    return pages


class ReviewOrderDialog(QtWidgets.QDialog):
    """Side-by-side review of one vendor order: the customer's original PO on
    the left; what is being ordered and where it is going on the right, with
    the vendor's checkout page underneath.  Returns 'submit', 'skip' or 'later'."""

    GOOD, WARN, BAD, TEXT, DIM, HEAD = "#a6e3a1", "#f9e2af", "#f38ba8", "#cdd6f4", "#9399b2", "#89b4fa"

    def __init__(self, summary: dict, parent=None, pdf_dir: str = ""):
        super().__init__(parent)
        from PySide6 import QtGui
        self.choice = "later"
        vendor = str(summary.get("vendor", "vendor")).title()
        po = str(summary.get("po", ""))
        client_po = str(summary.get("client_po") or "").strip()
        self.setWindowTitle(f"Review {vendor} order — PO {po}")
        self.resize(1320, 840)
        self.setWindowFlag(Qt.WindowMaximizeButtonHint, True)
        pdf_path, csv_path = _review_po_files(pdf_dir, client_po)
        po_data = _review_po_data(csv_path)
        ship = po_data["ship"]

        root = QtWidgets.QVBoxLayout(self)
        root.setContentsMargins(16, 14, 16, 14)
        root.setSpacing(10)

        head = QtWidgets.QLabel(f"{vendor} order ready to submit   ·   Customer PO {client_po or '?'}"
                                f"   ·   Our PO {po}")
        head.setStyleSheet(f"font-size: 13pt; font-weight: 600; color: {self.HEAD};")
        root.addWidget(head)

        blocked = str(summary.get("blocked") or "").strip()
        if blocked:
            root.addWidget(self._banner("⛔  Not ready to submit: " + blocked, self.BAD))
        for w in (summary.get("warnings") or []):
            root.addWidget(self._banner("⚠  " + str(w), self.WARN))

        split = QtWidgets.QSplitter(Qt.Horizontal)
        split.setChildrenCollapsible(False)
        root.addWidget(split, 1)

        # ---- left: the original PO -------------------------------------------
        left = QtWidgets.QWidget()
        lv = QtWidgets.QVBoxLayout(left)
        lv.setContentsMargins(0, 0, 6, 0)
        lv.setSpacing(6)
        lv.addWidget(self._title("ORIGINAL PO"))
        po_area = QtWidgets.QScrollArea()
        po_area.setWidgetResizable(True)
        holder = QtWidgets.QWidget()
        hv = QtWidgets.QVBoxLayout(holder)
        hv.setContentsMargins(0, 0, 0, 0)
        hv.setSpacing(8)
        pages = _review_pdf_pages(pdf_path, 1100)
        self._po_labels = []
        for img in pages:
            lab = QtWidgets.QLabel()
            lab.setAlignment(Qt.AlignTop | Qt.AlignHCenter)
            lab._pix = QtGui.QPixmap.fromImage(img)
            self._po_labels.append(lab)
            hv.addWidget(lab)
        if not pages:
            why = ("The PO's PDF was not found in the pdfs folder." if not pdf_path
                   else "The PO's PDF could not be displayed.")
            miss = QtWidgets.QLabel(why + "\nCompare against the PO yourself before submitting.")
            miss.setStyleSheet(f"color: {self.WARN};")
            miss.setAlignment(Qt.AlignCenter)
            miss.setWordWrap(True)
            hv.addWidget(miss)
        hv.addStretch(1)
        po_area.setWidget(holder)
        self._po_area = po_area
        lv.addWidget(po_area, 1)
        split.addWidget(left)

        # ---- right: what is ordered, where it goes -----------------------------
        right = QtWidgets.QWidget()
        rv = QtWidgets.QVBoxLayout(right)
        rv.setContentsMargins(6, 0, 0, 0)
        rv.setSpacing(8)

        rv.addWidget(self._title("SHIPPING TO"))
        grid = QtWidgets.QGridLayout()
        grid.setHorizontalSpacing(14)
        grid.setVerticalSpacing(2)
        grid.addWidget(self._small("On the PO"), 0, 0)
        grid.addWidget(self._small(f"On the {vendor} order"), 0, 1)
        po_addr = "\n".join(x for x in (
            ship.get("shipToCompany", ""), ship.get("shipToAttention", ""), ship.get("shipToStreet", ""),
            " ".join(y for y in (ship.get("shipToCity", "") + ("," if ship.get("shipToCity") else ""),
                                 ship.get("shipToState", ""), ship.get("shipToZip", "")) if y)) if x)
        vendor_addr = str(summary.get("ship_to") or "").strip()
        grid.addWidget(self._value(po_addr or "(not read from the PO)"), 1, 0)
        grid.addWidget(self._value(self._wrap_address(vendor_addr) or "(not read from the order)"), 1, 1)
        grid.setColumnStretch(0, 1)
        grid.setColumnStretch(1, 1)
        rv.addLayout(grid)
        checks = _review_address_checks(ship, vendor_addr)
        if checks:
            bits = [f"<span style='color:{self.GOOD if ok else self.BAD}'>{'✔' if ok else '✘'} {_html.escape(lbl)}"
                    f"{'' if ok else ' is NOT on the order'}</span>" for lbl, ok in checks]
            chk = QtWidgets.QLabel("&nbsp;&nbsp;&nbsp;".join(bits))
            chk.setTextFormat(Qt.RichText)
            rv.addWidget(chk)

        vendor_lines = [ln for ln in (summary.get("lines") or []) if isinstance(ln, dict)]
        own_lines = bool(vendor_lines)
        if own_lines:
            lines, leftover = _review_match_lines(vendor_lines, po_data["lines"])
        else:
            lines, leftover = [dict(ln, match="", note="") for ln in po_data["lines"]], []
        self.review_rows, self.review_leftover = lines, leftover     # (read by the tests)
        rv.addWidget(self._title(f"BEING ORDERED FROM {vendor.upper()}" if own_lines else "ITEMS ON THE PO"))
        if lines:
            from PySide6 import QtGui as _qg
            keys = ("item", "size", "qty", "note") if own_lines else ("item", "size", "qty")
            table = QtWidgets.QTableWidget(len(lines), len(keys))
            table.setHorizontalHeaderLabels(["Item", "Size", "Qty", "Against the PO"][:len(keys)])
            table.verticalHeader().setVisible(False)
            table.setEditTriggers(QtWidgets.QAbstractItemView.NoEditTriggers)
            table.setSelectionMode(QtWidgets.QAbstractItemView.NoSelection)
            table.setFocusPolicy(Qt.NoFocus)
            tint = {"yes": self.GOOD, "qty": self.BAD, "guess": self.WARN, "": self.WARN}
            for i, ln in enumerate(lines):
                for j, key in enumerate(keys):
                    it = QtWidgets.QTableWidgetItem(str(ln.get(key, "")))
                    if key == "qty":
                        it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                    if key == "note":
                        it.setForeground(_qg.QColor(tint.get(ln.get("match", ""), self.TEXT)))
                    table.setItem(i, j, it)
            hh = table.horizontalHeader()
            hh.setSectionResizeMode(0, QtWidgets.QHeaderView.Stretch if not own_lines
                                    else QtWidgets.QHeaderView.ResizeToContents)
            hh.setSectionResizeMode(1, QtWidgets.QHeaderView.ResizeToContents)
            hh.setSectionResizeMode(2, QtWidgets.QHeaderView.ResizeToContents)
            if own_lines:
                hh.setSectionResizeMode(3, QtWidgets.QHeaderView.Stretch)
            table.setMaximumHeight(min(34 + 30 * len(lines), 220))
            rv.addWidget(table)
            if not own_lines:
                rv.addWidget(self._small("Every line of the PO. A PO split between vendors shows the "
                                         "other vendors' lines here too."))
            elif leftover:
                rest = ";  ".join(f"{ln.get('item', '')} {ln.get('size', '')} ×{ln.get('qty', '')}".replace("  ", " ")
                                  for ln in leftover)
                rv.addWidget(self._small("PO lines that are not in this order (another vendor's, or not "
                                         "ordered): " + rest))

        units = str(summary.get("units") or "").strip()
        expected = str(summary.get("expected_units") or "").strip()
        facts = QtWidgets.QFormLayout()
        facts.setSpacing(5)
        if units or expected:
            same = bool(units) and units == expected
            colour = self.GOOD if same else (self.TEXT if not expected else self.BAD)
            text = f"{units or '?'} on the order"
            if expected:
                text += f"   {'✔' if same else '✘'}   {expected} in the upload file"
            facts.addRow("Units", self._value(text, colour))
        for label, key in (("Total", "total"), ("Ship via", "ship_via"),
                           ("Shipper number", "shipper_number"),
                           ("PO on the order", "po_field"), ("Cancel date", "cancel_date")):
            val = str(summary.get(key) or "").strip()
            if val:
                facts.addRow(label, self._value(val))
        rv.addLayout(facts)

        shot = str(summary.get("screenshot") or "")
        pix = QtGui.QPixmap(shot) if shot and os.path.isfile(shot) else QtGui.QPixmap()
        if not pix.isNull():
            rv.addWidget(self._title(f"{vendor.upper()} CHECKOUT PAGE"))
            self._shot_label = QtWidgets.QLabel()
            self._shot_label._pix = pix
            self._shot_label.setAlignment(Qt.AlignTop | Qt.AlignHCenter)
            area = QtWidgets.QScrollArea()
            area.setWidgetResizable(True)
            area.setWidget(self._shot_label)
            area.setMinimumHeight(200)
            self._shot_area = area
            rv.addWidget(area, 1)
        else:
            self._shot_label = None
            rv.addStretch(1)
        split.addWidget(right)
        split.setStretchFactor(0, 1)
        split.setStretchFactor(1, 1)
        split.setSizes([660, 660])
        split.splitterMoved.connect(lambda *_: self._fit_images())

        btns = QtWidgets.QHBoxLayout()
        btn_later = QtWidgets.QPushButton("Decide later")
        btn_later.setProperty("btnstyle", "util")
        btn_skip = QtWidgets.QPushButton("Skip this order")
        btn_skip.setProperty("btnstyle", "danger")
        btn_submit = QtWidgets.QPushButton("🚀  Submit order")
        btn_submit.setProperty("btnstyle", "go")
        btn_submit.setDefault(False)            # never submit on a stray Enter
        btn_submit.setAutoDefault(False)
        btn_skip.setAutoDefault(False)
        btn_later.setAutoDefault(False)
        btns.addWidget(btn_later)
        btns.addStretch(1)
        btns.addWidget(btn_skip)
        btns.addWidget(btn_submit)
        root.addLayout(btns)

        btn_later.clicked.connect(lambda: self._pick("later"))
        btn_skip.clicked.connect(lambda: self._pick("skip"))
        btn_submit.clicked.connect(lambda: self._pick("submit"))

    # -- small builders ---------------------------------------------------------
    def _title(self, text):
        lab = QtWidgets.QLabel(text)
        lab.setStyleSheet(f"color: {self.DIM}; font-size: 8pt; font-weight: 600; letter-spacing: 1px;")
        return lab

    def _small(self, text):
        lab = QtWidgets.QLabel(text)
        lab.setWordWrap(True)
        lab.setStyleSheet(f"color: {self.DIM}; font-size: 8pt;")
        return lab

    def _value(self, text, colour=None):
        lab = QtWidgets.QLabel(text)
        lab.setWordWrap(True)
        lab.setTextInteractionFlags(Qt.TextSelectableByMouse)
        lab.setAlignment(Qt.AlignTop | Qt.AlignLeft)
        lab.setStyleSheet(f"color: {colour or self.TEXT}; font-size: 10pt;")
        return lab

    def _banner(self, text, colour):
        lab = QtWidgets.QLabel(text)
        lab.setWordWrap(True)
        lab.setStyleSheet(f"color: {colour}; font-weight: 600;")
        return lab

    @staticmethod
    def _wrap_address(text):
        """One address per line where the vendor gave it as one long string."""
        text = str(text or "").strip()
        if "\n" in text:
            return text
        parts = [p.strip() for p in re.split(r"\s*[|,]\s*", text) if p.strip()]
        if len(parts) < 3:
            return text
        return "\n".join(parts[:-2] + [", ".join(parts[-2:])])

    def _fit_images(self):
        """Scale the PO pages and the checkout picture to the width they have."""
        w = max(self._po_area.viewport().width() - 4, 200)
        for lab in self._po_labels:
            lab.setPixmap(lab._pix.scaledToWidth(min(w, lab._pix.width()), Qt.SmoothTransformation))
        if self._shot_label is not None:
            w = max(self._shot_area.viewport().width() - 4, 200)
            pix = self._shot_label._pix
            self._shot_label.setPixmap(pix.scaledToWidth(min(w, pix.width()), Qt.SmoothTransformation))

    def showEvent(self, event):
        super().showEvent(event)
        QtCore.QTimer.singleShot(0, self._fit_images)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._fit_images()

    def _pick(self, what):
        self.choice = what
        self.accept()

# --- Back Orders window ---------------------------------------------------------
class BackOrdersDialog(QtWidgets.QDialog):
    """The stored back-order list: what is waiting for the customer, a
    ready-to-paste e-mail for each PO, and a tick for the ones the customer
    approved.  choice == 'run' when the user asked to run approved + new orders."""

    COLS = ("Approved", "PO", "Out of stock", "Restock date", "Found", "Status", "E-mail")

    def __init__(self, workspace: str, parent=None, pdf_dir: str = ""):
        super().__init__(parent)
        self.ws, self.pdf_dir, self.choice = workspace, pdf_dir, "close"
        self.setWindowTitle("Back Orders")
        self.resize(1180, 720)
        v = QtWidgets.QVBoxLayout(self)
        v.setContentsMargins(16, 14, 16, 14)
        v.setSpacing(8)
        head = QtWidgets.QLabel("Orders skipped for a back order")
        head.setStyleSheet("font-size: 13pt; font-weight: 600; color: #89b4fa;")
        v.addWidget(head)
        hint = QtWidgets.QLabel("Tick a PO when the customer approves the back order. The next run places the ticked "
                                "POs as back orders and still skips any new back order it finds.")
        hint.setWordWrap(True)
        hint.setStyleSheet("color: #9399b2;")
        v.addWidget(hint)

        self.table = QtWidgets.QTableWidget(0, len(self.COLS))
        self.table.setHorizontalHeaderLabels(list(self.COLS))
        self.table.verticalHeader().setVisible(False)
        self.table.setEditTriggers(QtWidgets.QAbstractItemView.NoEditTriggers)
        self.table.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QtWidgets.QAbstractItemView.SingleSelection)
        hh = self.table.horizontalHeader()
        for i in range(len(self.COLS)):
            hh.setSectionResizeMode(i, QtWidgets.QHeaderView.Stretch if i == 2
                                    else QtWidgets.QHeaderView.ResizeToContents)
        v.addWidget(self.table, 3)

        self.mail_title = QtWidgets.QLabel("E-MAIL FOR THE CUSTOMER")
        self.mail_title.setStyleSheet("color: #9399b2; font-size: 8pt; font-weight: 600; letter-spacing: 1px;")
        v.addWidget(self.mail_title)
        self.mail_hint = QtWidgets.QLabel("")
        self.mail_hint.setWordWrap(True)
        self.mail_hint.setStyleSheet("color: #9399b2;")
        v.addWidget(self.mail_hint)
        self.mail = QtWidgets.QPlainTextEdit()
        self.mail.setReadOnly(True)
        self.mail.setMinimumHeight(120)
        v.addWidget(self.mail, 2)
        self.checks = QtWidgets.QLabel("")
        self.checks.setWordWrap(True)
        self.checks.setStyleSheet("color: #f9e2af;")
        v.addWidget(self.checks)

        row = QtWidgets.QHBoxLayout()
        self.btn_copy = QtWidgets.QPushButton("📋  Copy e-mail")
        self.btn_copy.setProperty("btnstyle", "step")
        self.btn_sent = QtWidgets.QPushButton("Mark as sent")
        self.btn_sent.setProperty("btnstyle", "util")
        self.btn_declined = QtWidgets.QPushButton("Customer declined")
        self.btn_declined.setProperty("btnstyle", "util")
        self.btn_remove = QtWidgets.QPushButton("Remove from list")
        self.btn_remove.setProperty("btnstyle", "danger")
        self.btn_run = QtWidgets.QPushButton("▶  Run approved + new orders")
        self.btn_run.setProperty("btnstyle", "go")
        self.btn_close = QtWidgets.QPushButton("Close")
        self.btn_close.setProperty("btnstyle", "util")
        for b in (self.btn_copy, self.btn_sent, self.btn_declined, self.btn_remove):
            b.setAutoDefault(False)
            row.addWidget(b)
        row.addStretch(1)
        for b in (self.btn_close, self.btn_run):
            b.setAutoDefault(False)
            row.addWidget(b)
        v.addLayout(row)

        self.table.itemSelectionChanged.connect(self._show_mail)
        self.table.itemChanged.connect(self._ticked)
        self.btn_copy.clicked.connect(self._copy)
        self.btn_sent.clicked.connect(self._toggle_sent)
        self.btn_declined.clicked.connect(self._toggle_declined)
        self.btn_remove.clicked.connect(self._remove)
        self.btn_close.clicked.connect(self.reject)
        self.btn_run.clicked.connect(self._run)
        self.reload()

    # -- data -------------------------------------------------------------------
    def _orders(self) -> dict:
        return _backorders.load(self.ws)["orders"] if _backorders is not None else {}

    def reload(self, keep_po: str = "") -> None:
        orders = self._orders()
        order = {"waiting": 0, "approved": 1, "declined": 2, "placed": 3}
        self.pos = sorted(orders, key=lambda k: (order.get(orders[k].get("status"), 9), k))
        self._loading = True
        self.table.setRowCount(len(self.pos))
        for r, po in enumerate(self.pos):
            rec = orders[po]
            status = rec.get("status", "waiting")
            tick = QtWidgets.QTableWidgetItem()
            if status in ("waiting", "approved"):
                tick.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                tick.setCheckState(Qt.Checked if status == "approved" else Qt.Unchecked)
            else:
                tick.setFlags(Qt.ItemIsSelectable)
            self.table.setItem(r, 0, tick)
            lines = rec.get("lines") or []
            what = ";  ".join(f"{ln.get('item', '')} {ln.get('size', '')} ×{ln.get('qty', '')}" for ln in lines)
            dates = sorted({ln.get("restock") or "no date" for ln in lines})
            sent = rec.get("email_sent") or ""
            mail = ("sent " + sent[:10] + (" — changed since" if rec.get("changed_since_email") else "")) if sent else "not sent"
            where = {"shop": "shop", "ariat": "Ariat checkout"}.get(rec.get("source"), rec.get("source", ""))
            for c, text in enumerate((po, what, ", ".join(dates), f"{str(rec.get('first_seen', ''))[:10]} ({where})",
                                      status, mail), start=1):
                it = QtWidgets.QTableWidgetItem(str(text))
                it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                self.table.setItem(r, c, it)
        self._loading = False
        if self.pos:
            self.table.selectRow(self.pos.index(keep_po) if keep_po in self.pos else 0)
        self._show_mail()
        n = sum(1 for p in self.pos if orders[p].get("status") == "approved")
        self.btn_run.setText(f"▶  Run approved ({n}) + new orders")

    def current_po(self) -> str:
        r = self.table.currentRow()
        return self.pos[r] if 0 <= r < len(self.pos) else ""

    def _ticked(self, item) -> None:
        if self._loading or item.column() != 0 or _backorders is None:
            return
        po = self.pos[item.row()]
        _backorders.set_status(self.ws, po, "approved" if item.checkState() == Qt.Checked else "waiting")
        self.reload(po)

    def _show_mail(self) -> None:
        po = self.current_po()
        rec = self._orders().get(po)
        for b in (self.btn_copy, self.btn_sent, self.btn_declined, self.btn_remove):
            b.setEnabled(bool(rec))
        if not rec:
            self.mail.setPlainText("" if self.pos else "No orders are waiting on a back order.")
            self.mail_hint.setText("")
            self.checks.setText("")
            return
        _, csv_path = _review_po_files(self.pdf_dir, po)
        po_lines = [{"item": ln["item"], "size": ln["size"].replace(" x ", "x")} for ln in
                    _review_po_data(csv_path)["lines"]] if csv_path else None
        self.mail_data = _backorders.email_text(rec, po_lines)
        self.mail.setPlainText(self.mail_data["body"])
        self.mail_hint.setText(f"Reply All on the customer's e-mail for PO {po}, paste this, and add your signature. "
                               "The date is the one the shop showed when the order was skipped.")
        self.checks.setText("\n".join("⚠  Check before sending: " + c for c in self.mail_data["checks"]))
        self.btn_sent.setText("Mark as not sent" if rec.get("email_sent") else "Mark as sent")
        self.btn_declined.setText("Back to waiting" if rec.get("status") == "declined" else "Customer declined")
        self.btn_declined.setEnabled(rec.get("status") in ("waiting", "approved", "declined"))

    def _copy(self) -> None:
        if self.current_po():
            QtWidgets.QApplication.clipboard().setText(self.mail.toPlainText())
            self.btn_copy.setText("📋  Copied")
            QtCore.QTimer.singleShot(1500, lambda: self.btn_copy.setText("📋  Copy e-mail"))

    def _toggle_sent(self) -> None:
        po = self.current_po()
        rec = self._orders().get(po)
        if rec:
            _backorders.mark_email(self.ws, po, not rec.get("email_sent"))
            self.reload(po)

    def _toggle_declined(self) -> None:
        po = self.current_po()
        rec = self._orders().get(po)
        if rec:
            _backorders.set_status(self.ws, po, "waiting" if rec.get("status") == "declined" else "declined")
            self.reload(po)

    def _remove(self) -> None:
        po = self.current_po()
        if not po:
            return
        ans = QtWidgets.QMessageBox.question(self, "Remove from the list",
                                             f"Remove PO {po} from the back-order list?\n\nOnly the list entry is "
                                             "removed. No order is cancelled and no file is deleted.")
        if ans == QtWidgets.QMessageBox.Yes:
            _backorders.remove(self.ws, po)
            self.reload()

    def _run(self) -> None:
        self.choice = "run"
        self.accept()

# --- Manage Profiles Dialog ---------------------------------------------------
class ManageProfilesDialog(QtWidgets.QDialog):
    def __init__(self, profiles: dict, parent=None, on_generate_manifest=None):
        super().__init__(parent)
        self.setWindowTitle("Manage Profiles")
        self.resize(860, 460)
        self.profiles = {k: dict(v) for k, v in profiles.items()}
        self._on_generate_manifest = on_generate_manifest

        layout = QtWidgets.QHBoxLayout(self)
        layout.setContentsMargins(14, 14, 14, 14)
        layout.setSpacing(14)

        # ── Left: profile list ──────────────────────────────────────────────
        left_widget = QtWidgets.QWidget()
        left_widget.setFixedWidth(180)
        left = QtWidgets.QVBoxLayout(left_widget)
        left.setContentsMargins(0, 0, 0, 0)
        left.setSpacing(6)

        list_label = QtWidgets.QLabel("PROFILES")
        list_label.setStyleSheet("color: #585b70; font-size: 8pt; font-weight: 600; letter-spacing: 0.08em;")
        left.addWidget(list_label)

        self.list = QtWidgets.QListWidget()
        self.list.addItems(self.profiles.keys())
        self.list.currentItemChanged.connect(self.on_select)
        left.addWidget(self.list, 1)

        btnsL = QtWidgets.QHBoxLayout()
        self.btn_add = QtWidgets.QPushButton("＋ Add")
        self.btn_del = QtWidgets.QPushButton("✕ Delete")
        self.btn_add.setProperty("btnstyle", "step")
        self.btn_del.setProperty("btnstyle", "danger")
        self.btn_add.clicked.connect(self.add_profile)
        self.btn_del.clicked.connect(self.delete_profile)
        btnsL.addWidget(self.btn_add)
        btnsL.addWidget(self.btn_del)
        left.addLayout(btnsL)
        layout.addWidget(left_widget)

        # ── Right: fields ───────────────────────────────────────────────────
        right_widget = QtWidgets.QWidget()
        right = QtWidgets.QFormLayout(right_widget)
        right.setFieldGrowthPolicy(QtWidgets.QFormLayout.AllNonFixedFieldsGrow)
        right.setSpacing(8)
        right.setContentsMargins(4, 0, 0, 0)

        self.name = QtWidgets.QLineEdit()
        self.admin_email = QtWidgets.QLineEdit()
        self.admin_password = QtWidgets.QLineEdit(); self.admin_password.setEchoMode(QtWidgets.QLineEdit.Password)
        self.initials = QtWidgets.QLineEdit()
        self.wrg_email = QtWidgets.QLineEdit()
        self.wrg_password = QtWidgets.QLineEdit(); self.wrg_password.setEchoMode(QtWidgets.QLineEdit.Password)
        self.ariat_email = QtWidgets.QLineEdit()
        self.ariat_password = QtWidgets.QLineEdit(); self.ariat_password.setEchoMode(QtWidgets.QLineEdit.Password)
        self.propper_email = QtWidgets.QLineEdit()
        self.propper_password = QtWidgets.QLineEdit(); self.propper_password.setEchoMode(QtWidgets.QLineEdit.Password)

        # Workspace
        self.workspace_dir = QtWidgets.QLineEdit()
        self.workspace_dir.setPlaceholderText("Path to your TSG_Automate folder")
        browse_btn = QtWidgets.QPushButton("Browse…")
        def pick_dir():
            d = QtWidgets.QFileDialog.getExistingDirectory(
            self, "Choose Workspace Folder", self.workspace_dir.text() or APP_DIR
            )
            if d:
                self.workspace_dir.setText(native_path(d))
        browse_btn.clicked.connect(pick_dir)
        ws_row = QtWidgets.QHBoxLayout()
        ws_row.addWidget(self.workspace_dir, 1)
        ws_row.addWidget(browse_btn, 0)

        # Download folder
        self.download_dir = QtWidgets.QLineEdit()
        self.download_dir.setPlaceholderText("Folder where browser downloads go")
        dl_browse = QtWidgets.QPushButton("Browse…")
        def pick_dl():
            d = QtWidgets.QFileDialog.getExistingDirectory(
                self, "Choose Download Folder", self.download_dir.text() or os.path.expanduser("~\\Downloads")
            )
            if d:
                self.download_dir.setText(native_path(d))
        dl_browse.clicked.connect(pick_dl)
        dl_row = QtWidgets.QHBoxLayout()
        dl_row.addWidget(self.download_dir, 1)
        dl_row.addWidget(dl_browse, 0)

        for le in (self.name, self.admin_email, self.admin_password,
                   self.initials, self.wrg_email, self.wrg_password,
                   self.ariat_email, self.ariat_password,
                   self.propper_email, self.propper_password,
                   self.workspace_dir, self.download_dir):
            le.setMinimumWidth(420)
            le.setFixedHeight(30)
            le.setSizePolicy(QtWidgets.QSizePolicy.Expanding, QtWidgets.QSizePolicy.Fixed)

        # Show toggles for passwords
        self.admin_show = QtWidgets.QCheckBox("Show")
        self.admin_show.toggled.connect(
            lambda checked: self.admin_password.setEchoMode(
                QtWidgets.QLineEdit.Normal if checked else QtWidgets.QLineEdit.Password
            )
        )
        self.wrg_show = QtWidgets.QCheckBox("Show")
        self.wrg_show.toggled.connect(
            lambda checked: self.wrg_password.setEchoMode(
                QtWidgets.QLineEdit.Normal if checked else QtWidgets.QLineEdit.Password
            )
        )
        self.ariat_show = QtWidgets.QCheckBox("Show")
        self.ariat_show.toggled.connect(
            lambda checked: self.ariat_password.setEchoMode(
                QtWidgets.QLineEdit.Normal if checked else QtWidgets.QLineEdit.Password
            )
        )
        self.propper_show = QtWidgets.QCheckBox("Show")
        self.propper_show.toggled.connect(
            lambda checked: self.propper_password.setEchoMode(
                QtWidgets.QLineEdit.Normal if checked else QtWidgets.QLineEdit.Password
            )
        )

        right.addRow("Name", self.name)
        right.addRow("Admin Email", self.admin_email)
        right.addRow("Admin Password", self.admin_password)
        right.addRow("", self.admin_show)
        right.addRow("Initials", self.initials)
        right.addRow("Wrangler Email", self.wrg_email)
        right.addRow("Wrangler Password", self.wrg_password)
        right.addRow("", self.wrg_show)
        right.addRow("Ariat Email", self.ariat_email)
        right.addRow("Ariat Password", self.ariat_password)
        right.addRow("", self.ariat_show)
        right.addRow("Propper Email", self.propper_email)
        right.addRow("Propper Password", self.propper_password)
        right.addRow("", self.propper_show)
        right.addRow("Workspace Folder", ws_row)
        right.addRow("Download Folder", dl_row)

        # Wrap right-side form + developer tools in a tab widget
        right_tabs = QtWidgets.QTabWidget()
        right_tabs.addTab(right_widget, "Profile")

        # Developer tab (hidden utility for generating update manifests)
        dev_page = QtWidgets.QWidget()
        dev_lay = QtWidgets.QVBoxLayout(dev_page)
        dev_lay.setContentsMargins(12, 12, 12, 12)
        dev_lay.setSpacing(8)
        dev_label = QtWidgets.QLabel("Developer tools for publishing app updates.")
        dev_label.setStyleSheet("color: #7f849c; font-size: 9pt;")
        dev_lay.addWidget(dev_label)
        btn_gen_manifest = QtWidgets.QPushButton("🔄  Generate Update Manifest")
        btn_gen_manifest.setProperty("btnstyle", "manage")
        if self._on_generate_manifest:
            btn_gen_manifest.clicked.connect(self._on_generate_manifest)
        else:
            btn_gen_manifest.setEnabled(False)
        dev_lay.addWidget(btn_gen_manifest)
        dev_lay.addStretch(1)
        right_tabs.addTab(dev_page, "Developer")

        layout.addWidget(right_tabs, 2)

        # ── Bottom: save / close ────────────────────────────────────────────
        outer_v = QtWidgets.QVBoxLayout()
        outer_v.addStretch(1)
        bottom = QtWidgets.QHBoxLayout()
        bottom.addStretch(1)
        self.btn_save = QtWidgets.QPushButton("💾  Save")
        self.btn_close = QtWidgets.QPushButton("Close")
        self.btn_save.setProperty("btnstyle", "go")
        self.btn_save.clicked.connect(self.save)
        self.btn_close.clicked.connect(self.accept)
        bottom.addWidget(self.btn_save)
        bottom.addWidget(self.btn_close)
        outer_v.addLayout(bottom)
        container = QtWidgets.QWidget()
        container.setLayout(outer_v)
        layout.addWidget(container, 0)

        if self.list.count():
            self.list.setCurrentRow(0)

    def on_select(self, cur, prev=None):
        if not cur:
            self.name.clear()
            self.admin_email.clear()
            self.admin_password.clear()
            self.initials.clear()
            self.wrg_email.clear()
            self.wrg_password.clear()
            self.workspace_dir.setText(APP_DIR)
            self.download_dir.setText("")
            return

        n = cur.text()
        data = self.profiles.get(n, {})
        self.name.setText(n)
        self.admin_email.setText(data.get('admin_email', ''))
        self.admin_password.setText(data.get('admin_password', ''))
        self.initials.setText(data.get('initials', ''))
        self.wrg_email.setText(data.get('wrg_email', ''))
        self.wrg_password.setText(data.get('wrg_password', ''))
        self.ariat_email.setText(data.get('ariat_email', ''))
        self.ariat_password.setText(data.get('ariat_password', ''))
        self.propper_email.setText(data.get('propper_email', ''))
        self.propper_password.setText(data.get('propper_password', ''))
        self.workspace_dir.setText(data.get('workspace_dir', APP_DIR))
        self.download_dir.setText(data.get('download_dir', ""))

    def add_profile(self):
        base = "New Profile"
        n = base
        i = 1
        while n in self.profiles:
            i += 1
            n = f"{base} {i}"
        self.profiles[n] = {
            "admin_email": "", "admin_password": "", "initials": "MY",
            "wrg_email": "", "wrg_password": "",
            "ariat_email": "", "ariat_password": "",
            "propper_email": "", "propper_password": "",
            "workspace_dir": APP_DIR,
            "download_dir": ""
        }
        self.list.addItem(n)
        self.list.setCurrentRow(self.list.count()-1)

    def delete_profile(self):
        it = self.list.currentItem()
        if not it:
            return
        n = it.text()
        self.profiles.pop(n, None)
        row = self.list.row(it)
        self.list.takeItem(row)
        if self.list.count():
            self.list.setCurrentRow(min(row, self.list.count()-1))

    def save(self):
        it = self.list.currentItem()
        if it:
            old = it.text()
            new = self.name.text().strip() or old
            data = dict(self.profiles.get(old, {}))     # keep keys this form does not edit
            data.update({
                "admin_email": self.admin_email.text().strip(),
                "admin_password": self.admin_password.text(),
                "initials": self.initials.text().strip() or "MY",
                "wrg_email": self.wrg_email.text().strip(),
                "wrg_password": self.wrg_password.text(),
                "ariat_email": self.ariat_email.text().strip(),
                "ariat_password": self.ariat_password.text(),
                "propper_email": self.propper_email.text().strip(),
                "propper_password": self.propper_password.text(),
                "workspace_dir": native_path(self.workspace_dir.text().strip() or APP_DIR),
                "download_dir": native_path(self.download_dir.text().strip()),
            })
            if new != old:
                self.profiles.pop(old, None)
                self.profiles[new] = data
                it.setText(new)
            else:
                self.profiles[old] = data
        save_profiles(self.profiles)
        QtWidgets.QMessageBox.information(self, "Saved", "Profiles saved.")

# --- Process Runner -----------------------------------------------------------
# Programs that drive a browser for a script.  One of these still running after
# its script has ended is a leftover, and the only kind the app closes itself.
_DRIVER_EXES = ("chromedriver", "msedgedriver", "geckodriver")


def _process_table():
    """{pid: (parent pid, program name)} of everything running right now, or
    None when Windows will not say.  Never raises."""
    if os.name != "nt":
        return None
    try:
        import ctypes
        from ctypes import wintypes

        class _Entry(ctypes.Structure):          # PROCESSENTRY32W
            _fields_ = [("dwSize", wintypes.DWORD), ("cntUsage", wintypes.DWORD),
                        ("th32ProcessID", wintypes.DWORD), ("th32DefaultHeapID", ctypes.c_size_t),
                        ("th32ModuleID", wintypes.DWORD), ("cntThreads", wintypes.DWORD),
                        ("th32ParentProcessID", wintypes.DWORD), ("pcPriClassBase", wintypes.LONG),
                        ("dwFlags", wintypes.DWORD), ("szExeFile", wintypes.WCHAR * 260)]

        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
        k32.CreateToolhelp32Snapshot.argtypes = [wintypes.DWORD, wintypes.DWORD]
        k32.Process32FirstW.argtypes = [wintypes.HANDLE, ctypes.POINTER(_Entry)]
        k32.Process32NextW.argtypes = [wintypes.HANDLE, ctypes.POINTER(_Entry)]
        k32.CloseHandle.argtypes = [wintypes.HANDLE]
        snap = k32.CreateToolhelp32Snapshot(0x00000002, 0)       # TH32CS_SNAPPROCESS
        if not snap or snap == wintypes.HANDLE(-1).value:
            return None
        try:
            entry = _Entry()
            entry.dwSize = ctypes.sizeof(entry)
            table = {}
            more = k32.Process32FirstW(snap, ctypes.byref(entry))
            while more:
                table[int(entry.th32ProcessID)] = (int(entry.th32ParentProcessID), str(entry.szExeFile))
                more = k32.Process32NextW(snap, ctypes.byref(entry))
            return table or None
        finally:
            k32.CloseHandle(snap)
    except Exception:
        return None


def _process_created(pid: int):
    """When the process was started (seconds, same clock as time.time()), or
    None when that cannot be read.  Never raises."""
    if os.name != "nt":
        return None
    try:
        import ctypes
        from ctypes import wintypes

        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.OpenProcess.restype = wintypes.HANDLE
        k32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
        k32.GetProcessTimes.argtypes = [wintypes.HANDLE] + [ctypes.POINTER(wintypes.FILETIME)] * 4
        k32.CloseHandle.argtypes = [wintypes.HANDLE]
        handle = k32.OpenProcess(0x1000, False, int(pid))        # PROCESS_QUERY_LIMITED_INFORMATION
        if not handle:
            return None
        try:
            made, gone, kernel, user = (wintypes.FILETIME() for _ in range(4))
            if not k32.GetProcessTimes(handle, ctypes.byref(made), ctypes.byref(gone),
                                       ctypes.byref(kernel), ctypes.byref(user)):
                return None
            ticks = (made.dwHighDateTime << 32) | made.dwLowDateTime     # 100 ns since 1601
            return ticks / 1e7 - 11644473600.0
        finally:
            k32.CloseHandle(handle)
    except Exception:
        return None


def _leftover_drivers(script_pid: int, started_at: float) -> list:
    """Browser drivers a script that has ended left running: [(pid, name)].

    Only a driver that can be tied to that script counts: its parent is the
    script (or a process that no longer exists) AND it was started after the
    script was.  Any other driver on this PC is someone else's and is never
    touched."""
    table = _process_table()
    if not table:
        return []
    found = []
    for pid, (parent, name) in table.items():
        if not name.lower().startswith(_DRIVER_EXES):
            continue
        if parent != script_pid and parent in table:
            continue                    # its parent is alive and is not our script
        born = _process_created(pid)
        if born is None or born < started_at - 2.0:
            continue
        found.append((pid, name))
    return found


def _taskkill_tree(pid: int) -> bool:
    """End a process and everything it started.  False when that could not
    even be attempted (not Windows, taskkill missing)."""
    if os.name != "nt":
        return False
    try:
        subprocess.run(["taskkill", "/PID", str(pid), "/T", "/F"],
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                       timeout=15, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        return True
    except Exception:
        return False


class ProcWorker(QtCore.QThread):
    line = Signal(str)
    finished = Signal(int)

    # A script's output only ends when EVERY process holding it has ended, and a
    # browser driver the script started holds it too.  Once the script's own
    # process is gone and nothing has arrived for this long, the worker stops
    # waiting (see _close_leftovers) instead of keeping the app busy for ever.
    LEFTOVER_GRACE_SECS = 3.0

    def __init__(self, cmd, cwd=None, env=None, stdin_pipe=False, parent=None):
        super().__init__(parent)
        self.cmd = cmd
        self.cwd = cwd
        self.env = env or os.environ.copy()
        self.env["PYTHONIOENCODING"] = "utf-8"
        self.env.setdefault("PYTHONUTF8", "1")
        self.stdin_pipe = stdin_pipe
        self.proc: subprocess.Popen | None = None
        self.tag = ""               # what the log calls this script
        self.script = ""            # its file name, e.g. "PMtoWRG.py"
        # is_running() must be true from the moment the worker is started, not
        # from the moment the process exists: a second click in between used to
        # see "nothing running" and start a second copy of the script.
        self._launched = False
        self._ended = False
        self._killed = False
        self._started_at = 0.0
        # "closed" = the script ended without closing its browser and the app
        # closed it; "running" = something else it started is still running.
        self.left_behind = ""

    def start(self, *args, **kwargs):
        self._launched = True
        super().start(*args, **kwargs)

    @staticmethod
    def _pump(stream, lines) -> None:
        """Helper thread: hand the script's output over line by line; None
        marks its end."""
        try:
            for text in stream:
                lines.put(text)
        except Exception as e:          # noqa: BLE001
            lines.put(f"[ERROR] Reading the script's output failed: {e}\n")
        finally:
            lines.put(None)

    def run(self):
        rc = 1
        try:
            if isinstance(self.cmd, list) and self.cmd and self.cmd[0] == PYTHON_EXE:
                if '-u' not in self.cmd:
                    self.cmd.insert(1, '-u')
            if self._killed:        # "Kill" landed before the process existed
                self.line.emit("⛔ Stopped before it started.")
                return
            self._started_at = time.time()
            self.proc = subprocess.Popen(
                self.cmd,
                cwd=self.cwd,
                env=self.env,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                stdin=(subprocess.PIPE if self.stdin_pipe else None),
                bufsize=1,
                encoding='utf-8',
                errors='replace',
            )
            if self._killed:        # ...or in the instant it was being created
                self._kill_tree()
            assert self.proc.stdout is not None
            # The output is read by a helper thread, not here: reading only
            # ends when every process holding the output has ended, and
            # Selenium starts chromedriver in a way that makes it hold the
            # script's output as well.  A script that dies without closing its
            # browser (ended in Task Manager, a hard crash) used to leave this
            # loop — and with it the whole app — waiting for ever, with "Kill
            # Current Task" unable to help because the script was already gone.
            lines: queue.Queue = queue.Queue()
            threading.Thread(target=self._pump, args=(self.proc.stdout, lines),
                             name="tsg-script-output", daemon=True).start()
            quiet_since = None      # script gone AND nothing arriving, since when
            while True:
                try:
                    text = lines.get(timeout=0.2)
                except queue.Empty:
                    if self.proc.poll() is None:
                        continue                # still working, just silent
                    now = time.monotonic()
                    if quiet_since is None:
                        quiet_since = now
                    elif self._killed or now - quiet_since >= self.LEFTOVER_GRACE_SECS:
                        # ("Kill Current Task" does not sit out the grace period.)
                        self._close_leftovers(lines)
                        break
                    continue
                if text is None:
                    break                       # the normal end: everything was read
                quiet_since = None
                self.line.emit(text.rstrip('\n'))
            self.proc.wait()
            rc = self.proc.returncode
        except Exception as e:
            self.line.emit(f"[ERROR] {e}")
            rc = 1
        finally:
            # Set BEFORE the signal: the slots it reaches start the next step,
            # and that step's "is anything still running?" check must not see
            # this worker.
            self._ended = True
            self.finished.emit(rc)

    def _close_leftovers(self, lines) -> None:
        """The script's own process has ended but its output is still open:
        something it started is still running.  A browser driver is closed
        (with its browser); anything else is left alone.  Either way the worker
        stops waiting, so the app is free again."""
        assert self.proc is not None
        what = self.tag or self.script or "The script"
        drivers = _leftover_drivers(self.proc.pid, self._started_at)
        for pid, _name in drivers:
            _taskkill_tree(pid)
        if not drivers:
            self.left_behind = "running"
            self.line.emit(f"[WARN] {what} has ended, but something it started is still running in the "
                           "background. The app is not waiting for it.")
            return
        # With the driver gone the output ends by itself; pick up anything
        # that was still on its way.
        deadline = time.monotonic() + 5.0
        while time.monotonic() < deadline:
            try:
                text = lines.get(timeout=0.2)
            except queue.Empty:
                continue
            if text is None:
                break
            self.line.emit(text.rstrip('\n'))
        self.left_behind = "closed"
        if self.proc.returncode == 0 or self._killed:
            how = "ended"
        else:
            how = "stopped unexpectedly (it was ended from outside, or it crashed)"
        self.line.emit(f"[WARN] {what} {how} without closing its browser. "
                       "The leftover browser has been closed.")

    def send_enter(self):
        if self.proc and self.proc.stdin:
            try:
                self.proc.stdin.write('\n')
                self.proc.stdin.flush()
            except Exception as e:
                self.line.emit(f"[ERROR] Failed to send Enter: {e}")

    def send_line(self, text: str):
        if self.proc and self.proc.stdin:
            try:
                self.proc.stdin.write(text.rstrip('\n') + '\n')
                self.proc.stdin.flush()
            except Exception as e:
                self.line.emit(f"[ERROR] Failed to send input: {e}")

    def is_running(self) -> bool:
        """True from start() until the script has exited — including the
        moment before its process has been created."""
        return self._launched and not self._ended

    def _kill_tree(self) -> None:
        proc = self.proc
        if proc is None:
            return
        if not _taskkill_tree(proc.pid):
            try:
                proc.terminate()
            except Exception:
                pass

    def terminate_now(self):
        """Stop the script AND everything it started.

        proc.terminate() alone killed only the Python process; its Chrome and
        chromedriver children lived on (often off-screen), piling up and
        holding the vendor session open."""
        self._killed = True         # also stops a worker whose process does not exist yet
        if not self.proc:
            return
        self.line.emit("⛔ Terminating current task...")
        self._kill_tree()
        try:
            self.proc.wait(timeout=3.0)
        except Exception:
            try:
                self.line.emit("⛔ Forcing kill...")
                self.proc.kill()
            except Exception:
                pass

# --- Drag & Drop Widget -------------------------------------------------------
class DropArea(QtWidgets.QFrame):
    def __init__(self, log_fn, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setFrameShape(QtWidgets.QFrame.StyledPanel)
        self._idle_style = (
            "QFrame { background-color:#0f1117; border: 2px dashed #313244; border-radius: 10px; }"
        )
        self._hover_style = (
            "QFrame { background-color:#131328; border: 2px dashed #89b4fa; border-radius: 10px; }"
        )
        self.setStyleSheet(self._idle_style)
        self._target_dir = ""
        layout = QtWidgets.QVBoxLayout(self)
        layout.setContentsMargins(12, 8, 12, 8)

        icon = QtWidgets.QLabel("📂")
        icon.setAlignment(Qt.AlignCenter)
        icon.setStyleSheet("font-size: 22px; border: none; background: transparent;")
        layout.addWidget(icon)

        self.title = QtWidgets.QLabel("")
        self.title.setAlignment(Qt.AlignCenter)
        self.title.setWordWrap(True)
        self.title.setStyleSheet(
            "font-size: 9pt; color: #585b70; border: none; background: transparent; padding: 2px;"
        )
        layout.addWidget(self.title)
        self.log_fn = log_fn

    def setTargetDir(self, path: str):
        self._target_dir = path
        self.title.setText("Drop PDFs here — copied to:\n" + path)

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            self.setStyleSheet(self._hover_style)
            e.acceptProposedAction()

    def dragLeaveEvent(self, e):
        self.setStyleSheet(self._idle_style)

    def dropEvent(self, e):
        self.setStyleSheet(self._idle_style)
        if not self._target_dir:
            self.log_fn("[ERROR] PDF target directory is not set.")
            return
        urls = e.mimeData().urls()
        copied = 0
        for u in urls:
            src = u.toLocalFile()
            if not src:
                continue
            if not src.lower().endswith('.pdf'):
                self.log_fn(f"Skipped non-PDF: {src}")
                continue
            dest = os.path.join(self._target_dir, os.path.basename(src))
            try:
                shutil.copy2(src, dest)
                self.log_fn(f"📄 Copied → {dest}")
                copied += 1
            except Exception as ex:
                self.log_fn(f"[ERROR] Copy failed for {src}: {ex}")
        if copied:
            self.log_fn(f"✅ {copied} file(s) copied to {self._target_dir}")

# --- Main Window --------------------------------------------------------------
@dataclass
class RunningState:
    pm_to_wrg: ProcWorker | None = None
    pm_to_ariat: ProcWorker | None = None
    pm_to_propper: ProcWorker | None = None
    interactive: ProcWorker | None = None

class MainWindow(QtWidgets.QMainWindow):
    # Signal used to safely pass update results back to the main thread
    _update_done = Signal(dict)   # carries update result back to main thread
    _update_log  = Signal(str)    # carries log messages back to main thread safely

    def __init__(self):
        super().__init__()
        self.setWindowTitle("TSG Automate")
        self.setMinimumSize(760, 520)
        self.showMaximized()   # open full-screen by default

        self.running = RunningState()
        self._pipeline_active = False   # see the pipeline_active property
        self._vendor_chain_active = False   # "Place Orders with Vendors" is between/inside its steps
        self._kill_count = 0            # bumped by Kill Current Task; running chains compare against it
        self.active_workers = []
        self.pending_review = None      # {worker, po, summary, sent_at} while a script waits for review
        self._review_dialog = None      # the open ReviewOrderDialog, if any

        # ── Central widget ──────────────────────────────────────────────────
        central = QtWidgets.QWidget()
        self.setCentralWidget(central)
        root = QtWidgets.QHBoxLayout(central)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        # ═══════════════════════════════════════════════════════════════════
        #  LEFT SIDEBAR  (scrollable so nothing clips at small heights)
        # ═══════════════════════════════════════════════════════════════════

        # Inner widget that holds all sidebar content
        sidebar_inner = QtWidgets.QWidget()
        sidebar_layout = QtWidgets.QVBoxLayout(sidebar_inner)
        sidebar_layout.setContentsMargins(0, 0, 6, 0)   # 6px right margin for scrollbar gap
        sidebar_layout.setSpacing(8)

        # ── App title ───────────────────────────────────────────────────────
        title_label = QtWidgets.QLabel("TSG AUTOMATE")
        title_label.setStyleSheet(
            "font-size: 13pt; font-weight: 700; color: #89b4fa;"
            " letter-spacing: 0.1em; padding: 4px 2px 8px 2px;"
        )
        sidebar_layout.addWidget(title_label)

        # ── Profile group ───────────────────────────────────────────────────
        prof_group = QtWidgets.QGroupBox("Active Profile")
        prof_layout = QtWidgets.QVBoxLayout(prof_group)
        prof_layout.setSpacing(6)

        self.profile_combo = QtWidgets.QComboBox()
        self.profiles = load_profiles()
        self.profile_combo.addItems(sorted(self.profiles.keys()))
        prof_layout.addWidget(self.profile_combo)

        self.btn_manage = self._btn("⚙  Manage Profiles", "manage")
        self.btn_manage.clicked.connect(self.manage_profiles)
        prof_layout.addWidget(self.btn_manage)

        sidebar_layout.addWidget(prof_group)
        self.profile_combo.currentIndexChanged.connect(
            lambda _: (self.log(f"👤 Profile: {self.profile_combo.currentText()}"),
                       self.refresh_paths_and_ui())
        )

        # ── Create all buttons ──────────────────────────────────────────────

        # Main Workflow
        self.btn_run_to_pm = self._btn("▶  Run to PM",                  "go")
        self.btn_run_to_pm.setToolTip("Extract → Broberry → Download → enter PM numbers → merge")
        self.btn_wrg       = self._btn("📦  Place Orders with Vendors", "step")
        self.btn_verify    = self._btn("✅  Verification Complete",     "verify")
        self.btn_verify.setEnabled(False)
        self.btn_verify.setToolTip("Click after completing browser verification")
        self.btn_finalize_vendor = self._btn("🚀  Finalize With Vendor", "verify")
        self.btn_finalize_vendor.setEnabled(False)
        self.btn_finalize_vendor.setToolTip("Review the order in the browser, then click to submit it")
        self.btn_skip_vendor = self._btn("⏭  Skip This Order", "util")
        self.btn_skip_vendor.setEnabled(False)
        self.btn_skip_vendor.setToolTip("Leave the order that is waiting for review unplaced and move on")

        # Utilities
        self.btn_clear_pdf      = self._btn("🧹  Clear PDF Folder",      "util")
        self.btn_open_pdfs      = self._btn("📁  Open PDFs Folder",      "util")
        self.btn_open_processed = self._btn("📊  Processed Orders.xlsx",  "util")
        self.btn_update_app     = self._btn("🔄  Update App",            "manage")
        self.btn_update_app.setToolTip("Check for and download the latest scripts from the update server")
        if not _UPDATER_AVAILABLE:
            self.btn_update_app.setEnabled(False)
            self.btn_update_app.setToolTip("app_updater.py not found in app folder")
        self.btn_kill = self._btn("⛔  Kill Current Task", "danger")

        # Back Orders
        self.btn_open_skipped = self._btn("⚠   Skipped Orders.xlsx",       "util")
        self.btn_backorder_list = self._btn("📋  Back Orders + E-mails",     "step")
        self.btn_backorder_list.setToolTip(
            "Orders skipped for a back order: a ready-to-paste e-mail for each,\n"
            "a tick for the ones the customer approved, and a button that runs\n"
            "the approved ones together with the new orders.")
        self.btn_backorders   = self._btn("♻  Place as ordered",            "step")
        self.btn_backorders.setToolTip(
            "Place previously skipped (back-order) orders exactly as ordered, "
            "then enter PM numbers"
        )
        self.btn_backorders_sooner = self._btn("♻  Place soonest BO date",  "step")
        self.btn_backorders_sooner.setToolTip(
            "For PAIRABLE items, compare the restock date of the ordered SKU "
            "against its registered sub and place whichever has the sooner "
            "availability.  Runs the PM-numbers pipeline after."
        )
        self.btn_wrg2         = self._btn("📦  Place Orders with Vendors",  "step")

        # Individual Steps
        self.btn_extract       = self._btn("📄  Extract From PDF",         "step")
        self.btn_broberry      = self._btn("🛒  Place in Broberry Shop",   "step")
        self.btn_download      = self._btn("⬇  Download XML",              "step")
        self.btn_run_to_pm_ind = self._btn("▶  Run to PM",                 "go")
        self.btn_run_to_pm_ind.setToolTip("Extract → Broberry → Download → enter PM numbers → merge")
        self.btn_enter_pm      = self._btn("🔢  Enter PM Numbers",         "step")
        self.btn_enter_pm.setToolTip("Enter PM numbers manually and merge into Processed_orders.xlsx")
        self.btn_wrg_only      = self._btn("🤠  Place with Wrangler",      "step")
        self.btn_wrg_only.setToolTip("Run PMtoWRG.py directly")
        self.btn_ariat_only    = self._btn("👢  Place with Ariat",          "step")
        self.btn_ariat_only.setToolTip("Run PMtoARIAT.py directly")
        self.btn_propper_only  = self._btn("🪖  Place with Propper",        "step")
        self.btn_propper_only.setToolTip("Run PMtoPropper.py directly")
        self.btn_verify2       = self._btn("✅  Verification Complete",     "verify")
        self.btn_verify2.setEnabled(False)
        self.btn_verify2.setToolTip("Click after completing browser verification")
        self.btn_finalize_vendor2 = self._btn("🚀  Finalize With Vendor",   "verify")
        self.btn_finalize_vendor2.setEnabled(False)
        self.btn_finalize_vendor2.setToolTip("Review the order in the browser, then click to submit it")
        self.btn_get_order_ids = self._btn("🔍  Get Order IDs",             "step")
        self.btn_verify_orders = self._btn("📧  Check Orders vs Vendor E-mails", "step")
        self.btn_verify_orders.setToolTip(
            "Compares every Wrangler and Propper order in the sheet with the vendor's own\n"
            "acknowledgment e-mail (order number, PO, quantities, ship-to).\n"
            "Reads Outlook only — it never opens a vendor website. Outlook must be open.")
        self.btn_check_pm = self._btn("🔢  Check PM Numbers vs Admin", "step")
        self.btn_check_pm.setToolTip(
            "Compares the PM number of every row (column G) with the PM number the Broberry admin\n"
            "shows for that customer PO. Runs by itself before 'Place Orders with Vendors'.\n"
            "Read-only: it only opens the admin's order list, without a window.")

        # ── Main Workflow (always visible) ──────────────────────────────────
        main_group = QtWidgets.QGroupBox("Main Workflow")
        main_lay = QtWidgets.QVBoxLayout(main_group)
        main_lay.setSpacing(4)
        for btn in (self.btn_run_to_pm, self.btn_wrg,
                    self.btn_verify, self.btn_finalize_vendor, self.btn_skip_vendor):
            main_lay.addWidget(btn)
        sidebar_layout.addWidget(main_group)

        # ── Utilities (always visible) ──────────────────────────────────────
        util_group = QtWidgets.QGroupBox("Utilities")
        util_lay = QtWidgets.QVBoxLayout(util_group)
        util_lay.setSpacing(3)
        for btn in (self.btn_clear_pdf, self.btn_open_pdfs,
                    self.btn_open_processed, self.btn_update_app, self.btn_kill):
            util_lay.addWidget(btn)
        sidebar_layout.addWidget(util_group)

        # ── Run options (how the vendor browsers run) ───────────────────────
        opt_group = QtWidgets.QGroupBox("Run Options")
        opt_lay = QtWidgets.QVBoxLayout(opt_group)
        opt_lay.setSpacing(5)
        self.browser_mode_combo = QtWidgets.QComboBox()
        self.browser_mode_combo.addItem("Browser: Visible", "visible")
        self.browser_mode_combo.addItem("Browser: Background", "background")
        self.browser_mode_combo.addItem("Browser: Headless", "headless")
        self.browser_mode_combo.setToolTip(
            "Visible — the browser window opens as before.\n"
            "Background — a real window parked off-screen so you can keep working;\n"
            "   it comes back by itself whenever a site needs you.\n"
            "Headless — no window at all (Ariat, Propper, Broberry shop + download).\n"
            "   Reviews are shown in this app instead.\n"
            "Wrangler always needs a window for its 'confirm you are human' check:\n"
            "   with Background or Headless it is parked off-screen after login.")
        opt_lay.addWidget(self.browser_mode_combo)
        self.chk_auto_submit = QtWidgets.QCheckBox("Auto-submit verified orders")
        self.chk_auto_submit.setToolTip(
            "Ariat and Propper: submit an order WITHOUT the review pause when every\n"
            "check passes (cart matches the upload file, ship-to verified on the page,\n"
            "PO number in place). An order with any warning still stops for review.\n"
            "(Wrangler has always submitted without a pause.)")
        opt_lay.addWidget(self.chk_auto_submit)
        self.chk_dry_run = QtWidgets.QCheckBox("Test run (don't submit)")
        self.chk_dry_run.setToolTip(
            "Vendor scripts do every step EXCEPT the final submit, then empty the cart.\n"
            "Nothing is placed or recorded. Use it to check a batch end to end.")
        opt_lay.addWidget(self.chk_dry_run)
        sidebar_layout.addWidget(opt_group)
        self._load_run_options()
        self.browser_mode_combo.currentIndexChanged.connect(lambda _i: self._save_run_options())
        self.chk_auto_submit.toggled.connect(lambda _c: self._save_run_options())
        self.chk_dry_run.toggled.connect(
            lambda on: self.log("🧪 Test run ON — vendor scripts will NOT submit anything." if on
                                else "🧪 Test run off — vendor scripts place orders normally."))
        # ── Collapsible sections helper ─────────────────────────────────────
        def _collapsible(title, widgets):
            """Create a toggle header + hidden content panel."""
            container = QtWidgets.QWidget()
            container_lay = QtWidgets.QVBoxLayout(container)
            container_lay.setContentsMargins(0, 0, 0, 0)
            container_lay.setSpacing(0)

            toggle = QtWidgets.QToolButton()
            toggle.setText(f"  ▸  {title}")
            toggle.setCheckable(True)
            toggle.setChecked(False)
            toggle.setToolButtonStyle(Qt.ToolButtonTextOnly)
            toggle.setStyleSheet(
                "QToolButton { background: #181825; color: #6c7086;"
                " border: 1px solid #313244; border-radius: 6px;"
                " padding: 6px 10px; font-size: 8pt; font-weight: 600;"
                " letter-spacing: 0.06em; text-align: left; }"
                "QToolButton:hover { color: #89b4fa; border-color: #45475a; background: #1e1e2e; }"
                "QToolButton:checked { color: #89b4fa; }"
            )
            toggle.setSizePolicy(QtWidgets.QSizePolicy.Expanding, QtWidgets.QSizePolicy.Fixed)

            panel = QtWidgets.QWidget()
            panel_lay = QtWidgets.QVBoxLayout(panel)
            panel_lay.setContentsMargins(0, 4, 0, 0)
            panel_lay.setSpacing(4)
            for w in widgets:
                panel_lay.addWidget(w)
            panel.setVisible(False)

            def _toggle(checked):
                panel.setVisible(checked)
                toggle.setText(f"  ▾  {title}" if checked else f"  ▸  {title}")

            toggle.toggled.connect(_toggle)
            container_lay.addWidget(toggle)
            container_lay.addWidget(panel)
            return container

        # ── Back Orders (collapsible) ───────────────────────────────────────
        sidebar_layout.addWidget(_collapsible("Back Orders", [
            self.btn_backorder_list,
            self.btn_open_skipped,
            self.btn_backorders,
            self.btn_backorders_sooner,
            self.btn_wrg2,
        ]))

        # ── Individual Steps (collapsible) ──────────────────────────────────
        sidebar_layout.addWidget(_collapsible("Individual Steps", [
            self.btn_extract, self.btn_broberry, self.btn_download,
            self.btn_run_to_pm_ind, self.btn_enter_pm, self.btn_check_pm,
            self.btn_wrg_only, self.btn_ariat_only, self.btn_propper_only,
            self.btn_verify2, self.btn_finalize_vendor2,
            self.btn_get_order_ids, self.btn_verify_orders,
        ]))

        sidebar_layout.addStretch(1)

        # Wrap inner widget in a scroll area — no clipping even on small screens
        sidebar_scroll = QtWidgets.QScrollArea()
        sidebar_scroll.setWidgetResizable(True)
        sidebar_scroll.setWidget(sidebar_inner)
        sidebar_scroll.setFixedWidth(248)          # 230 content + scrollbar room
        sidebar_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        sidebar_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        sidebar_scroll.setFrameShape(QtWidgets.QFrame.NoFrame)
        sidebar_scroll.setStyleSheet(
            "QScrollArea { background: transparent; border: none; }"
            "QScrollArea > QWidget > QWidget { background: transparent; }"
        )
        root.addWidget(sidebar_scroll)

        # ═══════════════════════════════════════════════════════════════════
        #  RIGHT PANEL
        # ═══════════════════════════════════════════════════════════════════
        right = QtWidgets.QWidget()
        right_layout = QtWidgets.QVBoxLayout(right)
        right_layout.setContentsMargins(0, 0, 0, 0)
        right_layout.setSpacing(8)

        # ── Drop area ───────────────────────────────────────────────────────
        self.drop = DropArea(self.log)
        self.drop.setFixedHeight(90)
        right_layout.addWidget(self.drop)

        # ── Activity log ────────────────────────────────────────────────────
        log_group = QtWidgets.QGroupBox("Activity Log")
        log_gl = QtWidgets.QVBoxLayout(log_group)
        log_gl.setContentsMargins(6, 6, 6, 6)

        self.log_box = QtWidgets.QPlainTextEdit()
        self.log_box.setReadOnly(True)
        log_gl.addWidget(self.log_box)
        right_layout.addWidget(log_group, 1)

        root.addWidget(right, 1)

        # ── Wire up buttons ─────────────────────────────────────────────────
        # Main Workflow
        self.btn_run_to_pm.clicked.connect(self.run_to_pm_manual)
        self.btn_wrg.clicked.connect(self.run_orders_with_vendor)
        self.btn_verify.clicked.connect(self.verification_complete)
        self.btn_finalize_vendor.clicked.connect(self.finalize_vendor_order)
        self.btn_skip_vendor.clicked.connect(self.skip_vendor_order)

        # Utilities
        self.btn_clear_pdf.clicked.connect(self.clear_pdf_folder)
        self.btn_open_pdfs.clicked.connect(self.open_pdfs_folder)
        self.btn_open_processed.clicked.connect(self.open_processed_orders)
        self.btn_update_app.clicked.connect(self.update_app)
        self.btn_kill.clicked.connect(self.kill_current_task)

        # Back Orders — two modes: place as-ordered vs. pick sooner restock date
        self.btn_open_skipped.clicked.connect(self.open_skipped_orders)
        self.btn_backorder_list.clicked.connect(self.open_backorder_list)
        self.btn_backorders.clicked.connect(
            lambda _checked=False: self.run_backorders_then_pm()
        )
        self.btn_backorders_sooner.clicked.connect(
            lambda _checked=False: self.run_backorders_then_pm(extra_args=["--prefer-sooner"])
        )
        self.btn_wrg2.clicked.connect(self.run_orders_with_vendor)

        # Individual Steps
        self.btn_extract.clicked.connect(self.run_extract_pdf)
        self.btn_broberry.clicked.connect(
            lambda: None if self._refuse_if_busy("Place in Broberry Shop") else self.run_script("BroberryShop.py"))
        self.btn_download.clicked.connect(lambda: self.run_download_xml())
        self.btn_run_to_pm_ind.clicked.connect(self.run_to_pm_manual)
        self.btn_enter_pm.clicked.connect(self.enter_pm_numbers_manual)
        self.btn_wrg_only.clicked.connect(self.run_pm_to_wrg)
        self.btn_ariat_only.clicked.connect(self.run_pm_to_ariat)
        self.btn_propper_only.clicked.connect(self.run_pm_to_propper)
        self.btn_verify2.clicked.connect(self.verification_complete)
        self.btn_finalize_vendor2.clicked.connect(self.finalize_vendor_order)
        self.btn_get_order_ids.clicked.connect(self.run_get_order_ids)
        self.btn_verify_orders.clicked.connect(lambda: self.run_verify_orders())
        self.btn_check_pm.clicked.connect(lambda: self.run_check_pm_numbers())

        # ── Initialize paths/UI for selected profile ────────────────────────
        self.refresh_paths_and_ui()
        if _runlog is None:
            # Without it nothing can be checked against the placed-orders
            # record — say so where it cannot be missed, not just in passing.
            self.log(f"[ERROR] tsg_runlog.py could not be loaded ({_RUNLOG_ERROR}). The vendor steps will "
                     "not run and finished orders will not be archived until it is back in the app folder.")
            QtCore.QTimer.singleShot(0, lambda: QtWidgets.QMessageBox.critical(
                self, "A program file is missing",
                "tsg_runlog.py could not be loaded:\n\n" + _RUNLOG_ERROR + "\n\n"
                "It keeps the record of which orders were placed. Until it is back in the app folder "
                "the vendor steps will not run. Use 'Update App' or reinstall the scripts."))

    # ── What is running right now ────────────────────────────────────────────
    @property
    def pipeline_active(self) -> bool:
        return self._pipeline_active

    @pipeline_active.setter
    def pipeline_active(self, value) -> None:
        self._pipeline_active = bool(value)
        self._refresh_busy_ui()

    def _running_workers(self) -> list:
        return [w for w in self.active_workers if getattr(w, "is_running", None) and w.is_running()]

    def _busy_reason(self) -> str:
        """'' when nothing is going on, else what is (for the log)."""
        running = self._running_workers()
        if running:
            return (running[0].tag or "A script") + " is still running"
        if self._vendor_chain_active:
            return "'Place Orders with Vendors' is still in progress"
        if self._pipeline_active:
            return "a pipeline is still in progress"
        return ""

    def _refuse_if_busy(self, what: str) -> bool:
        """True (after saying why) when `what` must not start now.  Everything
        that starts a script or resets batch files asks here first — one job at
        a time: two scripts on the same sheet, cart or vendor account is how
        orders got doubled and files went missing."""
        why = self._busy_reason()
        if why:
            self.log(f"[INFO] {what} was not started: {why}. Wait for it to finish, or use Kill Current Task ⛔.")
            return True
        other = self._foreign_run()
        if other:
            self.log(f"[INFO] {what} was not started: {other} is still working in this folder. It was not started "
                     "from this window (the app was closed while it ran, or a second window is open).")
            self.log("       Wait until it has finished — it stops by itself — then click again.")
            return True
        return False

    # What each script holds while it works in a workspace (tsg_common.acquire_run_lock).
    _RUN_LOCKS = (("shop", "'Place in Broberry Shop'"), ("download", "'Download XML'"),
                  ("wrangler", "a Wrangler run"), ("ariat", "an Ariat run"), ("propper", "a Propper run"))

    def _foreign_run(self) -> str:
        """A TSG script that is working in this workspace although nothing is
        running in this window: the app was closed (or crashed) while it ran,
        or a second window / a double-clicked script started it.  '' when there
        is none.  Resetting the sheet or starting the same step next to it is
        how a batch gets mixed up."""
        if _runlog is None or not hasattr(_runlog, "run_lock_busy"):
            return ""
        try:
            ws = self.paths()["ws"]
        except Exception:
            return ""
        for name, label in self._RUN_LOCKS:
            try:
                if _runlog.run_lock_busy(ws, name):
                    return label
            except Exception:
                continue
        return ""

    def _refresh_busy_ui(self) -> None:
        """Profile and Run Options are fixed while anything runs: each script
        reads them when it starts, so changing them mid-chain used to give the
        next vendor a different mode (a test run turning into a real one) or a
        different profile's workspace and logins."""
        busy = bool(self._busy_reason())
        for name in ("profile_combo", "btn_manage", "browser_mode_combo", "chk_auto_submit", "chk_dry_run"):
            w = getattr(self, name, None)
            if w is not None:
                w.setEnabled(not busy)
        # ...and the PC stays awake for exactly as long as something runs.
        if busy != getattr(self, "_awake_held", False):
            self._awake_held = busy
            try:
                keep_pc_awake(busy)
            except Exception:
                pass

    def _cancelled_since(self, kills_at_start: int) -> bool:
        return self._kill_count != kills_at_start

    # ── Button factory ───────────────────────────────────────────────────────
    def _btn(self, text: str, style: str = "") -> QtWidgets.QPushButton:
        b = QtWidgets.QPushButton(text)
        if style:
            b.setProperty("btnstyle", style)
        return b

    # --- Synced enable/disable for verify + finalize across tabs -----------
    def _set_verify_enabled(self, on: bool):
        self.btn_verify.setEnabled(on)
        self.btn_verify2.setEnabled(on)

    def _set_finalize_enabled(self, on: bool):
        self.btn_finalize_vendor.setEnabled(on)
        self.btn_finalize_vendor2.setEnabled(on)
        if hasattr(self, "btn_skip_vendor"):
            self.btn_skip_vendor.setEnabled(on)

    # --- Run options (browser mode / auto-submit / test run) ----------------
    def _load_run_options(self):
        name = self.profile_combo.currentText().strip()
        data = self.profiles.get(name, {})
        mode = str(data.get("browser_mode", "visible")).lower()
        idx = self.browser_mode_combo.findData(mode)
        self.browser_mode_combo.blockSignals(True)
        self.browser_mode_combo.setCurrentIndex(idx if idx >= 0 else 0)
        self.browser_mode_combo.blockSignals(False)
        self.chk_auto_submit.blockSignals(True)
        self.chk_auto_submit.setChecked(bool(data.get("auto_submit", False)))
        self.chk_auto_submit.blockSignals(False)

    def _save_run_options(self):
        name = self.profile_combo.currentText().strip()
        if name not in self.profiles:
            return
        self.profiles[name]["browser_mode"] = self.browser_mode_combo.currentData() or "visible"
        self.profiles[name]["auto_submit"] = bool(self.chk_auto_submit.isChecked())
        save_profiles(self.profiles)
        self.log(f"⚙ Run options: browser={self.profiles[name]['browser_mode']}, "
                 f"auto-submit={'on' if self.profiles[name]['auto_submit'] else 'off'}")

    # --- Batch safety: archive instead of delete, never reset unplaced work ---
    def _archive_completed_orders(self):
        """Move the PDFs/CSVs of orders that every vendor has confirmed out of
        the PDF folder; leave everything else exactly where it is."""
        if _runlog is None:
            self.log("[WARN] tsg_runlog.py is missing — PDFs/CSVs were left in place.")
            return
        ws = self.paths()["ws"]
        try:
            res = _runlog.archive_completed_orders(ws, self.log)
            summary = _runlog.batch_summary(ws)
        except Exception as e:
            self.log(f"[WARN] Could not archive finished orders ({e}). PDFs/CSVs were left in place.")
            return
        if res["archived_orders"]:
            self.log(f"🗄 {res['archived_orders']} finished order(s): {res['archived_files']} PDF/CSV "
                     f"file(s) moved to {native_path(res['archive_dir'])}")
        pending = summary["pending"]
        if not pending:
            self.log(f"✅ All {summary['total']} order(s) in this batch are placed with their vendors.")
        else:
            self.log(f"⚠ {len(pending)} of {summary['total']} order(s) are NOT fully placed — "
                     "their PDFs/CSVs were kept:")
            for row in pending[:40]:
                self.log("    • " + _runlog.describe_row(row))
            self.log("   Fix the cause and click 'Place Orders with Vendors' again — "
                     "orders already placed are skipped.")
        try:
            _runlog.prune_archive(ws, log_fn=self.log)
        except Exception:
            pass

    def _ledger_ready(self) -> bool:
        """Before a step that reads or writes the placed-orders record: is the
        record usable?  When it is missing or damaged but its backup copy is
        there, offer to restore that copy.  False = do not start the step."""
        if _runlog is None:
            self.log("[ERROR] tsg_runlog.py is missing from the app folder — this step cannot run without it.")
            return False
        ws = self.paths()["ws"]
        try:
            _runlog.load_ledger(ws)
            return True
        except _runlog.LedgerError as e:
            self.log(f"[ERROR] {e}")
            problem = str(e)
        except Exception as e:
            self.log(f"[ERROR] Could not read the placed-orders record: {e}")
            return False
        info = None
        try:
            info = _runlog.backup_info(ws)
        except Exception:
            pass
        QtWidgets.QApplication.alert(self, 0)
        if not info:
            QtWidgets.QMessageBox.critical(
                self, "Placed-orders record cannot be used",
                problem + "\n\nNothing was started.")
            return False
        if not self._ask_restore_backup(info):
            self.log("[INFO] Nothing was started — the placed-orders record still needs attention.")
            return False
        try:
            n = _runlog.restore_backup(ws)
        except Exception as e:
            self.log(f"[ERROR] The backup copy could not be restored: {e}")
            return False
        self.log(f"🗄 Placed-orders record restored from its backup copy ({n} order(s)). "
                 "A damaged file, if there was one, was kept next to it as placed_orders.json.damaged_…")
        return True

    def _ask_restore_backup(self, info: dict) -> bool:
        """The question behind _ledger_ready(): restore the backup copy of the
        placed-orders record?  True = yes.  Closing the box means no."""
        box = QtWidgets.QMessageBox(self)
        box.setIcon(QtWidgets.QMessageBox.Warning)
        box.setWindowTitle("Placed-orders record cannot be used")
        box.setText(
            "The record of which orders were placed (placed_orders.json) is missing or damaged, so "
            "nothing can be sent to a vendor right now — every order would look unplaced.\n\n"
            f"A backup copy from the last successful save exists: {info['entries']} order(s), "
            f"saved {info['when']}.\n\nRestore the backup copy and continue?")
        restore = box.addButton("Restore the backup copy", QtWidgets.QMessageBox.AcceptRole)
        stop = box.addButton("Stop — I will look first", QtWidgets.QMessageBox.RejectRole)
        box.setDefaultButton(stop)
        box.exec()
        return box.clickedButton() is restore

    # Scripts that read Processed_orders.xlsx as it is (Download XML rebuilds it
    # and looks after the old one itself).
    _USES_WORKBOOK = {"PMtoWRG.py", "PMtoARIAT.py", "PMtoPropper.py", "GetOrderId.py",
                      "VerifyOrders.py", "Add_PM_Nums.py", "CheckPMNumbers.py"}

    def _workbook_ready(self) -> bool:
        """Before a step that reads Processed_orders.xlsx: is it a complete
        file?  A damaged sheet (a crash or power cut while a program was saving
        it) used to stop every step with an error nobody could act on.  When
        the last good copy is next to it, offer to put that back.
        False = do not start the step."""
        if _runlog is None or not hasattr(_runlog, "workbook_state"):
            return True
        ws = self.paths()["ws"]
        try:
            state = _runlog.workbook_state(ws)
            info = None if state == "ok" else _runlog.workbook_backup_info(ws)
        except Exception as e:
            self.log(f"[WARN] Could not check Processed_orders.xlsx: {e}")
            return True
        if state == "ok" or (state == "missing" and not info):
            return True         # fine — or nothing there and nothing to restore (the step says so itself)
        what = "is missing" if state == "missing" else "is damaged and cannot be opened"
        self.log(f"[ERROR] Processed_orders.xlsx {what}.")
        QtWidgets.QApplication.alert(self, 0)
        if not info:
            QtWidgets.QMessageBox.critical(
                self, "Processed_orders.xlsx cannot be used",
                f"Processed_orders.xlsx {what}, and there is no backup copy next to it.\n\n"
                "The newest copy of the sheet is in the archive folder; 'Download XML' rebuilds it "
                "from the CSV files.\n\nNothing was started.")
            return False
        if not self._ask_restore_workbook(what, info):
            self.log("[INFO] Nothing was started — Processed_orders.xlsx still needs attention.")
            return False
        try:
            kept = _runlog.restore_workbook_backup(ws)
        except Exception as e:
            self.log(f"[ERROR] The backup copy of the sheet could not be restored: {e}")
            return False
        self.log(f"🗄 Processed_orders.xlsx restored from its backup copy ({info['rows']} order row(s), "
                 f"saved {info['when']})."
                 + (f" The damaged file was kept as {os.path.basename(kept)}." if kept else ""))
        self.log("   Vendor order numbers missing from column M are written again from the placed-orders "
                 "record by the next vendor run.")
        return True

    def _sheet_free(self) -> bool:
        """Before anything that reads or writes Processed_orders.xlsx: is it
        out of Excel's hands?  A copy that is open there with nothing unsaved
        is closed; one with unsaved changes is closed only when the person
        says so.  False = nothing may start (it has been said in the log)."""
        try:
            path = self.paths()["processed"]
        except Exception:
            return True
        return ensure_processed_orders_closed_path(path, self.log, ask=self._ask_unsaved_excel)

    def _ask_unsaved_excel(self) -> str:
        """Processed_orders.xlsx is open in Excel with unsaved changes.
        Returns 'discard' or 'keep' (also when the box is simply closed)."""
        QtWidgets.QApplication.alert(self, 0)
        box = QtWidgets.QMessageBox(self)
        box.setIcon(QtWidgets.QMessageBox.Warning)
        box.setWindowTitle("Processed_orders.xlsx has unsaved changes in Excel")
        box.setText(
            "Processed_orders.xlsx is open in Excel and has changes that are NOT saved.\n\n"
            "The step you started needs that file, so it cannot stay open in Excel.\n\n"
            "• Go back — nothing is started. Save the workbook in Excel (Ctrl+S), then click the button again.\n"
            "• Discard the Excel changes — the workbook is closed WITHOUT saving; whatever was typed since "
            "its last save is lost.")
        keep = box.addButton("Go back — I will save it first", QtWidgets.QMessageBox.RejectRole)
        discard = box.addButton("Discard the Excel changes", QtWidgets.QMessageBox.DestructiveRole)
        box.setDefaultButton(keep)
        box.exec()
        return "discard" if box.clickedButton() is discard else "keep"

    def _ask_restore_workbook(self, what: str, info: dict) -> bool:
        """The question behind _workbook_ready().  True = restore.  Closing the box means no."""
        box = QtWidgets.QMessageBox(self)
        box.setIcon(QtWidgets.QMessageBox.Warning)
        box.setWindowTitle("Processed_orders.xlsx cannot be used")
        box.setText(
            f"Processed_orders.xlsx {what}.\n\n"
            f"The last good copy is still there: {info['rows']} order row(s), saved {info['when']}.\n\n"
            "Nothing is lost for orders that were already placed — they are in the placed-orders record "
            "and will not be placed again.\n\nPut the last good copy back and continue?")
        restore = box.addButton("Restore the last good copy", QtWidgets.QMessageBox.AcceptRole)
        stop = box.addButton("Stop — I will look first", QtWidgets.QMessageBox.RejectRole)
        box.setDefaultButton(stop)
        box.exec()
        return box.clickedButton() is restore

    def _confirm_new_batch(self) -> bool:
        """Starting a batch resets Processed_orders.xlsx.  Ask first when the
        current one still has orders that were never placed with a vendor."""
        if _runlog is None:
            reply = QtWidgets.QMessageBox.warning(
                self, "Cannot check the current batch",
                "tsg_runlog.py is missing, so the app cannot tell whether the current batch still has "
                "orders that were never placed.\n\nStart a new batch anyway? (The current workbook is "
                "copied before it is reset.)",
                QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No, QtWidgets.QMessageBox.No)
            return reply == QtWidgets.QMessageBox.Yes
        try:
            summary = _runlog.batch_summary(self.paths()["ws"])
        except getattr(_runlog, "LedgerError", ()) as e:
            # Cannot tell which orders are placed: do not reset the batch silently.
            self.log(f"[ERROR] {e}")
            reply = QtWidgets.QMessageBox.warning(
                self, "Placed-orders record cannot be read",
                "The record of which orders were placed (placed_orders.json) cannot be read, so "
                "the app cannot tell whether the current batch is finished.\n\n"
                "Start a new batch anyway?",
                QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No, QtWidgets.QMessageBox.No)
            return reply == QtWidgets.QMessageBox.Yes
        except Exception as e:
            # The workbook itself cannot be read (open elsewhere, damaged).  It
            # used to be reset without a word in exactly this case.
            self.log(f"[WARN] The current Processed_orders.xlsx cannot be read: {e}")
            reply = QtWidgets.QMessageBox.warning(
                self, "Current workbook cannot be read",
                "The current Processed_orders.xlsx cannot be read, so the app cannot tell whether it "
                f"still holds orders that were never placed.\n\n({e})\n\n"
                "Start a new batch anyway? (A copy of the workbook is kept in the archive folder.)",
                QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No, QtWidgets.QMessageBox.No)
            return reply == QtWidgets.QMessageBox.Yes
        pending = summary["pending"]
        if not pending:
            return True
        lines = "\n".join("  • " + _runlog.describe_row(r) for r in pending[:12])
        more = f"\n  … and {len(pending) - 12} more" if len(pending) > 12 else ""
        reply = QtWidgets.QMessageBox.warning(
            self, "Unfinished orders in the current batch",
            f"{len(pending)} order(s) in Processed_orders.xlsx have not been placed with "
            f"their vendor yet:\n\n{lines}{more}\n\n"
            "Starting a new batch builds the sheet again from the PDF folder (a backup is kept in the "
            "archive folder). Orders whose files are still in the PDF folder stay in it with their PM "
            "numbers; the others leave the sheet.\n\n"
            "Start a new batch anyway?",
            QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No, QtWidgets.QMessageBox.No)
        return reply == QtWidgets.QMessageBox.Yes

    def _ask_unfinished_batch(self, status: dict) -> str:
        """A pipeline button was clicked while a batch is under way.
        Returns 'continue', 'new' or 'cancel'."""
        QtWidgets.QApplication.alert(self, 0)
        new_pdfs = list(status.get("new_pdfs") or [])
        dropped = list(status.get("dropped") or [])
        text = f"The sheet already holds a batch that is not finished:\n\n  {status['line']}\n\n"
        if new_pdfs:
            shown = "\n".join("  • " + n for n in new_pdfs[:5])
            more = f"\n  … and {len(new_pdfs) - 5} more" if len(new_pdfs) > 5 else ""
            text += (f"The PDF folder holds {len(new_pdfs)} PDF(s) that are NOT in the sheet yet:\n"
                     f"{shown}{more}\n\n")
        text += ("• New batch from the PDF folder — reads every PDF in the folder and builds the sheet again. "
                 "Orders of the current batch whose files are still in the folder stay in it and keep their "
                 "PM numbers; orders that are already placed are never placed again.\n")
        if dropped:
            text += (f"   ⚠ {len(dropped)} unfinished order(s) have NO files in the PDF folder any more and would "
                     f"leave the sheet: {', '.join(dropped[:6])}{' …' if len(dropped) > 6 else ''} "
                     "(a copy of the sheet is kept in the archive folder).\n")
        text += ("• Continue this batch — reads no PDF; it carries on with the first step that is still missing"
                 + (f". The {len(new_pdfs)} new PDF(s) are left alone.\n" if new_pdfs else ".\n"))
        text += "• Cancel — nothing happens."
        box = QtWidgets.QMessageBox(self)
        box.setIcon(QtWidgets.QMessageBox.Question)
        box.setWindowTitle("A batch is already under way")
        box.setText(text)
        cont = box.addButton("Continue this batch", QtWidgets.QMessageBox.AcceptRole)
        new = box.addButton("New batch from the PDF folder", QtWidgets.QMessageBox.ActionRole)
        box.addButton("Cancel", QtWidgets.QMessageBox.RejectRole)
        # Enter does what the folder asks for: new PDFs -> read them; none -> carry on.
        box.setDefaultButton(new if new_pdfs else cont)
        box.exec()
        clicked = box.clickedButton()
        if clicked is cont:
            return "continue"
        if clicked is new:
            return "new"
        return "cancel"

    def _pdf_folder_view(self, ws: str) -> dict:
        """What the PDF folder holds next to the batch in the sheet:
        {'new_pdfs': PDFs that belong to no order in the sheet,
         'dropped': unfinished orders whose files are gone (a new batch could not read them again)}."""
        view = {"new_pdfs": [], "dropped": []}
        if _runlog is None or not hasattr(_runlog, "pdfs_not_in_sheet"):
            return view
        try:
            view["new_pdfs"] = _runlog.pdfs_not_in_sheet(ws)
            view["dropped"] = [(r["po"] or r["client_po"]) for r in _runlog.unfinished_without_files(ws)]
        except Exception:
            pass                        # the question is still asked, without these details
        return view

    def _batch_decision(self) -> str:
        """Before a pipeline starts a new batch: 'new' (go ahead), 'continue'
        (carry on with the batch that is under way) or 'cancel'."""
        ws = self.paths()["ws"]
        st = self._batch_status(ws)
        if st and st["placed"] < st["total"]:
            st.update(self._pdf_folder_view(ws))
            return self._ask_unfinished_batch(st)
        # Nothing unfinished that can be read: the plain guard (it also covers
        # a sheet or a record that cannot be read at all).
        return "new" if self._confirm_new_batch() else "cancel"

    def continue_batch(self, then_vendors: bool, on_done=None) -> None:
        """Carry on with the batch in the sheet from the first step it still
        needs: PM numbers for the rows that have none, then (then_vendors) the
        vendor orders.  Nothing is reset and no PDF is read again — so nothing
        that already happened can happen twice."""
        ws = self.paths()["ws"]
        done = on_done if callable(on_done) else (lambda rc: None)
        if not self._sheet_free():      # what Excel still holds unsaved is not in the file yet
            done(1)
            return
        st = self._batch_status(ws)
        if not st:
            self.log("[INFO] There is no batch in the sheet to continue.")
            done(1)
            return
        self.log("▶ Continuing the current batch: " + st["line"])
        kills = self._kill_count

        def vendors():
            if not then_vendors:
                self.log("◆ Every order has its PM number. Next: 'Place Orders with Vendors'.")
                done(0)
                return
            self.run_orders_with_vendor(on_complete=done)

        if not st["no_pm"]:
            vendors()
            return
        self.log(f"   {st['no_pm']} order(s) have no PM number yet — enter the PM numbers for the sheet's rows, "
                 "top to bottom. (If the orders are not in PM yet, do that first. Numbers the sheet already "
                 "has are shown in the box: Enter keeps them.)")
        nums = self.prompt_pm_numbers()
        if not nums or not self.write_pm_numbers_excel(nums):
            self.log("⏸ The batch is left as it is. Click the button again when you have the PM numbers.")
            done(1)
            return
        self.log("▶︎ Running Add_PM_Nums.py…")
        w = self.run_script("Add_PM_Nums.py", label="Add_PM_Nums.py")
        if not w:
            done(1)
            return

        def _after(rc):
            if self._cancelled_since(kills):
                return
            if rc != 0:
                self.log(f"[ERROR] Add_PM_Nums.py stopped with exit code {rc} — see its message above. "
                         "Nothing was sent to a vendor.")
                done(rc)
                return
            vendors()

        w.finished.connect(_after)

    # --- Review / human-needed prompts from vendor scripts -------------------
    def _on_review_ready(self, worker, payload: str):
        try:
            summary = json.loads(payload)
        except Exception:
            summary = {}
        po = str(summary.get("po", ""))
        self._close_review_dialog()     # a dialog for an earlier order must not answer for this one
        self.pending_review = {"worker": worker, "po": po, "summary": summary, "sent_at": 0.0}
        self._set_finalize_enabled(True)
        QtWidgets.QApplication.alert(self, 0)
        hidden = str(summary.get("browser_mode", "visible")).lower() in ("headless", "background")
        needs_eyes = bool(summary.get("blocked") or summary.get("warnings"))
        if hidden or needs_eyes:
            self._show_review_dialog()
        else:
            self.log(f"👀 PO {po}: review it in the browser, then click 'Finalize With Vendor' "
                     "(or 'Skip This Order').")

    def _show_review_dialog(self):
        pr = self.pending_review
        if not pr or self._review_dialog is not None:
            return
        dlg = ReviewOrderDialog(pr["summary"], self, pdf_dir=self.paths()["pdfs"])
        self._review_dialog = dlg
        try:
            dlg.exec()
        finally:
            if self._review_dialog is dlg:
                self._review_dialog = None
        if self.pending_review is not pr:
            return                      # the script moved on while the dialog was open
        if dlg.choice == "submit":
            self.finalize_vendor_order()
        elif dlg.choice == "skip":
            self.skip_vendor_order()
        else:
            self.log(f"⏸ PO {pr['po']} is still waiting — click 'Finalize With Vendor' or "
                     "'Skip This Order' when you have decided.")

    def _close_review_dialog(self) -> None:
        dlg, self._review_dialog = self._review_dialog, None
        if dlg is not None:
            try:
                dlg.choice = "later"
                dlg.reject()
            except Exception:
                pass

    def _clear_pending_review(self, worker=None) -> None:
        """The review is over (answered, done by hand, or its script ended)."""
        pr = self.pending_review
        if pr is None or (worker is not None and pr["worker"] is not worker):
            return
        self.pending_review = None
        self._set_finalize_enabled(False)
        self._close_review_dialog()

    # How long an answer may go unacknowledged before a second click re-sends
    # it.  The script confirms every answer at once with [REVIEW_DONE].
    REVIEW_RESEND_SECS = 4.0

    def _answer_review(self, action: str) -> bool:
        """Send 'submit <po>' / 'skip <po>' to the script holding an order for
        review.  The review stays pending until the script confirms it
        ([REVIEW_DONE]) — clearing it on the click meant that an answer the
        script never saw left the order waiting with nothing able to answer it."""
        pr = self.pending_review
        if not pr or not pr["worker"].is_running():
            self._clear_pending_review()
            self.log("[INFO] No order is waiting for review right now.")
            return False
        now = time.time()
        if pr.get("sent_at") and now - pr["sent_at"] < self.REVIEW_RESEND_SECS:
            self.log(f"[INFO] PO {pr['po']}: the answer was already sent — waiting for the script to confirm it.")
            return False
        if pr.get("sent_at"):
            self.log(f"[INFO] PO {pr['po']}: the script has not confirmed the first answer — sending it again.")
        pr["sent_at"] = now
        pr["worker"].send_line(f"{action} {pr['po']}".strip())
        return True

    def skip_vendor_order(self):
        """Tell the waiting vendor script to leave the current order unplaced."""
        pr = self.pending_review
        if self._answer_review("skip"):
            self.log(f"⏭ Told the script to skip PO {pr['po']} (it will NOT be placed).")

    def _on_human_needed(self, worker, payload: str):
        try:
            info = json.loads(payload)
        except Exception:
            info = {}
        vendor = str(info.get("vendor", "A vendor site")).title()
        self._set_verify_enabled(True)
        QtWidgets.QApplication.alert(self, 0)
        try:
            QtWidgets.QApplication.beep()
        except Exception:
            pass
        self.log(f"🙋 {vendor} needs you in its browser window — do what it asks there; the run "
                 "continues by itself (or click 'Verification Complete').")
    # --- Kill current task ---
    def kill_current_task(self):
        """Stop whatever is running AND everything queued behind it.

        Killing only the running script used to look like a failed step to the
        chain that started it — which then went on to the next vendor."""
        running = self._running_workers()
        chained = self._vendor_chain_active or self._pipeline_active
        if not running and not chained:
            self.log("[INFO] No running task to kill.")
            return
        self._kill_count += 1           # every chain started before this now knows it was cancelled
        for w in running:
            try:
                w.terminate_now()
                self.log(f"⛔ {w.tag or 'Task'} terminated by user.")
            except Exception as e:
                self.log(f"[WARN] Could not terminate {w.tag or 'the task'}: {e}")
        self.running.pm_to_wrg = None
        self.running.interactive = None
        self._clear_pending_review()
        self._set_verify_enabled(False)
        self._set_finalize_enabled(False)
        if chained:
            self.log("◆ Cancelled after manual kill — no further steps will run.")
        self._vendor_chain_active = False
        self.pipeline_active = False    # (the setter refreshes the Run Options lock)

    # --- App self-updater ---
    def update_app(self):
        if not _UPDATER_AVAILABLE:
            self.log("[ERROR] app_updater.py is missing from the app folder.")
            return
        if self._busy_reason():
            # Any running script counts, not only a pipeline: the updater
            # replaces the script files themselves.
            self.log(f"[INFO] Cannot update now: {self._busy_reason()}.")
            QtWidgets.QMessageBox.warning(
                self, "Update Blocked",
                "Please wait for the current task to finish before updating."
            )
            return

        # Guard: the updater compares file hashes, not versions.  Scripts on this
        # PC that are NEWER than the published ones (installed by hand, not yet
        # pushed) would be replaced by the older published copies.
        marker = os.path.join(APP_DIR, UNPUBLISHED_MARKER)
        if os.path.isfile(marker):
            try:
                with open(marker, "r", encoding="utf-8") as f:
                    note = f.read().strip()
            except Exception:
                note = ""
            ans = QtWidgets.QMessageBox.warning(
                self, "Newer scripts on this PC",
                "This PC is running script versions that have NOT been published yet.\n\n"
                "Updating now would replace them with the older published versions.\n\n"
                + (note + "\n\n" if note else "")
                + "Update anyway?",
                QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No,
                QtWidgets.QMessageBox.No)
            if ans != QtWidgets.QMessageBox.Yes:
                self.log("[INFO] Update cancelled — this PC has newer, unpublished scripts.")
                return

        self.btn_update_app.setEnabled(False)
        self.log("─" * 40)
        self.log("🔄 Starting app update…")

        # Wire up both signals so the background thread can safely
        # write to the log and return its result to the main thread.
        # Qt.QueuedConnection ensures delivery happens on the main thread.
        self._update_log.connect(self.log, QtCore.Qt.QueuedConnection)
        self._update_done.connect(self._on_update_done, QtCore.Qt.QueuedConnection)

        def _do_update():
            result = _app_updater.check_and_update(
                manifest_url=MANIFEST_URL,
                app_dir=APP_DIR,
                log=self._update_log.emit,   # emit through signal, never touch widgets directly
            )
            self._update_done.emit(result)

        threading.Thread(target=_do_update, daemon=True).start()

    def _on_update_done(self, result: dict):
        """Called on the main thread once the background worker finishes."""
        # Disconnect both signals so they don't accumulate if Update is pressed again
        try:
            self._update_log.disconnect(self.log)
        except RuntimeError:
            pass
        try:
            self._update_done.disconnect(self._on_update_done)
        except RuntimeError:
            pass

        self.btn_update_app.setEnabled(True)

        if result.get("error"):
            QtWidgets.QMessageBox.critical(
                self, "Update Error",
                f"Could not reach update server:\n\n{result['error']}"
            )
            return

        updated = result.get("updated", [])
        added   = result.get("added", [])
        failed  = result.get("failed", [])
        version = result.get("version", "?")

        if not updated and not added:
            QtWidgets.QMessageBox.information(
                self, "Already Up-To-Date",
                f"TSG Automate is already up-to-date.\n(Manifest v{version})"
            )
            return

        total = len(updated) + len(added)
        msg = f"{total} file(s) updated/added successfully."
        if failed:
            msg += f"\n\n⚠ {len(failed)} file(s) failed — check the log."

        if result.get("main_app_updated"):
            msg += "\n\nThe main application file was updated.\nRestart now to apply changes?"
            reply = QtWidgets.QMessageBox.question(
                self, "Restart Required", msg,
                QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No,
            )
            if reply == QtWidgets.QMessageBox.Yes:
                self.log("♻ Restarting…")
                QtCore.QTimer.singleShot(
                    300,
                    lambda: (
                        subprocess.Popen([PYTHON_EXE, os.path.join(APP_DIR, "tsg_automate_app.py")]),
                        QtWidgets.QApplication.quit(),
                    )
                )
        else:
            QtWidgets.QMessageBox.information(self, "Update Complete", msg)

    # --- Path helpers (per-profile) ---
    def current_workspace(self) -> str:
        name = self.profile_combo.currentText().strip()
        data = self.profiles.get(name, {}) if hasattr(self, 'profiles') else {}
        ws = native_path((data.get("workspace_dir") or APP_DIR).strip())
        return os.path.abspath(ws)

    def paths(self) -> dict:
        ws = self.current_workspace()
        return {
            "ws": ws,
            "pdfs": os.path.join(ws, "pdfs"),
            "pm_done": os.path.join(ws, "PM_Done.txt"),
            "processed": os.path.join(ws, "Processed_orders.xlsx"),
            "skipped": os.path.join(ws, "skipped_orders.xlsx"),
            "pmnum": os.path.join(ws, "PMNum.xlsx"),
            "scripts": {
                "PDFExtract.py": os.path.join(ws, "PDFExtract.py"),
                "BroberryShop.py": os.path.join(ws, "BroberryShop.py"),
                "ShoptoPM.py": os.path.join(ws, "ShoptoPM.py"),
                "Add_PM_Nums.py": os.path.join(ws, "Add_PM_Nums.py"),
                "PMtoWRG.py": os.path.join(ws, "PMtoWRG.py"),
                "PMtoARIAT.py": os.path.join(ws, "PMtoARIAT.py"),
                "PMtoPropper.py": os.path.join(ws, "PMtoPropper.py"),
                "GetOrderId.py": os.path.join(ws, "GetOrderId.py"),
                "VerifyOrders.py": os.path.join(ws, "VerifyOrders.py"),
                "CheckPMNumbers.py": os.path.join(ws, "CheckPMNumbers.py"),
                "BroberryShop_Backorders.py": os.path.join(ws, "BroberryShop_Backorders.py"),
                "generate_manifest.py": os.path.join(ws, "generate_manifest.py"),
            }
        }

    def refresh_paths_and_ui(self):
        p = self.paths()
        os.makedirs(p["pdfs"], exist_ok=True)
        self.drop.setTargetDir(native_path(p["pdfs"]))   # title text shows backslashes
        if hasattr(self, "browser_mode_combo"):
            self._load_run_options()
        self.log(f"📁 Workspace: {native_path(p['ws'])}")
        self._mention_lost_output(p["ws"])
        self._mention_batch_status(p["ws"])

    def _batch_status(self, ws: str) -> dict:
        """Where the batch in the sheet stands — read from the sheet and the
        placed-orders record, never from memory, so it is right after a crash:
        {'total', 'no_pm', 'placed', 'to_place', 'needs_check', 'line', 'next'}.
        None when there is no batch (or nothing can be said about it)."""
        if _runlog is None:
            return None
        try:
            rows = _runlog.batch_rows(ws)
        except Exception:
            return None
        if not rows:
            return None
        no_pm = [r for r in rows if not r["po"]]
        placed = [r for r in rows if r["done"]]
        check = [r for r in rows if r["po"] and not r["done"]
                 and any(s in ("submitting", "unconfirmed") for s in r["vendors"].values())]
        to_place = len(rows) - len(placed) - len(no_pm)
        total = len(rows)
        if len(placed) == total:
            line, nxt = f"all {total} order(s) are placed with their vendors.", ""
        elif len(no_pm) == total:
            line = f"{total} order(s), none has a PM number yet."
            nxt = "'Enter PM Numbers' (Individual Steps), then 'Place Orders with Vendors'"
        else:
            parts = [f"{len(placed)} placed"]
            if to_place:
                parts.append(f"{to_place} still to place" + (f" ({len(check)} of them NEED A CHECK)" if check else ""))
            if no_pm:
                parts.append(f"{len(no_pm)} without a PM number")
            line = f"{total} order(s) — " + ", ".join(parts) + "."
            nxt = ("'Enter PM Numbers' (Individual Steps), then 'Place Orders with Vendors'" if no_pm
                   else "'Place Orders with Vendors' — orders that are already placed are skipped")
        return {"total": total, "no_pm": len(no_pm), "placed": len(placed), "to_place": to_place,
                "needs_check": len(check), "line": line, "next": nxt}

    def _mention_batch_status(self, ws: str) -> None:
        """Say where the current batch stands when the app opens.  After a
        crash, a restart or a weekend nobody remembers which step was last —
        and the answer is on disk."""
        st = self._batch_status(ws)
        if not st:
            try:
                damaged = (_runlog is not None and hasattr(_runlog, "workbook_state")
                           and _runlog.workbook_state(ws) == "damaged")
            except Exception:
                damaged = False
            if damaged:
                self.log("[WARN] Processed_orders.xlsx is damaged and cannot be opened. Nothing is lost for orders "
                         "that were placed; the next step you start offers to put its last good copy back.")
            return
        self.log(("✅ " if st["placed"] == st["total"] else "📋 ") + "Batch in the sheet: " + st["line"])
        if st["next"]:
            self.log(f"   To carry on: {st['next']}.")
        if st["placed"] < st["total"]:
            new_pdfs = self._pdf_folder_view(ws)["new_pdfs"]
            if new_pdfs:
                self.log(f"📥 The PDF folder also holds {len(new_pdfs)} PDF(s) that are not in the sheet yet. "
                         "To add them: 'Run to PM', then 'New batch from the PDF folder' — the orders above "
                         "stay in the sheet with their PM numbers.")

    def _mention_lost_output(self, ws: str) -> None:
        """A script that outlived the app (the app was closed, or crashed,
        while it ran) wrote what it did from then on to a file in the
        workspace.  Say so — nobody would look for that file otherwise."""
        path = os.path.join(ws, LOST_OUTPUT_NAME)
        try:
            stamp = os.path.getmtime(path)
        except OSError:
            return
        if time.time() - stamp > LOST_OUTPUT_MENTION_DAYS * 86400:
            return
        when = time.strftime("%Y-%m-%d %H:%M", time.localtime(stamp))
        self.log(f"[WARN] A script was still running when the app was closed ({when}). What it did after "
                 f"that is in {LOST_OUTPUT_NAME} in the workspace folder. Orders it placed are recorded "
                 "and will not be placed again.")

    # --- Logging helpers ---
    def log(self, msg: str):
        self.log_box.appendPlainText(msg)
        self.log_box.verticalScrollBar().setValue(self.log_box.verticalScrollBar().maximum())
        # The console copy is a convenience; without a console (or with one
        # that has gone away) it must never get in the way of the app.
        try:
            print(msg)
        except UnicodeEncodeError:
            try:
                print(msg.encode("ascii", "replace").decode("ascii"))
            except Exception:
                pass
        except Exception:
            pass

    # --- File ops ---
    def open_pdfs_folder(self):
        try:
            os.startfile(self.paths()["pdfs"])
        except Exception as e:
            self.log(f"[ERROR] Cannot open folder: {e}")

    def open_processed_orders(self):
        xlsx = self.paths()["processed"]
        if os.path.isfile(xlsx):
            try:
                os.startfile(xlsx)
            except Exception as e:
                self.log(f"[ERROR] Cannot open Processed_orders.xlsx: {e}")
        else:
            self.log(f"[ERROR] Not found: {xlsx}")

    def open_skipped_orders(self):
        xlsx = self.paths()["skipped"]
        if os.path.isfile(xlsx):
            try:
                os.startfile(xlsx)
            except Exception as e:
                self.log(f"[ERROR] Cannot open skipped_orders.xlsx: {e}")
        else:
            self.log("[INFO] No skipped_orders.xlsx found — no orders were skipped this run.")

    # --- Profiles ---
    def manage_profiles(self):
        dlg = ManageProfilesDialog(self.profiles, self, on_generate_manifest=self.run_generate_manifest)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            cur = self.profile_combo.currentText()
            self.profiles = load_profiles()
            self.profile_combo.blockSignals(True)
            self.profile_combo.clear()
            self.profile_combo.addItems(sorted(self.profiles.keys()))
            if cur in self.profiles:
                idx = self.profile_combo.findText(cur)
                self.profile_combo.setCurrentIndex(idx)
            self.profile_combo.blockSignals(False)
            self.log("✅ Profiles updated.")
            self.refresh_paths_and_ui()

    def profile_env(self) -> dict:
        name = self.profile_combo.currentText().strip() if hasattr(self, 'profile_combo') else ''
        data = self.profiles.get(name, {}) if hasattr(self, 'profiles') else {}
        env = {}
        if data.get('admin_email') and data.get('admin_password'):
            env['BROBERRY_ADMIN_EMAIL'] = data['admin_email']
            env['BROBERRY_ADMIN_PASSWORD'] = data['admin_password']
        if data.get('initials'):
            env['ORDER_USER_INITIALS'] = data['initials']
        if data.get('wrg_email') and data.get('wrg_password'):
            env['WRANGLER_EMAIL']    = data['wrg_email']
            env['WRANGLER_PASSWORD'] = data['wrg_password']
        if data.get('ariat_email') and data.get('ariat_password'):
            env['ARIAT_USERNAME'] = data['ariat_email']
            env['ARIAT_PASSWORD'] = data['ariat_password']
        if data.get('propper_email') and data.get('propper_password'):
            env['PROPPER_USERNAME'] = data['propper_email']
            env['PROPPER_PASSWORD'] = data['propper_password']
        env['TSG_WORKSPACE_DIR'] = native_path(self.current_workspace())
        dl = (data.get('download_dir') or "").strip()
        if dl:
            dl = native_path(dl)
            os.makedirs(dl, exist_ok=True)
            env['TSG_DOWNLOAD_DIR'] = dl

        # Run options (see the Run Options box in the sidebar)
        mode = self.browser_mode_combo.currentData() if hasattr(self, 'browser_mode_combo') else None
        env['TSG_BROWSER_MODE'] = mode or "visible"
        env['TSG_AUTO_SUBMIT'] = "1" if (hasattr(self, 'chk_auto_submit')
                                         and self.chk_auto_submit.isChecked()) else "0"
        env['TSG_DRY_RUN'] = "1" if (hasattr(self, 'chk_dry_run')
                                     and self.chk_dry_run.isChecked()) else "0"
        # This app names the PO on every review answer ('submit <po>'), so the
        # scripts may ignore an untagged Enter at a review prompt — that is what
        # a late "Verification Complete" click sends (see tsg_common.ask_review).
        env['TSG_APP_PROTOCOL'] = "2"

        # The customer-approved back orders (Back Orders window).  The shop
        # places these POs even with lines on back order, and Ariat's
        # availability popup is accepted for them (still reviewed by a person);
        # every other back order is skipped / held as before.
        if _backorders is not None:
            try:
                ws = self.current_workspace()
                approved = _backorders.approved_pos(ws)
                allowed = _backorders.ariat_allow_pos(ws)
                if approved:
                    env['TSG_SHOP_BACKORDER_POS'] = ",".join(approved)
                if allowed:
                    env['TSG_ARIAT_ALLOW_BACKORDER'] = ",".join(allowed)
            except Exception:
                pass

        return env

    # --- Process execution helpers ---
    # --- Orders whose submit was never confirmed ("NEEDS CHECK") -------------
    _VENDOR_OF_SCRIPT = {"PMtoWRG.py": "wrangler", "PMtoARIAT.py": "ariat", "PMtoPropper.py": "propper"}

    def _ask_unconfirmed(self, vendor: str, row: dict, entry: dict):
        """Ask what really happened to one unconfirmed order.
        Returns ('placed', order_number) | ('retry', '') | ('later', '')."""
        name = vendor.title()
        box = QtWidgets.QMessageBox(self)
        box.setIcon(QtWidgets.QMessageBox.Question)
        box.setWindowTitle(f"{name} order needs a check")
        box.setText(
            f"PO {row['po']} (client PO {row['client_po']}) was sent to {name} on "
            f"{entry.get('when', '?')}, but no confirmation was seen.\n\n"
            + (f"{entry.get('note')}\n\n" if entry.get("note") else "")
            + f"Look for this PO on {name}'s site, or for its confirmation e-mail.\n\n"
            "Was the order placed?")
        yes = box.addButton("Yes, it was placed", QtWidgets.QMessageBox.YesRole)
        no = box.addButton("No, place it again", QtWidgets.QMessageBox.DestructiveRole)
        later = box.addButton("Decide later", QtWidgets.QMessageBox.RejectRole)
        box.setDefaultButton(later)
        box.exec()
        clicked = box.clickedButton()
        if clicked is yes:
            oid, ok = QtWidgets.QInputDialog.getText(
                self, f"{name} order number",
                f"{name} order number for PO {row['po']} (leave empty and click OK if you do not have it):")
            if not ok:
                # Cancel / Esc on the number box is not "yes, placed, no number".
                return ("later", "")
            return ("placed", (oid or "").strip())
        if clicked is no:
            return ("retry", "")
        return ("later", "")

    def _settle_unconfirmed(self, vendor: str) -> None:
        """Before a vendor run: settle orders whose submit was never confirmed.
        The scripts never place those again on their own (that is how double
        orders are avoided), so a person has to say what really happened."""
        if _runlog is None:
            return
        p = self.paths()
        try:
            rows = _runlog.batch_rows(p["ws"])
        except Exception as e:
            self.log(f"[WARN] Could not check for unconfirmed orders: {e}")
            return
        asked = set()
        for row in rows:
            if row["vendors"].get(vendor, "") not in (_runlog.STATUS_SUBMITTING, _runlog.STATUS_UNCONFIRMED):
                continue
            po = row["po"]
            if po in asked:             # the same PO on two rows: one question
                continue
            asked.add(po)
            try:
                entry = _runlog.already_placed(p["ws"], po, vendor) or {}
            except Exception as e:
                self.log(f"[WARN] Could not read the record for PO {po}: {e}")
                return
            QtWidgets.QApplication.alert(self, 0)       # the question may be behind other windows
            answer, oid = self._ask_unconfirmed(vendor, row, entry)
            if answer == "placed":
                if not _runlog.record_placed(p["ws"], po, vendor, oid):
                    self.log(f"[ERROR] PO {po}: could NOT be recorded as placed (see the warning above). "
                             "It stays marked NEEDS CHECK and is skipped on this run.")
                    continue
                self.log(f"✔ PO {po}: recorded as placed with {vendor.title()}"
                         + (f" (order {oid})." if oid else " (no order number given)."))
                if oid:
                    try:
                        from openpyxl import load_workbook
                        wb = load_workbook(p["processed"])
                        cell = wb.active.cell(row=row["row"], column=13)
                        existing = str(cell.value).strip() if cell.value is not None else ""
                        if oid not in existing:
                            cell.value = f"{existing}, {oid}" if existing else oid
                            if hasattr(_runlog, "save_workbook"):
                                _runlog.save_workbook(wb, p["processed"])   # whole file or nothing
                            else:
                                wb.save(p["processed"])
                    except Exception as e:
                        self.log(f"[WARN] Could not write the order number to column M ({e}) — add it by hand.")
            elif answer == "retry":
                if _runlog.clear_entry(p["ws"], po, vendor):
                    self.log(f"↺ PO {po}: cleared — {vendor.title()} will place it on this run.")
                else:
                    self.log(f"[ERROR] PO {po}: the NEEDS CHECK mark could not be removed (see the warning "
                             "above) — it is skipped on this run.")
            else:
                self.log(f"… PO {po}: still marked NEEDS CHECK — it is skipped until you decide.")

    # --- The same customer PO a second time ("HELD") ---------------------------
    def _ask_repeat(self, vendor: str, cand: dict) -> str:
        """One order whose customer PO is already with the vendor under another
        column-G text.  Returns 'same', 'new' or 'later'."""
        name = vendor.title()
        earlier = cand.get("earlier") or {}
        box = QtWidgets.QMessageBox(self)
        box.setIcon(QtWidgets.QMessageBox.Warning)
        box.setWindowTitle(f"{name}: this customer PO was ordered before")
        box.setText(
            f"PO {cand['po']} (customer PO {cand['client_po']}) is not recorded as placed — but customer PO "
            f"{cand['client_po']} was already sent to {name} on {earlier.get('when', '?')} as PO "
            f"{cand['earlier_po']}"
            + (f" (order {earlier.get('order_id')})" if earlier.get("order_id") else "") + ".\n\n"
            "• Same order — only the PM number in column G changed. It will NOT be placed again.\n"
            "• New order — the customer ordered again under the same PO number. It WILL be placed.\n"
            "• Decide later — it is left out of this run.")
        same = box.addButton("Same order — do not place", QtWidgets.QMessageBox.AcceptRole)
        new = box.addButton("New order — place it", QtWidgets.QMessageBox.DestructiveRole)
        later = box.addButton("Decide later", QtWidgets.QMessageBox.RejectRole)
        box.setDefaultButton(later)
        box.exec()
        clicked = box.clickedButton()
        if clicked is same:
            return "same"
        if clicked is new:
            sure = QtWidgets.QMessageBox.warning(
                self, f"Place a second {name} order?",
                f"This sends a SECOND order for customer PO {cand['client_po']} to {name} "
                f"(the first one went out as PO {cand['earlier_po']}).\n\nPlace it?",
                QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No, QtWidgets.QMessageBox.No)
            return "new" if sure == QtWidgets.QMessageBox.Yes else "later"
        return "later"

    def _settle_repeats(self, vendor: str) -> None:
        """Before a vendor run: orders the script would HOLD because their
        customer PO is already with this vendor under another column-G text
        (column G retyped after placing, or the same PDF processed again).
        The script never places those on a guess; a person says which it is."""
        if _runlog is None or not hasattr(_runlog, "repeat_candidates"):
            return
        ws = self.paths()["ws"]
        try:
            cands = _runlog.repeat_candidates(ws, vendor)
        except Exception as e:
            self.log(f"[WARN] Could not check for customer POs that were ordered before: {e}")
            return
        asked = set()
        for cand in cands:
            po = cand["po"]
            if po in asked:             # the same PO on two rows: one question
                continue
            asked.add(po)
            QtWidgets.QApplication.alert(self, 0)
            answer = self._ask_repeat(vendor, cand)
            if answer == "same":
                try:
                    _runlog.rekey_po(ws, cand["earlier_po"], po)
                except Exception as e:
                    self.log(f"[ERROR] PO {po}: could not be recorded as the same order ({e}) — "
                             "it is held on this run.")
                    continue
                self.log(f"✔ PO {po}: recorded as the same order as {cand['earlier_po']} — "
                         "it will not be placed again.")
            elif answer == "new":
                if _runlog.allow_repeat(ws, po, vendor,
                                        f"confirmed in the app as a separate order from {cand['earlier_po']}"):
                    self.log(f"↺ PO {po}: confirmed as a NEW order — {vendor.title()} will place it on this run.")
                else:
                    self.log(f"[ERROR] PO {po}: the decision could not be saved (see the warning above) — "
                             "it is held on this run.")
            else:
                self.log(f"… PO {po}: HELD — customer PO {cand['client_po']} is already with "
                         f"{vendor.title()} as {cand['earlier_po']}. It is left out until you decide.")

    # Scripts that read or write the placed-orders record: the record is
    # checked (and, if need be, restored from its backup copy) before they start.
    _USES_PLACED_RECORD = {"PMtoWRG.py", "PMtoARIAT.py", "PMtoPropper.py", "GetOrderId.py",
                           "VerifyOrders.py", "Add_PM_Nums.py"}

    def run_script(self, script_name: str, stdin_pipe: bool=False, label: str | None=None,
                   extra_args: list[str] | None = None, env_overrides: dict | None = None,
                   alongside: bool = False):
        """Start one script.  Returns its worker, or None when it was not started.

        One script at a time: a second start is refused while another script
        is running.  alongside=True is the one exception — the CSV rebuild that
        a paused vendor script is waiting for.
        env_overrides: the profile/run-option variables captured when a chain
        started, so every step of the chain runs with the same ones."""
        tag = label or os.path.basename(script_name)
        if extra_args:
            tag = f"{tag} {' '.join(extra_args)}"
        if getattr(self, "_closing", False):
            return None                 # the window is closing: start nothing
        running = self._running_workers()
        if running and (not alongside or any(w.script == script_name for w in running)):
            self.log(f"[INFO] {tag} was not started: {running[0].tag or 'another script'} is still running. "
                     "Wait for it to finish, or use Kill Current Task ⛔.")
            return None
        p = self.paths()
        if not self._sheet_free():
            self.log(f"[INFO] {tag} was not started.")
            return None
        script_path = p["scripts"].get(script_name, script_name)
        if not os.path.isfile(script_path):
            self.log(f"[ERROR] Script not found: {script_path}")
            return None
        if script_name in self._USES_PLACED_RECORD and not self._ledger_ready():
            self.log(f"[INFO] {tag} was not started.")
            return None
        if script_name in self._USES_WORKBOOK and not self._workbook_ready():
            self.log(f"[INFO] {tag} was not started.")
            return None
        if script_name in self._VENDOR_OF_SCRIPT:
            self._settle_unconfirmed(self._VENDOR_OF_SCRIPT[script_name])
            self._settle_repeats(self._VENDOR_OF_SCRIPT[script_name])
        self.log(f"▶︎ Running {tag}…")
        env = os.environ.copy()
        env.update(env_overrides if env_overrides is not None else self.profile_env())
        cmd = [PYTHON_EXE, script_path] + list(extra_args or [])
        worker = ProcWorker(cmd, cwd=p["ws"], stdin_pipe=stdin_pipe, env=env)
        worker.tag = tag
        worker.script = script_name
        worker.line.connect(self.log)
        # Bound-method connection → queued onto the GUI thread; the slot uses
        # self.sender() to reply to the right worker's stdin.
        worker.line.connect(self._on_script_prompt_line)
        def _done(rc):
            self.log(f"◆ {tag} exited with code {rc}")
            self._clear_pending_review(worker)
            if worker is self.running.pm_to_wrg:
                self.running.pm_to_wrg = None
            if worker is self.running.interactive:
                self.running.interactive = None
                self._set_verify_enabled(False)
            try:
                self.active_workers.remove(worker)
            except ValueError:
                pass
            self._refresh_busy_ui()
        worker.finished.connect(_done)
        self.active_workers.append(worker)
        worker.start()
        self._refresh_busy_ui()
        return worker

    # --- PAD flow → wait on PM_Done.txt → Add_PM_Nums.py ---
    def run_pad_flow_sequence(self, on_complete=None):
        p = self.paths()
        if not self._sheet_free():
            if on_complete:
                on_complete(1)
            return
        baseline = file_signature(p["pm_done"])
        self.log(f"⌛ Waiting for PM update signal: {p['pm_done']}")

        started = False
        for exe in PAD_EXE_CANDIDATES:
            if os.path.isfile(exe):
                try:
                    subprocess.Popen([exe, FLOW_URL], env={**os.environ, **self.profile_env()})
                    started = True
                    break
                except Exception as e:
                    self.log(f"[WARN] PAD console host failed: {e}")
        if not started:
            try:
                subprocess.Popen(["cmd", "/c", "start", "", FLOW_URL], close_fds=True)
                started = True
            except Exception as e:
                self.log(f"[ERROR] Could not start PAD flow: {e}")
                if on_complete:
                    on_complete(1)
                return
        self.log("…Place in PM launched.")

        # Polled from a timer on the GUI thread.  (It used to be a background
        # thread that wrote to the log and started the next script itself —
        # Qt objects must only be touched from the GUI thread — and "Kill
        # Current Task" could not stop it.)
        start = time.time()
        kills = self._kill_count
        timer = QtCore.QTimer(self)
        timer.setInterval(int(PM_DONE_POLL_SECS * 1000))

        def _poll():
            if self._cancelled_since(kills):
                timer.stop()
                self.log("[INFO] Stopped waiting for PM_Done.txt (cancelled).")
                if on_complete:
                    on_complete(1)
                return
            cur = file_signature(p["pm_done"])
            changed = (baseline is None and cur is not None) or (baseline is not None and cur != baseline)
            if not changed:
                if time.time() - start > PM_DONE_TIMEOUT_SECS:
                    timer.stop()
                    self.log("[ERROR] Timed out waiting for PM_Done.txt to update.")
                    if on_complete:
                        on_complete(1)
                return
            timer.stop()
            self.log("✅ Detected PM_Done.txt update.")
            self.log("▶︎ Running Add_PM_Nums.py…")
            worker = self.run_script("Add_PM_Nums.py", label='Add_PM_Nums.py')
            if worker:
                def _after_merge(rc):
                    if on_complete:
                        on_complete(rc)
                worker.finished.connect(_after_merge)
            elif on_complete:
                on_complete(1)

        timer.timeout.connect(_poll)
        timer.start()

    # --- Extract PDF (standalone button) ---
    def run_extract_pdf(self):
        """Regenerate pdfs/*.csv from the PDFs in the pdfs folder.

        Deliberately does NOT clear Processed_orders.xlsx: PDFExtract.py only
        writes CSVs, and keeping the workbook intact makes this button safe
        for regenerating a missing address CSV mid-run (PM numbers in column
        G survive). The full pipelines (Run to PM / Run All Steps) still
        clear the workbook at their own start.
        """
        # May run next to a paused VENDOR script (that is what it is for) — but
        # not next to a step that is reading or writing those same CSVs.
        others = [w for w in self._running_workers() if w.script not in self._VENDOR_OF_SCRIPT]
        if others or (self._pipeline_active and not self._vendor_chain_active):
            self.log(f"[INFO] Extract From PDF was not started: "
                     f"{others[0].tag if others else 'a pipeline'} is still running.")
            return
        self.run_script("PDFExtract.py", alongside=True)

    def run_download_xml(self):
        """'Download XML' on its own.  The step rebuilds Processed_orders.xlsx
        from the CSVs in the PDF folder, so ask first when the sheet already
        holds orders (in the pipelines it has just been reset)."""
        if self._refuse_if_busy("Download XML"):
            return None
        if not self._sheet_free():
            return None
        ws = self.paths()["ws"]
        rows = _runlog.workbook_order_rows(ws) if _runlog is not None else -1
        if rows != 0:
            holds = (f"The sheet currently holds {rows} order row(s)." if rows > 0
                     else "The current sheet cannot be read, so it is not known what it holds.")
            dropped = []
            if rows > 0 and _runlog is not None:
                try:        # this step reads the CSVs only: a PDF without its CSV does not count
                    dropped = [(r["po"] or r["client_po"]) for r in _runlog.batch_rows(ws) if not r["done"]
                               and not os.path.isfile(os.path.join(self.paths()["pdfs"], f"{r['client_po']}.csv"))]
                except Exception:
                    dropped = []
            lost = (f"   ⚠ {len(dropped)} of those are NOT placed yet: {', '.join(dropped[:6])}"
                    f"{' …' if len(dropped) > 6 else ''}\n" if dropped else "")
            reply = QtWidgets.QMessageBox.question(
                self, "Rebuild Processed_orders.xlsx?",
                "Download XML rebuilds Processed_orders.xlsx from the CSV files in the PDF folder.\n\n"
                f"{holds}\n\n"
                "• A copy of the current sheet is kept in the archive folder.\n"
                "• PM numbers and vendor order numbers are carried over for every order whose CSV is "
                "still in the PDF folder. An order that already has its PM number is not downloaded for "
                "PM a second time.\n"
                f"• Orders whose CSV is no longer there will NOT be in the rebuilt sheet.\n{lost}\n"
                "Rebuild it now?",
                QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No, QtWidgets.QMessageBox.No)
            if reply != QtWidgets.QMessageBox.Yes:
                self.log("[INFO] Download XML cancelled — the sheet was left as it is.")
                return None
        return self.run_script("ShoptoPM.py")

    # --- One vendor from its own button ---
    def _run_one_vendor(self, what: str, script: str, attr: str, hint: str):
        """Start one vendor script from its own button — behind the same
        PM-number check as 'Place Orders with Vendors'.  (These buttons used to
        go straight to the vendor: the one way an order could still leave under
        a PM number the Broberry admin does not show for it.)

        Returns the worker when the script started right away; None when it was
        not started, or starts only after the check has run."""
        if self._refuse_if_busy(what):
            return None
        if not self._sheet_free():          # one question, before the check reads the sheet
            return None
        env = self.profile_env()            # fixed now, like the chain does
        kills = self._kill_count
        started = []

        def go():
            worker = self.run_script(script, stdin_pipe=True, label=script, env_overrides=env)
            if worker is not None:
                setattr(self.running, attr, worker)
                self.running.interactive = worker
                self._set_verify_enabled(True)
                self.log(hint)
            started.append(worker)

        if env.get("TSG_DRY_RUN") == "1":
            go()                            # a test run sends nothing
        else:
            self._pm_check_gate(env, proceed=go, stop=lambda: None,
                                cancelled=lambda: self._cancelled_since(kills))
        return started[0] if started else None

    def run_pm_to_wrg(self):
        return self._run_one_vendor(
            "Place with Wrangler", "PMtoWRG.py", "pm_to_wrg",
            "🧩 Complete Wrangler login verification in the browser, then press “Verification Complete ✅”.")

    def run_pm_to_ariat(self):
        return self._run_one_vendor(
            "Place with Ariat", "PMtoARIAT.py", "pm_to_ariat",
            '👢 Ariat running — each order stops for your review; "Finalize With Vendor" lights up '
            'when one is ready.')

    def finalize_vendor_order(self):
        """Confirm the order a vendor script is holding for review.

        When the script announced which PO it is holding ([REVIEW_READY]), the
        reply names that PO — it cannot release any other order.  A click with
        nothing waiting is discarded by the script, so an early or double
        click can no longer submit the NEXT order unreviewed."""
        # No fallback to a plain Enter when nothing is waiting for review: the
        # scripts announce every review ([REVIEW_READY]), and a bare Enter sent
        # "just in case" answered whatever else the script was asking — e.g. a
        # "confirm you are human" pause — as if it had been dealt with.
        pr = getattr(self, "pending_review", None)
        if self._answer_review("submit"):
            self.log(f"🚀 Submitting PO {pr['po']}…")


    def run_pm_to_propper(self):
        return self._run_one_vendor(
            "Place with Propper", "PMtoPropper.py", "pm_to_propper",
            '🪖 Propper running — each order stops for your review; "Finalize With Vendor" lights up '
            'when one is ready.')

    def run_orders_with_vendor(self, on_complete=None):
        """
        Reads Processed_orders.xlsx and routes orders based on Column K (vendor).
        - Wrangler rows  -> PMtoWRG.py
        - Ariat/Carhartt -> PMtoARIAT.py
        - Propper        -> PMtoPropper.py

        Each vendor script reads the FULL Excel and self-filters by Column K,
        so we no longer overwrite the file with subsets.
        """
        if not callable(on_complete):
            # Started from its button (Qt passes the button's 'checked' flag
            # here): nothing else may be going on.
            on_complete = None
            if self._refuse_if_busy("Place Orders with Vendors"):
                return None
        elif self._running_workers() or self._vendor_chain_active:
            # Started as the last step of a pipeline: only a script that is
            # still running (or a chain already under way) stands in the way.
            self.log("[INFO] A vendor script is already running. Finish it or Kill Current Task ⛔.")
            on_complete(1)
            return None

        try:
            from openpyxl import load_workbook
        except Exception as e:
            self.log(f"[ERROR] openpyxl not installed: {e}")
            if on_complete:
                on_complete(1)
            return None

        # One question about a damaged/missing placed-orders record, up front —
        # not one per vendor.
        if not self._ledger_ready():
            if on_complete:
                on_complete(1)
            return None

        p = self.paths()
        processed_path = p["processed"]
        if not self._sheet_free():      # unsaved Excel changes: the file is not what the person sees
            if on_complete:
                on_complete(1)
            return None

        # A damaged sheet: offer its last good copy before anything else.
        if not self._workbook_ready():
            if on_complete:
                on_complete(1)
            return None

        if not os.path.isfile(processed_path):
            self.log(f"[ERROR] Missing Processed Orders.xlsx at: {processed_path}")
            if on_complete:
                on_complete(1)
            return None

        # Scan Column K to decide which vendor scripts need to run.
        has_wrg = False
        has_ariat = False
        has_propper = False
        VENDOR_COL = 11  # Column K
        try:
            wb = load_workbook(processed_path, data_only=True)
            try:
                ws = wb.active
                max_row = ws.max_row
                max_col = ws.max_column
                for r in range(2, max_row + 1) if max_col >= VENDOR_COL else ():
                    vend_val = ws.cell(row=r, column=VENDOR_COL).value
                    s = (str(vend_val) if vend_val is not None else "").strip().lower()
                    if ("wrangler" in s) or (s == "wrg") or (" wrg" in s) or ("wrg " in s):
                        has_wrg = True
                    if ("ariat" in s) or ("carhartt" in s):
                        has_ariat = True
                    if "propper" in s:
                        has_propper = True
            finally:
                wb.close()
        except Exception as e:
            # Unreadable sheet: this used to end the click with an error and
            # leave a pipeline "in progress" for good (every button refused).
            self.log(f"[ERROR] Processed_orders.xlsx cannot be read ({e}). Nothing was started.")
            if on_complete:
                on_complete(1)
            return None

        if max_col < VENDOR_COL:
            self.log("[ERROR] Processed_orders.xlsx does not have Column K (vendor).")
            if on_complete:
                on_complete(1)
            return None

        if not has_wrg and not has_ariat and not has_propper:
            self.log("[INFO] No Wrangler, Ariat, or Propper rows found in Column K. Nothing to run.")
            if on_complete:
                on_complete(0)
            return None

        # Build the list of vendor scripts to run sequentially.
        # Each script reads the full Excel and filters by its own vendor.
        steps = []
        if has_wrg:
            steps.append(("Wrangler", "PMtoWRG.py"))
        if has_ariat:
            steps.append(("Ariat", "PMtoARIAT.py"))
        if has_propper:
            steps.append(("Propper", "PMtoPropper.py"))

        # Exit code per vendor step — the purge below is gated on ALL of them
        # succeeding, so a crashed vendor's PDFs/CSVs survive for the re-run.
        step_results: dict[str, int] = {}

        # Everything the chain depends on is fixed NOW: the profile's
        # workspace and logins, browser mode, auto-submit and test run.  Each
        # script used to read them when ITS turn came, so a box ticked or a
        # profile switched while Wrangler ran changed what Propper did.
        chain_env = self.profile_env()
        dry_run = chain_env.get("TSG_DRY_RUN") == "1"
        kills = self._kill_count
        self._vendor_chain_active = True
        self._refresh_busy_ui()

        def _end_chain(rc: int):
            self._vendor_chain_active = False
            self._refresh_busy_ui()
            if on_complete:
                on_complete(rc)

        def _stop_if_cancelled(not_started: str = "") -> bool:
            """True when "Kill Current Task" was used since the chain began.
            The chain ends here: nothing further is started and nothing is
            archived (files of unfinished orders stay where they are)."""
            if not self._cancelled_since(kills):
                return False
            self.log("⛔ Place Orders with Vendors was cancelled"
                     + (f" — NOT started: {not_started}." if not_started else "."))
            self.log("   Orders already placed are recorded; run it again to continue with the rest.")
            _end_chain(1)
            return True

        def _purge_if_all_clean(extra_reason: str = ""):
            """Name kept, behaviour changed: nothing is deleted any more.

            Orders whose EVERY vendor is confirmed in the placement ledger
            get their PDF/CSV moved to the archive; anything unfinished
            stays put.  Decided per order from the ledger — not from script
            exit codes, which were 0 even when an order had been skipped."""
            failed = [name for name, rc in step_results.items() if rc != 0]
            if failed or extra_reason:
                why = ", ".join(failed) if failed else extra_reason
                self.log(f"[WARN] {why} did not finish cleanly — see its summary above.")
            if dry_run:
                self.log("🧪 Test run — nothing was placed, so no files were archived.")
                return
            self._archive_completed_orders()

        def run_get_order_ids_then_finish():
            """After all vendor scripts finish, run GetOrderId (Wrangler-only
            lookup — skipped when no Wrangler orders were placed), then purge
            old files ONLY if every vendor step exited cleanly."""
            def _wrap_up(extra_reason: str = ""):
                # Last of all: the vendors' own acknowledgment e-mails, THEN the
                # archive step (the check can complete the record first).
                def _finish():
                    if _stop_if_cancelled():
                        return
                    _purge_if_all_clean(extra_reason=extra_reason)
                    self.log("◆ Place Orders with Vendor complete.")
                    _end_chain(0)
                if _stop_if_cancelled("the vendor e-mail check"):
                    return
                if dry_run:
                    _finish()
                else:
                    self.run_verify_orders(on_done=_finish, env_overrides=chain_env)

            if not has_wrg:
                self.log("[INFO] No Wrangler orders in this batch — skipping Get Order IDs.")
                _wrap_up()
                return
            if dry_run:
                self.log("🧪 Test run — nothing was sent to Wrangler, so there are no Order IDs to fetch.")
                _wrap_up()
                return

            self.log("▶ Starting Get Order IDs…")
            worker = self.run_script("GetOrderId.py", stdin_pipe=True, label="GetOrderId.py",
                                     env_overrides=chain_env)
            if worker is None:
                self.log("[ERROR] GetOrderId.py did not start.")
                _purge_if_all_clean(extra_reason="GetOrderId.py (did not start)")
                _end_chain(1)
                return
            self.running.interactive = worker
            self._set_verify_enabled(True)

            def _after_ids(rc):
                self.running.interactive = None
                self._set_verify_enabled(False)
                if _stop_if_cancelled("the vendor e-mail check"):
                    return
                if rc == 0:
                    self.log("◆ Get Order IDs completed successfully.")
                else:
                    self.log(f"◆ Get Order IDs exited with code {rc}")
                _wrap_up(extra_reason="" if rc == 0 else "GetOrderId.py")

            worker.finished.connect(_after_ids)

        def run_step(i: int):
            if _stop_if_cancelled(", ".join(name for name, _s in steps[i:])):
                return
            if i >= len(steps):
                self._set_verify_enabled(False)
                self.running.interactive = None
                run_get_order_ids_then_finish()
                return

            vendor_name, script_name = steps[i]
            self.log(f"▶ Starting {vendor_name}…")

            worker = self.run_script(script_name, stdin_pipe=True, label=f"{script_name} ({vendor_name})",
                                     env_overrides=chain_env)
            if worker is None:
                step_results[vendor_name] = 1
                if not self._ledger_usable():
                    # Not a per-vendor problem: asking again for every vendor
                    # would only repeat the same question.
                    self.log("[ERROR] The placed-orders record cannot be used — stopping here. "
                             f"NOT started: {', '.join(name for name, _s in steps[i:])}.")
                    _end_chain(1)
                    return
                self.log(f"[ERROR] {script_name} did not start. Skipping {vendor_name}.")
                run_step(i + 1)
                return

            self.running.interactive = worker
            self._set_verify_enabled(True)

            if script_name == "PMtoWRG.py":
                self.running.pm_to_wrg = worker
            elif script_name == "PMtoARIAT.py":
                self.running.pm_to_ariat = worker
            elif script_name == "PMtoPropper.py":
                self.running.pm_to_propper = worker

            def _after(rc):
                self.running.interactive = None
                self._set_verify_enabled(False)
                step_results[vendor_name] = rc
                if _stop_if_cancelled(", ".join(name for name, _s in steps[i + 1:])):
                    return
                if rc == 0:
                    self.log(f"◆ {vendor_name} finished — "
                             + ("every order passed the test run." if dry_run else "every order placed."))
                elif rc == 3:
                    self.log(f"[WARN] {vendor_name} finished, but not every order was placed — "
                             "see its summary above. Unfinished orders keep their PDFs/CSVs.")
                else:
                    self.log(f"[ERROR] {vendor_name} stopped with an error (exit code {rc}) — "
                             "its unfinished orders keep their PDFs/CSVs for a re-run.")
                run_step(i + 1)

            worker.finished.connect(_after)

        if dry_run:
            self.log("🧪 Test run — the PM numbers are not checked against the Broberry admin (nothing is sent).")
            run_step(0)
        else:
            # First of all: are the PM numbers in column G the ones the
            # Broberry admin shows for these customer POs?
            self._pm_check_gate(chain_env, proceed=lambda: run_step(0), stop=lambda: _end_chain(1),
                                cancelled=lambda: _stop_if_cancelled("the vendor orders"))
        return None

    # --- PM numbers against the Broberry admin (CheckPMNumbers.py) -------------
    def _pm_mismatches(self) -> list:
        """[(column G text, verdict)] the last PM-number check found wrong."""
        try:
            rows = _runlog.load_pm_check(self.paths()["ws"]).get("rows", {})
        except Exception:
            return []
        return [(g, v) for g, v in rows.items() if isinstance(v, dict) and v.get("status") == "mismatch"]

    def _ask_pm_mismatch(self, bad: list) -> str:
        """The check found PM numbers the admin does not confirm.
        Returns 'stop', 'others' (place the rest, these stay held) or 'all'."""
        QtWidgets.QApplication.alert(self, 0)
        shown = "\n".join(f"  • PO {g}: {v.get('detail', '')}" for g, v in bad[:10])
        more = f"\n  … and {len(bad) - 10} more (see the log)" if len(bad) > 10 else ""
        box = QtWidgets.QMessageBox(self)
        box.setIcon(QtWidgets.QMessageBox.Warning)
        box.setWindowTitle("PM numbers do not match the Broberry admin")
        box.setText(
            f"The PM number of {len(bad)} order(s) is not the one the Broberry admin shows for that "
            f"customer PO:\n\n{shown}{more}\n\n"
            "An order sent to a vendor under the wrong PM number is hard to undo.\n\n"
            "• Stop — correct the numbers with 'Enter PM Numbers', then start again.\n"
            "• Place the others — these orders are held, the rest are placed.\n"
            "• They are right — place every order as the sheet says.")
        stop = box.addButton("Stop", QtWidgets.QMessageBox.RejectRole)
        others = box.addButton("Place the others", QtWidgets.QMessageBox.AcceptRole)
        allb = box.addButton("They are right", QtWidgets.QMessageBox.DestructiveRole)
        box.setDefaultButton(stop)
        box.exec()
        clicked = box.clickedButton()
        if clicked is others:
            return "others"
        if clicked is allb:
            sure = QtWidgets.QMessageBox.warning(
                self, "Place them under these PM numbers?",
                f"{len(bad)} order(s) will go to the vendor under a PM number the Broberry admin does not "
                "show for them.\n\nPlace them anyway?",
                QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No, QtWidgets.QMessageBox.No)
            return "all" if sure == QtWidgets.QMessageBox.Yes else "stop"
        return "stop"

    def _ask_pm_check_failed(self, why: str) -> bool:
        """The check could not run.  True = go on without it."""
        QtWidgets.QApplication.alert(self, 0)
        box = QtWidgets.QMessageBox(self)
        box.setIcon(QtWidgets.QMessageBox.Warning)
        box.setWindowTitle("PM numbers could not be checked")
        box.setText(
            "The PM numbers in column G could not be compared with the Broberry admin "
            f"({why}).\n\nThe check catches PM numbers that are one order off before they reach a vendor.\n\n"
            "Place the orders without it?")
        go = box.addButton("Place without the check", QtWidgets.QMessageBox.DestructiveRole)
        stop = box.addButton("Stop", QtWidgets.QMessageBox.RejectRole)
        box.setDefaultButton(stop)
        box.exec()
        return box.clickedButton() is go

    def _pm_check_gate(self, env, proceed, stop, cancelled=None) -> None:
        """Before orders go to a vendor: compare column G's PM numbers with
        the Broberry admin.  proceed() starts the vendors, stop() ends the
        chain.  The check is skipped while the sheet is exactly the one that
        was checked last time."""
        ws = self.paths()["ws"]
        script = self.paths()["scripts"].get("CheckPMNumbers.py", "")
        if _runlog is None or not hasattr(_runlog, "pm_check_is_current") or not os.path.isfile(script):
            self.log("[INFO] CheckPMNumbers.py is not in the app folder — the PM numbers are not checked "
                     "against the Broberry admin.")
            proceed()
            return

        def decide():
            bad = self._pm_mismatches()
            if not bad:
                proceed()
                return
            choice = self._ask_pm_mismatch(bad)
            if choice == "others":
                self.log(f"[WARN] {len(bad)} order(s) whose PM number the Broberry admin does not confirm are "
                         "HELD; placing the others.")
                proceed()
            elif choice == "all":
                try:
                    n = _runlog.accept_pm_mismatches(ws, "accepted in the app")
                except Exception as e:
                    self.log(f"[ERROR] The decision could not be saved ({e}) — nothing was started.")
                    stop()
                    return
                self.log(f"[WARN] {n} PM number(s) accepted although the Broberry admin shows another number.")
                proceed()
            else:
                self.log("⏸ Stopped before any vendor order — correct the PM numbers (Enter PM Numbers), "
                         "then start again.")
                stop()

        if _runlog.pm_check_is_current(ws):
            self.log("[INFO] PM numbers: this sheet was already checked against the Broberry admin.")
            decide()
            return
        self.log("▶ Checking the PM numbers against the Broberry admin…")
        worker = self.run_script("CheckPMNumbers.py", label="CheckPMNumbers.py", env_overrides=env)
        if worker is None:
            if getattr(self, "_closing", False):
                stop()
            elif self._ask_pm_check_failed("the check did not start"):
                self.log("[WARN] Continuing WITHOUT the PM-number check.")
                proceed()
            else:
                stop()
            return

        def _after(rc):
            if cancelled is not None and cancelled():
                return
            if rc in (0, 3):
                decide()
            elif self._ask_pm_check_failed(f"it stopped with exit code {rc} — see the log"):
                self.log("[WARN] Continuing WITHOUT the PM-number check.")
                proceed()
            else:
                self.log("⏸ Stopped before any vendor order.")
                stop()

        worker.finished.connect(_after)

    def run_check_pm_numbers(self):
        """'Check PM Numbers vs Admin' on its own."""
        if self._refuse_if_busy("Check PM Numbers"):
            return None
        if not os.path.isfile(self.paths()["scripts"].get("CheckPMNumbers.py", "")):
            self.log("[ERROR] CheckPMNumbers.py is missing from the app folder.")
            return None
        self.log("▶ Checking the PM numbers against the Broberry admin…")
        worker = self.run_script("CheckPMNumbers.py", label="CheckPMNumbers.py")
        if worker is None:
            return None

        def _after(rc):
            if rc == 0:
                self.log("◆ PM-number check finished — no PM number contradicts the Broberry admin.")
            elif rc == 3:
                bad = self._pm_mismatches()
                self.log(f"[WARN] {len(bad)} PM number(s) do not match the Broberry admin — see the "
                         "MISMATCH lines above. Those orders are held until column G is corrected.")
                QtWidgets.QApplication.alert(self, 0)
                more = f"\n\n… and {len(bad) - 8} more (see the log)." if len(bad) > 8 else ""
                QtWidgets.QMessageBox.warning(
                    self, "PM numbers do not match the Broberry admin",
                    "\n".join(f"• PO {g}: {v.get('detail', '')}" for g, v in bad[:8]) + more
                    + "\n\nThese orders will not be sent to a vendor until the PM numbers are corrected "
                      "(Enter PM Numbers).")
            else:
                self.log(f"[WARN] The PM-number check could not run (exit code {rc}) — see the log.")

        worker.finished.connect(_after)
        return worker

    def _ledger_usable(self) -> bool:
        """Quiet check (no dialog): can the placed-orders record be read?"""
        if _runlog is None:
            return False
        try:
            _runlog.load_ledger(self.paths()["ws"])
            return True
        except Exception:
            return False


    def run_verify_orders(self, on_done=None, env_overrides=None):
        """Compare the sheet's Wrangler / Propper orders with the vendors' own
        acknowledgment e-mails (VerifyOrders.py — reads Outlook, never a vendor
        site).  on_done() is called when it has finished, or at once when the
        check cannot run; a problem with the check never blocks the pipeline."""
        def _done():
            if on_done:
                on_done()

        if on_done is None and self._refuse_if_busy("Check Orders vs Vendor E-mails"):
            return None             # started from its own button while something else runs
        if not os.path.isfile(self.paths()["scripts"].get("VerifyOrders.py", "")):
            if on_done is None:
                self.log("[ERROR] VerifyOrders.py is missing from the app folder.")
            _done()
            return None
        self.log("▶ Checking the orders against the vendors' confirmation e-mails…")
        worker = self.run_script("VerifyOrders.py", stdin_pipe=True, label="VerifyOrders.py",
                                 env_overrides=env_overrides)
        if worker is None:
            _done()
            return None

        checks: list[str] = []

        def _collect(line: str):
            if line.startswith("[VERIFY] CHECK"):
                checks.append(line.split("CHECK", 1)[1].strip())

        worker.line.connect(_collect)

        def _after(rc):
            if rc == 0:
                self.log("◆ Vendor e-mail check finished — nothing to look at.")
            elif rc == 3:
                self.log("[WARN] The vendor e-mail check found something to look at — see the CHECK lines above.")
            else:
                self.log(f"[WARN] The vendor e-mail check stopped with an error (exit code {rc}).")
            _done()
            if rc == 3 and checks:
                # Easy to miss in a long log: say it once, in the operator's face.
                more = f"\n\n… and {len(checks) - 8} more (see the log)." if len(checks) > 8 else ""
                QtWidgets.QMessageBox.warning(
                    self, "Orders to look at",
                    f"The vendors' confirmation e-mails do not fully match {len(checks)} order(s):\n\n"
                    + "\n\n".join("• " + c for c in checks[:8]) + more)

        worker.finished.connect(_after)
        return worker

    def run_get_order_ids(self):
        """Run GetOrderId.py with stdin piping for CAPTCHA verification.

        From its own button it also looks for Wrangler orders the record knows
        nothing about (--all), e.g. one that was placed by hand on the site."""
        if self._refuse_if_busy("Get Order IDs"):
            return
        if not self._sheet_free():
            return
        self.log("▶ Starting Get Order IDs...")

        worker = self.run_script("GetOrderId.py", stdin_pipe=True, label="GetOrderId.py",
                                 extra_args=["--all"])
        if worker is None:
            self.log("[ERROR] GetOrderId.py did not start.")
            return
        
        # Track as interactive worker and enable verification button
        self.running.interactive = worker
        self._set_verify_enabled(True)
        
        def _after(rc):
            self.running.interactive = None
            self._set_verify_enabled(False)
            if rc == 0:
                self.log("◆ Get Order IDs completed successfully")
            else:
                self.log(f"◆ Get Order IDs exited with code {rc}")
        
        worker.finished.connect(_after)


    def verification_complete(self):
        # Sends Enter to whichever script is currently running & waiting (GetOrderId, Wrangler, or Ariat).
        w = getattr(self.running, "interactive", None)

        if w is None or not w.is_running():
            w = getattr(self.running, "pm_to_wrg", None)
        if w is None or not w.is_running():
            w = getattr(self.running, "pm_to_ariat", None)

        if w is None or not w.is_running():
            self.log("[INFO] No interactive script is currently waiting.")
            return

        w.send_enter()
        self.log('✅ Sent Enter to the running script ("Verification Complete").')

        # Keep enabled; many scripts pause multiple times per run.

    # --- Interactive script prompts (e.g. missing address CSV) ---
    def _on_script_prompt_line(self, line: str):
        """Watch script output for markers that need the user."""
        text = line.strip()
        if not text.startswith("["):
            return
        worker = self.sender()
        if not isinstance(worker, ProcWorker):
            return
        m = re.match(r"^\[ADDRESS_MISSING\]\s*(.*)$", text)
        if m:
            self._prompt_missing_address(worker, m.group(1).strip())
            return
        m = re.match(r"^\[REVIEW_READY\]\s*(.*)$", text)
        if m:
            self._on_review_ready(worker, m.group(1).strip())
            return
        m = re.match(r"^\[REVIEW_DONE\]\s*(.*)$", text)
        if m:
            pr = getattr(self, "pending_review", None)
            if pr and pr["worker"] is worker and pr["po"] == m.group(1).strip():
                self._clear_pending_review(worker)
            return
        m = re.match(r"^\[HUMAN_NEEDED\]\s*(.*)$", text)
        if m:
            self._on_human_needed(worker, m.group(1).strip())
            return

    def _prompt_missing_address(self, worker: ProcWorker, client_po: str):
        """Popup for a paused vendor script that found no address CSV for an order.

        Custom QDialog (not QMessageBox) so "Open PDFs Folder" can open
        Explorer WITHOUT closing the popup — the user drops the PDF in, then
        clicks Try Again, which re-runs PDFExtract.py to rebuild the CSVs and
        retries automatically. Closing the popup (X / Esc) counts as Try
        Again; it re-appears if the CSV is still missing. Only the explicit
        Skip Order button skips.
        """
        po_label = client_po or "(unknown)"
        pdfs_dir = native_path(self.paths()["pdfs"])

        dlg = QtWidgets.QDialog(self)
        dlg.setWindowTitle("Missing Ship-To Address")
        dlg.setMinimumWidth(520)
        v = QtWidgets.QVBoxLayout(dlg)
        v.setContentsMargins(16, 16, 16, 14)
        v.setSpacing(10)

        head = QtWidgets.QLabel(f"⚠  No address CSV was found for Client PO {po_label}.")
        head.setStyleSheet("font-size: 11pt; font-weight: 600; color: #f9e2af;")
        head.setWordWrap(True)
        v.addWidget(head)

        body = QtWidgets.QLabel(
            "The order is paused and has NOT been submitted.\n\n"
            "Put this order's PDF in:\n"
            f"{pdfs_dir}\n\n"
            "• Try Again — re-runs Extract From PDF to rebuild the CSVs, "
            "then retries this order\n"
            "• Skip Order — move on without placing this order"
        )
        body.setWordWrap(True)
        v.addWidget(body)

        btns = QtWidgets.QHBoxLayout()
        btn_open = QtWidgets.QPushButton("📂  Open PDFs Folder")
        btn_open.setProperty("btnstyle", "util")
        btn_skip = QtWidgets.QPushButton("Skip Order")
        btn_skip.setProperty("btnstyle", "danger")
        btn_retry = QtWidgets.QPushButton("Try Again")
        btn_retry.setProperty("btnstyle", "go")
        btn_retry.setDefault(True)
        btns.addWidget(btn_open)
        btns.addStretch(1)
        btns.addWidget(btn_skip)
        btns.addWidget(btn_retry)
        v.addLayout(btns)

        choice = {"value": "retry"}   # X / Esc default to Try Again, never Skip

        def _pick(val):
            choice["value"] = val
            dlg.accept()

        # Opens Explorer while the popup stays open.
        btn_open.clicked.connect(self.open_pdfs_folder)
        btn_retry.clicked.connect(lambda: _pick("retry"))
        btn_skip.clicked.connect(lambda: _pick("skip"))

        dlg.exec()

        if choice["value"] == "skip":
            worker.send_line(f"skip {client_po}".strip())
            self.log(f"⏭ Skipping order (Client PO {po_label}) — no address CSV.")
            return

        # Try Again → rebuild the CSVs from the PDFs, then retry automatically.
        self.log(f"🔄 Rebuilding CSVs from PDFs, then retrying Client PO {po_label}…")
        extract_worker = self.run_script(
            "PDFExtract.py", label="PDFExtract.py (rebuild CSVs)", alongside=True
        )
        if extract_worker is None:
            # Could not start extraction — fall back to a plain retry so the
            # popup re-appears instead of leaving the script hanging.
            worker.send_line(f"retry {client_po}".strip())
            return

        def _after_regen(rc):
            if rc == 0:
                self.log("🔁 CSV rebuild finished — telling the paused script to try again…")
            else:
                self.log(f"[WARN] PDFExtract exited with code {rc} — trying again anyway…")
            worker.send_line(f"retry {client_po}".strip())

        extract_worker.finished.connect(_after_regen)

    # --- Back-Orders + PM numbers pipeline ---
    def run_backorders_then_pm(self, extra_args: list[str] | None = None):
        if self._refuse_if_busy("Place Back-Orders"):
            return
        if not self._sheet_free():
            return
        self.pipeline_active = True
        kills = self._kill_count
        mode_tag = " (--prefer-sooner)" if extra_args and "--prefer-sooner" in extra_args else ""
        self.log(f"▶ Place Back-Orders{mode_tag} starting…")

        def cancelled() -> bool:
            return self._cancelled_since(kills)

        def halt(step_name: str, rc: int):
            self.pipeline_active = False
            self.log(f"[ERROR] {step_name} failed with exit code {rc}.")
            self.log("⏸ Pipeline halted.")

        def end():
            self.pipeline_active = False
            self.log("◆ Place Back-Orders + PM numbers complete.")

        def after_backorders():
            # Show the same PM numbers dialog as the manual pipeline
            nums = self.prompt_pm_numbers()
            if not nums:
                self.log("[INFO] No PM numbers entered — skipping Add_PM_Nums step.")
                end()
                return
            if not self.write_pm_numbers_excel(nums):
                end()
                return
            self.log("▶︎ Running Add_PM_Nums.py…")
            w = self.run_script("Add_PM_Nums.py", label="Add_PM_Nums.py")
            if w:
                w.finished.connect(lambda rc: None if cancelled() else
                                   (end() if rc == 0 else halt("Add_PM_Nums.py", rc)))
            else:
                halt("Add_PM_Nums.py", 1)

        def start_backorders():
            w = self.run_script(
                "BroberryShop_Backorders.py",
                label="BroberryShop_Backorders.py",
                extra_args=extra_args,
            )
            if w:
                w.finished.connect(lambda rc: None if cancelled() else
                                   (after_backorders() if rc == 0 else halt("BroberryShop_Backorders.py", rc)))
            else:
                halt("BroberryShop_Backorders.py", 1)

        start_backorders()

    # --- A step that ran, but not for every order (exit code 3) ----------------
    @staticmethod
    def _collect_problem_lines(worker) -> list:
        """The '    - PO 316567: why' (or '    - PDF name.pdf: why') lines of a
        script's own summary, as they arrive."""
        found: list[str] = []

        def _grab(line: str):
            m = re.match(r"^\s+-\s+((?:PO|PDF)\s.+)$", line)
            if m and m.group(1) not in found:
                found.append(m.group(1).strip())

        worker.line.connect(_grab)
        return found

    def _incomplete_step_choice(self, step: str, problems: list, retry_note: str, continue_note: str) -> str:
        """A pipeline step finished, but some orders did not go through.
        Returns 'retry', 'continue' or 'stop'.  (Halting was the only outcome
        before — one order the shop could not take stranded the whole batch at
        that step, to be finished button by button.)"""
        QtWidgets.QApplication.alert(self, 0)
        shown = "\n".join("  • " + p for p in problems[:10]) or "  (see the step's summary in the log)"
        more = f"\n  … and {len(problems) - 10} more" if len(problems) > 10 else ""
        box = QtWidgets.QMessageBox(self)
        box.setIcon(QtWidgets.QMessageBox.Warning)
        box.setWindowTitle(f"{step}: not every order went through")
        box.setText(
            f"{step} finished, but {len(problems) or 'some'} order(s) did not go through:\n\n"
            f"{shown}{more}\n\n"
            f"• Run the step again — {retry_note}\n"
            f"• Continue without them — {continue_note}\n"
            "• Stop here — nothing further runs; carry on later with the buttons under Individual Steps.")
        retry = box.addButton("Run the step again", QtWidgets.QMessageBox.AcceptRole)
        go_on = box.addButton("Continue without them", QtWidgets.QMessageBox.DestructiveRole)
        stop = box.addButton("Stop here", QtWidgets.QMessageBox.RejectRole)
        box.setDefaultButton(stop)
        box.exec()
        clicked = box.clickedButton()
        if clicked is retry:
            return "retry"
        if clicked is go_on:
            return "continue"
        return "stop"

    def _extract_shop_download(self, halt, then) -> None:
        """The first three pipeline steps — reset the sheet, Extract From PDF,
        Place in Broberry Shop, Download XML — shared by 'Run to PM' and 'Run
        All Steps'.  halt(step, rc) ends the pipeline; then() runs after the
        download.  Nothing here continues once Kill Current Task was used."""
        kills = self._kill_count

        def cancelled() -> bool:
            return self._cancelled_since(kills)

        def start_extract():
            # Reset — unless the sheet holds orders this batch reads again and
            # that already have their PM number (see start_new_batch_sheet).
            if not start_new_batch_sheet(self.paths()["ws"], self.log):
                halt("Resetting Processed_orders.xlsx", 1)
                return
            run_extract()

        def run_extract():
            w = self.run_script("PDFExtract.py")
            if not w:
                halt("PDFExtract.py", 1)
                return
            problems = self._collect_problem_lines(w)

            def _after(rc):
                if cancelled():
                    return
                if rc == 0:
                    start_broberry()
                    return
                if rc == 3:
                    # Some PDFs did not become an order.  That used to pass
                    # without a word: the order was simply not in the batch.
                    choice = self._incomplete_step_choice(
                        "Extract From PDF", problems,
                        "every PDF in the folder is read again (fix or remove the ones listed first).",
                        "those PDFs are NOT part of this batch: no shop order and no row in the sheet for them.")
                    if choice == "retry":
                        run_extract()
                        return
                    if choice == "continue":
                        self.log("[WARN] Continuing without the PDFs that could not be read — see the summary above.")
                        start_broberry()
                        return
                halt("PDFExtract.py", rc)

            w.finished.connect(_after)

        def start_broberry():
            w = self.run_script("BroberryShop.py")
            if not w:
                halt("BroberryShop.py", 1)
                return
            problems = self._collect_problem_lines(w)

            def _after(rc):
                if cancelled():
                    return
                if rc == 0:
                    start_download()
                    return
                if rc == 3:
                    choice = self._incomplete_step_choice(
                        "Place in Broberry Shop", problems,
                        "orders that are already in the shop are skipped, only the others are tried again.",
                        "they will be missing from the sheet (the download cannot find an order that "
                        "is not in the shop).")
                    if choice == "retry":
                        start_broberry()
                        return
                    if choice == "continue":
                        self.log("[WARN] Continuing without the shop orders that failed — see the summary above.")
                        start_download()
                        return
                halt("BroberryShop.py", rc)

            w.finished.connect(_after)

        def start_download():
            w = self.run_script("ShoptoPM.py")
            if not w:
                halt("ShoptoPM.py", 1)
                return
            problems = self._collect_problem_lines(w)

            def _after(rc):
                if cancelled():
                    return
                if rc == 0:
                    then()
                    return
                if rc == 3:
                    choice = self._incomplete_step_choice(
                        "Download XML", problems,
                        "every order's files are downloaded again and the sheet is rebuilt.",
                        "they are NOT in the sheet; PM numbers are then entered only for the orders that are.")
                    if choice == "retry":
                        start_download()
                        return
                    if choice == "continue":
                        self.log("[WARN] Continuing without the orders that could not be downloaded — "
                                 "they are not in the sheet.")
                        then()
                        return
                halt("ShoptoPM.py", rc)

            w.finished.connect(_after)

        start_extract()

    # --- Run All Steps (pipeline) ---

    def _continue_as_pipeline(self, name: str, then_vendors: bool) -> None:
        """'Continue this batch' from a pipeline button."""
        self.pipeline_active = True
        kills = self._kill_count

        def _done(rc):
            if self._cancelled_since(kills):
                return                      # Kill already said so and reset the pipeline
            self.pipeline_active = False
            self.log(f"◆ {name}: the batch was continued." if rc == 0 else
                     f"⏸ {name}: the batch is not finished yet — see above. Click the button again to carry on.")

        self.continue_batch(then_vendors, on_done=_done)

    def run_all_steps(self):
        if self._refuse_if_busy("Run All Steps"):
            return
        if not self._sheet_free():          # before the batch is judged from the file
            return
        choice = self._batch_decision()
        if choice == "continue":
            self._continue_as_pipeline("Run All Steps", then_vendors=True)
            return
        if choice != "new":
            self.log("[INFO] New batch cancelled — the current batch was left as it is.")
            return
        self.pipeline_active = True
        kills = self._kill_count
        self.log("▶ Run All Steps starting…")

        def halt_pipeline(step_name: str, rc: int):
            self.pipeline_active = False
            self.log(f"[ERROR] {step_name} failed with exit code {rc}.")
            self.log("⏸ Pausing pipeline; no further steps will run.")

        def end_pipeline():
            self.pipeline_active = False
            self.log("◆ Run All Steps complete.")

        def start_pm():
            self.run_pad_flow_sequence(
                on_complete=lambda rc: None if self._cancelled_since(kills) else
                (start_wrg() if rc == 0 else halt_pipeline("Place in PM", rc)))

        def start_wrg():
            self.log("▶ Starting vendor order placement…")

            def _after_vendors(rc):
                if self._cancelled_since(kills):
                    return              # Kill already said so and reset the pipeline
                if rc == 0:
                    end_pipeline()
                else:                   # the vendor step could not run to its end
                    halt_pipeline("Place Orders with Vendors", rc)

            self.run_orders_with_vendor(on_complete=_after_vendors)

        self._extract_shop_download(halt_pipeline, start_pm)

    # --- Enter PM numbers standalone (dialog + merge) ---
    def enter_pm_numbers_manual(self):
        """Open the PM numbers dialog, write to PMNum.xlsx, and run Add_PM_Nums.py."""
        if self._refuse_if_busy("Enter PM Numbers"):
            return
        if not self._sheet_free():
            return
        nums = self.prompt_pm_numbers()
        if not nums:
            return
        if not self.write_pm_numbers_excel(nums):
            return
        self.log("▶︎ Running Add_PM_Nums.py…")
        self.run_script("Add_PM_Nums.py", label="Add_PM_Nums.py")

    # --- Manual PM numbers flow (Run to PM) ---
    def _sheet_pm_rows(self) -> tuple:
        """(client POs, PM numbers those rows already have) of the sheet, top to
        bottom, up to the first blank client PO — exactly the rows
        Add_PM_Nums.py pairs the PM numbers with.  A row's PM number is taken
        from column G only when that reads '<PM number>-<this client PO>'."""
        def text(v):
            if v is None:
                return ""
            return str(int(v)) if isinstance(v, float) and v.is_integer() else str(v).strip()

        try:
            from openpyxl import load_workbook
            wb = load_workbook(self.paths()["processed"], data_only=True, read_only=True)
            try:
                pos, known = [], []
                for row in wb.active.iter_rows(min_row=2, max_col=7, values_only=True):
                    cells = list(row) + [None] * 7
                    cpo = text(cells[3])
                    if not cpo:
                        break
                    g, tail = text(cells[6]), "-" + cpo
                    pos.append(cpo)
                    known.append(g[:-len(tail)] if g.endswith(tail) and len(g) > len(tail) else "")
                return pos, known
            finally:
                wb.close()
        except Exception as e:
            self.log(f"[WARN] Could not read the client POs from Processed_orders.xlsx ({e}) — "
                     "the PM number list cannot be checked against the sheet.")
            return [], []

    def _sheet_client_pos(self) -> list:
        """Client POs (column D) of the sheet, top to bottom, up to the first blank."""
        return self._sheet_pm_rows()[0]

    def prompt_pm_numbers(self):
        pos, known = self._sheet_pm_rows()
        have = sum(1 for k in known if k)
        if have:
            self.log(f"ℹ {have} of the {len(pos)} order(s) already have a PM number in the sheet — the box shows "
                     "it when that order comes up: press Enter to keep it, or type over it to change it.")
        dlg = PMNumberEntryDialog(self, client_pos=pos, known=known)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            nums = dlg.values()
            if not nums:
                self.log("[INFO] No PM numbers entered.")
            return nums
        else:
            self.log("[INFO] PM number entry cancelled.")
            return []

    def write_pm_numbers_excel(self, numbers):
        try:
            from openpyxl import Workbook
        except Exception as e:
            self.log(f"[ERROR] openpyxl not installed: {e}")
            return False
        try:
            p = self.paths()
            os.makedirs(os.path.dirname(p["pmnum"]), exist_ok=True)
            wb = Workbook()
            ws = wb.active
            ws.title = "Sheet1"
            for i, val in enumerate(numbers, start=1):
                ws.cell(row=i, column=1, value=val)
            if _runlog is not None and hasattr(_runlog, "save_workbook"):
                _runlog.save_workbook(wb, p["pmnum"], backup=False)     # whole file or nothing
            else:
                wb.save(p["pmnum"])
            self.log(f"💾 Wrote {len(numbers)} PM number(s) to {p['pmnum']}")
            return True
        except Exception as e:
            self.log(f"[ERROR] Failed writing PMNum.xlsx: {e}")
            return False

    def open_backorder_list(self):
        """The Back Orders window; 'Run approved + new orders' starts Run to PM."""
        if _backorders is None:
            self.log("[ERROR] tsg_backorders.py is missing from the app folder — click Update App.")
            return
        dlg = BackOrdersDialog(self.current_workspace(), self, pdf_dir=self.paths()["pdfs"])
        dlg.exec()
        if dlg.choice != "run":
            return
        approved = _backorders.approved_pos(self.current_workspace())
        self.log("♻ Running the new orders together with the approved back orders: "
                 + (", ".join(approved) if approved else "none are ticked as approved")
                 + ". Any new back order is skipped and added to the Back Orders list.")
        self.run_to_pm_manual()

    def run_to_pm_manual(self):
        if self._refuse_if_busy("Run to PM"):
            return
        if not self._sheet_free():          # before the batch is judged from the file
            return
        choice = self._batch_decision()
        if choice == "continue":
            self._continue_as_pipeline("Run to PM", then_vendors=False)
            return
        if choice != "new":
            self.log("[INFO] New batch cancelled — the current batch was left as it is.")
            return
        self.pipeline_active = True
        kills = self._kill_count
        self.log("▶ Run to PM (manual) starting…")

        def halt_pipeline(step_name: str, rc: int):
            self.pipeline_active = False
            self.log(f"[ERROR] {step_name} failed with exit code {rc}.")
            self.log("⏸ Pausing pipeline; no further steps will run.")

        def end_pipeline():
            self.pipeline_active = False
            self.log("◆ Run to PM (manual) complete.")

        def after_download():
            nums = self.prompt_pm_numbers()
            if not nums:
                self.log("[INFO] No PM numbers entered; aborting manual merge. "
                         "(Use 'Enter PM Numbers' under Individual Steps when you have them.)")
                end_pipeline(); return
            if not self.write_pm_numbers_excel(nums):
                end_pipeline(); return
            self.log("▶︎ Running Add_PM_Nums.py…")
            w = self.run_script("Add_PM_Nums.py", label='Add_PM_Nums.py')
            if w:
                w.finished.connect(lambda rc: None if self._cancelled_since(kills) else
                                   (end_pipeline() if rc == 0 else halt_pipeline("Add_PM_Nums.py", rc)))
            else:
                halt_pipeline("Add_PM_Nums.py", 1)

        self._extract_shop_download(halt_pipeline, after_download)

    # --- Clear PDF folder ---
    def clear_pdf_folder(self):
        # Mid-run this pulled the address CSVs out from under the vendor script
        # (and the PDFs out from under the extract step).
        if self._refuse_if_busy("Clear PDF Folder"):
            return
        # Orders that are not placed yet still need their files: the vendor
        # step reads every order's ship-to address from its CSV.
        p = self.paths()
        st = self._batch_status(p["ws"])
        try:
            has_files = any(n.lower().endswith((".pdf", ".csv")) for n in os.listdir(p["pdfs"]))
        except OSError:
            has_files = False
        if has_files and st and st["placed"] < st["total"]:
            reply = QtWidgets.QMessageBox.warning(
                self, "Orders in the sheet are not placed yet",
                f"{st['total'] - st['placed']} order(s) in the sheet are not placed with their vendor yet:\n\n"
                f"  {st['line']}\n\n"
                "Their PDF and CSV files are still needed — the vendor step reads each order's ship-to "
                "address from its CSV.\n\n"
                "Move every file out of the PDF folder anyway? (They go to the archive folder; nothing is "
                "deleted.)",
                QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No, QtWidgets.QMessageBox.No)
            if reply != QtWidgets.QMessageBox.Yes:
                self.log("[INFO] Clear PDF Folder cancelled — the files were left where they are.")
                return
        archive_all_pdfs(p["ws"], self.log)

    def run_generate_manifest(self):
        self.log("▶ Running generate_manifest.py…")
        self.run_script("generate_manifest.py", label="generate_manifest.py")

    # --- Graceful shutdown ---
    def closeEvent(self, event):
        running = self._running_workers()
        if running:
            names = ", ".join(w.tag or "a script" for w in running)
            reply = QtWidgets.QMessageBox.warning(
                self, "Scripts are still running",
                f"Still running: {names}\n\n"
                "Closing the app stops it. An order that is being submitted at this very moment may or "
                "may not go through — it would be marked NEEDS CHECK for the next run.\n\n"
                "Close anyway?",
                QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No, QtWidgets.QMessageBox.No)
            if reply != QtWidgets.QMessageBox.Yes:
                event.ignore()
                return
        # From here on nothing may start: the scripts being stopped report
        # "finished" to chains that would otherwise launch their next step
        # while the window is going away.
        self._closing = True
        self._kill_count += 1
        self._vendor_chain_active = False
        self._pipeline_active = False
        try:
            for w in running:
                w.terminate_now()
        except Exception:
            pass
        return super().closeEvent(event)

# --- Entry point --------------------------------------------------------------
_APP_LOCK = None        # the open handle IS the lock; Windows drops it when the app ends, however it ends


def hold_app_lock(folder: str = None, wait: float = 4.0) -> bool:
    """Take 'TSG Automate is open' for this process.  False when another
    window of this app has it and keeps it for `wait` seconds (the app that
    restarts itself after an update is gone well within that).  True as well
    when the lock file cannot be created at all — a read-only folder must not
    keep the app shut."""
    global _APP_LOCK
    if _APP_LOCK is not None:
        return True
    try:
        fh = open(os.path.join(folder or APP_DIR, ".tsg_app.lock"), "a+b")
    except OSError:
        return True
    end = time.time() + max(0.0, wait)
    while True:
        try:
            fh.seek(0)
            if os.name == "nt":
                import msvcrt
                msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
            else:                                   # pragma: no cover
                import fcntl
                fcntl.flock(fh.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            break
        except OSError:
            if time.time() >= end:
                fh.close()
                return False
            time.sleep(0.2)
    _APP_LOCK = fh
    return True


def may_open_window(folder: str = None, wait: float = 4.0) -> bool:
    """False when another window of this app is already open and the person
    does not insist on a second one.  Two windows on one folder each believe
    nothing is running, and one of them resetting the sheet pulls it out from
    under the other's run."""
    if hold_app_lock(folder, wait):
        return True
    reply = QtWidgets.QMessageBox.warning(
        None, "TSG Automate is already open",
        "TSG Automate is already open in another window.\n\n"
        "Use that window. Two windows working on the same orders can mix a batch up.\n\n"
        "Open a second window anyway?",
        QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No, QtWidgets.QMessageBox.No)
    return reply == QtWidgets.QMessageBox.Yes


def main():
    app = QtWidgets.QApplication(sys.argv)
    app.setStyleSheet(DARK_STYLESHEET)
    if not may_open_window():
        sys.exit(0)
    w = MainWindow()
    w.show()
    sys.exit(app.exec())

if __name__ == '__main__':
    main()
