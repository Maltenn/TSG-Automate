"""Shared runtime for the TSG vendor scripts (added 2026-12-01).

Everything the three vendor scripts used to do slightly differently — and
slightly wrong — lives here once:

  * Browser launch   visible / background (off-screen) / headless, with the
                     flags that keep a hidden window running at full speed.
  * Stdin gate       a reader thread + queue.  Prompts discard anything typed or
                     clicked BEFORE the prompt appeared, so a stray "Finalize"
                     click can never submit the next order unreviewed, and a
                     prompt can also be released by a page condition (e.g. the
                     user already did the step by hand in the browser).
  * Verified steps   run_step(): skip when the result is already in place, act,
                     then REQUIRE the post-condition — "the click went out" is
                     never treated as "the step worked".
  * Sessions         detect a dead/closed browser or a logged-out session and
                     rebuild it instead of crashing the whole run.
  * Debug dumps      one debug/ folder, pruned by age and count.
  * Run report       one result line per order, a summary, and an exit code the
                     app can trust (0 = every order placed).

Environment switches (the app sets these from its Run Options):

  TSG_BROWSER_MODE   visible | background | headless        (default visible)
  TSG_AUTO_SUBMIT    1 = submit without the review pause when every check passes
  TSG_DRY_RUN        1 = do everything EXCEPT the final submit, then empty the cart
  TSG_ORDER_ATTEMPTS how many times to attempt one order before giving up (default 2)
  TSG_ORDER_LIMIT    only handle the first N orders this run (0 = all; for trial runs)
  TSG_HOLD_POS       comma-separated PO numbers (column G) to leave out of this run
  TSG_DEBUG          1 = DevTools port + hold the browser open on errors

Set by hand, only for back orders the customer has APPROVED (client POs,
comma-separated; 'TSG 316830' works too):

  TSG_SHOP_BACKORDER_POS     shop step: place these POs even with lines on back order
  TSG_ARIAT_ALLOW_BACKORDER  Ariat: let these POs through Ariat's availability popup
                             (review still warns and is never auto-submitted; 1 = all)
"""
import datetime
import json
import os
import queue
import sys
import threading
import time
import traceback


# ─── Environment ──────────────────────────────────────────────────────────────

def _truthy(name: str) -> bool:
    return os.getenv(name, "").strip().lower() not in ("", "0", "false", "no", "off")


def _browser_mode() -> str:
    m = os.getenv("TSG_BROWSER_MODE", "visible").strip().lower()
    return m if m in ("visible", "background", "headless") else "visible"


def _int_env(name: str, default: int, lo: int, hi: int) -> int:
    try:
        return max(lo, min(hi, int(os.getenv(name, "").strip() or default)))
    except ValueError:
        return default


BROWSER_MODE = _browser_mode()
AUTO_SUBMIT = _truthy("TSG_AUTO_SUBMIT")
DRY_RUN = _truthy("TSG_DRY_RUN")
DEBUG = _truthy("TSG_DEBUG")
ORDER_ATTEMPTS = _int_env("TSG_ORDER_ATTEMPTS", 2, 1, 4)
ORDER_LIMIT = _int_env("TSG_ORDER_LIMIT", 0, 0, 100000)     # 0 = no limit
# Set to "2" by the app once it tags every review answer with the PO
# ('submit <po>' / 'skip <po>').  Then an untagged Enter at a review prompt is
# ignored; run from a console (variable unset) a bare Enter still submits.
APP_TAGS_REPLIES = os.getenv("TSG_APP_PROTOCOL", "").strip() == "2"
# PO numbers (column G, comma-separated) to leave out of this run — e.g. one
# order whose PO number still has to be confirmed while the rest go through.
HOLD_POS = {p.strip().upper() for p in os.getenv("TSG_HOLD_POS", "").replace(";", ",").split(",")
            if p.strip()}


def workspace_dir(script_file: str) -> str:
    """The folder holding Processed_orders.xlsx, pdfs/, the ledger and debug/.

    The app passes it as TSG_WORKSPACE_DIR; standalone runs use the script's
    own folder (which is the same place in a normal install)."""
    ws = (os.getenv("TSG_WORKSPACE_DIR") or "").strip()
    return os.path.abspath(ws) if ws else os.path.dirname(os.path.abspath(script_file))


# ─── Console ──────────────────────────────────────────────────────────────────

# Every line a script prints goes down a pipe to the app.  When the app is
# closed or crashes while a script is running, the next print() raises — which
# used to turn "nobody is watching any more" into "the script crashed in the
# middle of an order": a log line that failed right after a click was handled
# like a failed step, and one that failed inside a `finally:` kept the browser
# from being closed.  Through these wrappers a print can never raise: the lines
# go to a file in the workspace instead and console_lost() turns true, so a
# vendor run finishes (and records) the order it is on and starts no other.

LOST_OUTPUT_NAME = "output_after_app_closed.log"
_console = {"lost": False, "path": "", "unwritable": False}


def console_lost() -> bool:
    """True once a line could not be delivered to whoever started the script
    (the app was closed, or it crashed)."""
    return _console["lost"]


def _keep_lost_output(text: str) -> None:
    """Append text that could not be printed to LOST_OUTPUT_NAME.  Never raises."""
    if not text or _console["unwritable"]:
        return
    try:
        first = not _console["path"]
        if first:
            folder = (os.getenv("TSG_WORKSPACE_DIR") or "").strip()
            if not folder or not os.path.isdir(folder):
                folder = os.path.dirname(os.path.abspath(sys.argv[0])) if sys.argv and sys.argv[0] else os.getcwd()
            _console["path"] = os.path.join(folder, LOST_OUTPUT_NAME)
        with open(_console["path"], "a", encoding="utf-8", errors="replace") as fh:
            if first:
                script = os.path.basename(sys.argv[0]) if sys.argv and sys.argv[0] else "a script"
                fh.write(f"\n===== {datetime.datetime.now():%Y-%m-%d %H:%M:%S}  {script}: the app stopped "
                         "listening while this script was running. What it did from here on: =====\n")
            fh.write(text)
    except Exception:           # noqa: BLE001
        _console["unwritable"] = True


class _SafeStream:
    """stdout / stderr that cannot raise (see the note above)."""

    def __init__(self, stream):
        self._stream = stream
        self._line = ""         # what was handed over since the last line end

    def write(self, text):
        if not isinstance(text, str):
            text = str(text)
        if not _console["lost"]:
            try:
                n = self._stream.write(text)
                self._line = "" if text.endswith("\n") else (self._line + text)[-4000:]
                return n
            except UnicodeError:            # (a ValueError, but not a lost reader)
                raise
            except (OSError, ValueError):   # the reader is gone / the stream is closed
                _console["lost"] = True
                text = self._line + text    # the start of this line went down with it
        self._line = ""
        _keep_lost_output(text)
        return len(text)

    def writelines(self, lines):
        for text in lines:
            self.write(text)

    def flush(self):
        if _console["lost"]:
            return
        try:
            self._stream.flush()
        except (OSError, ValueError):
            _console["lost"] = True

    def __getattr__(self, name):
        return getattr(self._stream, name)


def setup_console() -> None:
    """UTF-8, line-buffered stdout/stderr that cannot raise — and start reading
    stdin.

    Without the encoding fix a print() with a non-cp1252 character raised
    UnicodeEncodeError and killed standalone/redirected runs."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)
        except Exception:
            pass
    if sys.stdout is not None and not isinstance(sys.stdout, _SafeStream):
        sys.stdout = _SafeStream(sys.stdout)
    if sys.stderr is not None and not isinstance(sys.stderr, _SafeStream):
        sys.stderr = _SafeStream(sys.stderr)
    # Start reading stdin NOW.  The gate can only recognise input as stale if
    # it was already read when the prompt appears; started lazily, a click made
    # before the first prompt sat in the pipe and then answered that prompt.
    GATE.start()


def log(msg: str = "") -> None:
    print(msg, flush=True)


# Chrome's "the page could not be loaded" codes in plain words.  The order
# matters: the first entry whose text is part of the code wins.
_NET_ERRORS = (
    ("ERR_INTERNET_DISCONNECTED", "this PC has no internet connection"),
    ("ERR_NAME_NOT_RESOLVED", "the site's address could not be found - is the internet connection working?"),
    ("ERR_NETWORK_CHANGED", "the network connection changed while the page was loading"),
    ("ERR_PROXY_CONNECTION_FAILED", "the proxy / VPN connection failed"),
    ("ERR_TUNNEL_CONNECTION_FAILED", "the proxy / VPN connection failed"),
    ("TIMED_OUT", "the site did not answer in time"),
    ("ERR_ADDRESS_UNREACHABLE", "the site could not be reached - is the internet connection working?"),
    ("ERR_CONNECTION_", "the connection to the site failed - is the internet connection working?"),
)


def net_error_code(e) -> str:
    """'ERR_INTERNET_DISCONNECTED' when e is Chrome failing to LOAD a page
    (no internet, no DNS, a dropped connection...); '' for anything else."""
    s = str(e)
    at = s.find("net::ERR_")
    if at < 0:
        return ""
    code = ""
    for ch in s[at + 5:]:
        if not (ch.isalnum() or ch == "_"):
            break
        code += ch
    return code


def short_err(e) -> str:
    """First line of an exception — WebDriver errors append a full chromedriver
    stack trace to str(e), which drowned the logs.  A page that could not be
    loaded is put in plain words: 'unknown error: net::ERR_INTERNET_DISCONNECTED'
    told nobody that the Wi-Fi was off."""
    s = str(e).strip()
    first = s.splitlines()[0] if s else ""
    if first.lower().startswith("message:"):
        first = first[8:].strip()
    code = net_error_code(e)
    if code:
        for key, plain in _NET_ERRORS:
            if key in code:
                return f"{plain} ({code})"
    return first or type(e).__name__


def mode_banner(vendor: str) -> None:
    bits = [f"browser={BROWSER_MODE}"]
    if AUTO_SUBMIT:
        bits.append("AUTO-SUBMIT on (no review pause when every check passes)")
    if DRY_RUN:
        bits.append("DRY RUN (nothing will be submitted)")
    log(f"[MODE] {vendor}: " + ", ".join(bits))
    if DRY_RUN:
        log("[DRY_RUN] ************************************************************")
        log("[DRY_RUN] Dry run: every step runs EXCEPT the final submit click.")
        log("[DRY_RUN] The cart is emptied after each order. Nothing is recorded as placed.")
        log("[DRY_RUN] ************************************************************")


# ─── Exceptions ───────────────────────────────────────────────────────────────

class OrderAbort(RuntimeError):
    """This order cannot succeed by retrying (bad upload data, missing file,
    vendor rejected an item...).  Fail the ORDER, keep the run going."""


class StepFailed(RuntimeError):
    def __init__(self, step: str, cause):
        self.step = step
        self.cause = cause
        super().__init__(f"step '{step}' failed: {short_err(cause)}")


class SubmitUncertain(RuntimeError):
    """The final submit click went out but no confirmation was seen.  NEVER
    retried automatically — a retry could place the order twice."""


# ─── Small waits ──────────────────────────────────────────────────────────────

class SiteBlocked(RuntimeError):
    """The vendor's protection layer is refusing this browser.

    kind 'captcha'   — a human check is showing (only a person may answer it);
    kind 'forbidden' — the site is turning this PC away (rate limit / block).
    Never retried blindly: run_step lets it through so the script can hand the
    check to the operator, wait, or stop — instead of knocking again."""

    def __init__(self, kind: str, message: str):
        super().__init__(message)
        self.kind = kind


def wait_until(fn, timeout: float = 30, poll: float = 0.25, desc: str = "condition"):
    """Poll fn() until it returns something truthy; return that value.

    Exceptions raised by fn are treated as 'not yet' (stale elements during a
    re-render are normal) and reported if the wait times out."""
    from selenium.common.exceptions import TimeoutException
    end = time.time() + timeout
    last = None
    while True:
        try:
            v = fn()
            if v:
                return v
        except Exception as e:      # noqa: BLE001 - polled condition
            if is_browser_dead(e):
                raise
            last = e
        if time.time() >= end:
            tail = f" (last error: {short_err(last)})" if last else ""
            raise TimeoutException(f"Timed out after {timeout:g}s waiting for {desc}{tail}")
        time.sleep(poll)


def js_visible(driver, css: str) -> bool:
    """True if any element matching css is laid out on screen (one round-trip)."""
    try:
        return bool(driver.execute_script(
            "return [...document.querySelectorAll(arguments[0])].some(function(e){"
            "  return !!(e.offsetParent || e.getClientRects().length); });", css))
    except Exception as e:      # noqa: BLE001
        if is_browser_dead(e):
            raise
        return False


# ─── Browser ──────────────────────────────────────────────────────────────────

_DEAD_MARKERS = (
    "invalid session id", "no such window", "target window already closed",
    "chrome not reachable", "disconnected", "session deleted", "web view not found",
    "unable to receive message from renderer", "not connected to devtools",
    "connection refused", "max retries exceeded", "failed to establish a new connection",
    "remote end closed connection", "tab crashed", "browser has closed",
    "forcibly closed by the remote host",
)


def is_browser_dead(exc) -> bool:
    """True when exc means the browser/driver itself is gone (closed window,
    crash, killed chromedriver) rather than a problem with the page."""
    name = type(exc).__name__
    if name in ("InvalidSessionIdException", "NoSuchWindowException",
                "MaxRetryError", "NewConnectionError", "RemoteDisconnected",
                "ConnectionRefusedError", "ConnectionResetError", "ProtocolError"):
        return True
    if net_error_code(exc):
        # Chrome could not LOAD a page ("net::ERR_INTERNET_DISCONNECTED",
        # "net::ERR_CONNECTION_REFUSED"...).  The browser is alive and well;
        # those words used to match the markers below, so a dropped internet
        # connection was handled as a crashed browser.
        return False
    text = str(exc).lower()
    return any(m in text for m in _DEAD_MARKERS)


def build_options(debug_port=None, mode=None, download_dir=None):
    from selenium import webdriver
    mode = mode or BROWSER_MODE
    o = webdriver.ChromeOptions()
    if mode == "headless":
        o.add_argument("--headless=new")
        o.add_argument("--window-size=1920,1200")
    else:
        o.add_argument("--window-size=1500,1000")
    # A hidden / off-screen / covered window must keep running at full speed:
    # Chrome otherwise throttles timers and pauses rendering, which stalls the
    # vendor sites' own scripts (and our waits) the moment you cover the window.
    o.add_argument("--disable-backgrounding-occluded-windows")
    o.add_argument("--disable-renderer-backgrounding")
    o.add_argument("--disable-background-timer-throttling")
    o.add_argument("--no-first-run")
    o.add_argument("--no-default-browser-check")
    prefs = {
        # Password/breach bubbles sit on top of the page and steal focus.
        "credentials_enable_service": False,
        "profile.password_manager_enabled": False,
        "profile.password_manager_leak_detection": False,
    }
    if download_dir:
        prefs.update({
            "download.default_directory": download_dir,
            "download.prompt_for_download": False,
        })
    o.add_experimental_option("prefs", prefs)
    if DEBUG and debug_port:
        o.add_argument(f"--remote-debugging-port={debug_port}")
        log(f"[DEBUG] TSG_DEBUG on — Chrome DevTools will listen on 127.0.0.1:{debug_port}")
    return o


def make_driver(debug_port=None, mode=None, start_hidden=None):
    """Launch Chrome in the requested mode.

    mode 'background' starts a normal window and (unless start_hidden=False)
    parks it off-screen straight away.  Pass start_hidden=False when a human
    must use the window first (Wrangler's security check) and call
    hide_window() once that is done."""
    if _truthy("TSG_NO_BROWSER"):
        # Test harness switch: a run that is supposed to finish in pre-flight can
        # never reach a vendor site by accident.
        raise RuntimeError("TSG_NO_BROWSER is set — this run is not allowed to open a browser.")
    from selenium import webdriver
    mode = mode or BROWSER_MODE
    driver = webdriver.Chrome(options=build_options(debug_port=debug_port, mode=mode))
    try:
        driver.set_page_load_timeout(120)
        driver.set_script_timeout(60)
    except Exception:
        pass
    # Headless Chrome keeps its own user agent on purpose: a vendor site that
    # turns headless browsers away is to be respected, not worked around — run
    # that vendor in 'background' mode (a real window parked off-screen) instead.
    driver._tsg_mode = mode          # remembered for show/hide decisions
    if mode == "background":
        hide = True if start_hidden is None else start_hidden
        if hide:
            hide_window(driver)
    return driver


# Far enough left to clear any monitor arrangement, but not the magic -32000
# Windows uses for minimised windows (some code treats that as "minimised").
_OFFSCREEN_X = -6000


def hide_window(driver) -> None:
    """Park the browser window off-screen (it keeps rendering normally)."""
    if getattr(driver, "_tsg_mode", BROWSER_MODE) == "headless":
        return
    try:
        driver.set_window_position(_OFFSCREEN_X, 0)
        driver._tsg_hidden = True
    except Exception as e:      # noqa: BLE001
        log(f"[WARN] Could not move the browser window off-screen: {short_err(e)}")


def show_window(driver) -> None:
    """Bring the browser window back on-screen (a human needs to use it)."""
    if getattr(driver, "_tsg_mode", BROWSER_MODE) == "headless":
        return
    try:
        # Minimise-then-restore makes Windows raise the window (or at least
        # flash its taskbar button) — a window merely moved on-screen can sit
        # unnoticed behind everything else.
        try:
            driver.minimize_window()
        except Exception:           # noqa: BLE001
            pass
        driver.set_window_rect(x=40, y=30, width=1500, height=1000)
        driver._tsg_hidden = False
    except Exception as e:      # noqa: BLE001
        log(f"[WARN] Could not bring the browser window on-screen: {short_err(e)}")


def window_is_hidden(driver) -> bool:
    return bool(getattr(driver, "_tsg_hidden", False))


class Session:
    """Owns the browser for one vendor run and can rebuild it.

    login_fn(driver) must leave the browser logged in and ready (it is called
    again after a restart).  Scripts keep using `session.driver`, never a
    captured local, so a rebuilt browser is picked up everywhere."""

    def __init__(self, vendor: str, login_fn, debug_port=None, mode=None, start_hidden=None):
        self.vendor = vendor
        self.login_fn = login_fn
        self.debug_port = debug_port
        self.mode = mode or BROWSER_MODE
        self.start_hidden = start_hidden
        self.driver = None
        self.restarts = 0

    def start(self):
        self.driver = make_driver(debug_port=self.debug_port, mode=self.mode,
                                  start_hidden=self.start_hidden)
        self.login_fn(self.driver)
        return self.driver

    def alive(self) -> bool:
        if self.driver is None:
            return False
        try:
            _ = self.driver.current_url
            return bool(self.driver.window_handles)
        except Exception as e:      # noqa: BLE001
            # An open JavaScript alert makes every command raise — that is a
            # page with a pop-up, not a dead browser (a restart would mean a
            # fresh login, and for Wrangler another human check).
            if "alert" in type(e).__name__.lower() or "unexpected alert" in str(e).lower():
                try:
                    self.driver.switch_to.alert.dismiss()
                    log("[RECOVER] Dismissed a stray browser alert.")
                except Exception:   # noqa: BLE001
                    pass
                try:
                    return bool(self.driver.window_handles)
                except Exception:   # noqa: BLE001
                    return False
            return False

    def quit(self) -> None:
        d, self.driver = self.driver, None
        if d is not None:
            try:
                d.quit()
            except Exception:
                pass

    def restart(self, reason: str = ""):
        self.restarts += 1
        log(f"[RECOVER] Restarting the {self.vendor} browser (restart #{self.restarts})"
            + (f" — {reason}" if reason else "") + "...")
        self.quit()
        return self.start()


# ─── Stdin gate ───────────────────────────────────────────────────────────────

STDIN_POLL = 0.02       # seconds between looks at a piped stdin (see StdinGate._read_pipe)


class StdinGate:
    """All prompts read through here instead of input().

    A daemon thread drains stdin into a queue, which buys three things the
    blocking input() calls could not give:

      * stale input is discarded: anything that arrived BEFORE a prompt was
        printed (an early or double click on "Finalize"/"Verification
        Complete") can no longer answer that prompt;
      * a prompt can be released by a page condition as well as by a reply, so
        doing the step by hand in the browser un-sticks the script;
      * EOF is sticky and explicit — a script with no stdin never submits.
    """

    def __init__(self):
        self._q = queue.Queue()
        self._started = False
        self._eof = False
        self._lock = threading.Lock()

    def start(self) -> None:
        with self._lock:
            if self._started:
                return
            self._started = True
        threading.Thread(target=self._reader, name="tsg-stdin", daemon=True).start()

    def _reader(self) -> None:
        try:
            if not self._read_pipe():
                for line in sys.stdin:
                    self._q.put(line.rstrip("\r\n"))
        except Exception:
            pass
        self._q.put(None)       # EOF sentinel

    def _read_pipe(self) -> bool:
        """Windows, stdin is a pipe (the app's vendor scripts, or anything else
        that starts a script with one): read it WITHOUT ever waiting inside a
        read.  True = the pipe was read to its end here; False = not that case,
        the caller reads the plain way.

        While a thread waits inside a read on a pipe, Windows makes other
        operations on that same pipe wait until the read returns — even only
        looking whether anything has arrived.  numpy touches stdin that way
        when it is loaded, and openpyxl and pandas both load numpy.  So in a
        script started with a pipe, the first sheet opened AFTER this reader
        had started never came back: no error, no output, a script that sits
        there for ever.  (2026-12-02: the PM-number check froze on its first
        line; Verify Orders, which the app starts with a pipe, froze the same
        way.)  Here the pipe is only ever looked at (PeekNamedPipe, which does
        not wait when no read is pending) and read when the input is already
        there, so nothing can queue up behind this thread.

        A console is not affected and is read the plain way."""
        if os.name != "nt":
            return False
        try:
            import msvcrt
            import _winapi
            fd = sys.stdin.fileno()
            handle = msvcrt.get_osfhandle(fd)
            if _winapi.GetFileType(handle) != _winapi.FILE_TYPE_PIPE:
                return False
        except Exception:               # no stdin at all, or not a real handle
            return False
        encoding = getattr(sys.stdin, "encoding", None) or "utf-8"
        pending = b""
        while True:
            try:
                waiting = _winapi.PeekNamedPipe(handle, 0)[0]
            except OSError:
                break                   # the other end is closed
            if not waiting:
                time.sleep(STDIN_POLL)
                continue
            try:
                chunk = os.read(fd, waiting)
            except OSError:
                break
            if not chunk:
                break
            pending += chunk
            while b"\n" in pending:
                line, pending = pending.split(b"\n", 1)
                self._q.put(line.decode(encoding, "replace").rstrip("\r\n"))
        if pending:
            self._q.put(pending.decode(encoding, "replace").rstrip("\r\n"))
        return True

    def drain(self) -> list:
        """Throw away everything already queued; return what was discarded."""
        self.start()
        time.sleep(0.05 + STDIN_POLL)   # let the reader thread hand over anything in flight
        stale = []
        while True:
            try:
                item = self._q.get_nowait()
            except queue.Empty:
                break
            if item is None:
                self._eof = True
                break
            stale.append(item)
        return stale

    def read(self, timeout=None):
        """Next line, None on EOF.  Raises queue.Empty on timeout."""
        self.start()
        if self._eof:
            return None
        item = self._q.get(timeout=timeout) if timeout is not None else self._q.get()
        if item is None:
            self._eof = True
        return item

    def ask(self, lines, condition=None, poll: float = 0.6, timeout=None):
        """Print the prompt lines, then wait for a reply OR for condition().

        Returns (kind, value):
            ('line', text)       a reply line arrived after the prompt
            ('condition', v)     condition() returned something truthy
            ('eof', None)        stdin is closed — nobody can answer
            ('timeout', None)    timeout seconds elapsed (only if timeout given)

        With stdin closed, a prompt that has BOTH a condition and a timeout
        keeps watching the page until the timeout: a person can still do the
        step in the browser even though nobody can type a reply.

        Input is discarded as stale only when a NEW prompt is printed.  A
        silent re-ask (no lines — the caller just ignored a reply that was
        not for this prompt) keeps whatever arrived meanwhile: the real answer
        can come in right behind the ignored one, and throwing it away left
        the prompt waiting for a click the app believed it had delivered.
        """
        lines = [lines] if isinstance(lines, str) else list(lines or [])
        if lines:
            stale = self.drain()
            if stale:
                shown = ", ".join(repr(s) for s in stale[:3])
                log(f"[INFO] Ignored {len(stale)} input line(s) sent before this prompt ({shown}).")
        for ln in lines:
            log(ln)
        end = (time.time() + timeout) if timeout else None
        while True:
            if condition is not None:
                try:
                    v = condition()
                except Exception as e:      # noqa: BLE001
                    if is_browser_dead(e):
                        raise
                    v = None
                if v:
                    return ("condition", v)
            if self._eof:
                if condition is None or end is None:
                    return ("eof", None)
                if time.time() >= end:
                    return ("timeout", None)
                time.sleep(poll)
                continue
            wait = poll if (condition is not None or end is not None) else None
            try:
                item = self.read(timeout=wait)
            except queue.Empty:
                if end is not None and time.time() >= end:
                    return ("timeout", None)
                continue
            if item is None:
                continue        # EOF is now flagged; the top of the loop decides
            return ("line", item)


GATE = StdinGate()


def parse_reply(text: str):
    """'submit 171699-316436' -> ('submit', '171699-316436');  '' -> ('', '')."""
    parts = (text or "").strip().split(None, 1)
    action = parts[0].lower() if parts else ""
    arg = parts[1].strip() if len(parts) > 1 else ""
    return action, arg


def ask_address_decision(marker_token: str, missing_lines) -> str:
    """Missing ship-to address prompt.  Returns 'retry', 'skip' or 'recheck'.

    Protocol (unchanged, the app answers the [ADDRESS_MISSING] marker):
      'retry <po>' / 'skip <po>' — tagged replies for another PO are ignored;
      anything else (e.g. a bare Enter) just re-checks for the CSV;
      EOF means nobody is there -> skip (never guess an address)."""
    expected = str(marker_token).strip().lower()
    lines = list(missing_lines)
    while True:
        kind, text = GATE.ask(lines)
        lines = []              # re-prompt silently: one marker = one popup
        if kind == "eof":
            log("[WARN] Input closed; skipping this order (no address).")
            return "skip"
        action, arg = parse_reply(text)
        if arg and expected and arg.lower() != expected:
            log(f"[INFO] Ignoring a reply meant for PO '{arg}' (waiting on {marker_token}).")
            continue
        if action == "skip":
            return "skip"
        if action == "retry":
            return "retry"
        return "recheck"


def ask_human(vendor: str, reason: str, message_lines, condition=None, token: str = "",
              timeout=None) -> str:
    """Pause because a person has to do something in the browser.

    Emits a [HUMAN_NEEDED] marker (the app alerts the user and arms the
    "Verification Complete" button).  Returns:
        'done'       the user confirmed (Enter / the app button)
        'condition'  the page shows the step is already complete
        'eof'        no stdin — nobody can help
        'timeout'    timeout seconds passed and the page still needs the person
    With a timeout the wait also works without stdin (the page is watched).
    """
    payload = json.dumps({"vendor": vendor, "reason": reason, "token": token,
                          "message": " ".join(message_lines)})
    lines = ["", "[ACTION REQUIRED]"] + list(message_lines) + [f"[HUMAN_NEEDED] {payload}"]
    end = (time.time() + timeout) if timeout else None
    while True:
        left = max(1.0, end - time.time()) if end is not None else None
        kind, text = GATE.ask(lines, condition=condition, timeout=left)
        lines = []
        if kind == "condition":
            log("[INFO] The page shows this step is complete — continuing.")
            log(f"[HUMAN_DONE] {vendor}")
            return "condition"
        if kind == "eof":
            return "eof"
        if kind == "timeout":
            return "timeout"
        action, _ = parse_reply(text)
        if action in ("retry", "skip", "submit"):
            log(f"[INFO] Ignoring a stale reply ('{text}').")
            continue
        log(f"[HUMAN_DONE] {vendor}")
        return "done"


def ask_review(vendor: str, po: str, summary: dict, condition=None):
    """Review-before-submit prompt.

    Emits [REVIEW_READY] <json>; the app arms "Finalize With Vendor" (and, when
    the browser is hidden, shows the summary + screenshot itself).

    Returns (decision, value):
        ('submit', None)      'submit <po>' from the app, or a bare Enter
        ('skip', None)        'skip <po>' — leave this order unplaced
        ('condition', v)      condition() fired (e.g. the user placed the order
                              by hand in the browser)
        ('eof', None)         no stdin — the order is NOT submitted
    A reply tagged with a different PO is ignored, so an answer meant for one
    order can never release another."""
    expected = str(po).strip().lower()
    payload = dict(summary or {})
    payload.update({"vendor": vendor, "po": po})
    lines = ["", "[ACTION REQUIRED]",
             f"Review the {vendor} order for PO {po}, then click 'Finalize With Vendor' in the TSG app",
             "(running standalone: press Enter to submit, or type 'skip' + Enter to leave it unplaced).",
             "[REVIEW_READY] " + json.dumps(payload)]
    while True:
        kind, text = GATE.ask(lines, condition=condition)
        lines = []
        if kind == "condition":
            log(f"[REVIEW_DONE] {po}")
            return ("condition", text)
        if kind == "eof":
            log("[WARN] Input closed during review — this order will NOT be submitted.")
            log(f"[REVIEW_DONE] {po}")
            return ("eof", None)
        action, arg = parse_reply(text)
        if arg and arg.lower() != expected:
            log(f"[INFO] Ignoring a reply meant for PO '{arg}' (reviewing {po}).")
            continue
        if action == "retry":
            log(f"[INFO] Ignoring a stale address-prompt reply ('{text}').")
            continue
        if action == "skip":
            log(f"[REVIEW_DONE] {po}")
            return ("skip", None)
        if action in ("", "submit"):
            if APP_TAGS_REPLIES and not arg:
                # The app names the PO on every answer ('submit <po>').  A bare
                # Enter here is its "Verification Complete" button clicked late
                # (the step it was for finished by itself) — it must never
                # submit an order nobody reviewed.
                log("[INFO] Ignored a click that did not name this order. Use 'Finalize With Vendor' "
                    "to submit it, or 'Skip This Order'.")
                continue
            log(f"[REVIEW_DONE] {po}")
            return ("submit", None)
        log(f"[INFO] Unrecognised reply '{text}' — press Enter to submit or type 'skip'.")


# ─── Verified steps ───────────────────────────────────────────────────────────

# A vendor script may install a callable(driver) -> bool that looks for a
# site-wide blocker (bot check, session-expired page, stray modal), deals with
# it, and returns True if it found one.  run_step consults it when an attempt
# fails, and does not count that attempt against the step.
_blocker_check = None


def set_blocker_check(fn) -> None:
    global _blocker_check
    _blocker_check = fn


def run_step(driver, name: str, action, done=None, attempts: int = 2, recover=None,
             skip_if_done: bool = True, verify_timeout: float = 0, pause: float = 1.0):
    """Run one verified, idempotent step.

    done()   -> truthy when the step's result is in place.  Checked FIRST (so a
                step the user already did by hand, or a retry, is skipped) and
                AFTER the action (so "the click went out" is never mistaken for
                "it worked").  With verify_timeout the post-check is polled.
    recover()-> optional cleanup between attempts.

    Raises StepFailed once every attempt is used up.
    """
    def is_done():
        return bool(done()) if done is not None else True

    if done is not None and skip_if_done:
        try:
            if is_done():
                log(f"[STEP] {name}: already done — skipping.")
                return None
        except Exception as e:      # noqa: BLE001
            if is_browser_dead(e):
                raise
    last = None
    blocker_rounds = 0
    n = 0
    while n < attempts:
        n += 1
        t0 = time.time()
        try:
            result = action()
            if done is not None:
                if verify_timeout > 0:
                    wait_until(is_done, timeout=verify_timeout, poll=0.3,
                               desc=f"'{name}' to take effect")
                elif not is_done():
                    raise RuntimeError("the action ran but its result is not on the page")
            log(f"[STEP] {name}: ok ({time.time() - t0:.1f}s)")
            return result
        except (OrderAbort, SubmitUncertain, SiteBlocked):
            raise
        except Exception as e:      # noqa: BLE001
            if is_browser_dead(e):
                raise
            last = e
            log(f"[STEP_RETRY] {name}: attempt {n}/{attempts} failed after "
                f"{time.time() - t0:.1f}s — {short_err(e)}")
            handled = False
            if _blocker_check is not None and blocker_rounds < 3:
                try:
                    handled = bool(_blocker_check(driver))
                except SiteBlocked:
                    raise
                except Exception as be:      # noqa: BLE001
                    if is_browser_dead(be):
                        raise
                    log(f"[WARN] Blocker check failed: {short_err(be)}")
            if handled:
                blocker_rounds += 1
                n -= 1          # a blocker is not the step's fault
                continue
            if n < attempts:
                if recover is not None:
                    try:
                        recover()
                    except Exception as re_:      # noqa: BLE001
                        if is_browser_dead(re_):
                            raise
                        log(f"[WARN] Recovery before retrying '{name}' failed: {short_err(re_)}")
                time.sleep(pause)
    raise StepFailed(name, last)


# ─── Debug dumps ──────────────────────────────────────────────────────────────

DEBUG_DIRNAME = "debug"
DEBUG_KEEP_DAYS = 10
DEBUG_KEEP_FILES = 120


def debug_dir(workspace: str) -> str:
    d = os.path.join(workspace, DEBUG_DIRNAME)
    os.makedirs(d, exist_ok=True)
    return d


def _safe_name(s: str) -> str:
    return "".join(c if (c.isalnum() or c in "-_") else "_" for c in str(s))[:80]


def debug_dump(driver, workspace: str, vendor: str, name: str = "error") -> str:
    """Save a screenshot + page HTML + URL so a failure can be diagnosed later.
    Returns the screenshot path ('' if nothing could be saved)."""
    try:
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        base = os.path.join(debug_dir(workspace), f"{vendor}_{_safe_name(name)}_{ts}")
        png = base + ".png"
        driver.save_screenshot(png)
        log(f"[DEBUG] Screenshot saved: {png}")
        try:
            with open(base + ".html", "w", encoding="utf-8") as f:
                f.write(driver.page_source)
            log(f"[DEBUG] HTML saved: {base}.html")
        except Exception as e:      # noqa: BLE001
            log(f"[DEBUG] Could not save page HTML: {short_err(e)}")
        try:
            log(f"[DEBUG] URL at failure: {driver.current_url}")
        except Exception:
            pass
        return png
    except Exception as e:      # noqa: BLE001
        log(f"[DEBUG] Failed to save debug info: {short_err(e)}")
        return ""


ARIAT_UPC_FILE = "ariat_upc_map.json.gz"
_ARIAT_UPC = {"loaded": False, "map": {}, "pulled_at": ""}


def ariat_upc_info(upc: str) -> dict:
    """What an Ariat UPC is, from the table next to the scripts:
    {'style', 'size', 'colour', 'name'} — or {} when the UPC (or the table) is
    not there.  The table is built from Ariat's catalog; it is for DISPLAY in
    the review window only and never decides what is ordered."""
    if not _ARIAT_UPC["loaded"]:
        _ARIAT_UPC["loaded"] = True
        try:
            import gzip
            path = os.path.join(os.path.dirname(os.path.abspath(__file__)), ARIAT_UPC_FILE)
            with gzip.open(path, "rt", encoding="utf-8") as fh:
                blob = json.load(fh)
            _ARIAT_UPC["pulled_at"] = str(blob.get("pulled_at") or "")
            flat = {}
            for style, rec in (blob.get("styles") or {}).items():
                for code, size in (rec.get("u") or {}).items():
                    flat[code] = (style, size, rec.get("c", ""), rec.get("n", ""))
            _ARIAT_UPC["map"] = flat
        except Exception:       # noqa: BLE001 — no table: the review shows the UPC itself
            _ARIAT_UPC["map"] = {}
    digits = "".join(ch for ch in str(upc or "") if ch.isdigit())
    hit = None
    for cand in (digits, digits.zfill(12), digits.lstrip("0")):
        hit = _ARIAT_UPC["map"].get(cand)
        if hit:
            break
    if not hit:
        return {}
    style, size, colour, name = hit
    return {"style": style, "size": " x ".join(x for x in str(size).split("|") if x),
            "colour": colour, "name": name}


def upload_lines(path: str) -> list:
    """The lines of a vendor upload file for the review window:
    [{'item': code, 'size': 'W x L' or '', 'qty': n}].  The code is the file's
    item number / SKU / UPC.  Never raises — an unreadable file gives []."""
    try:
        import pandas as pd
        if str(path).lower().endswith(".csv"):
            df = pd.read_csv(path, dtype=str, encoding="utf-8-sig")
        else:
            df = pd.read_excel(path, dtype=str)
        cols = {str(c).strip().lower(): c for c in df.columns}
        code = next((cols[k] for k in ("item_number", "sku", "upc") if k in cols), None)
        qty = next((cols[k] for k in ("units", "qty", "quantity") if k in cols), None)
        if code is None or qty is None:
            return []
        out = []
        for _, row in df.iterrows():
            item = str(row.get(code) or "").strip().strip('"')
            if not item or item.lower() == "nan":
                continue
            dims = []
            for k in ("dim1", "dim2"):
                v = str(row.get(cols[k]) or "").strip() if k in cols else ""
                if v and v.lower() != "nan":
                    dims.append(v)
            q = str(row.get(qty) or "").strip().strip('"')
            line = {"item": item, "size": " x ".join(dims), "qty": int(float(q)) if q.replace(".", "", 1).isdigit() else q}
            if code != cols.get("upc") and "upc" in cols:
                u = str(row.get(cols["upc"]) or "").strip()
                if u and u.lower() != "nan":
                    line["upc"] = u
            elif code == cols.get("upc"):
                # a UPC-only file (Ariat): say which style and size the UPC is
                info = ariat_upc_info(item)
                if info:
                    line.update({"item": info["style"], "size": info["size"], "upc": item,
                                 "desc": ", ".join(x for x in (info["name"], info["colour"]) if x)})
            out.append(line)
        return out
    except Exception:       # noqa: BLE001 — the lines are for display only
        return []


def review_screenshot(driver, workspace: str, vendor: str, po: str, element=None) -> str:
    """Screenshot shown to the reviewer: the given element (a WebElement) on its
    own, or else the top of the page as the browser shows it.

    Deliberately NOT a stitched full-page capture — resizing the capture area
    makes these checkout pages re-lay themselves out mid-order."""
    path = os.path.join(debug_dir(workspace), f"review_{vendor}_{_safe_name(po)}.png")
    try:
        if element is not None:
            element.screenshot(path)
            return path
    except Exception as e:      # noqa: BLE001
        if is_browser_dead(e):
            raise
        log(f"[INFO] Element screenshot failed ({short_err(e)}) — capturing the page instead.")
    try:
        driver.execute_script("window.scrollTo(0, 0);")
        driver.save_screenshot(path)
        return path
    except Exception as e:      # noqa: BLE001
        if is_browser_dead(e):
            raise
        log(f"[WARN] Could not capture a review screenshot: {short_err(e)}")
        return ""


def prune_debug(workspace: str, keep_days: int = DEBUG_KEEP_DAYS,
                keep_files: int = DEBUG_KEEP_FILES) -> None:
    """Drop old dumps: anything older than keep_days, then the oldest beyond
    keep_files.  (The previous behaviour — Wrangler wiping every debug_* file
    in the folder at start-up — destroyed the other vendors' evidence.)"""
    try:
        d = os.path.join(workspace, DEBUG_DIRNAME)
        if not os.path.isdir(d):
            return
        items = []
        for name in os.listdir(d):
            p = os.path.join(d, name)
            if os.path.isfile(p) and name.lower().endswith((".png", ".html")):
                items.append((os.path.getmtime(p), p))
        items.sort(reverse=True)
        cutoff = time.time() - keep_days * 86400
        removed = 0
        for i, (mtime, p) in enumerate(items):
            if mtime < cutoff or i >= keep_files:
                try:
                    os.remove(p)
                    removed += 1
                except Exception:
                    pass
        if removed:
            log(f"[INFO] Pruned {removed} old debug file(s) from {d}.")
    except Exception as e:      # noqa: BLE001
        log(f"[WARN] Debug-file pruning failed: {short_err(e)}")


def debug_hold(driver, debug_port, context: str = "") -> str:
    """TSG_DEBUG only: keep the browser open for live inspection.
    Returns 'continue' or 'abort'.  Outside debug mode returns 'continue' at
    once — a failed order no longer ends the run (the cart guards make moving
    on safe)."""
    if not DEBUG:
        return "continue"
    lines = ["", f"[DEBUG_HOLD] {context}",
             f"[DEBUG_HOLD] Browser held open (DevTools on 127.0.0.1:{debug_port}).",
             "[DEBUG_HOLD] Type 'continue' to move to the next order, or 'abort' to end the run."]
    while True:
        kind, text = GATE.ask(lines)
        lines = []
        if kind == "eof":
            return "abort"
        resp = (text or "").strip().lower()
        if resp in ("continue", "abort"):
            log(f"[DEBUG_HOLD] {resp}.")
            return resp
        if resp:
            log(f"[DEBUG_HOLD] Unrecognised input '{resp}' — type 'continue' or 'abort'.")


# ─── Run report ───────────────────────────────────────────────────────────────

OK_STATUSES = ("placed", "already_placed", "dry_run_ok")

EXIT_OK = 0
EXIT_FATAL = 1          # could not even start (login, browser, workbook)
EXIT_INCOMPLETE = 3     # the run finished, but not every order was placed


class RunReport:
    """Per-order outcomes for one vendor run."""

    LABELS = {
        "placed": "PLACED",
        "already_placed": "already placed earlier",
        "dry_run_ok": "DRY RUN ok (not submitted)",
        "failed": "FAILED",
        "skipped": "SKIPPED",
        "unconfirmed": "NEEDS CHECK",
        "held": "HELD (needs your decision)",
    }

    def __init__(self, vendor: str, workspace: str):
        self.vendor = vendor
        self.workspace = workspace
        self.rows = []
        self.started = time.time()

    def add(self, po: str, client_po: str, status: str, detail: str = "",
            order_id: str = "", seconds: float = 0.0) -> None:
        row = {"po": str(po), "client_po": str(client_po), "status": status,
               "detail": str(detail or "")[:400], "order_id": str(order_id or ""),
               "seconds": round(float(seconds or 0), 1)}
        self.rows.append(row)
        log("[ORDER_RESULT] " + json.dumps(dict(row, vendor=self.vendor)))
        self._save()

    def _save(self) -> None:
        try:
            path = os.path.join(self.workspace, f"run_report_{self.vendor}.json")
            with open(path + ".tmp", "w", encoding="utf-8") as f:
                json.dump({"vendor": self.vendor,
                           "when": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                           "dry_run": DRY_RUN, "orders": self.rows}, f, indent=2)
            os.replace(path + ".tmp", path)
        except Exception:
            pass

    def mark_unreached(self, todo, why: str) -> int:
        """Give every order in `todo` that has no result yet a 'failed' row, so
        a run that was stopped part-way can never report 'everything placed'."""
        have = {r["po"] for r in self.rows}
        n = 0
        for o in todo:
            if str(o.get("po", "")) not in have:
                self.add(o.get("po", ""), o.get("client_po", ""), "failed", why)
                n += 1
        return n

    def stop_if_app_gone(self, todo) -> bool:
        """Call before starting each order.  True = start no further order:
        the app that started this run is no longer listening (console_lost),
        so nobody could review, stop or even see what happens next.  Every
        order not reached gets its row, so the run cannot count as complete."""
        if not console_lost():
            return False
        n = self.mark_unreached(todo, "not started — the app was closed while this run was working")
        if n:
            log(f"[WARN] The app stopped listening during this run — {n} order(s) were not started. "
                "Run this vendor again from the app; orders already placed are skipped.")
        return True

    def counts(self) -> dict:
        c = {}
        for r in self.rows:
            c[r["status"]] = c.get(r["status"], 0) + 1
        return c

    def exit_code(self) -> int:
        return EXIT_OK if all(r["status"] in OK_STATUSES for r in self.rows) else EXIT_INCOMPLETE

    def finish(self, exit_code=None) -> int:
        """Print the end-of-run summary and return the process exit code.

        exit_code: the code the script is about to end with when that is not
        the one the rows alone give (a run that could not sign in ends with
        EXIT_FATAL) — the summary line has to name the real one."""
        c = self.counts()
        mins = (time.time() - self.started) / 60.0
        log("")
        log("=" * 64)
        log(f"*** {self.vendor.upper()} RUN SUMMARY — {len(self.rows)} order(s), {mins:.1f} min ***")
        for st in ("placed", "dry_run_ok", "already_placed", "unconfirmed", "held", "failed", "skipped"):
            if c.get(st):
                log(f"  {self.LABELS[st]:<28} {c[st]}")
        problems = [r for r in self.rows if r["status"] not in OK_STATUSES]
        if problems:
            log("")
            log("  Orders that still need attention:")
            for r in problems:
                log(f"    - PO {r['po']} (client {r['client_po']}): "
                    f"{self.LABELS.get(r['status'], r['status'])} — {r['detail'] or 'no detail'}")
            log("")
            log("  Their PDFs/CSVs are kept. Fix the cause and run this vendor again —")
            log("  orders already placed are skipped automatically.")
        log("=" * 64)
        code = self.exit_code() if exit_code is None else exit_code
        log("[RUN_SUMMARY] " + json.dumps({"vendor": self.vendor, "counts": c,
                                           "exit_code": code, "dry_run": DRY_RUN}))
        return code


def names_number(path: str, number) -> bool:
    """True when the file's NAME contains `number` as a whole number.

    The upload and address files are found with '*<number>*' patterns; without
    this test order 2454 would also 'find' Order_No_24544_wrangler.xlsx, and
    client PO 31654 would pick up 316542.csv — another order's items or
    address."""
    num = str(number or "").strip()
    if not num:
        return False
    import re
    return re.search(r"(?<!\d)" + re.escape(num) + r"(?!\d)", os.path.basename(str(path))) is not None


def running_scripts(names) -> list:
    """Which of the script file names in `names` are running in ANOTHER Python
    process on this PC right now (matched on the process command line).

    Used to keep two automations off the same vendor account at once.  Returns
    [] when nothing matches — and also when the process list cannot be read, so
    a broken check can never block ordering by itself (it logs a warning)."""
    import subprocess
    wanted = [n for n in names if n]
    if not wanted:
        return []
    try:
        out = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-Command",
             "Get-CimInstance Win32_Process | Where-Object { $_.Name -like 'python*' -or $_.Name -eq 'py.exe' } | "
             "ForEach-Object { \"$($_.ProcessId)`t$($_.ParentProcessId)`t$($_.CommandLine)\" }"],
            capture_output=True, text=True, timeout=60).stdout
    except Exception as e:      # noqa: BLE001
        log(f"[WARN] Could not list running programs ({short_err(e)}) — not checking for other automations.")
        return []
    mine = {str(os.getpid()), str(os.getppid())}
    found = []
    for line in out.splitlines():
        parts = line.split("\t", 2)
        if len(parts) < 3 or parts[0].strip() in mine:
            continue
        low = parts[2].lower()
        for n in wanted:
            if n.lower() in low and n not in found:
                found.append(n)
    return found


def wait_while_running(names, what: str, why: str, max_minutes: float = 90, poll: float = 20) -> bool:
    """Wait until none of the scripts in `names` is running.  `what` names the
    other job for the operator, `why` says what would go wrong.  Returns True
    when the coast is clear, False if it is still running after max_minutes."""
    busy = running_scripts(names)
    if not busy:
        return True
    log(f"[WAIT] {what} is running on this PC ({', '.join(busy)}). {why}")
    log(f"[WAIT] Waiting for it to finish (up to {max_minutes:g} min) — nothing has been sent yet.")
    end = time.time() + max_minutes * 60
    last_note = time.time()
    while time.time() < end:
        time.sleep(poll)
        if not running_scripts(names):
            log(f"[WAIT] {what} has finished — continuing.")
            return True
        if time.time() - last_note >= 300:
            last_note = time.time()
            log(f"[WAIT] Still waiting for {what} to finish...")
    return False


def pm_number_problems(rows) -> list:
    """rows: iterable of (sheet_row, column_G_text) with G = '<PM number>-<client PO>'.

    One PM order holds exactly one customer PO, so the same PM number on two
    rows is always a slip in the list — and it usually means every row after it
    is one order off.  (2026-12-01: a repeated 171784 shifted ten rows; six
    vendor orders went out under the previous order's PM number.)
    Returns readable problems; an empty list means the column is consistent."""
    seen, out = {}, []
    for sheet_row, text in rows:
        text = str(text or "").strip()
        if "-" not in text:
            continue
        pm, rest = (p.strip() for p in text.split("-", 1))
        if not pm:
            continue
        if pm in seen and seen[pm][1] != rest:
            out.append(f"PM number {pm} is on row {seen[pm][0]} (PO {seen[pm][1]}) and again on "
                       f"row {sheet_row} (PO {rest})")
        else:
            seen.setdefault(pm, (sheet_row, rest))
    return out


def refuse_duplicate_pm_numbers(vendor: str, excel_path: str, workspace: str = None) -> bool:
    """Pre-flight for the vendor scripts.  Returns True — after saying why —
    when column G cannot be right and nothing should be sent to a vendor:

      * a PM number is on two rows of the sheet, or
      * a PM number on a row that was never placed is one the placed-orders
        record already ties to ANOTHER customer PO (an earlier batch's list, or
        numbers that are one order off).

    TSG_ALLOW_DUPLICATE_PM=1 turns the stop into a warning."""
    try:
        from openpyxl import load_workbook
        wb = load_workbook(excel_path, data_only=True, read_only=True)
        try:
            rows = [(i, (r[6] if len(r) > 6 else None))
                    for i, r in enumerate(wb.active.iter_rows(min_row=2, values_only=True), start=2)]
        finally:
            wb.close()
    except Exception as e:      # noqa: BLE001
        log(f"[WARN] Could not check column G for repeated PM numbers: {short_err(e)}")
        return False
    problems = pm_number_problems(rows)
    used_before = []
    if workspace:
        import tsg_runlog           # an unreadable record raises LedgerError: place nothing
        used_before = tsg_runlog.pm_number_conflicts(workspace, rows)
    if not problems and not used_before:
        return False
    log("")
    log("=" * 64)
    if problems:
        log(f"[PM_NUMBERS] {vendor}: column G of Processed_orders.xlsx repeats a PM number:")
        for p in problems:
            log(f"    - {p}")
        log("  Every order has its own PM number. A repeat usually means the numbers below it are")
        log("  one order off, so they would reach the vendor under the wrong PM number.")
    if used_before:
        log(f"[PM_NUMBERS] {vendor}: column G has PM numbers that already belong to other orders:")
        for p in used_before:
            log(f"    - {p}")
        log("  A PM number is never used for two customer POs. This usually means the PM-number list")
        log("  of an earlier batch was entered again, or the numbers are one order off.")
    if _truthy("TSG_ALLOW_DUPLICATE_PM"):
        log("  TSG_ALLOW_DUPLICATE_PM is set — continuing anyway.")
        log("=" * 64)
        return False
    log("  NOTHING was sent. Check the PM numbers against PM, fix column G, then run again.")
    log("=" * 64)
    return True


def order_hold(vendor: str, workspace: str, po, client_po) -> str:
    """Why an order must NOT be placed although nothing is recorded under its
    own column-G text — '' when it may go ahead.  The reason has been logged;
    the caller reports the order as 'held'.

      * the PM-number check against the Broberry admin found this row's PM
        number wrong (and nobody accepted it), or
      * the same CUSTOMER PO is already with this vendor under another
        column-G text (column G retyped after placing, or the same PDF
        processed again under a new PM number) and nobody has said it is a
        separate order.
    """
    import tsg_runlog
    bad = tsg_runlog.pm_check_mismatch(workspace, po)
    if bad:
        why = (f"its PM number does not match the Broberry admin ({bad.get('detail') or 'see the PM-number check'}) "
               "— correct column G and enter the PM numbers again")
        log(f"[PM_HOLD] PO {po}: {why}. NOT placed.")
        return why
    others = tsg_runlog.other_entries_for_client_po(workspace, po, client_po, vendor)
    if not others or tsg_runlog.repeat_allowed(workspace, po, vendor):
        return ""
    other_po, entry = others[-1]
    sent = ("was already sent to" if tsg_runlog.entry_status(entry) == tsg_runlog.STATUS_PLACED
            else "was already submitted (never confirmed) to")
    oid = str(entry.get("order_id") or "").strip()
    why = (f"customer PO {client_po} {sent} {vendor.title()} as PO {other_po} on {entry.get('when', '?')}"
           + (f" (order {oid})" if oid else "") + " — held so it is not ordered twice")
    log(f"[REPEAT_HOLD] PO {po}: {why}.")
    log("              The app asks about it at the start of the next vendor run: the SAME order "
        "(column G was changed) or a NEW order that reuses the PO number.")
    return why


def backfill_due(prior, col_m) -> str:
    """The vendor order number the record holds for a PLACED order whose row
    does not show it in column M yet — a run that died between recording the
    order and saving the sheet leaves exactly that.  '' when there is nothing
    to write (and always in a dry run, which changes nothing)."""
    if DRY_RUN or not prior:
        return ""
    oid = str(prior.get("order_id") or "").strip()
    if not oid or oid.upper() == "UNCONFIRMED":
        return ""
    import re
    shown = [t for t in re.split(r"[\s,;/]+", str(col_m or "")) if t]
    return "" if oid in shown else oid


def apply_order_limit(todo: list, report=None) -> list:
    """Honour TSG_HOLD_POS (leave the named POs out of this run) and
    TSG_ORDER_LIMIT (trial runs: keep only the first N orders).

    With a RunReport, every order left out gets a 'skipped' row — otherwise a
    run that deliberately handled only part of the batch ended with exit code
    0, which the app reads as "every order placed"."""
    def _po(o):
        return str(o.get("po", "") if isinstance(o, dict) else "").strip()

    def _left_out(orders, why):
        if report is None:
            return
        for o in orders:
            report.add(_po(o), o.get("client_po", "") if isinstance(o, dict) else "", "skipped", why)

    if HOLD_POS:
        held = [o for o in todo if _po(o).upper() in HOLD_POS]
        if held:
            log("[INFO] TSG_HOLD_POS: leaving " + ", ".join(_po(o) for o in held)
                + " out of this run (not placed, not recorded).")
            todo = [o for o in todo if _po(o).upper() not in HOLD_POS]
            _left_out(held, "left out of this run on purpose (TSG_HOLD_POS)")
    if ORDER_LIMIT and len(todo) > ORDER_LIMIT:
        log(f"[INFO] TSG_ORDER_LIMIT={ORDER_LIMIT}: handling the first {ORDER_LIMIT} of "
            f"{len(todo)} order(s) this run.")
        _left_out(todo[ORDER_LIMIT:], f"left out of this run on purpose (TSG_ORDER_LIMIT={ORDER_LIMIT})")
        return todo[:ORDER_LIMIT]
    return todo


# ─── One run per vendor ───────────────────────────────────────────────────────

_RUN_LOCKS = {}


def acquire_run_lock(name: str, workspace: str) -> bool:
    """Hold '<name> is running in this workspace' for the life of this process.

    False when another process already holds it.  It is an OS file lock, so
    Windows releases it by itself when the holder exits or is killed — it can
    never be left behind.  Two copies of one vendor script (a double-click, or
    a manual start while the app's pipeline is running) would otherwise work
    the same cart and the same order list side by side."""
    if name in _RUN_LOCKS:
        return True
    path = os.path.join(workspace, f".tsg_run_{name}.lock")
    try:
        fh = open(path, "a+b")
    except OSError as e:
        log(f"[WARN] Could not create the run lock ({short_err(e)}) — continuing without it.")
        return True
    try:
        fh.seek(0)
        if os.name == "nt":
            import msvcrt
            msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
        else:                                       # pragma: no cover
            import fcntl
            fcntl.flock(fh.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        fh.close()
        return False
    _RUN_LOCKS[name] = fh       # keep the handle (and with it the lock) alive
    return True


def release_run_lock(name: str) -> None:
    fh = _RUN_LOCKS.pop(name, None)
    if fh is not None:
        try:
            fh.close()          # closing the handle releases the lock
        except OSError:
            pass


def sheet_says_placed(vendor_cell: str, col_m: str, workspace: str):
    """Second line of defence behind the placed-orders record: column M of the
    order's row ("Order Number in vendor system").  Consulted only for an order
    the record knows nothing about.

    Returns (verdict, text of column M):
      ('', '')          column M is empty, or it settles nothing -> place as usual
      ('placed', m)     the row has ONE vendor and column M is filled: that
                        vendor's order number is already in the sheet
      ('unknown', m)    several vendors share the row, column M is filled, and
                        there is no placed-orders record at all — it cannot be
                        told whose number it is
    """
    m = str(col_m or "").strip()
    if not m or m.lower() in ("nan", "none"):
        return ("", "")
    cell = str(vendor_cell or "")
    try:
        import tsg_runlog
        several = "/" in cell or len(tsg_runlog.vendors_in_cell(cell)) > 1
    except Exception:           # noqa: BLE001
        several = "/" in cell
    if not several:
        return ("placed", m)
    ledger = os.path.join(workspace, "placed_orders.json")
    if not os.path.exists(ledger) and not os.path.exists(ledger + ".bak"):
        return ("unknown", m)
    return ("", "")


def preflight_stop(vendor: str, workspace: str, excel_path: str) -> bool:
    """The checks every vendor script makes before it reads its order list.
    Returns True — after saying why — when this run must not start."""
    if not acquire_run_lock(vendor, workspace):
        log("")
        log("=" * 64)
        log(f"[FATAL] {vendor}: another {vendor.title()} run is already working in this folder.")
        log("        This copy is stopping without doing anything — let the first one finish.")
        log("=" * 64)
        return True
    return refuse_duplicate_pm_numbers(vendor, excel_path, workspace)


def fatal(vendor: str, message: str, exc=None) -> int:
    """Log a run-level failure consistently; returns EXIT_FATAL."""
    log("")
    log("=" * 64)
    log(f"[FATAL] {vendor}: {message}")
    if exc is not None:
        log(f"        {short_err(exc)}")
        traceback.print_exc()
    log("=" * 64)
    return EXIT_FATAL
