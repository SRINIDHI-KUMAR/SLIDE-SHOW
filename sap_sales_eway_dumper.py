"""
Mondelez South Region — SAP Sales & E-Way Bill Dumper + Outlook Material Master Fetcher
========================================================================================
Reference architecture modeled on app.py (SAP GUI Scripting via win32com + auto Security Popup).

Workflow:
  1. Connect to active SAP GUI session (via win32com.client.GetObject("SAPGUI")).
  2. Download Sales Dump (T-Code: YOTC_IN_PRICE)  --> ready to paste into 'Sales Dump' & 'Sales Base File'.
  3. Download EWB Dump   (T-Code: ZEWAY_TOOL)     --> ready to paste into 'EWB Dump'.
  4. Check Outlook Classic Inbox for today's/yesterday's Material Master email attachment and replace if newer.

Note: Paste your exact recorded SAP GUI steps inside `run_sales_dump_steps()` and `run_eway_dump_steps()`.
"""

import os
import sys
import time
import shutil
import threading
import datetime
import ctypes
from ctypes import wintypes
import argparse


class SAPAuthenticationError(RuntimeError):
    """Raised when SAP GUI is not logged in, session expired, or MFA/SSO re-auth is required."""


# ---------------------------------------------------------------------------
# CONFIGURATION
# ---------------------------------------------------------------------------
DEFAULT_SYSTEM_NAME = ""  # Leave blank to attach to the primary active SAP session
DEFAULT_EXPORT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sap_dumps")

SALES_DUMP_FILENAME = "sales_{date_dot}.xls"
EWAY_DUMP_FILENAME = "ewaydump_{date_dot}.XLSX"
MATERIAL_MASTER_KEYWORDS = ["material master", "material_master", "sku master"]
SOUTH_PLANT_WILDCARDS = ["*7c", "*7z", "*7t", "*8r", "*8v", "*8y", "*8t", "*8u"]
SOUTH_7_CODES = {"IN7C", "IN7E", "IN7T", "IN7Z", "IN8R", "IN8V", "IN8Y"}


def _norm_hdr(s):
    return "".join(ch for ch in str(s or "").lower() if ch.isalnum())


# ---------------------------------------------------------------------------
# SAP & OUTLOOK AUTOMATION ENGINE
# ---------------------------------------------------------------------------
class SAPSalesEwayDumper:
    def __init__(self, export_dir=DEFAULT_EXPORT_DIR, system_name=DEFAULT_SYSTEM_NAME):
        self.export_dir = export_dir
        self.system_name = system_name
        os.makedirs(self.export_dir, exist_ok=True)

    def log(self, msg, level="INFO"):
        ts = datetime.datetime.now().strftime("%H:%M:%S")
        print(f"[{ts}] [{level}] {msg}")

    # -----------------------------------------------------------------------
    # 1. CONNECT & VALIDATE SAP GUI SESSION (No credential storage / MFA safe)
    # -----------------------------------------------------------------------
    def validate_sap_session(self, session):
        """
        Verify that an attached SAP GUI session is actually authenticated and usable
        (not on the login screen, not expired, and not showing an auth error).
        Never bypasses SSO/MFA or stores credentials.
        """
        try:
            info = session.Info
            user = str(getattr(info, "User", "") or "").strip()
            sys_name = str(getattr(info, "SystemName", "") or "").strip()
            tcode = str(getattr(info, "Transaction", "") or "").strip()
            client = str(getattr(info, "Client", "") or "").strip()
        except Exception as e:
            raise SAPAuthenticationError(
                f"SAP session appears expired or disconnected (cannot read session.Info): {e}"
            ) from e

        # Detect SAP login screen directly
        try:
            session.findById("wnd[0]/usr/txtRSYST-BNAME")
            raise SAPAuthenticationError(
                "SAP session is on the login screen (unauthenticated / expired). Please complete SSO/login manually."
            )
        except SAPAuthenticationError:
            raise
        except Exception:
            pass

        if not user:
            raise SAPAuthenticationError(
                "SAP session has no active logged-in user (session expired or pending SSO/MFA). Please log in manually."
            )

        self.log(f"SAP session validated: System={sys_name}, Client={client}, User={user}, TCode={tcode}", "SUCCESS")
        return {"system": sys_name, "client": client, "user": user, "transaction": tcode}

    def read_status_bar(self, session):
        """Return (msg_type, msg_text) from SAP status bar wnd[0]/sbar."""
        try:
            sb = session.findById("wnd[0]/sbar")
            return str(getattr(sb, "MessageType", "") or "").strip().upper(), str(getattr(sb, "Text", "") or "").strip()
        except Exception:
            return "", ""

    def wait_until_ready(self, session, timeout_sec=180):
        """Wait for SAP session.Busy to clear with timeout."""
        start = time.time()
        while getattr(session, "Busy", False):
            if time.time() - start > timeout_sec:
                raise TimeoutError(f"SAP session stayed busy for over {timeout_sec}s.")
            time.sleep(1.0)

    def _check_sbar_for_abort(self, session, context):
        mtype, mtext = self.read_status_bar(session)
        if mtype in ("E", "A"):
            raise RuntimeError(f"SAP {context} error [{mtype}]: {mtext}")
        low = mtext.lower()
        if any(p in low for p in ("no authorization", "you are not authorized", "session expired", "log on again")):
            raise SAPAuthenticationError(f"SAP {context} auth/permission error: {mtext}")
        if any(p in low for p in ("no data", "no list", "no records found", "no entries found")):
            raise RuntimeError(f"SAP {context} returned no data: {mtext}")
        if mtext:
            self.log(f"SAP status ({context}) [{mtype or 'I'}]: {mtext}")

    def connect_sap_session(self):
        try:
            import pythoncom
            import win32com.client
        except ImportError:
            raise RuntimeError("pywin32 is required. Run: python -m pip install pywin32")

        pythoncom.CoInitialize()
        self.log("Attaching to active SAP GUI session...")

        try:
            sap_gui_auto = win32com.client.GetObject("SAPGUI")
        except Exception as e:
            raise SAPAuthenticationError("SAP GUI is not running. Please open SAP Logon and log in first.") from e

        application = getattr(sap_gui_auto, "GetScriptingEngine", None)
        if not application:
            raise RuntimeError(
                "SAP GUI Scripting is disabled. Enable it in SAP Logon -> Alt+F12 -> Options -> Accessibility & Scripting."
            )

        if application.Children.Count == 0:
            raise SAPAuthenticationError("No open SAP connections found. Please log in to your SAP system.")

        session = None
        for i in range(application.Children.Count):
            conn = application.Children(i)
            for j in range(conn.Children.Count):
                sess = conn.Children(j)
                try:
                    sess_sys = sess.Info.SystemName
                    if self.system_name and sess_sys.strip().upper() == self.system_name.strip().upper():
                        session = sess
                        break
                except Exception:
                    pass
            if session:
                break

        if not session:
            session = application.Children(0).Children(0)

        self.validate_sap_session(session)

        try:
            session.findById("wnd[0]").maximize()
        except Exception:
            pass

        return session

    # -----------------------------------------------------------------------
    # 1b. EXPORT VALIDATION & ATOMIC COMMIT HELPERS (Never overwrite good dumps)
    # -----------------------------------------------------------------------
    def _staging_path(self, target_path):
        staging_dir = os.path.join(os.path.dirname(target_path), "_staging")
        os.makedirs(staging_dir, exist_ok=True)
        # Unique timestamped filename prevents SAP 'Access denied sy-subrc: 15'
        # when an earlier Excel/OneDrive lock still holds the previous staged file.
        stem, ext = os.path.splitext(os.path.basename(target_path))
        ts = datetime.datetime.now().strftime("%H%M%S")
        return os.path.join(staging_dir, f"{stem}_{ts}{ext}")

    def validate_sales_export(self, filepath):
        """Validate SAP YOTC_IN_PRICE tab-delimited export before committing."""
        if not os.path.exists(filepath):
            raise RuntimeError(f"Sales dump file missing: {filepath}")
        size = os.path.getsize(filepath)
        if size < 100:
            raise RuntimeError(f"Sales dump file appears empty/incomplete ({size} bytes): {filepath}")

        south_hits = 0
        for enc in ("utf-16-le", "utf-8-sig", "utf-8", "cp1252"):
            try:
                with open(filepath, "r", encoding=enc, errors="strict") as f:
                    for line in f:
                        parts = [p.strip() for p in line.split("\t")]
                        if len(parts) < 10:
                            continue
                        for p in parts[:3]:
                            if "-" in p and p.split("-", 1)[0].strip() in SOUTH_7_CODES:
                                south_hits += 1
                                break
                if south_hits > 0:
                    return south_hits
            except Exception:
                continue

        raise RuntimeError(
            f"Sales dump validation failed: no valid South Depot rows found in {filepath} ({size:,} bytes)."
        )

    def validate_eway_export(self, filepath):
        """Validate SAP ZEWAY_TOOL .XLSX export before committing."""
        if not os.path.exists(filepath):
            raise RuntimeError(f"EWB dump file missing: {filepath}")
        size = os.path.getsize(filepath)
        if size < 500:
            raise RuntimeError(f"EWB dump file appears empty/incomplete ({size} bytes): {filepath}")

        if filepath.lower().endswith((".xlsx", ".xlsm")):
            import openpyxl
            wb = None
            last_err = None
            for attempt in range(4):
                self.close_excel_if_open(filepath)
                try:
                    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
                    break
                except PermissionError as pe:
                    last_err = pe
                    time.sleep(1.5)
                except Exception as e:
                    raise RuntimeError(f"EWB XLSX export is corrupted or unreadable: {e}") from e
            if wb is None:
                raise RuntimeError(f"EWB XLSX export is still locked by Excel/OneDrive: {last_err}") from last_err
            try:
                ws = wb.active
                hdr = None
                data_rows = 0
                for i, r in enumerate(ws.iter_rows(values_only=True)):
                    if i == 0:
                        hdr = [_norm_hdr(c) for c in r]
                        continue
                    if any(c is not None and str(c).strip() != "" for c in r):
                        data_rows += 1
                if not hdr:
                    raise RuntimeError("EWB XLSX export has no header row.")
                has_inv = any("invoice" in h or "billing" in h for h in hdr)
                has_ewb = any("eway" in h or "ewb" in h for h in hdr)
                if not (has_inv and has_ewb):
                    raise RuntimeError(f"EWB XLSX export missing expected Invoice/EWB headers. Found: {hdr[:15]}")
                if data_rows == 0:
                    raise RuntimeError("EWB XLSX export contains header only (0 data rows).")
                return data_rows
            finally:
                wb.close()

        # Fallback text validation
        lines = 0
        for enc in ("utf-16-le", "utf-8-sig", "utf-8", "cp1252"):
            try:
                with open(filepath, "r", encoding=enc, errors="strict") as f:
                    for line in f:
                        if "\t" in line and line.strip():
                            lines += 1
                if lines > 1:
                    return lines - 1
            except Exception:
                continue
        raise RuntimeError(f"EWB export validation failed: insufficient data in {filepath}.")

    def _commit_staged_file(self, staged_path, target_path):
        last_err = None
        for attempt in range(5):
            self.close_excel_if_open(staged_path)
            self.close_excel_if_open(target_path)
            try:
                if os.path.exists(target_path):
                    os.remove(target_path)
                shutil.move(staged_path, target_path)
                self.log(f"Validated & committed dump -> {target_path} ({os.path.getsize(target_path):,} bytes)", "SUCCESS")
                return
            except PermissionError as ex:
                last_err = ex
                time.sleep(1.5)
        raise last_err

    # -----------------------------------------------------------------------
    # 2. EXCEL LOCK & SAP SECURITY POPUP HELPERS (From app.py)
    # -----------------------------------------------------------------------
    def close_excel_if_open(self, filepath):
        """Close workbook by both local path and filename (handles OneDrive URLs)."""
        try:
            import win32com.client
            xl = win32com.client.GetObject(None, "Excel.Application")
            target_abs = os.path.abspath(filepath).lower()
            target_name = os.path.basename(filepath).lower()
            for wb in list(xl.Workbooks):
                try:
                    full_l = str(wb.FullName or "").lower()
                    name_l = str(wb.Name or "").lower()
                    if full_l == target_abs or name_l == target_name:
                        wb.Close(SaveChanges=False)
                        self.log(f"Closed open Excel file: {os.path.basename(filepath)}")
                        time.sleep(0.8)
                except Exception:
                    continue
        except Exception:
            pass

    def _force_foreground(self, user32, hwnd):
        """Reliably bring a modal dialog to foreground (bypasses Windows focus lock from worker thread)."""
        try:
            kernel32 = ctypes.windll.kernel32
            cur_tid = kernel32.GetCurrentThreadId()
            fg_hwnd = user32.GetForegroundWindow()
            fg_tid = user32.GetWindowThreadProcessId(fg_hwnd, None) if fg_hwnd else 0
            tgt_tid = user32.GetWindowThreadProcessId(hwnd, None)
            attached_fg = False
            attached_tgt = False
            if fg_tid and fg_tid != cur_tid:
                attached_fg = bool(user32.AttachThreadInput(cur_tid, fg_tid, True))
            if tgt_tid and tgt_tid != cur_tid:
                attached_tgt = bool(user32.AttachThreadInput(cur_tid, tgt_tid, True))
            user32.ShowWindow(hwnd, 9)  # SW_RESTORE
            user32.BringWindowToTop(hwnd)
            user32.SetForegroundWindow(hwnd)
            user32.SetActiveWindow(hwnd)
            if attached_tgt:
                user32.AttachThreadInput(cur_tid, tgt_tid, False)
            if attached_fg:
                user32.AttachThreadInput(cur_tid, fg_tid, False)
        except Exception:
            pass

    def _send_alt_a(self, user32):
        """Send Alt+A (triggers the underlined 'A' accelerator on the 'Allow' button)."""
        VK_MENU = 0x12
        VK_A = 0x41
        KEYEVENTF_KEYUP = 0x0002
        user32.keybd_event(VK_MENU, 0, 0, 0)
        time.sleep(0.05)
        user32.keybd_event(VK_A, 0, 0, 0)
        time.sleep(0.05)
        user32.keybd_event(VK_A, 0, KEYEVENTF_KEYUP, 0)
        time.sleep(0.05)
        user32.keybd_event(VK_MENU, 0, KEYEVENTF_KEYUP, 0)

    def handle_sap_security_popup(self, action="allow"):
        """
        Auto-clicks 'Allow' on native & modern SAP GUI Security dialogs (7.50 / 7.70 / 8.00).
        Uses 4 escalating methods so it works even when 'Deny' has focus or Quartz/Belize theme
        uses owner-drawn buttons:
          1. Win32 BM_CLICK + WM_LBUTTONDOWN/UP on the 'Allow' button handle
          2. Win32 WM_COMMAND with Allow control ID
          3. Forced foreground + keyboard Alt+A (&Allow accelerator)
          4. WScript.Shell AppActivate + SendKeys('%a')
        """
        user32 = ctypes.windll.user32
        EnumWindowsProc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        EnumChildProc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        found = {"hwnd": None, "title": ""}

        # Fast exact lookup first
        exact_hwnd = user32.FindWindowW(None, "SAP GUI Security")
        if exact_hwnd and user32.IsWindowVisible(exact_hwnd):
            found["hwnd"] = exact_hwnd
            found["title"] = "SAP GUI Security"
        else:
            def enum_cb(hwnd, extra):
                if user32.IsWindowVisible(hwnd):
                    length = user32.GetWindowTextLengthW(hwnd)
                    if length > 0:
                        buf = ctypes.create_unicode_buffer(length + 1)
                        user32.GetWindowTextW(hwnd, buf, length + 1)
                        if "sap gui security" in buf.value.lower():
                            found["hwnd"] = hwnd
                            found["title"] = buf.value
                            return False
                return True
            user32.EnumWindows(EnumWindowsProc(enum_cb), 0)

        hwnd = found["hwnd"]
        if not hwnd:
            return False

        want_allow = action.lower() == "allow"
        target_btn = {"hwnd": None}

        def enum_child(ch, extra):
            cls_buf = ctypes.create_unicode_buffer(64)
            user32.GetClassNameW(ch, cls_buf, 64)
            txt_buf = ctypes.create_unicode_buffer(128)
            user32.GetWindowTextW(ch, txt_buf, 128)
            txt = txt_buf.value.replace("&", "").strip().lower()
            cls_low = cls_buf.value.lower()
            if "button" in cls_low or txt in ("allow", "deny", "yes", "ok"):
                if want_allow and txt in ("allow", "yes", "ok"):
                    target_btn["hwnd"] = ch
                    return False
                if not want_allow and txt == "deny":
                    target_btn["hwnd"] = ch
                    return False
            return True

        user32.EnumChildWindows(hwnd, EnumChildProc(enum_child), 0)

        # Force dialog to foreground first
        self._force_foreground(user32, hwnd)
        time.sleep(0.1)

        # Method 1 & 2: Direct Win32 button click messages
        btn = target_btn["hwnd"]
        if btn:
            user32.PostMessageW(btn, 0x00F5, 0, 0)  # BM_CLICK
            user32.PostMessageW(btn, 0x0201, 1, 0x000A000A)  # WM_LBUTTONDOWN
            user32.PostMessageW(btn, 0x0202, 0, 0x000A000A)  # WM_LBUTTONUP
            time.sleep(0.25)
            if user32.IsWindowVisible(hwnd):
                try:
                    ctrl_id = user32.GetDlgCtrlID(btn)
                    user32.PostMessageW(hwnd, 0x0111, ctrl_id, btn)  # WM_COMMAND
                except Exception:
                    pass
                time.sleep(0.2)

        # Method 3: Keyboard Alt+A (&Allow accelerator — works even on custom/owner-drawn buttons)
        if want_allow and user32.IsWindowVisible(hwnd):
            self._force_foreground(user32, hwnd)
            time.sleep(0.1)
            self._send_alt_a(user32)
            time.sleep(0.25)

        # Method 4: WScript.Shell AppActivate + SendKeys('%a') fallback
        if want_allow and user32.IsWindowVisible(hwnd):
            try:
                import win32com.client
                wsh = win32com.client.Dispatch("WScript.Shell")
                if wsh.AppActivate("SAP GUI Security"):
                    time.sleep(0.1)
                    wsh.SendKeys("%a")
                    time.sleep(0.25)
            except Exception:
                pass

        # If still open after all 4 methods, try Left Arrow + Space (Allow is 1 button left of Deny)
        if want_allow and user32.IsWindowVisible(hwnd):
            try:
                self._force_foreground(user32, hwnd)
                VK_LEFT, VK_SPACE, KEYUP = 0x25, 0x20, 0x0002
                user32.keybd_event(VK_LEFT, 0, 0, 0)
                time.sleep(0.05)
                user32.keybd_event(VK_LEFT, 0, KEYUP, 0)
                time.sleep(0.1)
                user32.keybd_event(VK_SPACE, 0, 0, 0)
                time.sleep(0.05)
                user32.keybd_event(VK_SPACE, 0, KEYUP, 0)
                time.sleep(0.2)
            except Exception:
                pass

        closed = not user32.IsWindowVisible(hwnd)
        self.log(f"SAP GUI Security popup handled (method={'win32+kbd' if btn else 'kbd-alt-a'}, closed={closed}).")
        return True

    def _start_security_watcher(self, stop_event):
        """
        Starts a background thread (with COM initialized) that clicks 'Allow' on
        SAP GUI Security popups WHILE blocking COM calls like btn[11].press() wait.
        """
        def _watch():
            try:
                import pythoncom
                pythoncom.CoInitialize()
            except Exception:
                pass
            clicks = 0
            while not stop_event.is_set():
                try:
                    if self.handle_sap_security_popup("allow"):
                        clicks += 1
                        self.log(f"[Watcher] Auto-allowed SAP GUI Security popup #{clicks}.")
                        time.sleep(0.6)
                        continue
                except Exception as ex:
                    self.log(f"[Watcher] Warning: {ex}", "WARN")
                stop_event.wait(0.25)
            try:
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass

        t = threading.Thread(target=_watch, daemon=True)
        t.start()
        return t

    def auto_allow_security_popups(self, target_path=None, max_wait_sec=20):
        """
        Polls for multiple back-to-back 'SAP GUI Security' dialogs (e.g. Allow -> Allow)
        and auto-clicks Allow until the target file appears and no popup remains.
        """
        clicks = 0
        start = time.time()
        last_click_at = start
        while (time.time() - start) < max_wait_sec:
            if self.handle_sap_security_popup("allow"):
                clicks += 1
                last_click_at = time.time()
                self.log(f"Auto-allowed SAP GUI Security popup #{clicks}.")
                time.sleep(1.0)
                continue
            # If file already exists & is non-empty and no new popup appeared for 3s, stop polling
            if target_path and os.path.exists(target_path) and os.path.getsize(target_path) > 0:
                if (time.time() - last_click_at) >= 3.0:
                    break
            time.sleep(0.5)
        return clicks

    def save_local_file_with_tabs(self, session, target_path):
        """Standard SAP Local File (mbar -> Export -> Local File) -> Text with Tabs -> Save."""
        self.close_excel_if_open(target_path)
        directory = os.path.dirname(target_path)
        filename = os.path.basename(target_path)

        # Open Local File dialog (recorded menu path, fallback to %PC)
        try:
            session.findById("wnd[0]/mbar/menu[0]/menu[3]/menu[2]").select()
            time.sleep(1.5)
        except Exception:
            session.findById("wnd[0]/tbar[0]/okcd").text = "%PC"
            session.findById("wnd[0]").sendVKey(0)
            time.sleep(1.5)

        # Select 'Text with Tabs' in SAPLSPO5:0150
        base = "wnd[1]/usr/subSUBSCREEN_STEPLOOP:SAPLSPO5:0150/sub:SAPLSPO5:0150"
        try:
            session.findById(f"{base}/radSPOPLI-SELFLAG[1,0]").select()
        except Exception:
            pass
        session.findById("wnd[1]").sendVKey(0)
        time.sleep(1.5)

        # Start background watcher BEFORE pressing Save so blocking COM call gets auto-allowed
        stop_ev = threading.Event()
        watcher = self._start_security_watcher(stop_ev)
        try:
            # Enter Directory & Filename (Replace button btn[11], fallback btn[0])
            session.findById("wnd[1]/usr/ctxtDY_PATH").text = directory
            session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = filename
            try:
                session.findById("wnd[1]/tbar[0]/btn[11]").press()
            except Exception:
                session.findById("wnd[1]/tbar[0]/btn[0]").press()
            time.sleep(1.0)
            self.auto_allow_security_popups(target_path=target_path, max_wait_sec=15)
        finally:
            stop_ev.set()
            watcher.join(timeout=2)

        if not os.path.exists(target_path) or os.path.getsize(target_path) == 0:
            raise RuntimeError(f"SAP export failed or created empty file: {target_path}")
        self.log(f"Saved dump -> {target_path} ({os.path.getsize(target_path):,} bytes)", "SUCCESS")

    # -----------------------------------------------------------------------
    # 3. SALES DUMP (T-Code: YOTC_IN_PRICE, Variant: sales_SB)
    # -----------------------------------------------------------------------
    def run_sales_dump_steps(self, session, target_path, from_date=None, to_date=None):
        """
        Executes SAP T-Code yotc_in_price using variant 'sales_SB' for today's date
        (setting BOTH S_FKDAT-LOW and S_FKDAT-HIGH), exports via Local File
        (Text with Tabs) to target_path (sales_DD.MM.YYYY.xls).
        """
        today = datetime.date.today()
        if not from_date:
            from_date = today.strftime("%m/%d/%Y")
        if not to_date:
            to_date = from_date

        self.log(f"Running Daily Sales Dump (yotc_in_price | Variant: sales_SB) {from_date} -> {to_date}...")
        try:
            session.findById("wnd[0]").resizeWorkingPane(144, 26, False)
        except Exception:
            session.findById("wnd[0]").maximize()

        session.findById("wnd[0]/tbar[0]/okcd").text = "/nyotc_in_price"
        session.findById("wnd[0]").sendVKey(0)
        time.sleep(1.5)

        # Load Variant 'sales_SB'
        try:
            session.findById("wnd[0]/tbar[1]/btn[17]").press()
        except Exception:
            session.findById("wnd[0]").sendVKey(17)
        time.sleep(1.0)
        session.findById("wnd[1]/usr/txtV-LOW").text = "sales_SB"
        try:
            session.findById("wnd[1]/usr/txtENAME-LOW").text = ""
        except Exception:
            pass
        session.findById("wnd[1]/tbar[0]/btn[8]").press()
        time.sleep(1.0)

        # Set BOTH Posting Date LOW and HIGH (prevents 'Lower limit is greater than upper limit')
        session.findById("wnd[0]/usr/ctxtS_FKDAT-LOW").text = from_date
        try:
            session.findById("wnd[0]/usr/ctxtS_FKDAT-HIGH").text = to_date
        except Exception:
            pass
        # Confirm plant selection popup if recorded variant triggers multi-select dialog
        try:
            session.findById("wnd[0]/usr/btn%_S_WERKS_%_APP_%-VALU_PUSH").press()
            time.sleep(0.6)
            session.findById("wnd[1]/tbar[0]/btn[8]").press()
            time.sleep(0.6)
        except Exception:
            pass
        session.findById("wnd[0]").sendVKey(0)
        time.sleep(0.5)

        # Execute report (F8)
        session.findById("wnd[0]/tbar[1]/btn[8]").press()
        time.sleep(2.0)
        self.wait_until_ready(session, timeout_sec=180)
        self._check_sbar_for_abort(session, "Sales Dump")

        # Export to staging path, validate, and only then overwrite target_path
        staged_path = self._staging_path(target_path)
        self.save_local_file_with_tabs(session, staged_path)
        row_cnt = self.validate_sales_export(staged_path)
        self.log(f"Sales dump validation passed ({row_cnt:,} South depot rows).", "SUCCESS")
        self._commit_staged_file(staged_path, target_path)

    # -----------------------------------------------------------------------
    # 4. E-WAY BILL DUMP (T-Code: ZEWAY_TOOL, Variant: pending_SB, Export: &XXL)
    # -----------------------------------------------------------------------
    def run_eway_dump_steps(self, session, target_path):
        """
        Executes SAP T-Code ZEWAY_TOOL using variant 'pending_SB' from 1st of month
        to today, and exports via &MB_EXPORT -> &XXL to target_path (eway_DD.MM.YYYY.XLSX).
        """
        today = datetime.date.today()
        first_of_month = today.replace(day=1).strftime("%m/%d/%Y")
        to_date = today.strftime("%m/%d/%Y")

        self.log(f"Running E-Way Bill Dump (ZEWAY_TOOL | Variant: pending_SB) {first_of_month} -> {to_date}...")
        try:
            session.findById("wnd[0]").resizeWorkingPane(144, 26, False)
        except Exception:
            session.findById("wnd[0]").maximize()

        session.findById("wnd[0]/tbar[0]/okcd").text = "/nZEWAY_TOOL"
        session.findById("wnd[0]").sendVKey(0)
        time.sleep(1.5)

        # Load Variant 'pending_SB'
        session.findById("wnd[0]/tbar[1]/btn[17]").press()
        time.sleep(1.0)
        session.findById("wnd[1]/usr/txtV-LOW").text = "pending_SB"
        try:
            session.findById("wnd[1]/usr/txtENAME-LOW").text = ""
        except Exception:
            pass
        session.findById("wnd[1]/tbar[0]/btn[8]").press()
        time.sleep(1.0)

        session.findById("wnd[0]/usr/ctxtSO_DATS-LOW").text = first_of_month
        session.findById("wnd[0]/usr/ctxtSO_DATS-HIGH").text = to_date

        # Execute report (F8)
        session.findById("wnd[0]/tbar[1]/btn[8]").press()
        time.sleep(2.0)
        self.wait_until_ready(session, timeout_sec=180)
        self._check_sbar_for_abort(session, "EWB Dump")

        # Export via ALV Toolbar (&MB_EXPORT -> &XXL) to staging path first
        staged_path = self._staging_path(target_path)
        staged_dir = os.path.dirname(staged_path)
        staged_name = os.path.basename(staged_path)
        self.close_excel_if_open(staged_path)
        shell = session.findById("wnd[0]/usr/cntlCUSTOM/shellcont/shell")
        shell.pressToolbarContextButton("&MB_EXPORT")
        shell.selectContextMenuItem("&XXL")
        time.sleep(2.0)

        # Start background watcher BEFORE pressing Save so blocking COM call gets auto-allowed
        stop_ev = threading.Event()
        watcher = self._start_security_watcher(stop_ev)
        try:
            for _ in range(3):
                try:
                    session.findById("wnd[1]/usr/ctxtDY_PATH").text = staged_dir
                    session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = staged_name
                    session.findById("wnd[1]/tbar[0]/btn[11]").press()
                    break
                except Exception:
                    try:
                        session.findById("wnd[1]/tbar[0]/btn[0]").press()
                        time.sleep(1.0)
                    except Exception:
                        time.sleep(1.0)

            time.sleep(1.5)
            # Auto-click Allow on both back-to-back SAP GUI Security popups (Allow -> Allow)
            self.auto_allow_security_popups(target_path=staged_path, max_wait_sec=20)
        finally:
            stop_ev.set()
            watcher.join(timeout=2)

        # SAP XXL auto-opens Excel when done; close it cleanly so pipeline can validate it
        time.sleep(2.0)
        self.close_excel_if_open(staged_path)
        row_cnt = self.validate_eway_export(staged_path)
        self.log(f"EWB dump validation passed ({row_cnt:,} records).", "SUCCESS")
        self._commit_staged_file(staged_path, target_path)

    # -----------------------------------------------------------------------
    # 5. OUTLOOK CLASSIC: CHECK MATERIAL MASTER MAIL (TODAY OR YESTERDAY)
    # -----------------------------------------------------------------------
    def check_material_master_mail(self):
        """
        Checks Outlook Classic Inbox for emails received today or yesterday matching
        Material Master keywords, and saves the latest Excel attachment into export_dir.
        """
        try:
            import win32com.client
        except ImportError:
            self.log("pywin32 not available; skipping Outlook check.", "WARN")
            return None

        self.log("Checking Outlook Classic Inbox for Material Master mail (today/yesterday)...")
        outlook = win32com.client.Dispatch("Outlook.Application")
        ns = outlook.GetNamespace("MAPI")
        inbox = ns.GetDefaultFolder(6)  # 6 = olFolderInbox
        messages = inbox.Items
        messages.Sort("[ReceivedTime]", True)

        today = datetime.date.today()
        yesterday = today - datetime.timedelta(days=1)

        checked = 0
        for msg in messages:
            if checked >= 150:
                break
            checked += 1
            try:
                rec_dt = msg.ReceivedTime.date()
                if rec_dt < yesterday:
                    break
                subj = str(getattr(msg, "Subject", "") or "").lower()
                if any(kw in subj for kw in MATERIAL_MASTER_KEYWORDS):
                    for att in msg.Attachments:
                        fname = str(att.FileName or "")
                        if fname.lower().endswith((".xlsx", ".xlsb", ".xls")):
                            dest = os.path.join(self.export_dir, fname)
                            self.close_excel_if_open(dest)
                            att.SaveAsFile(dest)
                            self.log(f"Updated Material Master from Outlook ({rec_dt}): {dest}", "SUCCESS")
                            return dest
            except Exception:
                continue

        self.log("No new Material Master email found for today or yesterday.", "INFO")
        return None

    # -----------------------------------------------------------------------
    # 5b. APPEND DAILY SALES TO BASE FILE & UPDATE EWB (COLS T & U)
    # -----------------------------------------------------------------------
    def append_sales_and_update_ewb(self, sales_dump_path, ewb_dump_path, tracker_xlsx_path=None):
        """
        1. Reads today's SAP Sales Dump (tab-delimited UTF-16LE/UTF-8) and appends
           only new (Inv. No + SKU Code) rows into 'Sales Base File'.
        2. Reads EWB Dump (1st of month to today) and updates Column T (EWB No.)
           and Column U (EWB Date) by matching Inv. No.
           Rows where Column T is blank = Billed but Not Dispatched.
        """
        import openpyxl

        if not tracker_xlsx_path or not os.path.exists(tracker_xlsx_path):
            self.log("Tracker .xlsx not specified; skipping append step (dumps saved in project folder).", "INFO")
            return

        # Parse EWB Dump (Invoice document No. -> EWB No, EWB Date)
        ewb_lookup = {}
        if os.path.exists(ewb_dump_path):
            with open(ewb_dump_path, "r", encoding="utf-16-le", errors="replace") as f:
                for line in f:
                    parts = [p.strip() for p in line.split("\t")]
                    if len(parts) > 12 and parts[3].isdigit():
                        ewb_lookup[parts[3]] = (parts[11], parts[12])

        wb = openpyxl.load_workbook(tracker_xlsx_path)
        ws = wb["Sales Base File"]
        existing_keys = set()
        for r in range(8, ws.max_row + 1):
            inv = str(ws.cell(r, 5).value or "").strip()
            sku = str(ws.cell(r, 9).value or "").strip()
            if inv:
                existing_keys.add((inv, sku))
            # Update Col T (20) & Col U (21) from EWB Dump
            if inv in ewb_lookup and not ws.cell(r, 20).value:
                ws.cell(r, 20).value = ewb_lookup[inv][0]
                ws.cell(r, 21).value = ewb_lookup[inv][1]

        # Append new daily sales rows
        appended = 0
        if os.path.exists(sales_dump_path):
            with open(sales_dump_path, "r", encoding="utf-16-le", errors="replace") as f:
                for line in f:
                    parts = [p.strip() for p in line.split("\t")]
                    if len(parts) >= 12 and parts[0][:2] == "IN":
                        inv = parts[4]
                        sku = parts[8]
                        if (inv, sku) not in existing_keys:
                            ewb_no, ewb_dt = ewb_lookup.get(inv, (None, None))
                            ws.append([
                                None, parts[0], parts[1], parts[3], inv, parts[5],
                                parts[6], parts[7], sku, parts[9], parts[10], parts[11],
                                None, None, parts[11], None, None, None, None, ewb_no, ewb_dt
                            ])
                            existing_keys.add((inv, sku))
                            appended += 1

        wb.save(tracker_xlsx_path)
        self.log(f"Appended {appended} new daily sales rows and synced EWB Cols T/U.", "SUCCESS")

    # -----------------------------------------------------------------------
    # 6. MAIN RUNNER
    # -----------------------------------------------------------------------
    def run(self, simulate=False, check_mail=True):
        today_dot = datetime.datetime.now().strftime("%d.%m.%Y")
        sales_path = os.path.join(self.export_dir, SALES_DUMP_FILENAME.format(date_dot=today_dot))
        eway_path = os.path.join(self.export_dir, EWAY_DUMP_FILENAME.format(date_dot=today_dot))

        if simulate:
            self.log("=== SIMULATION MODE (No live SAP / Outlook calls) ===")
            self.log(f"[SIM] Would validate SAP session (User, System, not login screen / expired).")
            self.log(f"[SIM] Would export Sales Dump -> _staging -> validate -> {sales_path}")
            self.log(f"[SIM] Would export EWB Dump   -> _staging -> validate -> {eway_path}")
            if check_mail:
                self.log("[SIM] Would scan Outlook Classic Inbox (today/yesterday) for Material Master attachment.")
            self.log("=== Simulation complete ===")
            return {"sales_path": sales_path, "eway_path": eway_path, "material_master": None}

        session = self.connect_sap_session()
        self.run_sales_dump_steps(session, sales_path)
        self.run_eway_dump_steps(session, eway_path)
        mat_path = self.check_material_master_mail() if check_mail else None

        return {"sales_path": sales_path, "eway_path": eway_path, "material_master": mat_path}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="SAP Sales & EWB Dumper + Outlook Material Master Checker")
    parser.add_argument("--simulate", action="store_true", help="Run in simulation mode without SAP/Outlook")
    parser.add_argument("--check-session", action="store_true", help="Only verify SAP GUI scripting & authenticated session")
    parser.add_argument("--no-mail", action="store_true", help="Skip Outlook Classic Material Master check")
    parser.add_argument("--out", default=DEFAULT_EXPORT_DIR, help="Output folder for SAP dumps")
    args = parser.parse_args()

    dumper = SAPSalesEwayDumper(export_dir=args.out)
    if args.check_session:
        try:
            dumper.connect_sap_session()
            print("[PASS] SAP GUI session is active and authenticated.")
            sys.exit(0)
        except Exception as ex:
            print(f"[FAIL] {ex}")
            sys.exit(1)
    dumper.run(simulate=args.simulate, check_mail=not args.no_mail)
