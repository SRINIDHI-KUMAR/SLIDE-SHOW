"""
SAP All-in-One Report Automation Desktop Application
Combines all 3 SAP report workflows into a single-click desktop dashboard:
  1. PM Report (YMTI_SSDEP) -> plusorminus_<date>.xls
  2. Sales vs Estimation (YOTC_SALEST) -> salesvsestimation_<date>.xls
  3. Shipment Report (YOTC_SHIP_RPT) -> shipmentreport_<date>.xls
Automates variant loading (Mani), report execution (F8), export to Text with Tabs,
and auto-clicks 'Allow' on native SAP GUI Security dialogs.
"""

import os
import queue
import threading
import time
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, ttk

try:
    from openpyxl import Workbook  # noqa: F401
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# Enable Windows DPI awareness for razor-sharp typography
try:
    import ctypes
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

# Master Configuration
DEFAULT_SYSTEM = "EAP"
DEFAULT_VARIANT = "Mani"
DEFAULT_EXPORT_DIR = r"C:\PM_REPORT_FILES"

# 3 Reports Pipeline Definition
REPORTS_PIPELINE = [
    {
        "id": "pm",
        "name": "PM Report",
        "tcode": "YMTI_SSDEP",
        "file_prefix": "plusorminus_",
        "step_num": 2,
        "title": "PM Report (YMTI_SSDEP)",
    },
    {
        "id": "sales",
        "name": "Sales vs Estimation",
        "tcode": "YOTC_SALEST",
        "file_prefix": "salesvsestimation_",
        "step_num": 3,
        "title": "Sales vs Estimation (YOTC_SALEST)",
    },
    {
        "id": "shipment",
        "name": "Shipment Report",
        "tcode": "YOTC_SHIP_RPT",
        "file_prefix": "shipmentreport_",
        "step_num": 4,
        "title": "Shipment Report (YOTC_SHIP_RPT)",
        "layout": "SOUTH",
    }
]

try:
    os.makedirs(DEFAULT_EXPORT_DIR, exist_ok=True)
except Exception:
    pass

# ==============================================================================
# Modern Dark Theme Palette (matching enterprise dashboard)
# ==============================================================================
C_BG_APP         = "#0d0e12"   # Outer background
C_CARD_BG        = "#16171d"   # Main card container
C_CARD_BORDER    = "#232530"   # Border lines
C_TEXT_MAIN      = "#f1f2f6"   # Primary text
C_TEXT_MUTED     = "#888a96"   # Secondary text
C_TEXT_DIM       = "#5a5c68"   # Subtle text / icons
C_DIVIDER        = "#21232d"   # Separator

C_BTN_BG         = "#07080a"   # Run button card background
C_BTN_HOVER      = "#121319"   # Hover state
C_BTN_BORDER     = "#262835"   # Border
C_BTN_BORDER_HOV = "#3e4256"

C_GREEN          = "#22c55e"
C_GREEN_BG       = "#0f2e1e"
C_GREEN_TEXT     = "#4ade80"

C_BLUE           = "#38bdf8"
C_BLUE_BG        = "#0a2538"

C_AMBER          = "#f59e0b"
C_RED            = "#ef4444"
C_RED_BG         = "#301316"

C_CONSOLE_BG     = "#07080a"
C_CONSOLE_FG     = "#b4b9c5"


class SAPMasterAutomationEngine:
    """Handles execution of all 3 SAP reports sequentially in a single click."""

    def __init__(self, log_callback, step_callback, status_callback, config):
        self.log = log_callback
        self.set_step = step_callback
        self.set_status = status_callback
        self.config = config
        self._stop_event = threading.Event()

    def wait(self, seconds):
        end_time = time.time() + seconds
        while time.time() < end_time:
            if self._stop_event.is_set():
                raise RuntimeError("Automation stopped by user.")
            time.sleep(0.1)

    def _close_excel_if_open(self, filepath):
        """Closes target workbook in Excel if open so SAP can write a fresh dump cleanly."""
        if not filepath or not os.path.exists(filepath):
            return
        try:
            if "close_open_excel_file" in globals() and callable(globals()["close_open_excel_file"]):
                globals()["close_open_excel_file"](filepath)
                return
        except Exception:
            pass
        try:
            import win32com.client
            xl = win32com.client.GetObject(None, "Excel.Application")
            target_norm = os.path.abspath(filepath).lower()
            target_name = os.path.basename(filepath).lower()
            for wb in xl.Workbooks:
                if wb.FullName.lower() == target_norm or wb.Name.lower() == target_name:
                    wb.Close(False)
        except Exception:
            pass

    def _open_local_file_dialog(self, session):
        """Opens SAP 'Save list in file...' (%PC -> SAPLSPO5:0150) reliably."""
        def _has_spo5_dialog():
            try:
                session.findById(
                    "wnd[1]/usr/subSUBSCREEN_STEPLOOP:SAPLSPO5:0150/sub:SAPLSPO5:0150/radSPOPLI-SELFLAG[1,0]"
                )
                return True
            except Exception:
                return False

        # Prefer %PC directly (always triggers Local File instead of Spreadsheet export)
        try:
            session.findById("wnd[0]/tbar[0]/okcd").text = "%PC"
            session.findById("wnd[0]").sendVKey(0)
            for _ in range(10):
                self.wait(0.3)
                if _has_spo5_dialog():
                    return
        except Exception:
            pass

        for menu_path in ("wnd[0]/mbar/menu[0]/menu[1]/menu[2]", "wnd[0]/mbar/menu[0]/menu[3]/menu[2]"):
            try:
                session.findById(menu_path).Select()
                for _ in range(10):
                    self.wait(0.3)
                    if _has_spo5_dialog():
                        return
            except Exception:
                continue

    def _select_text_with_tabs_format(self, session):
        """Selects 'Text with Tabs' radio option in SAPLSPO5:0150 and confirms."""
        base = "wnd[1]/usr/subSUBSCREEN_STEPLOOP:SAPLSPO5:0150/sub:SAPLSPO5:0150"
        selected = False
        for row_idx in range(0, 6):
            rid = f"{base}/radSPOPLI-SELFLAG[{row_idx},0]"
            try:
                ctrl = session.findById(rid)
                label = str(getattr(ctrl, "Text", "") or getattr(ctrl, "Tooltip", "") or "").lower()
                if "tab" in label or (row_idx == 1 and not label):
                    ctrl.Select()
                    ctrl.SetFocus()
                    selected = True
                    break
            except Exception:
                continue

        if not selected:
            fallback_id = f"{base}/radSPOPLI-SELFLAG[1,0]"
            session.findById(fallback_id).Select()
            session.findById(fallback_id).SetFocus()

        session.findById("wnd[1]/tbar[0]/btn[0]").Press()

    def _validate_exported_dump(self, target_path, rpt_id):
        """Verifies the freshly exported SAP dump exists, is non-empty, and has readable text."""
        if not os.path.exists(target_path):
            raise RuntimeError(f"SAP did not create dump file: {target_path}")
        size = os.path.getsize(target_path)
        if size == 0:
            raise RuntimeError(f"SAP created an empty dump file (0 bytes): {target_path}")

        with open(target_path, "rb") as f:
            head = f.read(8192)

        if head[:4] == b"PK\x03\x04" or head[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
            return

        decoded = None
        if head.startswith((b"\xff\xfe", b"\xfe\xff")):
            decoded = head.decode("utf-16", errors="replace")
        else:
            half = max(len(head) // 2, 1)
            odd_nulls = sum(1 for i in range(1, len(head), 2) if head[i] == 0)
            if odd_nulls / half > 0.25:
                decoded = head.decode("utf-16-le", errors="replace")
            else:
                for enc in ("utf-8-sig", "utf-8", "cp1252"):
                    try:
                        decoded = head.decode(enc)
                        break
                    except Exception:
                        continue

        if decoded is not None:
            cjk_hits = sum(1 for ch in decoded if 0x3400 <= ord(ch) <= 0x9FFF)
            if cjk_hits >= 3 and "shipment" not in decoded.lower():
                raise RuntimeError(
                    f"Exported dump '{os.path.basename(target_path)}' appears to have garbled encoding ({cjk_hits} CJK chars). "
                    "Check SAP GUI Local File encoding settings."
                )

    def _handle_sap_security_popup(self, action="allow"):
        """
        Detects the native 'SAP GUI Security' popup dialog.
        If action=='deny', clicks 'Deny' (used for Shipment Report spreadsheet export).
        If action=='allow', clicks 'Allow' (used for Text with Tabs exports).
        """
        try:
            import win32con
            import win32gui
        except ImportError:
            return False

        dialogs = []
        def enum_cb(hwnd, extra):
            try:
                if win32gui.IsWindowVisible(hwnd):
                    txt = win32gui.GetWindowText(hwnd)
                    if "SAP GUI Security" in txt:
                        extra.append(hwnd)
            except Exception:
                pass
            return True

        try:
            win32gui.EnumWindows(enum_cb, dialogs)
        except Exception:
            pass

        for dlg in dialogs:
            children = []
            try:
                def enum_child(ch, extra):
                    try:
                        extra.append((ch, win32gui.GetWindowText(ch)))
                    except Exception:
                        pass
                    return True
                win32gui.EnumChildWindows(dlg, enum_child, children)
            except Exception:
                pass

            target_btn = None
            action_lower = action.lower()
            for ch, txt in children:
                t = txt.strip().lower()
                if action_lower == "deny" and ("deny" in t or t == "&deny"):
                    target_btn = ch
                    break
                elif action_lower == "allow" and ("allow" in t or t == "&allow"):
                    target_btn = ch
                    break

            if not target_btn and action_lower == "deny":
                for ch, txt in children:
                    if "deny" in txt.lower():
                        target_btn = ch
                        break

            if target_btn:
                try:
                    btn_text = "Deny" if action_lower == "deny" else "Allow"
                    self.log(f"Detected SAP GUI Security dialog; clicking '{btn_text}'...", "info")
                    try:
                        win32gui.SetForegroundWindow(dlg)
                    except Exception:
                        pass
                    win32gui.SendMessage(target_btn, win32con.BM_CLICK, 0, 0)
                    win32gui.PostMessage(target_btn, win32con.BM_CLICK, 0, 0)
                    try:
                        import win32api
                        ctrl_id = win32api.GetDlgCtrlID(target_btn)
                        win32gui.SendMessage(dlg, win32con.WM_COMMAND, ctrl_id, target_btn)
                    except Exception:
                        pass
                    self.log(f"Clicked '{btn_text}' successfully.", "success")
                    return True
                except Exception as click_err:
                    self.log(f"Security click notice: {click_err}", "warning")

        return False

    def _set_shipment_date_range(self, session):
        """
        Sets the 'Shipment create on' date range in YOTC_SHIP_RPT selection screen:
        - From: 1st day of current month (e.g. 10/01/2026 or 01.10.2026)
        - To: Current date / today (e.g. 10/21/2026 or 21.10.2026)
        Dynamically adapts to the next month and matches the user's SAP date format.
        """
        now = datetime.now()
        first_day = now.replace(day=1)

        low_ctrl = None
        high_ctrl = None

        # 1. Candidate technical IDs for Shipment create on (LOW / HIGH)
        candidate_prefixes = [
            "ctxtS_ERDAT",
            "txtS_ERDAT",
            "ctxtSO_ERDAT",
            "txtSO_ERDAT",
            "ctxtS_CRDAT",
            "ctxtS_DATE",
            "ctxtS_SHDATE",
        ]

        for pref in candidate_prefixes:
            try:
                c_low = session.findById(f"wnd[0]/usr/{pref}-LOW")
                c_high = session.findById(f"wnd[0]/usr/{pref}-HIGH")
                if c_low is not None and c_high is not None:
                    low_ctrl = c_low
                    high_ctrl = c_high
                    self.log(f"Detected 'Shipment create on' fields by ID: {pref}", "info")
                    break
            except Exception:
                pass

        # 2. Dynamic scan of wnd[0]/usr children by label text
        if low_ctrl is None or high_ctrl is None:
            try:
                usr = session.findById("wnd[0]/usr")
                target_top = None
                for i in range(usr.Children.Count):
                    child = usr.Children(i)
                    txt = getattr(child, "Text", "") or ""
                    tooltip = getattr(child, "Tooltip", "") or ""
                    clean_txt = (str(txt) + " " + str(tooltip)).lower()
                    if "shipment create on" in clean_txt or "create on" in clean_txt:
                        target_top = getattr(child, "Top", None)
                        tid = getattr(child, "TargetId", None)
                        if tid:
                            try:
                                low_ctrl = session.findById(tid)
                                high_ctrl = session.findById(tid.replace("-LOW", "-HIGH"))
                                break
                            except Exception:
                                pass
                        break

                if (low_ctrl is None or high_ctrl is None) and target_top is not None:
                    row_fields = []
                    for i in range(usr.Children.Count):
                        child = usr.Children(i)
                        c_type = getattr(child, "Type", "")
                        c_top = getattr(child, "Top", None)
                        if ("TextField" in c_type or "CTextField" in c_type) and c_top == target_top:
                            row_fields.append(child)

                    row_fields.sort(key=lambda x: getattr(x, "Left", 0))
                    if len(row_fields) >= 2:
                        low_ctrl = row_fields[0]
                        high_ctrl = row_fields[1]
            except Exception as ex_scan:
                self.log(f"Dynamic field scan note: {ex_scan}", "info")

        # 3. Search children by Id ending in -LOW and -HIGH
        if low_ctrl is None or high_ctrl is None:
            try:
                usr = session.findById("wnd[0]/usr")
                for i in range(usr.Children.Count):
                    c = usr.Children(i)
                    c_id = getattr(c, "Id", "")
                    if "-LOW" in c_id and any(k in c_id.upper() for k in ["ERDAT", "DATE", "CRDAT"]):
                        low_ctrl = c
                        high_ctrl = session.findById(c_id.replace("-LOW", "-HIGH"))
                        break
            except Exception:
                pass

        if low_ctrl is not None and high_ctrl is not None:
            # Determine date format from existing text or default
            curr_text = str(getattr(low_ctrl, "text", "")).strip()
            date_fmt = "%m/%d/%Y"  # Default matching user screenshot (10/01/2026)
            if "." in curr_text:
                date_fmt = "%d.%m.%Y"
            elif "/" in curr_text:
                date_fmt = "%m/%d/%Y"

            from_date_str = first_day.strftime(date_fmt)
            to_date_str = now.strftime(date_fmt)

            self.log(f"Setting 'Shipment create on' range: {from_date_str} to {to_date_str}...", "info")
            low_ctrl.text = from_date_str
            high_ctrl.text = to_date_str
            self.wait(0.5)
            self.log(f"Successfully applied date range ({from_date_str} to {to_date_str}) for Shipment Report.", "success")
        else:
            self.log("Note: Could not locate 'Shipment create on' fields on screen; proceeding with loaded variant dates.", "warning")

    def _configure_sales_plants(self, session):
        """
        Ensures Sales vs Estimation (YOTC_SALEST) includes depot IN7F and excludes IN7D
        in Plant (S_WERKS) selection after loading the variant.
        """
        default_sales_depots = ["IN7C", "IN7E", "IN7Z", "IN8R", "IN8Y", "IN8V", "IN7T", "IN7F"]

        # Clear any Plant HIGH range (e.g. IN7C..IN7E would implicitly include IN7D)
        for fld_id in ("wnd[0]/usr/ctxtS_WERKS-HIGH", "wnd[0]/usr/txtS_WERKS-HIGH"):
            try:
                ctrl_hi = session.findById(fld_id)
                if str(getattr(ctrl_hi, "text", "") or "").strip():
                    ctrl_hi.text = ""
                    self.log("Cleared Plant HIGH range so IN7D is not included.", "info")
                break
            except Exception:
                continue

        for fld_id in ("wnd[0]/usr/ctxtS_WERKS-LOW", "wnd[0]/usr/txtS_WERKS-LOW"):
            try:
                ctrl_lo = session.findById(fld_id)
                if str(getattr(ctrl_lo, "text", "") or "").strip().upper() == "IN7D":
                    ctrl_lo.text = ""
                break
            except Exception:
                continue

        push_btn = None
        for btn_id in (
            "wnd[0]/usr/btn%_S_WERKS_%_APP_%-VALU_PUSH",
            "wnd[0]/usr/btn%_P_WERKS_%_APP_%-VALU_PUSH",
        ):
            try:
                push_btn = session.findById(btn_id)
                if push_btn is not None:
                    break
            except Exception:
                continue

        if push_btn is None:
            try:
                usr = session.findById("wnd[0]/usr")
                for i in range(usr.Children.Count):
                    ch = usr.Children(i)
                    cid = str(getattr(ch, "Id", "") or "")
                    if "WERKS" in cid.upper() and "VALU_PUSH" in cid.upper():
                        push_btn = ch
                        break
            except Exception:
                pass

        if push_btn is None:
            self.log("Note: Could not locate Plant multiple-selection button on YOTC_SALEST; proceeding with variant plants.", "warning")
            return

        push_btn.press()
        self.wait(1.2)

        tbl_id = "wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/ssubSCREEN_HEADER:SAPLALDB:3010/tblSAPLALDBSINGLE"

        # Read existing plant entries from the variant
        existing_plants = []
        try:
            empty_streak = 0
            for idx in range(50):
                tbl = session.findById(tbl_id)
                vis_rows = getattr(tbl, "VisibleRowCount", 8)
                scroll_pos = tbl.verticalScrollbar.position
                while idx >= scroll_pos + vis_rows:
                    scroll_pos += 1
                    tbl.verticalScrollbar.position = scroll_pos
                    self.wait(0.15)
                    tbl = session.findById(tbl_id)
                rel_row = idx - scroll_pos
                val = str(session.findById(f"{tbl_id}/ctxtRSCSEL_255-SLOW_I[1,{rel_row}]").text or "").strip().upper()
                if val:
                    existing_plants.append(val)
                    empty_streak = 0
                else:
                    empty_streak += 1
                    if empty_streak >= 2:
                        break
        except Exception:
            pass

        # Remove IN7D and always ensure all 8 South depots (including IN8V, IN8Y, IN7F) are included
        seed = existing_plants + default_sales_depots
        final_plants = []
        for p in seed:
            p_up = p.strip().upper()
            if p_up and p_up != "IN7D" and p_up not in final_plants:
                final_plants.append(p_up)

        # Clear existing table entries (btn[16] = Delete Entire Selection)
        try:
            session.findById("wnd[1]/tbar[0]/btn[16]").press()
            self.wait(0.4)
        except Exception:
            try:
                tbl = session.findById(tbl_id)
                tbl.verticalScrollbar.position = 0
                vis_rows = getattr(tbl, "VisibleRowCount", 8)
                for r in range(vis_rows):
                    session.findById(f"{tbl_id}/ctxtRSCSEL_255-SLOW_I[1,{r}]").text = ""
            except Exception:
                pass

        try:
            session.findById(tbl_id).verticalScrollbar.position = 0
        except Exception:
            pass

        self.log(f"Setting Sales vs Estimation depots ({len(final_plants)}): {', '.join(final_plants)} (IN7D excluded, IN7F included)...", "info")
        for idx, plant in enumerate(final_plants):
            try:
                tbl = session.findById(tbl_id)
                vis_rows = getattr(tbl, "VisibleRowCount", 8)
                scroll_pos = tbl.verticalScrollbar.position
                while idx >= scroll_pos + vis_rows:
                    scroll_pos += 1
                    tbl.verticalScrollbar.position = scroll_pos
                    self.wait(0.2)
                    tbl = session.findById(tbl_id)
                rel_row = idx - scroll_pos
            except Exception:
                rel_row = idx

            cell_id = f"{tbl_id}/ctxtRSCSEL_255-SLOW_I[1,{rel_row}]"
            ctrl = session.findById(cell_id)
            ctrl.text = plant
            ctrl.setFocus()
            ctrl.caretPosition = len(plant)
            session.findById("wnd[1]").sendVKey(0)
            self.wait(0.2)

        session.findById("wnd[1]/tbar[0]/btn[8]").press()
        self.wait(0.8)
        self.log(f"Updated YOTC_SALEST Plant selection: {', '.join(final_plants)}.", "success")

    def run(self, simulate=False):
        system_name = self.config.get("system", DEFAULT_SYSTEM)
        variant = self.config.get("variant", DEFAULT_VARIANT)
        export_dir = self.config.get("export_dir", DEFAULT_EXPORT_DIR)

        os.makedirs(export_dir, exist_ok=True)
        today_str = datetime.now().strftime("%d.%m.%Y")

        if simulate:
            self._run_simulation(system_name, variant, export_dir, today_str)
            return

        self._run_live_master(system_name, variant, export_dir, today_str)

    def _run_simulation(self, system_name, variant, export_dir, today_str):
        self.log(f"[SIMULATION] Starting all-in-one run for system {system_name}...", "info")
        self.set_status("Running (Test)", "blue")

        # Step 1: Connect
        self.set_step(1, "running")
        self.log("Connecting to SAP GUI session (simulated)...", "info")
        self.wait(1.0)
        self.log(f"Attached to SAP session (System: {system_name}).", "success")
        self.set_step(1, "completed")

        for rpt in REPORTS_PIPELINE:
            step_num = rpt["step_num"]
            tcode = rpt["tcode"]
            filename = f"{rpt['file_prefix']}{today_str}{rpt.get('file_ext', '.xls')}"
            target_path = os.path.join(export_dir, filename)

            self.set_step(step_num, "running")
            self.set_status(f"Running ({step_num - 1}/3)", "blue")
            self.log(f"--- Processing {rpt['name']} ({tcode}) ---", "info")
            self.log(f"Navigating to transaction /n{tcode}...", "info")
            self.wait(0.8)
            self.log(f"Applying variant '{variant}' and verifying selection...", "info")
            self.wait(1.0)
            if rpt.get("id") == "shipment":
                now = datetime.now()
                first_day = now.replace(day=1)
                self.log(f"Setting 'Shipment create on' date range: {first_day.strftime('%m/%d/%Y')} to {now.strftime('%m/%d/%Y')}...", "info")
            self.log("Executing report with F8...", "info")
            self.wait(2.0)
            if rpt.get("id") == "shipment":
                self.log("Applying ALV layout 'SOUTH'...", "info")
                self.wait(0.8)
            self.log(f"Exporting format 'Text with Tabs' to {filename}...", "info")
            self.wait(0.8)

            # Create dummy sample file
            with open(target_path, "w", encoding="utf-8") as f:
                f.write(f"SAMPLE {rpt['name'].upper()} DUMP\tTRANSACTION:{tcode}\tVARIANT:{variant}\tDATE:{today_str}\n")
                f.write("Col1\tCol2\tCol3\tCol4\tAmount\n")
                f.write("10001\tMaterial-A\tPlant-1\tUnit-EA\t45000.00\n")
                f.write("10002\tMaterial-B\tPlant-1\tUnit-EA\t92000.00\n")

            self.log(f"Dump saved: {filename} ({os.path.getsize(target_path)} bytes)", "success")
            self.set_step(step_num, "completed")

        self.set_status("Completed (3/3)", "green")
        self.log("All 3 SAP reports generated and downloaded successfully!", "success")

    def _run_live_master(self, system_name, variant, export_dir, today_str):
        try:
            import pythoncom
            import win32com.client
        except ImportError:
            raise RuntimeError("pywin32 is required. Run: python -m pip install pywin32")

        pythoncom.CoInitialize()

        try:
            self.set_status("Running (1/3)", "blue")

            # -------------------------------------------------------------
            # STEP 1: Connect to SAP Session
            # -------------------------------------------------------------
            self.set_step(1, "running")
            self.log("Attaching to active SAP GUI session...", "info")

            try:
                sap_gui_auto = win32com.client.GetObject("SAPGUI")
            except Exception as e:
                raise RuntimeError(
                    "SAP GUI is not currently running. Please launch SAP Logon and log in first."
                ) from e

            if not sap_gui_auto:
                raise RuntimeError("Could not access SAPGUI COM object.")

            application = getattr(sap_gui_auto, "GetScriptingEngine", None)
            if not application:
                raise RuntimeError(
                    "SAP GUI Scripting is disabled. In SAP Logon, press Alt+F12 -> "
                    "Options -> Accessibility & Scripting -> Scripting -> Enable scripting."
                )

            session = None
            if application.Children.Count == 0:
                raise RuntimeError("No open SAP connections found. Please log in to your SAP system.")

            for i in range(application.Children.Count):
                conn = application.Children(i)
                for j in range(conn.Children.Count):
                    sess = conn.Children(j)
                    try:
                        sess_sys = sess.Info.SystemName
                        if system_name and sess_sys.strip().upper() == system_name.strip().upper():
                            session = sess
                            self.log(f"Connected to SAP system '{sess_sys}'.", "info")
                            break
                    except Exception:
                        pass
                if session:
                    break

            if not session:
                self.log(f"System '{system_name}' not matched by name; using primary active session.", "warning")
                session = application.Children(0).Children(0)

            if not session:
                raise RuntimeError("Failed to bind to active SAP session.")

            try:
                session.findById("wnd[0]").maximize()
            except Exception:
                pass

            self.log("Connected to SAP session.", "success")
            self.set_step(1, "completed")

            # -------------------------------------------------------------
            # EXECUTE 3 REPORTS SEQUENTIALLY
            # -------------------------------------------------------------
            for idx, rpt in enumerate(REPORTS_PIPELINE, start=1):
                step_num = rpt["step_num"]
                rpt_id = rpt.get("id", "")
                tcode = rpt["tcode"]
                rpt_name = rpt["name"]
                filename = f"{rpt['file_prefix']}{today_str}{rpt.get('file_ext', '.xls')}"
                target_path = os.path.join(export_dir, filename)

                self.set_step(step_num, "running")
                self.set_status(f"Running ({idx}/3)", "blue")
                self.log("\n==========================================", "info")
                self.log(f"[{idx}/3] Processing {rpt_name} ({tcode})...", "info")
                self.log("==========================================", "info")

                # 1. Navigate to transaction
                self.log(f"Navigating to transaction /n{tcode}...", "info")
                session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{tcode}"
                session.findById("wnd[0]").sendVKey(0)  # Enter
                self.wait(1.5)

                # 2. Open variant selection dialog
                self.log(f"Opening Variant selection dialog for {tcode}...", "info")
                try:
                    session.findById("wnd[0]/tbar[1]/btn[17]").Press()
                except Exception:
                    session.findById("wnd[0]").sendVKey(17)

                self.wait(1.5)

                # 3. Load variant 'Mani'
                variant_loaded = False
                for attempt in range(1, 4):
                    try:
                        self.log(f"Loading variant '{variant}' (attempt {attempt}/3)...", "info")
                        session.findById("wnd[1]/usr/txtV-LOW").text = variant
                        try:
                            session.findById("wnd[1]/usr/txtENAME-LOW").text = ""
                        except Exception:
                            pass

                        session.findById("wnd[1]/tbar[0]/btn[8]").Press()
                        self.wait(1.5)

                        try:
                            session.findById("wnd[1]/usr/txtV-LOW")
                            popup_still_open = True
                        except Exception:
                            popup_still_open = False

                        if popup_still_open:
                            self.log("Variant window still open; retrying...", "warning")
                            self.wait(1.0)
                            continue

                        variant_loaded = True
                        self.log(f"Variant '{variant}' loaded successfully.", "success")
                        break

                    except Exception as ex:
                        if attempt == 3:
                            raise RuntimeError(f"Variant confirmation failed on {tcode}: {ex}")
                        self.wait(1.0)

                if not variant_loaded:
                    raise RuntimeError(f"Variant '{variant}' was not confirmed for {tcode}.")

                # If Sales vs Estimation, ensure depot IN7F is included and IN7D is excluded
                if rpt_id == "sales":
                    self._configure_sales_plants(session)

                # If Shipment Report, set 'Shipment create on' date range (1st of month to today)
                if rpt_id == "shipment":
                    self._set_shipment_date_range(session)

                # 4. Execute report with F8
                self.log("Executing report with F8...", "info")
                session.findById("wnd[0]").sendVKey(8)  # F8
                self.wait(2.0)
                busy_start = time.time()
                while getattr(session, "Busy", False) and (time.time() - busy_start < 180):
                    self.wait(1.0)
                self.wait(3.0)
                self.log("Report executed. Preparing file export...", "success")

                if rpt_id == "shipment":
                    # -------------------------------------------------------------
                    # SHIPMENT REPORT: Change Layout to 'SOUTH'
                    # -------------------------------------------------------------
                    self.log("Changing Layout to 'SOUTH'...", "info")
                    try:
                        session.findById("wnd[0]").resizeWorkingPane(145, 26, False)
                    except Exception:
                        pass

                    # Press 'Select Layout' button (btn[33])
                    try:
                        session.findById("wnd[0]/tbar[1]/btn[33]").Press()
                    except Exception as e:
                        self.log(f"Layout button note: {e}, trying alternative key...", "warning")
                        try:
                            session.findById("wnd[0]").sendVKey(33)
                        except Exception:
                            pass

                    self.wait(2.0)

                    # In the layout selection popup dialog, locate and click 'SOUTH'
                    layout_name = "SOUTH"
                    try:
                        layout_grid = session.findById("wnd[1]/usr/ssubD0500_SUBSCREEN:SAPLSLVC_DIALOG:0501/cntlG51_CONTAINER/shellcont/shell")
                        row_count = layout_grid.RowCount
                        target_row = -1

                        self.log(f"Searching layout dialog for '{layout_name}'...", "info")
                        for r in range(row_count):
                            try:
                                v_code = str(layout_grid.GetCellValue(r, "VARIANT")).strip().upper()
                                t_desc = str(layout_grid.GetCellValue(r, "TEXT")).strip().upper()
                                if layout_name.upper() in v_code or layout_name.upper() in t_desc:
                                    target_row = r
                                    self.log(f"Found layout '{layout_name}' at row {r} (Variant: {v_code}, Text: {t_desc}).", "info")
                                    break
                            except Exception:
                                pass

                        if target_row == -1:
                            self.log(f"Layout '{layout_name}' not found by name; using recorded row 40.", "warning")
                            target_row = 40

                        layout_grid.setCurrentCell(target_row, "TEXT")
                        if target_row >= 4:
                            layout_grid.firstVisibleRow = max(0, target_row - 4)
                        layout_grid.selectedRows = str(target_row)
                        layout_grid.clickCurrentCell()
                        self.log(f"Applied layout '{layout_name}' (row {target_row}).", "success")

                    except Exception as ex:
                        self.log(f"Layout selection grid note: {ex}. Retrying direct selection...", "warning")
                        try:
                            layout_grid = session.findById("wnd[1]/usr/ssubD0500_SUBSCREEN:SAPLSLVC_DIALOG:0501/cntlG51_CONTAINER/shellcont/shell")
                            layout_grid.setCurrentCell(40, "TEXT")
                            layout_grid.selectedRows = "40"
                            layout_grid.clickCurrentCell()
                            self.log("Applied layout at row 40.", "success")
                        except Exception as ex2:
                            self.log(f"Layout selection warning: {ex2}", "error")

                    self.wait(2.5)

                # -------------------------------------------------------------
                # 5. Export menu: List > Save/Send > Local File (%PC) -> 'Text with Tabs'
                # (Unified for PM, Sales & Shipment reports)
                # -------------------------------------------------------------
                self.log("Opening List > Save/Send > Local File (%PC)...", "info")
                self._open_local_file_dialog(session)

                # 6. Select 'Text with Tabs' format
                self.log("Selecting 'Text with Tabs' format...", "info")
                try:
                    self._select_text_with_tabs_format(session)
                except Exception:
                    try:
                        session.findById("wnd[1]/tbar[0]/btn[0]").Press()
                    except Exception as e:
                        self.log(f"Format dialog note: {e}", "warning")

                self.wait(1.5)

                if not os.path.isdir(export_dir):
                    os.makedirs(export_dir, exist_ok=True)

                # Close if open in Excel and remove any stale/corrupted dump so SAP writes a fresh file
                self._close_excel_if_open(target_path)
                if os.path.exists(target_path):
                    try:
                        os.remove(target_path)
                        self.log(f"Removed previous dump before fresh SAP export: {filename}", "info")
                    except Exception as rm_err:
                        self.log(f"Could not remove old dump '{filename}': {rm_err}", "warning")

                sap_export_dir = os.path.normpath(export_dir)
                if not sap_export_dir.endswith("\\"):
                    sap_export_dir += "\\"

                self.log(f"Target path: {sap_export_dir}", "info")
                self.log(f"Target filename: {filename}", "info")
                try:
                    session.findById("wnd[1]/usr/ctxtDY_PATH").text = sap_export_dir
                except Exception:
                    pass

                try:
                    session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = filename
                except Exception:
                    pass

                # 7. Start background watcher to auto-click 'Allow' on native SAP GUI Security dialog
                stop_security_watcher = threading.Event()
                def security_watcher_worker():
                    start_w = time.time()
                    while time.time() - start_w < 20.0 and not stop_security_watcher.is_set():
                        if self._handle_sap_security_popup(action="allow"):
                            break
                        time.sleep(0.3)

                sec_thread = threading.Thread(target=security_watcher_worker, daemon=True)
                sec_thread.start()

                # Press Replace/Generate (btn[11]) or fallback Continue (btn[0])
                btn_order = ("wnd[1]/tbar[0]/btn[11]", "wnd[1]/tbar[0]/btn[0]")
                pressed_save = False
                for btn_id in btn_order:
                    try:
                        session.findById(btn_id).Press()
                        pressed_save = True
                        break
                    except Exception:
                        continue
                if not pressed_save:
                    try:
                        session.findById("wnd[1]").sendVKey(0)
                    except Exception:
                        pass

                self.wait(1.0)
                self._handle_sap_security_popup(action="allow")

                # Confirm overwrite popup if present (wnd[2])
                for ov_btn in ("wnd[2]/tbar[0]/btn[11]", "wnd[2]/tbar[0]/btn[0]"):
                    try:
                        session.findById(ov_btn).Press()
                        self.log("Confirmed file overwrite in SAP.", "info")
                        break
                    except Exception:
                        continue

                # Wait for SAP to finish writing and flushing the file to disk
                last_sz = -1
                stable_checks = 0
                for _ in range(30):
                    self._handle_sap_security_popup(action="allow")
                    if os.path.exists(target_path):
                        cur_sz = os.path.getsize(target_path)
                        if cur_sz > 0 and cur_sz == last_sz:
                            stable_checks += 1
                            if stable_checks >= 2:
                                break
                        else:
                            stable_checks = 0
                        last_sz = cur_sz
                    self.wait(0.5)

                stop_security_watcher.set()

                self._validate_exported_dump(target_path, rpt_id)
                size_kb = os.path.getsize(target_path) / 1024
                self.log(f"Dump saved & verified: {target_path} ({size_kb:.1f} KB)", "success")

                self.set_step(step_num, "completed")
                self.log(f"Completed {rpt_name} successfully!", "success")

            self.set_status("Completed (3/3)", "green")
            self.log("\nAll 3 reports (PM, Sales vs Estimation, Shipment) finished successfully in 1 click!", "success")

        except Exception as e:
            self.log(f"ERROR: {str(e)}", "error")
            self.set_status("Error", "red")
            raise e
        finally:
            pythoncom.CoUninitialize()


# ==============================================================================
# PM Report Data Cleaning (plusorminus_and_salesvsestimation_cleaner.py)
# ==============================================================================
try:
    from plusorminus_and_salesvsestimation_cleaner import (  # noqa: F401
        clean_plusorminus_report,
        close_open_excel_file,
        run_combined_pm_and_salest_cleaning,
        run_sale_vs_estimate_cleaner,
        update_new_pm_report,
        update_pm_working_and_report,
        update_pm_working_file,
    )
except ImportError:
    try:
        from plusorminuscleaner import (  # noqa: F401
            clean_plusorminus_report,
            close_open_excel_file,
            update_new_pm_report,
            update_pm_working_and_report,
            update_pm_working_file,
        )
    except ImportError:
        pass


# ==============================================================================
# Modern Dark UI Application (Unified 3-in-1 Dashboard)
# ==============================================================================
class SAPMasterReportApp(tk.Tk):
    """
    Sleek dark dashboard for running all 3 SAP Reports in a single click:
    1. PM Report (YMTI_SSDEP)
    2. Sales vs Estimation (YOTC_SALEST)
    3. Shipment Report (YOTC_SHIP_RPT)
    """

    def __init__(self):
        super().__init__()
        self.title("SAP Report Automation")
        self.geometry("860x570")
        self.minsize(780, 520)
        self.configure(bg=C_BG_APP)

        self.config_data = {
            "system": DEFAULT_SYSTEM,
            "variant": DEFAULT_VARIANT,
            "export_dir": DEFAULT_EXPORT_DIR
        }

        self.simulate_mode = tk.BooleanVar(value=False)
        self.is_running = False

        self.event_queue = queue.Queue()

        self._build_ui()
        self._process_queue()

    def _build_ui(self):
        self.wrapper = tk.Frame(self, bg=C_BG_APP)
        self.wrapper.pack(fill=tk.BOTH, expand=True, padx=24, pady=16)

        # -------------------------------------------------------------
        # 1. TOP HEADER
        # -------------------------------------------------------------
        header_frame = tk.Frame(self.wrapper, bg=C_BG_APP)
        header_frame.pack(fill=tk.X, pady=(0, 12))

        icon_canvas = tk.Canvas(header_frame, width=30, height=30, bg=C_BG_APP, highlightthickness=0)
        icon_canvas.pack(side=tk.LEFT, padx=(0, 10))
        self._draw_master_icon(icon_canvas)

        header_text = tk.Frame(header_frame, bg=C_BG_APP)
        header_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.title_lbl = tk.Label(
            header_text,
            text="SAP Report Automation",
            font=("Segoe UI", 13, "bold"),
            fg=C_TEXT_MAIN,
            bg=C_BG_APP,
            anchor="w"
        )
        self.title_lbl.pack(fill=tk.X)

        today_preview = datetime.now().strftime("%d.%m.%Y")
        self.subtitle_lbl = tk.Label(
            header_text,
            text=f"SAP system {self.config_data['system']} Date: {today_preview}",
            font=("Segoe UI", 8),
            fg=C_TEXT_MUTED,
            bg=C_BG_APP,
            anchor="w"
        )
        self.subtitle_lbl.pack(fill=tk.X, pady=(1, 0))

        # Quick settings / folder access buttons on top-right
        top_actions = tk.Frame(header_frame, bg=C_BG_APP)
        top_actions.pack(side=tk.RIGHT, pady=(4, 0))

        btn_folder = tk.Button(
            top_actions,
            text="📁 Export Folder",
            font=("Segoe UI", 8),
            fg=C_TEXT_MUTED,
            bg=C_CARD_BG,
            activebackground=C_BTN_HOVER,
            activeforeground=C_TEXT_MAIN,
            bd=0,
            padx=8,
            pady=3,
            cursor="hand2",
            command=self.open_export_folder
        )
        btn_folder.pack(side=tk.LEFT, padx=(0, 6))

        btn_settings = tk.Button(
            top_actions,
            text="⚙️ Settings",
            font=("Segoe UI", 8),
            fg=C_TEXT_MUTED,
            bg=C_CARD_BG,
            activebackground=C_BTN_HOVER,
            activeforeground=C_TEXT_MAIN,
            bd=0,
            padx=8,
            pady=3,
            cursor="hand2",
            command=self.open_settings_dialog
        )
        btn_settings.pack(side=tk.LEFT)

        # -------------------------------------------------------------
        # 2. MAIN CARD
        # -------------------------------------------------------------
        self.card = tk.Frame(self.wrapper, bg=C_CARD_BG, highlightbackground=C_CARD_BORDER, highlightthickness=1)
        self.card.pack(fill=tk.BOTH, expand=True)

        self.card_inner = tk.Frame(self.card, bg=C_CARD_BG)
        self.card_inner.pack(fill=tk.BOTH, expand=True, padx=20, pady=16)

        # Status Row
        status_row = tk.Frame(self.card_inner, bg=C_CARD_BG)
        status_row.pack(fill=tk.X, pady=(0, 10))

        status_title = tk.Label(
            status_row,
            text="Automation status",
            font=("Segoe UI", 10, "bold"),
            fg=C_TEXT_MAIN,
            bg=C_CARD_BG
        )
        status_title.pack(side=tk.LEFT)

        self.badge_canvas = tk.Canvas(status_row, width=135, height=24, bg=C_CARD_BG, highlightthickness=0)
        self.badge_canvas.pack(side=tk.RIGHT)
        self.update_status_badge("Ready", "green")

        # Action Run Button Card (Full Width for SAP 3-Report Automation)
        self.btn_card = tk.Canvas(
            self.card_inner,
            height=76,
            bg=C_CARD_BG,
            highlightthickness=0,
            cursor="hand2"
        )
        self.btn_card.pack(fill=tk.X, pady=(0, 14))
        self.btn_card.bind("<Configure>", lambda e: self._draw_run_button(hover=False))
        self.btn_card.bind("<Enter>", lambda e: self._draw_run_button(hover=True))
        self.btn_card.bind("<Leave>", lambda e: self._draw_run_button(hover=False))
        self.btn_card.bind("<Button-1>", lambda e: self.on_run_clicked())

        # -------------------------------------------------------------
        # 3. PROCESS LOG SECTION (The 3 Combined Reports)
        # -------------------------------------------------------------
        proc_hdr_row = tk.Frame(self.card_inner, bg=C_CARD_BG)
        proc_hdr_row.pack(fill=tk.X, pady=(0, 6))

        tk.Label(
            proc_hdr_row,
            text="Process pipeline",
            font=("Segoe UI", 9, "bold"),
            fg=C_TEXT_MAIN,
            bg=C_CARD_BG
        ).pack(side=tk.LEFT)

        today_date = datetime.now().strftime("%d.%m.%Y")
        self.steps_data = [
            {
                "num": 1,
                "title": "Connect to SAP",
                "sub": f"Attach to active session on system {self.config_data['system']}",
                "status": "pending"
            },
            {
                "num": 2,
                "title": "PM Report (YMTI_SSDEP)",
                "sub": f"Variant {self.config_data['variant']} ➔ Save plusorminus_{today_date}.xls",
                "status": "pending"
            },
            {
                "num": 3,
                "title": "Sales vs Estimation (YOTC_SALEST)",
                "sub": f"Variant {self.config_data['variant']} ➔ Save salesvsestimation_{today_date}.xls",
                "status": "pending"
            },
            {
                "num": 4,
                "title": "Shipment Report (YOTC_SHIP_RPT)",
                "sub": f"Variant {self.config_data['variant']} · Layout SOUTH ➔ Save shipmentreport_{today_date}.xls",
                "status": "pending"
            }
        ]

        self.step_widgets = []
        for step in self.steps_data:
            step_row = tk.Frame(self.card_inner, bg=C_CARD_BG)
            step_row.pack(fill=tk.X, pady=2)

            icon_c = tk.Canvas(step_row, width=18, height=18, bg=C_CARD_BG, highlightthickness=0)
            icon_c.pack(side=tk.LEFT, padx=(0, 8))

            text_col = tk.Frame(step_row, bg=C_CARD_BG)
            text_col.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

            t_lbl = tk.Label(
                text_col,
                text=step["title"],
                font=("Segoe UI", 8, "bold"),
                fg=C_TEXT_MAIN,
                bg=C_CARD_BG,
                anchor="w"
            )
            t_lbl.pack(fill=tk.X)

            s_lbl = tk.Label(
                text_col,
                text=step["sub"],
                font=("Segoe UI", 7),
                fg=C_TEXT_MUTED,
                bg=C_CARD_BG,
                anchor="w"
            )
            s_lbl.pack(fill=tk.X)

            self.step_widgets.append({
                "canvas": icon_c,
                "title_lbl": t_lbl,
                "sub_lbl": s_lbl,
                "spinner_angle": 0
            })

        self._render_all_steps()

        # -------------------------------------------------------------
        # 4. DETAILED PROCESS OUTPUT
        # -------------------------------------------------------------
        console_bar = tk.Frame(self.card_inner, bg=C_CARD_BG)
        console_bar.pack(fill=tk.X, pady=(10, 4))

        tk.Label(
            console_bar,
            text="Logs",
            font=("Segoe UI", 8, "bold"),
            fg=C_TEXT_MUTED,
            bg=C_CARD_BG
        ).pack(side=tk.LEFT)

        sim_cb = tk.Checkbutton(
            console_bar,
            text="Simulate",
            variable=self.simulate_mode,
            font=("Segoe UI", 8),
            fg=C_TEXT_MUTED,
            bg=C_CARD_BG,
            selectcolor=C_CARD_BG,
            activebackground=C_CARD_BG,
            activeforeground=C_TEXT_MAIN,
            bd=0
        )
        sim_cb.pack(side=tk.RIGHT)

        text_frame = tk.Frame(self.card_inner, bg=C_CONSOLE_BG, highlightbackground=C_CARD_BORDER, highlightthickness=1)
        text_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 2))

        self.log_text = tk.Text(
            text_frame,
            height=3,
            bg=C_CONSOLE_BG,
            fg=C_CONSOLE_FG,
            font=("Consolas", 8),
            wrap=tk.WORD,
            bd=0,
            padx=8,
            pady=4,
            highlightthickness=0
        )
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        scroll = ttk.Scrollbar(text_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.configure(yscrollcommand=scroll.set)

        self.log_text.tag_config("timestamp", foreground=C_TEXT_DIM)
        self.log_text.tag_config("info", foreground="#93c5fd")
        self.log_text.tag_config("success", foreground="#86efac")
        self.log_text.tag_config("warning", foreground="#fde047")
        self.log_text.tag_config("error", foreground="#fca5a5")

        today_msg = datetime.now().strftime("%d.%m.%Y")
        self.append_log(f"Ready. One-click workflow will download all 3 reports with date {today_msg}.", "info")

    # -----------------------------------------------------------------
    # GRAPHICS & ICONS
    # -----------------------------------------------------------------
    def _draw_master_icon(self, canvas):
        """Draws layered stack icon representing 3 reports."""
        canvas.delete("all")
        # 3 layered sheets
        canvas.create_rectangle(9, 3, 27, 21, outline=C_TEXT_DIM, width=1.3)
        canvas.create_rectangle(6, 6, 24, 24, outline=C_TEXT_MUTED, width=1.3)
        canvas.create_rectangle(3, 9, 21, 27, outline=C_TEXT_MAIN, width=1.5)
        # Checkmark on top sheet
        canvas.create_line(7, 18, 10, 21, fill=C_GREEN, width=1.8)
        canvas.create_line(10, 21, 16, 14, fill=C_GREEN, width=1.8)

    def _draw_run_button(self, hover=False):
        c = self.btn_card
        c.delete("all")
        w = c.winfo_width()
        h = c.winfo_height()
        if w <= 1 or h <= 1:
            w, h = 760, 76

        bg_col = C_BTN_HOVER if (hover and not self.is_running) else C_BTN_BG
        border_col = C_BTN_BORDER_HOV if (hover and not self.is_running) else C_BTN_BORDER
        if self.is_running:
            bg_col = "#060608"
            border_col = "#1d1f27"

        r = 8
        points = [
            r, 0, w - r, 0, w, 0, w, r,
            w, h - r, w, h, w - r, h, r, h,
            0, h, 0, h - r, 0, r, 0, 0
        ]
        c.create_polygon(points, fill=bg_col, outline=border_col, width=1, smooth=True)

        cx = w / 2
        icon_y = 25
        icon_color = "#64748b" if self.is_running else C_TEXT_MAIN

        # Play circle
        c.create_oval(cx - 11, icon_y - 11, cx + 11, icon_y + 11, outline=icon_color, width=1.5)
        c.create_polygon(
            cx - 3, icon_y - 5,
            cx - 3, icon_y + 5,
            cx + 6, icon_y,
            fill=icon_color, outline=icon_color
        )

        title_text = "Running Automation..." if self.is_running else "Run All-in-One Automation"
        c.create_text(cx, 47, text=title_text, fill=icon_color, font=("Segoe UI", 11, "bold"))

        sub_text = "Processing 3 SAP reports..." if self.is_running else "Execute PM, Sales vs Est, and Shipment reports ➔ Export to C:\\PM_REPORT_FILES"
        c.create_text(cx, 63, text=sub_text, fill=C_TEXT_MUTED if not self.is_running else C_TEXT_DIM, font=("Segoe UI", 8))

    def update_status_badge(self, text, style="green"):
        c = self.badge_canvas
        c.delete("all")
        w, h = 135, 24
        c.config(width=w, height=h)

        if style == "green":
            bg, fg = C_GREEN_BG, C_GREEN_TEXT
        elif style == "blue":
            bg, fg = C_BLUE_BG, C_BLUE
        elif style == "red":
            bg, fg = C_RED_BG, C_RED
        else:
            bg, fg = "#1e2028", C_TEXT_MUTED

        r = 11
        points = [
            r, 0, w - r, 0, w, 0, w, r,
            w, h - r, w, h, w - r, h, r, h,
            0, h, 0, h - r, 0, r, 0, 0
        ]
        c.create_polygon(points, fill=bg, outline="", smooth=True)
        c.create_text(w / 2, h / 2, text=text, fill=fg, font=("Segoe UI", 8, "bold"))

    def _render_step_icon(self, index, status):
        widget = self.step_widgets[index]
        c = widget["canvas"]
        c.delete("all")
        cx, cy = 9, 9

        if status == "completed":
            c.create_oval(1, 1, 17, 17, outline=C_GREEN, width=1.5)
            c.create_line(5, 9, 8, 12, fill=C_GREEN, width=1.7)
            c.create_line(8, 12, 13, 6, fill=C_GREEN, width=1.7)

        elif status == "running":
            angle = widget.get("spinner_angle", 0)
            import math
            for i in range(8):
                rad = math.radians(angle + (i * 45))
                c.create_line(
                    cx + math.cos(rad) * 3, cy + math.sin(rad) * 3,
                    cx + math.cos(rad) * 7, cy + math.sin(rad) * 7,
                    fill=C_BLUE, width=1.4
                )

        elif status == "error":
            c.create_oval(1, 1, 17, 17, outline=C_RED, width=1.5)
            c.create_line(5, 5, 13, 13, fill=C_RED, width=1.6)
            c.create_line(13, 5, 5, 13, fill=C_RED, width=1.6)

        else:
            if index == 0:
                c.create_oval(2, 2, 16, 16, outline=C_TEXT_DIM, width=1.3)
                c.create_oval(7, 7, 11, 11, outline=C_TEXT_DIM, width=1.3)
            elif index == 1:
                # Factory / PM icon outline
                c.create_rectangle(3, 8, 15, 15, outline=C_TEXT_DIM, width=1.3)
                c.create_polygon(3, 8, 7, 4, 7, 8, outline=C_TEXT_DIM, fill="", width=1.3)
                c.create_polygon(7, 8, 11, 4, 11, 8, outline=C_TEXT_DIM, fill="", width=1.3)
            elif index == 2:
                # Chart icon outline
                c.create_line(3, 15, 15, 15, fill=C_TEXT_DIM, width=1.3)
                c.create_rectangle(4, 10, 7, 15, fill=C_TEXT_DIM, outline="")
                c.create_rectangle(8, 7, 11, 15, fill=C_TEXT_DIM, outline="")
                c.create_rectangle(12, 4, 15, 15, fill=C_TEXT_DIM, outline="")
            else:
                # Truck outline
                c.create_rectangle(3, 6, 12, 14, outline=C_TEXT_DIM, width=1.2)
                c.create_polygon(12, 9, 16, 9, 17, 12, 17, 14, 12, 14, outline=C_TEXT_DIM, fill="", width=1.2)
                c.create_oval(5, 13, 8, 16, fill=C_TEXT_DIM, outline="")
                c.create_oval(13, 13, 16, 16, fill=C_TEXT_DIM, outline="")

    def _render_all_steps(self):
        for i, step in enumerate(self.steps_data):
            self._render_step_icon(i, step["status"])

    # -----------------------------------------------------------------
    # LOGGING & QUEUE
    # -----------------------------------------------------------------
    def append_log(self, message, level="info"):
        timestamp = datetime.now().strftime("[%H:%M:%S] ")
        self.log_text.insert(tk.END, timestamp, "timestamp")
        self.log_text.insert(tk.END, f"{message}\n", level)
        self.log_text.see(tk.END)

    def _process_queue(self):
        try:
            while True:
                msg_type, payload = self.event_queue.get_nowait()
                if msg_type == "log":
                    text, level = payload
                    self.append_log(text, level)

                elif msg_type == "status":
                    status_text, style = payload
                    self.update_status_badge(status_text, style)

                elif msg_type == "step":
                    step_num, status = payload
                    idx = step_num - 1
                    if 0 <= idx < len(self.steps_data):
                        self.steps_data[idx]["status"] = status
                        self._render_step_icon(idx, status)

                elif msg_type == "finished":
                    self.is_running = False
                    self._draw_run_button(hover=False)

        except queue.Empty:
            pass

        for i, step in enumerate(self.steps_data):
            if step["status"] == "running":
                w = self.step_widgets[i]
                w["spinner_angle"] = (w.get("spinner_angle", 0) + 30) % 360
                self._render_step_icon(i, "running")

        self.after(100, self._process_queue)

    # -----------------------------------------------------------------
    # EXECUTION
    # -----------------------------------------------------------------
    def on_run_clicked(self):
        if self.is_running:
            return

        self.is_running = True
        self._draw_run_button(hover=False)

        today_date = datetime.now().strftime("%d.%m.%Y")
        self.steps_data[1]["sub"] = f"Variant {self.config_data['variant']} ➔ Save plusorminus_{today_date}.xls"
        self.steps_data[2]["sub"] = f"Variant {self.config_data['variant']} ➔ Save salesvsestimation_{today_date}.xls"
        self.steps_data[3]["sub"] = f"Variant {self.config_data['variant']} · Layout SOUTH ➔ Save shipmentreport_{today_date}.xls"

        for i in range(1, 4):
            self.step_widgets[i]["sub_lbl"].config(text=self.steps_data[i]["sub"])

        for step in self.steps_data:
            step["status"] = "pending"
        self._render_all_steps()

        self.update_status_badge("Running (1/3)", "blue")
        self.append_log("Starting All-in-One SAP 3-Report Pipeline...", "info")

        is_sim = self.simulate_mode.get()

        def thread_target():
            def log_cb(txt, lvl="info"):
                self.event_queue.put(("log", (txt, lvl)))

            def step_cb(num, st):
                self.event_queue.put(("step", (num, st)))

            def status_cb(st, style="blue"):
                self.event_queue.put(("status", (st, style)))

            engine = SAPMasterAutomationEngine(log_cb, step_cb, status_cb, self.config_data)
            try:
                engine.run(simulate=is_sim)
            except Exception as e:
                log_cb(f"Workflow halted: {e}", "error")
                status_cb("Error", "red")
            finally:
                self.event_queue.put(("finished", None))

        worker = threading.Thread(target=thread_target, daemon=True)
        worker.start()

    def open_export_folder(self):
        folder = self.config_data.get("export_dir", DEFAULT_EXPORT_DIR)
        os.makedirs(folder, exist_ok=True)
        os.startfile(folder)

    def open_settings_dialog(self):
        dialog = tk.Toplevel(self)
        dialog.title("Automation Settings")
        dialog.geometry("460x260")
        dialog.configure(bg=C_CARD_BG)
        dialog.transient(self)
        dialog.grab_set()

        pad = {"padx": 16, "pady": 6}

        tk.Label(
            dialog,
            text="Master SAP Pipeline Settings",
            font=("Segoe UI", 10, "bold"),
            fg=C_TEXT_MAIN,
            bg=C_CARD_BG
        ).pack(anchor="w", padx=16, pady=(12, 6))

        fields = [
            ("SAP System ID:", "system", self.config_data["system"]),
            ("Report Variant:", "variant", self.config_data["variant"]),
            ("Export Directory:", "export_dir", self.config_data["export_dir"]),
        ]

        entries = {}
        for label_text, key, val in fields:
            row = tk.Frame(dialog, bg=C_CARD_BG)
            row.pack(fill=tk.X, **pad)

            tk.Label(
                row,
                text=label_text,
                font=("Segoe UI", 8),
                fg=C_TEXT_MUTED,
                bg=C_CARD_BG,
                width=16,
                anchor="w"
            ).pack(side=tk.LEFT)

            ent = tk.Entry(
                row,
                font=("Segoe UI", 8),
                bg=C_CONSOLE_BG,
                fg=C_TEXT_MAIN,
                insertbackground=C_TEXT_MAIN,
                highlightthickness=1,
                highlightbackground=C_CARD_BORDER
            )
            ent.insert(0, val)
            ent.pack(side=tk.LEFT, fill=tk.X, expand=True)
            entries[key] = ent

            if key == "export_dir":
                def browse():
                    selected = filedialog.askdirectory(initialdir=ent.get())
                    if selected:
                        ent.delete(0, tk.END)
                        ent.insert(0, selected)
                tk.Button(
                    row,
                    text="...",
                    font=("Segoe UI", 8),
                    bg=C_CARD_BG,
                    fg=C_TEXT_MAIN,
                    command=browse
                ).pack(side=tk.RIGHT, padx=(4, 0))

        def save():
            for k in entries:
                self.config_data[k] = entries[k].get().strip()

            today_str = datetime.now().strftime("%d.%m.%Y")
            self.subtitle_lbl.config(
                text=f"SAP system {self.config_data['system']} · 3 Reports: PM · Sales vs Est · Shipment · Date: {today_str}"
            )
            for i in range(1, 4):
                prefix = REPORTS_PIPELINE[i-1]["file_prefix"]
                self.steps_data[i]["sub"] = f"Variant {self.config_data['variant']} ➔ Save {prefix}{today_str}.xls"
                self.step_widgets[i]["sub_lbl"].config(text=self.steps_data[i]["sub"])

            self.append_log("Settings updated.", "info")
            dialog.destroy()

        btn_row = tk.Frame(dialog, bg=C_CARD_BG)
        btn_row.pack(fill=tk.X, padx=16, pady=(16, 0))

        tk.Button(
            btn_row,
            text="Save Settings",
            bg=C_GREEN,
            fg="#ffffff",
            font=("Segoe UI", 9, "bold"),
            bd=0,
            padx=14,
            pady=4,
            command=save
        ).pack(side=tk.RIGHT)

        tk.Button(
            btn_row,
            text="Cancel",
            bg=C_CARD_BG,
            fg=C_TEXT_MUTED,
            font=("Segoe UI", 8),
            bd=0,
            padx=10,
            pady=4,
            command=dialog.destroy
        ).pack(side=tk.RIGHT, padx=(0, 8))


def main():
    app = SAPMasterReportApp()
    app.mainloop()


if __name__ == "__main__":
    main()
