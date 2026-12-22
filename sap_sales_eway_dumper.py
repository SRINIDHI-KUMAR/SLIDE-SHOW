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
import datetime
import ctypes
from ctypes import wintypes
import argparse


# ---------------------------------------------------------------------------
# CONFIGURATION
# ---------------------------------------------------------------------------
DEFAULT_SYSTEM_NAME = ""  # Leave blank to attach to the primary active SAP session
DEFAULT_EXPORT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sap_dumps")

SALES_DUMP_FILENAME = "sales_{date_dot}.xls"
EWAY_DUMP_FILENAME = "eway_{date_dot}.XLSX"
MATERIAL_MASTER_KEYWORDS = ["material master", "material_master", "sku master"]
SOUTH_PLANT_WILDCARDS = ["*7c", "*7z", "*7t", "*8r", "*8v", "*8y", "*8t", "*8u"]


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
    # 1. CONNECT TO SAP GUI SESSION (Same pattern as app.py)
    # -----------------------------------------------------------------------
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
            raise RuntimeError("SAP GUI is not running. Please open SAP Logon and log in first.") from e

        application = getattr(sap_gui_auto, "GetScriptingEngine", None)
        if not application:
            raise RuntimeError(
                "SAP GUI Scripting is disabled. Enable it in SAP Logon -> Alt+F12 -> Options -> Accessibility & Scripting."
            )

        if application.Children.Count == 0:
            raise RuntimeError("No open SAP connections found. Please log in to your SAP system.")

        session = None
        for i in range(application.Children.Count):
            conn = application.Children(i)
            for j in range(conn.Children.Count):
                sess = conn.Children(j)
                try:
                    sess_sys = sess.Info.SystemName
                    if self.system_name and sess_sys.strip().upper() == self.system_name.strip().upper():
                        session = sess
                        self.log(f"Connected to SAP system '{sess_sys}'.", "SUCCESS")
                        break
                except Exception:
                    pass
            if session:
                break

        if not session:
            session = application.Children(0).Children(0)
            self.log("Attached to primary active SAP session.", "SUCCESS")

        try:
            session.findById("wnd[0]").maximize()
        except Exception:
            pass

        return session

    # -----------------------------------------------------------------------
    # 2. EXCEL LOCK & SAP SECURITY POPUP HELPERS (From app.py)
    # -----------------------------------------------------------------------
    def close_excel_if_open(self, filepath):
        try:
            import win32com.client
            xl = win32com.client.GetObject(None, "Excel.Application")
            target_abs = os.path.abspath(filepath).lower()
            for wb in list(xl.Workbooks):
                if os.path.abspath(wb.FullName).lower() == target_abs:
                    wb.Close(SaveChanges=False)
                    self.log(f"Closed open Excel file: {os.path.basename(filepath)}")
                    time.sleep(0.5)
        except Exception:
            pass

    def handle_sap_security_popup(self, action="allow"):
        """Auto-clicks 'Allow' on native SAP GUI Security dialogs."""
        user32 = ctypes.windll.user32
        EnumWindowsProc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        EnumChildProc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        found = {"hwnd": None}

        def enum_cb(hwnd, extra):
            if user32.IsWindowVisibleW(hwnd):
                length = user32.GetWindowTextLengthW(hwnd)
                if length > 0:
                    buf = ctypes.create_unicode_buffer(length + 1)
                    user32.GetWindowTextW(hwnd, buf, length + 1)
                    if "SAP GUI Security" in buf.value:
                        found["hwnd"] = hwnd
                        return False
            return True

        user32.EnumWindows(EnumWindowsProc(enum_cb), 0)
        if not found["hwnd"]:
            return False

        target_btn = {"hwnd": None}
        want_allow = action.lower() == "allow"

        def enum_child(ch, extra):
            cls_buf = ctypes.create_unicode_buffer(64)
            user32.GetClassNameW(ch, cls_buf, 64)
            if "Button" in cls_buf.value:
                txt_buf = ctypes.create_unicode_buffer(128)
                user32.GetWindowTextW(ch, txt_buf, 128)
                txt = txt_buf.value.replace("&", "").strip().lower()
                if want_allow and ("allow" in txt or "yes" in txt or "ok" in txt):
                    target_btn["hwnd"] = ch
                    return False
                if not want_allow and "deny" in txt:
                    target_btn["hwnd"] = ch
                    return False
            return True

        user32.EnumChildWindows(found["hwnd"], EnumChildProc(enum_child), 0)
        if target_btn["hwnd"]:
            user32.SendMessageW(target_btn["hwnd"], 0x00F5, 0, 0)  # BM_CLICK
            self.log(f"Auto-clicked '{action.upper()}' on SAP GUI Security popup.")
            return True
        return False

    def save_local_file_with_tabs(self, session, target_path):
        """Standard SAP '%PC' -> Text with Tabs -> Save to target_path."""
        self.close_excel_if_open(target_path)
        directory = os.path.dirname(target_path)
        filename = os.path.basename(target_path)

        # Open Local File dialog (%PC)
        try:
            session.findById("wnd[0]/tbar[0]/okcd").text = "%PC"
            session.findById("wnd[0]").sendVKey(0)
            time.sleep(1.5)
        except Exception:
            session.findById("wnd[0]/mbar/menu[0]/menu[3]/menu[2]").select()
            time.sleep(1.5)

        # Select 'Text with Tabs' in SAPLSPO5:0150
        base = "wnd[1]/usr/subSUBSCREEN_STEPLOOP:SAPLSPO5:0150/sub:SAPLSPO5:0150"
        try:
            session.findById(f"{base}/radSPOPLI-SELFLAG[1,0]").select()
        except Exception:
            pass
        session.findById("wnd[1]/tbar[0]/btn[0]").press()
        time.sleep(1.5)

        # Enter Directory & Filename
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = directory
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = filename
        session.findById("wnd[1]/tbar[0]/btn[11]").press()  # Replace / Generate
        time.sleep(1.5)

        # Handle any SAP GUI Security popups
        for _ in range(5):
            if self.handle_sap_security_popup("allow"):
                time.sleep(1.0)
            else:
                time.sleep(0.5)

        if not os.path.exists(target_path) or os.path.getsize(target_path) == 0:
            raise RuntimeError(f"SAP export failed or created empty file: {target_path}")
        self.log(f"Saved dump -> {target_path} ({os.path.getsize(target_path):,} bytes)", "SUCCESS")

    # -----------------------------------------------------------------------
    # 3. SALES DUMP (T-Code: YOTC_IN_PRICE, Variant: sales_SB)
    # -----------------------------------------------------------------------
    def run_sales_dump_steps(self, session, target_path, from_date=None):
        """
        Executes SAP T-Code yotc_in_price using variant 'sales_SB' for today's date,
        exports via Local File (Text with Tabs) to target_path (sales_DD.MM.YYYY.xls).
        """
        today = datetime.date.today()
        if not from_date:
            from_date = today.strftime("%m/%d/%Y")

        self.log(f"Running Daily Sales Dump (yotc_in_price | Variant: sales_SB) for {from_date}...")
        try:
            session.findById("wnd[0]").resizeWorkingPane(144, 26, False)
        except Exception:
            session.findById("wnd[0]").maximize()

        session.findById("wnd[0]/tbar[0]/okcd").text = "/nyotc_in_price"
        session.findById("wnd[0]").sendVKey(0)
        time.sleep(1.5)

        # Load Variant 'sales_SB'
        session.findById("wnd[0]").sendVKey(17)
        time.sleep(1.0)
        session.findById("wnd[1]/usr/txtV-LOW").text = "sales_SB"
        try:
            session.findById("wnd[1]/usr/txtENAME-LOW").text = ""
        except Exception:
            pass
        session.findById("wnd[1]/tbar[0]/btn[8]").press()
        time.sleep(1.0)

        # Set today's Posting Date (S_FKDAT-LOW)
        session.findById("wnd[0]/usr/ctxtS_FKDAT-LOW").text = from_date
        session.findById("wnd[0]").sendVKey(0)
        time.sleep(0.5)

        # Execute report (F8)
        session.findById("wnd[0]/tbar[1]/btn[8]").press()
        time.sleep(2.0)
        busy_start = time.time()
        while getattr(session, "Busy", False) and (time.time() - busy_start < 180):
            time.sleep(1.0)

        self.save_local_file_with_tabs(session, target_path)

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
        filename = os.path.basename(target_path)
        directory = os.path.dirname(target_path)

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
        busy_start = time.time()
        while getattr(session, "Busy", False) and (time.time() - busy_start < 180):
            time.sleep(1.0)

        # Export via ALV Toolbar (&MB_EXPORT -> &XXL)
        self.close_excel_if_open(target_path)
        shell = session.findById("wnd[0]/usr/cntlCUSTOM/shellcont/shell")
        shell.pressToolbarContextButton("&MB_EXPORT")
        shell.selectContextMenuItem("&XXL")
        time.sleep(2.0)

        # Handle SAP XXL Export dialog (set Directory & Filename)
        for _ in range(3):
            try:
                session.findById("wnd[1]/usr/ctxtDY_PATH").text = directory
                session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = filename
                session.findById("wnd[1]/tbar[0]/btn[11]").press()
                break
            except Exception:
                try:
                    session.findById("wnd[1]/tbar[0]/btn[0]").press()
                    time.sleep(1.0)
                except Exception:
                    time.sleep(1.0)

        time.sleep(2.0)
        for _ in range(6):
            if self.handle_sap_security_popup("allow"):
                time.sleep(1.0)
            else:
                time.sleep(0.5)

        # SAP XXL auto-opens Excel when done; close it cleanly so pipeline can read it
        time.sleep(2.0)
        self.close_excel_if_open(target_path)
        if not os.path.exists(target_path) or os.path.getsize(target_path) == 0:
            raise RuntimeError(f"SAP EWB XXL export failed or created empty file: {target_path}")
        self.log(f"Saved EWB dump -> {target_path} ({os.path.getsize(target_path):,} bytes)", "SUCCESS")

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
            self.log("Tracker .xlsx not specified; skipping append step (dumps saved in sap_dumps/).", "INFO")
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
        today_str = datetime.datetime.now().strftime("%d-%m-%Y")
        today_dot = datetime.datetime.now().strftime("%d.%m.%Y")
        sales_path = os.path.join(self.export_dir, SALES_DUMP_FILENAME.format(date=today_str))
        eway_path = os.path.join(self.export_dir, EWAY_DUMP_FILENAME.format(date_dot=today_dot))

        if simulate:
            self.log("=== SIMULATION MODE (No live SAP / Outlook calls) ===")
            self.log(f"[SIM] Would connect to SAPGUI and export Sales Dump -> {sales_path}")
            self.log(f"[SIM] Would connect to SAPGUI and export EWB Dump   -> {eway_path}")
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
    parser.add_argument("--no-mail", action="store_true", help="Skip Outlook Classic Material Master check")
    parser.add_argument("--out", default=DEFAULT_EXPORT_DIR, help="Output folder for SAP dumps")
    args = parser.parse_args()

    dumper = SAPSalesEwayDumper(export_dir=args.out)
    dumper.run(simulate=args.simulate, check_mail=not args.no_mail)
