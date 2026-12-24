"""
Mondelez South Region — Live Dynamic Dashboard Automation Pipeline
===================================================================
Implements the 3-Schedule Daily Refresh Architecture (11:00 AM, 3:00 PM, 6:00 PM)
AND Local 3-File Processing Mode (--stock-file, --sales-file, --eway-file)
on top of Dispatch working tracker_South.xlsb, SAP GUI Scripting, Outlook Classic,
and the TV Slideshow Dashboard (index.html).

Features:
  - Morning   (11:00 AM): Full refresh — All India Stock (7 South Depots + IN5S/IN88)
                          -> WH Stock Position -> Pallet Working (SIT=0) & SIT (SIT>0)
                          -> WH Summary + SAP Sales + SAP EWB + Dashboard.
  - Afternoon (03:00 PM): Sales & Dispatch refresh ONLY — Retains Morning Stock & WH Utilization.
  - Evening   (06:00 PM): Final daily Sales & Dispatch refresh — Retains Morning Stock & WH Utilization.
  - Master Check Alert  : Checks every Customer (RD) and SKU/Material against 'RD Master'
                          and 'Material Master'. Pops up a Tkinter dialog box if any new
                          RD or new Product is found so the mentor can update the masters.
  - --verify            : Pure-Python PASS/FAIL verification of dumps, workbook sheets,
                          XLOOKUPs, WH Summary, and refresh_status.json.
"""

import os
import sys
import json
import argparse
import datetime
import re

from sap_sales_eway_dumper import SAPSalesEwayDumper

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TRACKER_XLSB = os.path.join(BASE_DIR, "Dispatch working tracker_South.xlsb")
DUMPS_DIR = os.path.join(BASE_DIR, "sap_dumps")
ALL_INDIA_DIR = os.path.join(BASE_DIR, "all_india_mail")
STATUS_JSON = os.path.join(BASE_DIR, "refresh_status.json")
MASTER_ALERT_JSON = os.path.join(BASE_DIR, "missing_masters_alert.json")
LOGS_DIR = os.path.join(BASE_DIR, "logs")
LOCK_FILE = os.path.join(BASE_DIR, "pipeline.lock")
LOCK_STALE_MINUTES = 45
os.makedirs(DUMPS_DIR, exist_ok=True)
os.makedirs(ALL_INDIA_DIR, exist_ok=True)
os.makedirs(LOGS_DIR, exist_ok=True)


def _is_pid_alive(pid):
    try:
        pid = int(pid)
        if pid <= 0:
            return False
        if os.name == "nt":
            import ctypes
            handle = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
            if not handle:
                return False
            exit_code = ctypes.c_ulong()
            ok = ctypes.windll.kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code))
            ctypes.windll.kernel32.CloseHandle(handle)
            return bool(ok and exit_code.value == 259)  # STILL_ACTIVE
        os.kill(pid, 0)
        return True
    except Exception:
        return False

SOUTH_7_CODES = {"IN7C", "IN7E", "IN7T", "IN7Z", "IN8R", "IN8V", "IN8Y"}
SOUTH_WH_CODES = SOUTH_7_CODES | {"IN5S", "IN88"}
TARGET_DEPOTS_9 = ["IN5S", "IN7C", "IN7E", "IN7T", "IN7Z", "IN8R", "IN8V", "IN8Y", "IN88"]
EXT_WH_PALLET_POSITIONS = {"IN88": 2500, "IN5S": 4000}
YOTC_BASELINE_FILENAME = ".yotc_material_baseline.json"
ALL_INDIA_MAIL_KEYWORDS = ["all india", "yotc_cs_stk", "stock position", "accenture"]


def classify_ref_dry(local_category):
    """M12 rule: Local Category containing 'base' or 'mass' (base choc / mass choc) -> REF, else DRY."""
    cat_lower = str(local_category or "").strip().lower()
    return "REF" if ("base" in cat_lower or "mass" in cat_lower) else "DRY"


def _norm_ac_type(val):
    return "REF" if str(val or "").strip().upper() == "REF" else "DRY"


def _is_excel_err_or_blank(val):
    if val is None:
        return True
    if isinstance(val, int) and val == -2146826246:  # #N/A COM error code
        return True
    if isinstance(val, int) and val < -2146826000:
        return True
    s = str(val).strip().upper()
    return s in ("", "#N/A", "N/A", "#VALUE!", "#REF!", "0X2A", "-2146826246", "NONE")


def _as_col_2d(val):
    if val is None:
        return ((None,),)
    if not isinstance(val, tuple):
        return ((val,),)
    return val


def _norm_code(val):
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val)).strip()
    s = str(val).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s


def _to_num(val):
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", "")
    try:
        return float(s)
    except Exception:
        return 0.0


def _fmt_sap_date(val):
    """Normalize Posting Date to DD.MM.YYYY for Sales Base File consistency."""
    if val is None:
        return datetime.date.today().strftime("%d.%m.%Y")
    s = str(val).strip()
    # MM/DD/YYYY (from SAP Dynamic List Display) -> DD.MM.YYYY
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", s)
    if m:
        mm, dd, yyyy = int(m.group(1)), int(m.group(2)), int(m.group(3))
        return f"{dd:02d}.{mm:02d}.{yyyy}"
    m2 = re.match(r"^(\d{1,2})\.(\d{1,2})\.(\d{4})$", s)
    if m2:
        dd, mm, yyyy = int(m2.group(1)), int(m2.group(2)), int(m2.group(3))
        return f"{dd:02d}.{mm:02d}.{yyyy}"
    return s


def show_master_alert_dialog(missing_rds, missing_skus):
    """Pop up a native Python Tkinter dialog box if new RD or Product/SKU is detected."""
    if not missing_rds and not missing_skus:
        return

    payload = {
        "detected_at": datetime.datetime.now().strftime("%d-%b-%Y %I:%M %p"),
        "missing_rds": [{"code": k, "name": v} for k, v in sorted(missing_rds.items())],
        "missing_skus": [{"code": k, "desc": v} for k, v in sorted(missing_skus.items())],
    }
    with open(MASTER_ALERT_JSON, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2)

    lines = ["New Master Data Detected! Please ask your mentor to update the Masters in Excel and re-run:\n"]
    if missing_rds:
        lines.append(f"--- NEW RD / CUSTOMERS ({len(missing_rds)}) -> Add to 'RD Master' ---")
        for code, name in list(sorted(missing_rds.items()))[:15]:
            lines.append(f"  * {code}  |  {name}")
        if len(missing_rds) > 15:
            lines.append(f"  ... and {len(missing_rds) - 15} more (see missing_masters_alert.json)")
        lines.append("")
    if missing_skus:
        lines.append(f"--- NEW PRODUCTS / SKUs ({len(missing_skus)}) -> Add to 'Material Master' ---")
        for code, desc in list(sorted(missing_skus.items()))[:15]:
            lines.append(f"  * {code}  |  {desc}")
        if len(missing_skus) > 15:
            lines.append(f"  ... and {len(missing_skus) - 15} more (see missing_masters_alert.json)")

    msg = "\n".join(lines)
    print("\n" + "=" * 70)
    print(msg)
    print("=" * 70 + "\n")

    try:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        messagebox.showwarning("Mondelez Dashboard — Master Update Required", msg)
        root.destroy()
    except Exception as ex:
        print(f"[WARN] Could not open Tkinter dialog ({ex}); details saved to {MASTER_ALERT_JSON}.")


class MondelezLivePipeline:
    def __init__(self, schedule="morning", simulate=False, stock_file=None, sales_file=None, eway_file=None, replace_sales_base=False, no_dialog=False, refresh_wh_from_sheet=False):
        self.schedule = schedule.lower()
        self.simulate = simulate
        self.stock_file = stock_file
        self.sales_file = sales_file
        self.eway_file = eway_file
        self.replace_sales_base = replace_sales_base
        self.no_dialog = no_dialog
        self.refresh_wh_from_sheet = refresh_wh_from_sheet
        self.dumper = SAPSalesEwayDumper(export_dir=DUMPS_DIR)
        self.results = {
            "schedule": self.schedule,
            "run_at": datetime.datetime.now().strftime("%d-%b-%Y %I:%M %p"),
            "stock_updated": False,
            "sales_updated": False,
            "ewb_updated": False,
            "warehouse_refreshed": False,
            "dashboard_synced": False,
            "missing_rds_count": 0,
            "missing_skus_count": 0,
            "errors": [],
        }

    def log(self, msg, level="INFO"):
        now = datetime.datetime.now()
        line = f"[{now.strftime('%Y-%m-%d %H:%M:%S')}] [{self.schedule.upper()}] [{level}] {msg}"
        print(f"[{now.strftime('%H:%M:%S')}] [{self.schedule.upper()}] [{level}] {msg}")
        try:
            log_file = os.path.join(LOGS_DIR, f"pipeline_{now.strftime('%Y_%m')}.log")
            with open(log_file, "a", encoding="utf-8") as lf:
                lf.write(line + "\n")
        except Exception:
            pass

    def _acquire_lock(self):
        """Atomic overlap lock with stale-lock recovery (crash / laptop reboot safe)."""
        for _ in range(2):
            try:
                fd = os.open(LOCK_FILE, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                with os.fdopen(fd, "w", encoding="utf-8") as f:
                    json.dump({
                        "pid": os.getpid(),
                        "schedule": self.schedule,
                        "started_at": datetime.datetime.now().isoformat(),
                    }, f)
                return True
            except FileExistsError:
                try:
                    with open(LOCK_FILE, "r", encoding="utf-8") as f:
                        info = json.load(f)
                    started = datetime.datetime.fromisoformat(info.get("started_at", ""))
                    age_min = (datetime.datetime.now() - started).total_seconds() / 60.0
                    alive = _is_pid_alive(info.get("pid"))
                    if not alive or age_min > LOCK_STALE_MINUTES:
                        self.log(f"Clearing stale lock (pid={info.get('pid')}, alive={alive}, age={age_min:.1f}m).", "WARN")
                        os.remove(LOCK_FILE)
                        continue
                    self.log(f"Overlap prevented: schedule '{info.get('schedule')}' (PID {info.get('pid')}) already running.", "WARN")
                    return False
                except Exception:
                    try:
                        os.remove(LOCK_FILE)
                    except Exception:
                        return False
        return False

    def _release_lock(self):
        try:
            if os.path.exists(LOCK_FILE):
                with open(LOCK_FILE, "r", encoding="utf-8") as f:
                    info = json.load(f)
                if info.get("pid") == os.getpid():
                    os.remove(LOCK_FILE)
        except Exception:
            pass

    # -----------------------------------------------------------------------
    # STEP 1 (MORNING ONLY): ALL INDIA STOCK REPORT (LOCAL FILE OR OUTLOOK)
    # -----------------------------------------------------------------------
    def _validate_all_india_stock(self, filepath):
        """Validate an All India Stock file (.xlsb/.xlsx/.xls) has South depot rows before committing."""
        if not filepath or not os.path.exists(filepath):
            raise FileNotFoundError(f"Stock file not found: {filepath}")
        size = os.path.getsize(filepath)
        if size < 500:
            raise RuntimeError(f"All India Stock file appears empty/incomplete ({size} bytes): {filepath}")
        rows = self._parse_all_india_stock(filepath)
        if not rows:
            raise RuntimeError(f"All India Stock validation failed: 0 South depot rows found in {filepath}.")
        depots_found = {_norm_code(r[0]) for r in rows} & SOUTH_7_CODES
        if len(depots_found) < 7:
            missing_dc = sorted(SOUTH_7_CODES - depots_found)
            self.log(f"WARNING: All India Stock missing {len(missing_dc)} South depot(s): {missing_dc}", "WARN")
        return rows

    def fetch_all_india_stock_mail(self):
        if self.stock_file:
            rows = self._validate_all_india_stock(self.stock_file)
            self.log(f"Validated local All India Stock file: {self.stock_file} ({len(rows):,} South rows)", "SUCCESS")
            self.results["stock_updated"] = True
            self.results["stock_rows"] = len(rows)
            return self.stock_file

        if self.simulate:
            self.log("[SIM] Scanning Outlook Classic Inbox for today's All India Stock Report (Accenture)...")
            self.results["stock_updated"] = True
            return os.path.join(DUMPS_DIR, "SIM_All_India_Stock.xlsb")

        try:
            import shutil
            import pythoncom
            import win32com.client
            pythoncom.CoInitialize()

            outlook = win32com.client.Dispatch("Outlook.Application")
            ns = outlook.GetNamespace("MAPI")
            inbox = ns.GetDefaultFolder(6)
            items = inbox.Items
            items.Sort("[ReceivedTime]", True)

            today = datetime.date.today()
            staging_dir = os.path.join(ALL_INDIA_DIR, "_staging")
            os.makedirs(staging_dir, exist_ok=True)
            for idx, msg in enumerate(items):
                if idx >= 150:
                    break
                try:
                    rec_date = msg.ReceivedTime.date()
                    if rec_date < today:
                        break
                    subj = str(getattr(msg, "Subject", "") or "").lower()
                    sender = str(getattr(msg, "SenderEmailAddress", "") or "").lower()
                    if any(k in subj for k in ALL_INDIA_MAIL_KEYWORDS) or "accenture" in sender:
                        for att in msg.Attachments:
                            fname = str(att.FileName or "")
                            if fname.lower().endswith((".xlsb", ".xlsx", ".xls")):
                                staged = os.path.join(staging_dir, f"All_India_Stock_{today.strftime('%d-%m-%Y')}_{fname}")
                                dest = os.path.join(ALL_INDIA_DIR, f"All_India_Stock_{today.strftime('%d-%m-%Y')}_{fname}")
                                self.dumper.close_excel_if_open(staged)
                                att.SaveAsFile(staged)
                                rows = self._validate_all_india_stock(staged)
                                self.dumper.close_excel_if_open(dest)
                                shutil.move(staged, dest)
                                self.log(f"Validated & saved All India Stock Report ({len(rows):,} South rows): {dest}", "SUCCESS")
                                self.results["stock_updated"] = True
                                self.results["stock_rows"] = len(rows)
                                return dest
                except Exception as att_ex:
                    self.log(f"Skipped candidate Outlook attachment: {att_ex}", "WARN")
                    continue

            self.log("WARNING: Today's All India Stock email not found. Retaining last loaded stock report.", "WARN")
            self.results["errors"].append("All India Stock mail missing for today (retained previous snapshot).")
            self.results["stock_retained_previous"] = True
            return None
        except Exception as ex:
            self.log(f"Outlook check failed: {ex}. Retaining last loaded stock report.", "ERROR")
            self.results["errors"].append(f"Outlook error: {ex}")
            self.results["stock_retained_previous"] = True
            return None

    # -----------------------------------------------------------------------
    # STEP 2: SAP SALES DUMP & E-WAY BILL DUMP (LOCAL FILE OR LIVE SAP)
    # -----------------------------------------------------------------------
    def fetch_sap_sales_and_ewb(self):
        today_dot = datetime.datetime.now().strftime("%d.%m.%Y")
        sales_path = self.sales_file or os.path.join(DUMPS_DIR, f"sales_{today_dot}.xls")
        eway_path = self.eway_file or os.path.join(DUMPS_DIR, f"ewaydump_{today_dot}.XLSX")

        session = None
        if not (self.sales_file and self.eway_file) and not self.simulate:
            try:
                session = self.dumper.connect_sap_session()
            except Exception as ex:
                self.log(f"SAP session unavailable / auth required (existing data preserved): {ex}", "ERROR")
                self.results["errors"].append(f"SAP auth/session error: {ex}")
                self.results["sap_auth_ok"] = False
                return (sales_path if self.sales_file and os.path.exists(sales_path) else None,
                        eway_path if self.eway_file and os.path.exists(eway_path) else None)
            self.results["sap_auth_ok"] = True

        if self.sales_file:
            if not os.path.exists(sales_path):
                raise FileNotFoundError(f"Sales dump file not found: {sales_path}")
            cnt = self.dumper.validate_sales_export(sales_path)
            self.log(f"Using validated local Sales Dump file: {sales_path} ({cnt:,} South rows)", "SUCCESS")
            self.results["sales_updated"] = True
        elif self.simulate:
            self.log(f"[SIM] Fetching SAP Sales Dump (yotc_in_price, today cumulative) -> {sales_path}")
            self.results["sales_updated"] = True
        else:
            try:
                self.dumper.run_sales_dump_steps(session, sales_path)
                self.results["sales_updated"] = True
            except Exception as ex:
                self.log(f"SAP Sales Dump failed (existing data preserved): {ex}", "ERROR")
                self.results["errors"].append(f"Sales Dump error: {ex}")
                sales_path = None

        if self.eway_file:
            if not os.path.exists(eway_path):
                raise FileNotFoundError(f"EWB dump file not found: {eway_path}")
            cnt = self.dumper.validate_eway_export(eway_path)
            self.log(f"Using validated local EWB Dump file: {eway_path} ({cnt:,} records)", "SUCCESS")
            self.results["ewb_updated"] = True
        elif self.simulate:
            self.log(f"[SIM] Fetching SAP EWB Dump (ZEWAY_TOOL, 1st to today) -> {eway_path}")
            self.results["ewb_updated"] = True
        else:
            try:
                self.dumper.run_eway_dump_steps(session, eway_path)
                self.results["ewb_updated"] = True
            except Exception as ex:
                self.log(f"SAP EWB Dump failed (existing data preserved): {ex}", "ERROR")
                self.results["errors"].append(f"EWB Dump error: {ex}")
                eway_path = None

        return sales_path, eway_path

    # -----------------------------------------------------------------------
    # PARSERS FOR ALL INDIA STOCK, SAP SALES, AND SAP EWB
    # -----------------------------------------------------------------------
    def _parse_all_india_stock(self, filepath):
        """Read All India Stock (.xlsb/.xlsx/.xls) and filter to South depots (Cols A:AH, 34 cols)."""
        rows = []
        ext = os.path.splitext(filepath)[1].lower()
        if ext == ".xlsb":
            import pyxlsb
            with pyxlsb.open_workbook(filepath) as wb:
                sheet_name = wb.sheets[0]
                for s in wb.sheets:
                    if "all" in s.lower() or "stock" in s.lower():
                        sheet_name = s
                        break
                with wb.get_sheet(sheet_name) as sh:
                    for i, r in enumerate(sh.rows()):
                        if i == 0:
                            continue
                        vals = [c.v for c in r[:34]]
                        dc = _norm_code(vals[0] if vals else "")
                        if dc in SOUTH_WH_CODES:
                            rows.append(vals + [None] * (34 - len(vals)))
        elif ext in (".xlsx", ".xlsm"):
            import openpyxl
            wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
            try:
                ws = wb.active
                for i, r in enumerate(ws.iter_rows(values_only=True)):
                    if i == 0:
                        continue
                    vals = list(r[:34])
                    dc = _norm_code(vals[0] if vals else "")
                    if dc in SOUTH_WH_CODES:
                        rows.append(vals + [None] * (34 - len(vals)))
            finally:
                wb.close()
        else:
            # Tab-separated SAP .xls
            rows = self._read_sap_tsv_generic(filepath, filter_codes=SOUTH_WH_CODES, width=34)
        return rows

    def _read_sap_tsv_generic(self, filepath, filter_codes=None, width=None):
        for enc in ("utf-16-le", "utf-8-sig", "utf-8", "cp1252"):
            try:
                with open(filepath, "r", encoding=enc, errors="strict") as f:
                    lines = f.readlines()
                out = []
                for line in lines:
                    parts = [p.strip() for p in line.split("\t")]
                    if filter_codes:
                        if not any(p in filter_codes for p in parts[:3]):
                            continue
                    if width:
                        parts = (parts + [""] * width)[:width]
                    out.append(parts)
                if out:
                    return out
            except Exception:
                continue
        return []

    def _parse_sales_dump(self, filepath):
        """
        Parse SAP YOTC_IN_PRICE export (like sales_21.12.2026.xls) into 15-col rows:
        [DC Code, DC Name, Shipping Point, Sales order No, Inv. No, Posting Date,
         Customer, Customer Name, SKU Code, SKU Desc., Qty(pcs), Invoice Price,
         Canc Bill No, Canc. Doc No., Gross Weight]
        """
        ext = os.path.splitext(filepath)[1].lower()
        parsed = []
        if ext in (".xlsx", ".xlsm"):
            import openpyxl
            wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
            for r in wb.active.iter_rows(values_only=True):
                sp = str(r[0] or "").strip()
                if "-" in sp:
                    dc = sp.split("-")[0].strip()
                    dc_name = sp.split("-", 1)[1].strip()
                else:
                    dc = _norm_code(r[0])
                    dc_name = ""
                if dc not in SOUTH_7_CODES:
                    continue
                parsed.append([
                    dc, dc_name, sp,
                    _norm_code(r[1]), _norm_code(r[2]), _fmt_sap_date(r[3]),
                    _norm_code(r[4]), str(r[5] or "").strip(),
                    _norm_code(r[6]), str(r[7] or "").strip(),
                    _to_num(r[8]), _to_num(r[9]),
                    _norm_code(r[10]), _norm_code(r[11]), _to_num(r[12])
                ])
            return parsed

        for enc in ("utf-16-le", "utf-8-sig", "utf-8", "cp1252"):
            try:
                with open(filepath, "r", encoding=enc, errors="strict") as f:
                    lines = f.readlines()
                for line in lines:
                    parts = [p.strip() for p in line.split("\t")]
                    # Find Shipping Point column (e.g. IN7Z-CHENNAI DEPOT)
                    sp_idx = None
                    for idx in range(min(3, len(parts))):
                        if "-" in parts[idx] and parts[idx].split("-")[0].strip() in SOUTH_7_CODES:
                            sp_idx = idx
                            break
                    if sp_idx is None:
                        continue
                    row = parts[sp_idx:]
                    row = (row + [""] * 14)[:14]
                    sp = row[0]
                    dc, dc_name = sp.split("-", 1)[0].strip(), sp.split("-", 1)[1].strip()
                    parsed.append([
                        dc, dc_name, sp,
                        _norm_code(row[1]), _norm_code(row[2]), _fmt_sap_date(row[3]),
                        _norm_code(row[4]), row[5],
                        _norm_code(row[6]), row[7],
                        _to_num(row[8]), _to_num(row[9]),
                        _norm_code(row[10]), _norm_code(row[11]), _to_num(row[12])
                    ])
                if parsed:
                    return parsed
            except Exception:
                continue
        return parsed

    def _parse_eway_dump(self, filepath):
        """
        Parse SAP ZEWAY_TOOL export (.XLSX from &XXL export OR tab-delimited text)
        and align to EWB Dump sheet Cols A..AA (27 cols) so:
          Col B (idx 1)  = Plant
          Col C (idx 2)  = SAP document No.
          Col D (idx 3)  = Invoice document No. (XLOOKUP key for Sales Base File Col T/U)
          Col L (idx 11) = E-way Bill No
          Col M (idx 12) = EWB Date
        """
        parsed = []
        # 1. Try real Excel .XLSX (from SAP &MB_EXPORT -> &XXL)
        if filepath.lower().endswith((".xlsx", ".xlsm")):
            try:
                import openpyxl
                wb_e = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
                ws_e = wb_e.active
                hdr = None
                for i, r in enumerate(ws_e.iter_rows(values_only=True)):
                    if i == 0:
                        hdr = [str(c or "").strip().lower() for c in r]
                        continue
                    vals = list(r)
                    if not any(vals):
                        continue
                    plant = _norm_code(vals[1] if len(vals) > 1 else "")
                    if plant not in SOUTH_WH_CODES:
                        # Fallback if Plant is in col 0
                        p0 = _norm_code(vals[0] if vals else "")
                        if p0 in SOUTH_WH_CODES:
                            vals = ["false"] + vals
                            plant = p0
                        else:
                            continue
                    row27 = []
                    for c_idx in range(27):
                        v = vals[c_idx] if c_idx < len(vals) else ""
                        if c_idx in (2, 3, 11):
                            v = _norm_code(v)
                        elif c_idx in (12, 14) and isinstance(v, (datetime.datetime, datetime.date)):
                            v = v.strftime("%d.%m.%Y")
                        row27.append(v if v is not None else "")
                    parsed.append(row27)
                if parsed:
                    return parsed
            except Exception:
                pass

        last_plant = ""
        for enc in ("utf-8-sig", "utf-16-le", "utf-8", "cp1252"):
            try:
                with open(filepath, "r", encoding=enc, errors="strict") as f:
                    lines = f.readlines()
                for line in lines:
                    if "\t" not in line:
                        continue
                    tokens = [p.strip() for p in line.split("\t") if p.strip()]
                    if not tokens or tokens[0] in ("Select", "Plant") or "Dynamic List Display" in line:
                        continue
                    # Detect if Plant is first token or suppressed (starts with SAP doc 10-digit)
                    if tokens[0] in SOUTH_WH_CODES or (len(tokens[0]) == 4 and tokens[0].startswith("IN")):
                        plant = tokens[0]
                        last_plant = plant
                        rest = tokens[1:]
                    elif tokens[0].isdigit() and len(tokens[0]) >= 9 and last_plant:
                        plant = last_plant
                        rest = tokens
                    else:
                        continue

                    if plant not in SOUTH_WH_CODES or len(rest) < 10:
                        continue

                    # rest: [SAP_doc, Inv_doc, DocType, IRN, FromStateCode, FromState, ToStateCode, ToState, EWB_No, EWB_Date, EWB_Time, ValidUpto, ...]
                    sap_doc = _norm_code(rest[0])
                    inv_doc = _norm_code(rest[1])
                    doc_type = rest[2]
                    irn = rest[3]
                    from_sc, from_st = rest[4], rest[5]
                    to_sc, to_st = rest[6], rest[7]
                    ewb_no = _norm_code(rest[8])
                    ewb_date = _fmt_sap_date(rest[9])
                    ewb_time = rest[10] if len(rest) > 10 else ""
                    valid_upto = _fmt_sap_date(rest[11]) if len(rest) > 11 else ""

                    row27 = [
                        "false", plant, sap_doc, inv_doc, "", doc_type, irn,
                        from_sc, from_st, to_sc, to_st,
                        ewb_no, ewb_date, ewb_time, valid_upto
                    ] + [""] * 12
                    parsed.append(row27[:27])
                if parsed:
                    return parsed
            except Exception:
                continue
        return parsed

    # -----------------------------------------------------------------------
    # MASTER VALIDATION (RD Master & Material Master) + M12 AUTO-RESOLUTION
    # -----------------------------------------------------------------------
    def check_masters(self, wb, stock_rows, sales_rows):
        ws_rd = wb.Worksheets("RD Master")
        rd_last = ws_rd.Cells(ws_rd.Rows.Count, 1).End(-4162).Row
        rd_vals = ws_rd.Range(f"A2:A{rd_last}").Value if rd_last >= 2 else ()
        known_rds = set()
        if isinstance(rd_vals, tuple):
            for row in rd_vals:
                code = _norm_code(row[0] if isinstance(row, tuple) else row)
                if code:
                    known_rds.add(code)

        ws_mm = wb.Worksheets("Material Master")
        mm_last = ws_mm.Cells(ws_mm.Rows.Count, 1).End(-4162).Row
        mm_vals = ws_mm.Range(f"A2:A{mm_last}").Value if mm_last >= 2 else ()
        known_skus = set()
        if isinstance(mm_vals, tuple):
            for row in mm_vals:
                code = _norm_code(row[0] if isinstance(row, tuple) else row)
                if code:
                    known_skus.add(code)

        missing_rds = {}
        missing_skus = {}
        for r in (sales_rows or []):
            cust_code, cust_name = _norm_code(r[6]), str(r[7] or "").strip()
            sku_code, sku_desc = _norm_code(r[8]), str(r[9] or "").strip()
            if cust_code and cust_code not in known_rds:
                missing_rds[cust_code] = cust_name
            if sku_code and sku_code not in known_skus:
                missing_skus[sku_code] = sku_desc

        # Note: WH Stock Position SKUs missing from 'Material Master' are auto-resolved
        # by resolve_missing_skus_in_material_master() using the M12 REF/DRY rule
        # (Local Category contains 'base' or 'mass' -> REF, else DRY).
        self.results["missing_rds_count"] = len(missing_rds)
        self.results["missing_skus_count"] = len(missing_skus)

        if missing_rds or missing_skus:
            self.log(f"MASTER ALERT: {len(missing_rds)} new RDs, {len(missing_skus)} new Sales SKUs missing from Masters!", "WARN")
            if not self.no_dialog:
                show_master_alert_dialog(missing_rds, missing_skus)
        else:
            self.log("Master Check PASSED: All Sales RDs and Products exist in RD Master & Material Master.", "SUCCESS")

    def resolve_missing_skus_in_material_master(self, wb, xl, ws_wsp, end_row):
        """
        M12 logic adapted for 'Material Master':
        Scans 'WH Stock Position' Col AI ('AC / NON AC') for #N/A or blank rows.
        If missing -> classifies Local Category (Col F):
          - contains 'base' or 'mass' (base choc / mass choc) -> 'REF'
          - otherwise -> 'DRY'
        Updates existing blank-type rows or appends new SKU rows in 'Material Master'
        (Cols A: Material/SKU code, B: SKU Des, D: Link Code, G: Category, K: SKU type),
        then recalculates so 'WH Stock Position'!AI refreshes cleanly.
        """
        if end_row < 2:
            return []

        xl.Calculate()
        ai_values = _as_col_2d(ws_wsp.Range(f"AI2:AI{end_row}").Value)
        depots = _as_col_2d(ws_wsp.Range(f"A2:A{end_row}").Value)
        mat_ids = _as_col_2d(ws_wsp.Range(f"D2:D{end_row}").Value)
        local_cats = _as_col_2d(ws_wsp.Range(f"F2:F{end_row}").Value)
        mat_names = _as_col_2d(ws_wsp.Range(f"G2:G{end_row}").Value)
        link_nos = _as_col_2d(ws_wsp.Range(f"I2:I{end_row}").Value)
        stocks_cse = _as_col_2d(ws_wsp.Range(f"W2:W{end_row}").Value)
        amounts_tot = _as_col_2d(ws_wsp.Range(f"AH2:AH{end_row}").Value)

        missing_skus = {}
        total_na_initial = 0
        row_count = end_row - 1
        for idx in range(row_count):
            ai_val = ai_values[idx][0]
            if not _is_excel_err_or_blank(ai_val):
                continue
            total_na_initial += 1
            raw_mat = mat_ids[idx][0]
            mat_key = _norm_code(raw_mat)
            if not mat_key or mat_key in missing_skus:
                continue
            cat_raw = str(local_cats[idx][0] or "").strip()
            ac_type = classify_ref_dry(cat_raw)
            link_key = _norm_code(link_nos[idx][0])
            missing_skus[mat_key] = {
                "material_id": int(mat_key) if mat_key.isdigit() else mat_key,
                "ac_type": ac_type,
                "local_category": cat_raw,
                "material_description": str(mat_names[idx][0] or "").strip(),
                "link_no": (int(link_key) if link_key.isdigit() else link_key) if link_key else None,
                "depot": _norm_code(depots[idx][0]),
                "row": idx + 2,
            }

        resolved_list = []
        if not missing_skus:
            self.log("No #N/A / blank values found in 'WH Stock Position' Col AI. 'Material Master' is up-to-date.", "SUCCESS")
        else:
            self.log(f"Detected {total_na_initial} #N/A/blank row(s) in Col AI ({len(missing_skus)} unique SKU(s)). Auto-resolving (base/mass -> REF, others -> DRY)...", "WARN")
            ws_mm = wb.Worksheets("Material Master")
            mm_last_a = ws_mm.Cells(ws_mm.Rows.Count, 1).End(-4162).Row
            mm_last_k = ws_mm.Cells(ws_mm.Rows.Count, 11).End(-4162).Row
            existing_mm_row = {}
            if mm_last_a >= 2:
                mm_codes = _as_col_2d(ws_mm.Range(f"A2:A{mm_last_a}").Value)
                for offset, rv in enumerate(mm_codes):
                    mk = _norm_code(rv[0])
                    if mk and mk not in existing_mm_row:
                        existing_mm_row[mk] = 2 + offset

            next_mm_row = max(mm_last_a, mm_last_k, 2) + 1
            for mat_key, item in sorted(missing_skus.items()):
                ac_t = item["ac_type"]
                cat_desc = item["local_category"] or "Unknown"
                if mat_key in existing_mm_row:
                    target_r = existing_mm_row[mat_key]
                    ws_mm.Cells(target_r, 11).Value = ac_t
                    action = "updated"
                else:
                    target_r = next_mm_row
                    next_mm_row += 1
                    ws_mm.Cells(target_r, 1).Value = item["material_id"]
                    if item["material_description"]:
                        ws_mm.Cells(target_r, 2).Value = item["material_description"]
                    if item["link_no"] is not None:
                        ws_mm.Cells(target_r, 4).Value = item["link_no"]
                    if item["local_category"]:
                        ws_mm.Cells(target_r, 7).Value = item["local_category"]
                    ws_mm.Cells(target_r, 11).Value = ac_t
                    action = "appended"
                self.log(f"  + {action.title()} 'Material Master' Row {target_r}: Mat {item['material_id']} -> {ac_t} (Category: '{cat_desc}')", "SUCCESS")
                resolved_list.append({
                    "material_id": item["material_id"],
                    "ac_type": ac_t,
                    "category": cat_desc,
                    "description": item["material_description"],
                    "action": action,
                    "row": target_r,
                })

            xl.Calculate()
            ai_values = _as_col_2d(ws_wsp.Range(f"AI2:AI{end_row}").Value)

        cat_counts = {}
        final_na_with_val = 0
        for idx in range(row_count):
            v = ai_values[idx][0]
            if _is_excel_err_or_blank(v):
                cat_counts["#N/A"] = cat_counts.get("#N/A", 0) + 1
                if _to_num(stocks_cse[idx][0]) != 0.0 or _to_num(amounts_tot[idx][0]) != 0.0:
                    final_na_with_val += 1
            else:
                key = _norm_ac_type(v)
                cat_counts[key] = cat_counts.get(key, 0) + 1

        self.results["auto_resolved_skus"] = resolved_list
        self.results["wsp_category_breakdown"] = cat_counts
        self.results["remaining_na_with_value"] = final_na_with_val
        self.log(f"WH Stock Position AI breakdown: {cat_counts} | auto-resolved={len(resolved_list)} | remaining #N/A w/ value={final_na_with_val}", "SUCCESS" if final_na_with_val == 0 else "WARN")
        return resolved_list

    def _update_yotc_new_sku_baseline(self, stock_rows):
        """
        Non-blocking M12 baseline tracker (.yotc_material_baseline.json):
        Compares today's 9-South-Depot Material IDs against the previous day's snapshot
        and logs any brand-new SKU codes introduced today.
        """
        if not stock_rows:
            return
        baseline_path = os.path.join(BASE_DIR, YOTC_BASELINE_FILENAME)
        today_str = datetime.date.today().isoformat()
        today_mats = {}
        for r in stock_rows:
            dep = _norm_code(r[0])
            if dep not in SOUTH_WH_CODES:
                continue
            mat_k = _norm_code(r[3])
            if not mat_k:
                continue
            if mat_k not in today_mats:
                today_mats[mat_k] = {
                    "material_id": mat_k,
                    "description": str(r[6] or "").strip(),
                    "local_category": str(r[5] or "").strip(),
                    "suggested_type": classify_ref_dry(r[5]),
                    "depots": [dep],
                }
            elif dep not in today_mats[mat_k]["depots"]:
                today_mats[mat_k]["depots"].append(dep)

        prev = {}
        if os.path.exists(baseline_path):
            try:
                with open(baseline_path, "r", encoding="utf-8") as bf:
                    prev = json.load(bf)
            except Exception:
                prev = {}

        if prev.get("latest_date") == today_str:
            prev_date = prev.get("prev_date")
            prev_mats = prev.get("prev_materials")
        else:
            prev_date = prev.get("latest_date")
            prev_mats = prev.get("latest_materials")

        try:
            with open(baseline_path, "w", encoding="utf-8") as bf:
                json.dump({
                    "prev_date": prev_date,
                    "prev_materials": prev_mats,
                    "latest_date": today_str,
                    "latest_materials": today_mats,
                }, bf, indent=2)
        except Exception as ex:
            self.log(f"Note saving YOTC material baseline: {ex}", "WARN")

        if isinstance(prev_mats, dict):
            new_keys = sorted(set(today_mats.keys()) - set(prev_mats.keys()))
            self.results["yotc_new_sku_count"] = len(new_keys)
            if new_keys:
                self.log(f"YOTC New SKU Alert vs {prev_date}: {len(new_keys)} new Material ID(s): {new_keys[:10]}", "WARN")
            else:
                self.log(f"YOTC New SKU Check vs {prev_date}: 0 new Material IDs ({len(today_mats)} South SKUs).", "INFO")
        else:
            self.results["yotc_new_sku_count"] = 0
            self.log(f"Created YOTC material baseline for {today_str} ({len(today_mats)} South SKUs).", "INFO")

    # -----------------------------------------------------------------------
    # STEP 3: UPDATE Dispatch working tracker_South.xlsb VIA EXCEL COM
    # -----------------------------------------------------------------------
    def update_tracker_workbook(self, stock_path, sales_path, eway_path):
        if self.simulate:
            if self.schedule == "morning":
                self.log("[SIM] Morning: Would update WH Stock Position (South Depots), Pallet Working (SIT=0), SIT (>0), and refresh Pivots -> WH Summary.")
                self.results["warehouse_refreshed"] = True
            else:
                self.log(f"[SIM] {self.schedule.title()}: Retaining Morning Stock, Pallet Working, SIT, and WH Summary unchanged.")
            self.log("[SIM] Replacing 'Sales Dump' (C:O + A:B formulas), appending unique new rows to 'Sales Base File' (B:O, preserving existing P:Y & EWB formulas), replacing 'EWB Dump', and recalculating lookups.")
            return

        if not os.path.exists(TRACKER_XLSB):
            raise FileNotFoundError(f"Master tracker not found: {TRACKER_XLSB}")

        stock_rows = self._parse_all_india_stock(stock_path) if (self.schedule == "morning" and stock_path and os.path.exists(stock_path)) else []
        sales_rows = self._parse_sales_dump(sales_path) if (sales_path and os.path.exists(sales_path)) else []
        eway_rows = self._parse_eway_dump(eway_path) if (eway_path and os.path.exists(eway_path)) else []

        import shutil
        import glob
        backup_dir = os.path.join(BASE_DIR, "backups")
        os.makedirs(backup_dir, exist_ok=True)
        ts_bk = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        bk_path = os.path.join(backup_dir, f"Dispatch working tracker_South_{ts_bk}.xlsb")
        shutil.copy2(TRACKER_XLSB, bk_path)
        old_bks = sorted(glob.glob(os.path.join(backup_dir, "Dispatch working tracker_South_*.xlsb")))
        for ob in old_bks[:-10]:
            try:
                os.remove(ob)
            except Exception:
                pass
        self.log(f"Created workbook backup: {os.path.basename(bk_path)}", "INFO")

        self.dumper.close_excel_if_open(TRACKER_XLSB)

        import time
        import tempfile
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()

        # Remove Windows Mark-of-the-Web (Zone.Identifier) if downloaded from GitHub ZIP
        for target_f in (TRACKER_XLSB,):
            try:
                ads = target_f + ":Zone.Identifier"
                if os.path.exists(ads):
                    os.remove(ads)
            except Exception:
                pass

        # Work on a LOCAL temp copy OUTSIDE OneDrive so OneDrive sync / AutoSave / Protected View
        # can NEVER block Excel COM from opening Dispatch working tracker_South.xlsb!
        work_dir = os.path.join(tempfile.gettempdir(), "mdlz_tracker_work")
        os.makedirs(work_dir, exist_ok=True)
        work_xlsb = os.path.join(work_dir, os.path.basename(TRACKER_XLSB))
        self.dumper.close_excel_if_open(TRACKER_XLSB)
        self.dumper.close_excel_if_open(work_xlsb)
        shutil.copy2(TRACKER_XLSB, work_xlsb)
        try:
            ads = work_xlsb + ":Zone.Identifier"
            if os.path.exists(ads):
                os.remove(ads)
        except Exception:
            pass
        self.log(f"Working on local temp copy (bypassing OneDrive lock): {work_xlsb}", "INFO")

        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.AutomationSecurity = 3  # msoAutomationSecurityForceDisable (no macro popup blocking COM)
        wb = None
        saved_ok = False

        try:
            last_open_err = None
            for attempt in range(3):
                try:
                    wb = xl.Workbooks.Open(os.path.abspath(work_xlsb), UpdateLinks=0, ReadOnly=False)
                    break
                except Exception as ex:
                    last_open_err = ex
                    self.log(f"Local temp workbook open attempt {attempt + 1}/3: {ex}", "WARN")
                    time.sleep(2.0)
            if wb is None:
                raise last_open_err

            # 0. Check Masters first and alert mentor via Dialog Box if new RD / Product appears
            self.check_masters(wb, stock_rows, sales_rows)

            # 1. Morning Stock -> WH Stock Position (A:AH) + AI formula + AutoFilter + M12 SKU resolution
            if stock_rows:
                ws_wsp = wb.Worksheets("WH Stock Position")
                last_r = ws_wsp.Cells(ws_wsp.Rows.Count, 1).End(-4162).Row
                wsp_end = 1 + len(stock_rows)
                if last_r > wsp_end:
                    ws_wsp.Range(f"A{wsp_end + 1}:AI{last_r}").ClearContents()
                elif last_r > 1:
                    ws_wsp.Range(f"A2:AI{last_r}").ClearContents()
                ws_wsp.Range(ws_wsp.Cells(2, 1), ws_wsp.Cells(wsp_end, 34)).Value = stock_rows
                # Fill Col AI formula (=VLOOKUP(D2,'Material Master'!A:K,11,0))
                ws_wsp.Range(f"AI2:AI{wsp_end}").Formula = "=VLOOKUP(D2,'Material Master'!A:K,11,0)"
                try:
                    ws_wsp.AutoFilterMode = False
                    ws_wsp.Range(f"A1:AI{wsp_end}").AutoFilter()
                except Exception:
                    pass
                self.log(f"Updated WH Stock Position with {len(stock_rows):,} South depot rows (A2:AH{wsp_end}).", "SUCCESS")
                self._update_yotc_new_sku_baseline(stock_rows)
                self.resolve_missing_skus_in_material_master(wb, xl, ws_wsp, wsp_end)
            elif self.refresh_wh_from_sheet:
                ws_wsp = wb.Worksheets("WH Stock Position")
                wsp_end = ws_wsp.Cells(ws_wsp.Rows.Count, 1).End(-4162).Row
                if wsp_end >= 2:
                    self.log(f"Rebuilding WH Utilization from existing 'WH Stock Position' ({wsp_end - 1:,} rows)...", "INFO")
                    self.resolve_missing_skus_in_material_master(wb, xl, ws_wsp, wsp_end)

            # 2. Sales Dump (Replace Latest) + Sales Base File (Append Unique New Rows, Preserve P:Y & EWB Formulas)
            if sales_rows:
                def _base_tx_key(inv_no, sku_code, so_no):
                    return (_norm_code(inv_no), _norm_code(sku_code), _norm_code(so_no))

                # Assign deterministic occurrence index per (Inv. No, SKU Code, Sales order No)
                # so SAP batch-split lines on the same invoice+SKU are all preserved without loss,
                # while cumulative 10 AM -> 3 PM -> 6 PM dumps never create duplicate rows.
                incoming_occ = {}
                clean_sales = []
                skipped_invalid = 0
                for r in sales_rows:
                    bk = _base_tx_key(r[4], r[8], r[3])
                    if not bk[0] or not bk[1]:
                        skipped_invalid += 1
                        continue
                    occ = incoming_occ.get(bk, 0)
                    incoming_occ[bk] = occ + 1
                    clean_sales.append((bk + (occ,), r))
                if not clean_sales:
                    raise RuntimeError("Sales Dump contained zero valid transaction rows (missing Inv. No / SKU Code).")
                if skipped_invalid:
                    self.log(f"Skipped {skipped_invalid} incomplete sales row(s) missing Inv. No or SKU Code.", "WARN")

                dump_dates = {r[5] for _, r in clean_sales}

                # 2A. Sales Dump (Temporary): clear previous data, paste latest dump in C:O, preserve A & B formulas
                ws_sd = wb.Worksheets("Sales Dump")
                sd_last = ws_sd.Cells(ws_sd.Rows.Count, 3).End(-4162).Row
                if sd_last > 1:
                    ws_sd.Range(f"A2:O{sd_last}").ClearContents()
                sd_co = [r[2:15] for _, r in clean_sales]
                ws_sd.Range(ws_sd.Cells(2, 3), ws_sd.Cells(1 + len(sd_co), 15)).Value = sd_co
                ws_sd.Range(f"A2:A{1 + len(sd_co)}").Formula = "=MID(C2,1,4)"
                ws_sd.Range(f"B2:B{1 + len(sd_co)}").Formula = "=VLOOKUP(A2,'RD Master'!G:H,2,0)"

                # 2B. Sales Base File (Permanent Historical Master): append unique new rows in B:O;
                #     update matching existing rows in B:O only (NEVER clear history or overwrite P:Y / EWB formulas)
                ws_sbf = wb.Worksheets("Sales Base File")
                sbf_last = ws_sbf.Cells(ws_sbf.Rows.Count, 5).End(-4162).Row

                if self.replace_sales_base and sbf_last >= 8:
                    ws_sbf.Range(f"B8:Y{sbf_last}").ClearContents()
                    sbf_last = 7

                sbf_idx, sbf_occ = {}, {}
                if sbf_last >= 8:
                    sbf_vals = ws_sbf.Range(f"B8:O{sbf_last}").Value or ()
                    for offset, row_v in enumerate(sbf_vals):
                        bk = _base_tx_key(row_v[3], row_v[7], row_v[2])
                        if bk[0] and bk[1]:
                            occ = sbf_occ.get(bk, 0)
                            sbf_occ[bk] = occ + 1
                            sbf_idx[bk + (occ,)] = 8 + offset

                sbf_upd, sbf_ins = 0, []
                for k, r in clean_sales:
                    sbf_row = [r[0], r[1], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11], r[12], r[13], r[14]]
                    if k in sbf_idx:
                        row_num = sbf_idx[k]
                        ws_sbf.Range(ws_sbf.Cells(row_num, 2), ws_sbf.Cells(row_num, 15)).Value = [sbf_row]
                        sbf_upd += 1
                    else:
                        sbf_ins.append(sbf_row)

                if sbf_ins:
                    insert_start = max(8, sbf_last + 1)
                    end_r = insert_start + len(sbf_ins) - 1
                    ws_sbf.Range(ws_sbf.Cells(insert_start, 2), ws_sbf.Cells(end_r, 15)).Value = sbf_ins

                    # Fill down existing formulas verbatim from the last historical row (Cols P:Y & any extra formula cols)
                    # so all existing P:Y formulas and both E-way Bill lookup columns remain 100% intact.
                    if insert_start > 8:
                        src_r = insert_start - 1
                        last_hdr_col = max(25, ws_sbf.Cells(7, ws_sbf.Columns.Count).End(-4159).Column)
                        ws_sbf.Range(ws_sbf.Cells(src_r, 16), ws_sbf.Cells(end_r, last_hdr_col)).FillDown()
                    else:
                        ws_sbf.Range(f"P{insert_start}:P{end_r}").Formula = f'=K{insert_start}/IFERROR((XLOOKUP(I{insert_start},\'Material Master\'!$Q:$Q,\'Material Master\'!$AF:$AF)),"")'
                        ws_sbf.Range(f"Q{insert_start}:Q{end_r}").Formula = f"=L{insert_start}"
                        ws_sbf.Range(f"R{insert_start}:R{end_r}").Formula = f"=XLOOKUP(G{insert_start},'RD Master'!A:A,'RD Master'!L:L)"
                        ws_sbf.Range(f"S{insert_start}:S{end_r}").Formula = f"=XLOOKUP(I{insert_start},'Material Master'!A:A,'Material Master'!G:G)"
                        ws_sbf.Range(f"T{insert_start}:T{end_r}").Formula = f"=XLOOKUP(I{insert_start},'Material Master'!A:A,'Material Master'!H:H)"
                        ws_sbf.Range(f"U{insert_start}:U{end_r}").Formula = f"=VLOOKUP(G{insert_start},'RD Master'!A:M,13,0)"
                        ws_sbf.Range(f"V{insert_start}:V{end_r}").Formula = f"=VLOOKUP(G{insert_start},'RD Master'!A:E,5,0)"
                        ws_sbf.Range(f"W{insert_start}:W{end_r}").Formula = f"=XLOOKUP($E{insert_start},'EWB Dump'!$D:$D,'EWB Dump'!$L:$L)"
                        ws_sbf.Range(f"X{insert_start}:X{end_r}").Formula = f"=XLOOKUP($E{insert_start},'EWB Dump'!$D:$D,'EWB Dump'!$M:$M)"
                        ws_sbf.Range(f"Y{insert_start}:Y{end_r}").Formula = f'=IFERROR(IF(OR(AND(M{insert_start}<>"",ISNUMBER(--M{insert_start})),AND(N{insert_start}<>"",ISNUMBER(--N{insert_start}))),"Canceled",IF(OR(W{insert_start}="",W{insert_start}=0,X{insert_start}="",X{insert_start}=0),"Pending","Dispatched")),"Pending")'

                self.results["sales_inserted"] = len(sbf_ins)
                self.results["sales_updated"] = sbf_upd
                self.log(f"Sales Dump replaced ({len(clean_sales)}) | Sales Base File: {len(sbf_ins)} appended, {sbf_upd} updated (dates={sorted(dump_dates)}, existing P:Y & EWB formulas preserved).", "SUCCESS")

            # 3. EWB Dump (Cols A:AA) — Replace latest (1st of month -> today); preserve Sales Base File lookup formulas
            if eway_rows:
                ws_ewb = wb.Worksheets("EWB Dump")
                ewb_last = ws_ewb.Cells(ws_ewb.Rows.Count, 2).End(-4162).Row
                if ewb_last > 1:
                    ws_ewb.Range(f"A2:AA{ewb_last}").ClearContents()
                ws_ewb.Range(ws_ewb.Cells(2, 1), ws_ewb.Cells(1 + len(eway_rows), 27)).Value = eway_rows

                # Only update 'EWB History' if the user already has that sheet; never alter existing Sales Base File formulas
                if "EWB History" in [s.Name for s in wb.Worksheets]:
                    ws_hist = wb.Worksheets("EWB History")
                    ewb_dedup = {}
                    for er in eway_rows:
                        inv_k = _norm_code(er[3])
                        if inv_k:
                            ewb_dedup[inv_k] = er
                    hist_last = ws_hist.Cells(ws_hist.Rows.Count, 4).End(-4162).Row
                    hist_idx = {}
                    if hist_last >= 2:
                        hist_vals = ws_hist.Range(f"D2:D{hist_last}").Value or ()
                        for offset, hv in enumerate(hist_vals):
                            inv_k = _norm_code(hv[0] if isinstance(hv, (tuple, list)) else hv)
                            if inv_k and inv_k not in hist_idx:
                                hist_idx[inv_k] = 2 + offset
                    hist_upd, hist_ins = 0, []
                    for inv_k, er in ewb_dedup.items():
                        if inv_k in hist_idx:
                            rn = hist_idx[inv_k]
                            ws_hist.Range(ws_hist.Cells(rn, 1), ws_hist.Cells(rn, 27)).Value = [er]
                            hist_upd += 1
                        else:
                            hist_ins.append(er)
                    if hist_ins:
                        h_start = max(2, hist_last + 1)
                        ws_hist.Range(ws_hist.Cells(h_start, 1), ws_hist.Cells(h_start + len(hist_ins) - 1, 27)).Value = hist_ins
                    self.results["ewb_history_inserted"] = len(hist_ins)
                    self.results["ewb_history_updated"] = hist_upd

                self.log(f"Replaced EWB Dump with {len(eway_rows)} records (existing Sales Base File EWB formulas preserved).", "SUCCESS")

            # 4. Refresh Warehouse Utilization (Morning with new stock OR --refresh-wh-from-sheet)
            #    Uses M12 direct-accumulation logic (no truck arrival / detention steps).
            if (self.schedule == "morning" and stock_rows) or self.refresh_wh_from_sheet:
                ws_wsp = wb.Worksheets("WH Stock Position")
                wsp_end = ws_wsp.Cells(ws_wsp.Rows.Count, 1).End(-4162).Row
                self._sync_pallet_sit_and_wh_summary(wb, xl, ws_wsp, wsp_end)
                xl.Calculate()
                self.results["warehouse_refreshed"] = True
                self.log("Morning Pallet Working (SIT KG=0), SIT (CSE=0) & WH Summary refreshed (M12 logic).", "SUCCESS")
            else:
                xl.Calculate()

            wb.Save()
            saved_ok = True
            self.log("Saved local working copy cleanly.", "SUCCESS")
        finally:
            if wb is not None:
                try:
                    wb.Close(SaveChanges=False)
                except Exception:
                    pass
            try:
                xl.Quit()
            except Exception:
                pass

        # Atomically copy the updated local working copy back to TRACKER_XLSB
        if saved_ok:
            last_copy_err = None
            for attempt in range(5):
                self.dumper.close_excel_if_open(TRACKER_XLSB)
                try:
                    shutil.copy2(work_xlsb, TRACKER_XLSB)
                    self.log("Updated Dispatch working tracker_South.xlsb cleanly (OneDrive-safe).", "SUCCESS")
                    last_copy_err = None
                    break
                except PermissionError as pe:
                    last_copy_err = pe
                    self.log(f"Target workbook busy during copy-back ({attempt + 1}/5), retrying...", "WARN")
                    time.sleep(2.0)
            if last_copy_err is not None:
                fallback_out = os.path.join(BASE_DIR, f"Dispatch working tracker_South_UPDATED_{ts_bk}.xlsb")
                shutil.copy2(work_xlsb, fallback_out)
                self.log(f"Target workbook was still open in Excel! Saved updated file to: {os.path.basename(fallback_out)}", "WARN")
                raise RuntimeError(f"Close Dispatch working tracker_South.xlsb in Excel and re-run. Updated copy saved as {os.path.basename(fallback_out)}.") from last_copy_err

    def _sync_pallet_sit_and_wh_summary(self, wb, xl, ws_wsp, end_row):
        """
        Ported directly from the M12 WH Utilization script (excluding truck arrival/detention):
          1. Pallet Working (Cols L:V): filter 'WH Stock Position' where SIT in KG (Col M) == 0
             and (Total stock in CSE (W) > 0 or Total stock in KG (AA) > 0), grouped by unique
             (Depot, Depot Desc, Mat ID, Desc, Link No, AC/NON AC) WITHOUT Batch.
             Applies Storage (T), Best Fit (U: Rack for R or B), Pallet Required (V: ROUNDUP((S/U)*105%,0)).
          2. SIT (Cols A:K): filter 'WH Stock Position' where Total stock in CSE (Col W) == 0
             and (SIT in CSE (L) > 0 or SIT in KG (M) > 0), grouped WITHOUT Batch.
             Applies Storage (I), Best Fit (J: Rack for R or B), Pallet Required (K: ROUNDUP((H/J)*105%,0)).
          3. WH Summary (Rows 4..12 for 9 South DCs, Row 13 Totals / =SUM/9 Avg %):
             Writes directly by DC Code (so stale PivotTable caches can never cause #N/A or 0%):
               - D:F  Pallet Position (enforces IN88=2500/0, IN5S=4000/0)
               - G:I  Req Pallet - Current Inventory (from Pallet Working)
               - J:L  Req Pallet - For SIT Stocks (from SIT)
               - M:O  Current Inventory (In Tons) = Total stock in KG (AA) / 1000
               - P:R  Current Inventory (In Case) = Total stock in CSE (W)
               - S:U  SIT Inventory (In Tons)     = SIT in KG (M) / 1000
               - V:X  Current Utilization %       = IFERROR(G/D,0), IFERROR(H/E,0), IFERROR(I/F,0)
               - Y:AA SIT Utilization %           = IFERROR(J/D,0), IFERROR(K/E,0), IFERROR(L/F,0)
               - AB:AD Current + SIT Util %       = V+Y, W+Z, X+AA
               - Row 13: SUM(4:12) for D:U, SUM(4:12)/9 for V:AD
        """
        if end_row < 2:
            self.log("WH Stock Position has no data rows; leaving Pallet Working, SIT & WH Summary untouched.", "WARN")
            return

        wsp_data = ws_wsp.Range(f"A2:AI{end_row}").Value
        if not isinstance(wsp_data, tuple):
            wsp_data = (wsp_data,)

        pw_grp = {}
        sit_grp = {}
        depot_summary = {
            d: {
                "cse": {"REF": 0.0, "DRY": 0.0},
                "sit_kg": {"REF": 0.0, "DRY": 0.0},
                "tot_kg": {"REF": 0.0, "DRY": 0.0},
            }
            for d in TARGET_DEPOTS_9
        }

        for row in wsp_data:
            dep_code = _norm_code(row[0]).upper()
            if dep_code not in depot_summary:
                continue
            dep_desc = str(row[1] or "").strip()
            mat_str = _norm_code(row[3])
            mat_val = int(mat_str) if mat_str.isdigit() else mat_str
            mat_desc = str(row[6] or "").strip()
            link_str = _norm_code(row[8])
            link_val = int(link_str) if link_str.isdigit() else link_str
            ac_cat = _norm_ac_type(row[34])

            sit_cse = _to_num(row[11])   # Col L
            sit_kg = _to_num(row[12])    # Col M
            tot_cse = _to_num(row[22])   # Col W
            tot_kg = _to_num(row[26])    # Col AA

            # Accumulate WH Summary metrics across all rows for this DC
            depot_summary[dep_code]["cse"][ac_cat] += tot_cse
            depot_summary[dep_code]["sit_kg"][ac_cat] += sit_kg
            depot_summary[dep_code]["tot_kg"][ac_cat] += tot_kg

            grp_key = (dep_code, dep_desc, mat_str, mat_desc, link_str, ac_cat)

            # M12 Pallet Working rule: SIT in KG == 0 AND (Total CSE > 0 OR Total KG > 0)
            if sit_kg == 0.0 and (tot_cse > 0.0 or tot_kg > 0.0):
                if grp_key not in pw_grp:
                    pw_grp[grp_key] = [dep_code, dep_desc, mat_val, mat_desc, link_val, ac_cat, 0.0, 0.0]
                pw_grp[grp_key][6] += tot_kg
                pw_grp[grp_key][7] += tot_cse

            # M12 SIT rule: Total stock in CSE == 0 AND (SIT CSE > 0 OR SIT KG > 0)
            if tot_cse == 0.0 and (sit_cse > 0.0 or sit_kg > 0.0):
                if grp_key not in sit_grp:
                    sit_grp[grp_key] = [dep_code, dep_desc, mat_val, mat_desc, link_val, ac_cat, 0.0, 0.0]
                sit_grp[grp_key][6] += sit_kg
                sit_grp[grp_key][7] += sit_cse

        pw_rows = list(pw_grp.values())
        sit_rows = list(sit_grp.values())

        # --- 1. Write & Calculate 'Pallet Working' (Cols L:V, rows 2+) ---
        ws_pw = wb.Worksheets("Pallet Working")
        old_pw_last = ws_pw.Cells(ws_pw.Rows.Count, 12).End(-4162).Row
        pw_end_row = 1 + len(pw_rows)
        if old_pw_last > pw_end_row and old_pw_last >= 2:
            ws_pw.Range(f"L{max(2, pw_end_row + 1)}:V{old_pw_last}").ClearContents()
        elif old_pw_last >= 2 and not pw_rows:
            ws_pw.Range(f"L2:V{old_pw_last}").ClearContents()

        cur_pallet_accum = {d: {"REF": 0.0, "DRY": 0.0} for d in TARGET_DEPOTS_9}
        if pw_rows:
            ws_pw.Range(f"L2:S{pw_end_row}").Value = pw_rows
            ws_pw.Range(f"T2:T{pw_end_row}").Formula = "=VLOOKUP(CONCATENATE(L2,Q2),AH:AI,2,0)"
            ws_pw.Range(f"U2:U{pw_end_row}").Formula = '=IFERROR(IF($T2="R",VLOOKUP(N2,$Z:$AB,3,0),IF($T2="B",VLOOKUP(N2,$Z:$AB,3,0),0)),0)'
            ws_pw.Range(f"V2:V{pw_end_row}").Formula = "=IFERROR(ROUNDUP((S2/U2)*105%,0),0)"
            xl.Calculate()

            pw_pal_vals = _as_col_2d(ws_pw.Range(f"V2:V{pw_end_row}").Value)
            pw_dep_vals = _as_col_2d(ws_pw.Range(f"L2:L{pw_end_row}").Value)
            pw_ac_vals = _as_col_2d(ws_pw.Range(f"Q2:Q{pw_end_row}").Value)
            for idx in range(len(pw_rows)):
                dc = _norm_code(pw_dep_vals[idx][0]).upper()
                if dc not in cur_pallet_accum:
                    continue
                cat = _norm_ac_type(pw_ac_vals[idx][0])
                p_raw = pw_pal_vals[idx][0]
                p_val = 0.0 if _is_excel_err_or_blank(p_raw) else max(0.0, _to_num(p_raw))
                cur_pallet_accum[dc][cat] += p_val
        self.results["pallet_rows"] = len(pw_rows)

        # --- 2. Write & Calculate 'SIT' (Cols A:K, rows 3+) ---
        ws_sit = wb.Worksheets("SIT")
        old_sit_last = ws_sit.Cells(ws_sit.Rows.Count, 1).End(-4162).Row
        sit_end_row = 2 + len(sit_rows)
        if old_sit_last > sit_end_row and old_sit_last >= 3:
            ws_sit.Range(f"A{max(3, sit_end_row + 1)}:K{old_sit_last}").ClearContents()
        elif old_sit_last >= 3 and not sit_rows:
            ws_sit.Range(f"A3:K{old_sit_last}").ClearContents()

        sit_pallet_accum = {d: {"REF": 0.0, "DRY": 0.0} for d in TARGET_DEPOTS_9}
        if sit_rows:
            ws_sit.Range(f"A3:H{sit_end_row}").Value = sit_rows
            ws_sit.Range(f"I3:I{sit_end_row}").Formula = "=VLOOKUP(CONCATENATE(A3,F3),S:T,2,0)"
            ws_sit.Range(f"J3:J{sit_end_row}").Formula = '=IFERROR(IF($I3="R",VLOOKUP(C3,$M:$O,3,0),IF($I3="B",VLOOKUP(C3,$M:$O,3,0),0)),0)'
            ws_sit.Range(f"K3:K{sit_end_row}").Formula = "=IFERROR(ROUNDUP((H3/J3)*105%,0),0)"
            xl.Calculate()

            sit_pal_vals = _as_col_2d(ws_sit.Range(f"K3:K{sit_end_row}").Value)
            sit_dep_vals = _as_col_2d(ws_sit.Range(f"A3:A{sit_end_row}").Value)
            sit_ac_vals = _as_col_2d(ws_sit.Range(f"F3:F{sit_end_row}").Value)
            for idx in range(len(sit_rows)):
                dc = _norm_code(sit_dep_vals[idx][0]).upper()
                if dc not in sit_pallet_accum:
                    continue
                cat = _norm_ac_type(sit_ac_vals[idx][0])
                p_raw = sit_pal_vals[idx][0]
                p_val = 0.0 if _is_excel_err_or_blank(p_raw) else max(0.0, _to_num(p_raw))
                sit_pallet_accum[dc][cat] += p_val
        self.results["sit_rows"] = len(sit_rows)

        # --- 3. Populate 'WH Summary' directly by DC Code (Rows 4..12, Total/Avg Row 13) ---
        ws_sum = wb.Worksheets("WH Summary")
        updated_dcs = 0
        for r in range(4, 13):
            code_cell = _norm_code(ws_sum.Cells(r, 1).Value).upper()
            if code_cell not in depot_summary:
                continue
            d_data = depot_summary[code_cell]
            cp = cur_pallet_accum[code_cell]
            sp = sit_pallet_accum[code_cell]

            # External warehouse fixed pallet positions (M12 rule)
            if code_cell in EXT_WH_PALLET_POSITIONS:
                ws_sum.Cells(r, 4).Value = EXT_WH_PALLET_POSITIONS[code_cell]
                ws_sum.Cells(r, 5).Value = 0
            ws_sum.Cells(r, 6).Formula = f"=D{r}+E{r}"

            # Req Pallet - Current Inventory (Cols G:I)
            ws_sum.Cells(r, 7).Value = cp["REF"]
            ws_sum.Cells(r, 8).Value = cp["DRY"]
            ws_sum.Cells(r, 9).Formula = f"=+G{r}+H{r}"

            # Req Pallet - For SIT Stocks (Cols J:L)
            ws_sum.Cells(r, 10).Value = sp["REF"]
            ws_sum.Cells(r, 11).Value = sp["DRY"]
            ws_sum.Cells(r, 12).Formula = f"=+J{r}+K{r}"

            # Current Inventory (In Tons) (Cols M:O) [Total stock in KG / 1000]
            ws_sum.Cells(r, 13).Value = d_data["tot_kg"]["REF"] / 1000.0
            ws_sum.Cells(r, 14).Value = d_data["tot_kg"]["DRY"] / 1000.0
            ws_sum.Cells(r, 15).Formula = f"=+M{r}+N{r}"

            # Current Inventory (In Case) (Cols P:R)
            ws_sum.Cells(r, 16).Value = d_data["cse"]["REF"]
            ws_sum.Cells(r, 17).Value = d_data["cse"]["DRY"]
            ws_sum.Cells(r, 18).Formula = f"=SUM(P{r}:Q{r})"

            # SIT Inventory (In Tons) (Cols S:U) [SIT in KG / 1000]
            ws_sum.Cells(r, 19).Value = d_data["sit_kg"]["REF"] / 1000.0
            ws_sum.Cells(r, 20).Value = d_data["sit_kg"]["DRY"] / 1000.0
            ws_sum.Cells(r, 21).Formula = f"=+S{r}+T{r}"

            # Utilization % formulas (Cols V:X Current, Y:AA SIT, AB:AD Combined)
            ws_sum.Cells(r, 22).Formula = f"=IFERROR(+G{r}/D{r},0)"
            ws_sum.Cells(r, 23).Formula = f"=IFERROR(+H{r}/E{r},0)"
            ws_sum.Cells(r, 24).Formula = f"=IFERROR(+I{r}/F{r},0)"
            ws_sum.Cells(r, 25).Formula = f"=IFERROR(+J{r}/D{r},0)"
            ws_sum.Cells(r, 26).Formula = f"=IFERROR(+K{r}/E{r},0)"
            ws_sum.Cells(r, 27).Formula = f"=IFERROR(+L{r}/F{r},0)"
            ws_sum.Cells(r, 28).Formula = f"=+V{r}+Y{r}"
            ws_sum.Cells(r, 29).Formula = f"=+W{r}+Z{r}"
            ws_sum.Cells(r, 30).Formula = f"=+X{r}+AA{r}"
            updated_dcs += 1

        # Row 13 Totals (D:U) and 9-DC Simple Average % (V:AD) matching M12 script
        for col_idx, col_ltr in [
            (4, "D"), (5, "E"), (6, "F"),
            (7, "G"), (8, "H"), (9, "I"),
            (10, "J"), (11, "K"), (12, "L"),
            (13, "M"), (14, "N"), (15, "O"),
            (16, "P"), (17, "Q"), (18, "R"),
            (19, "S"), (20, "T"), (21, "U"),
        ]:
            ws_sum.Cells(13, col_idx).Formula = f"=SUM({col_ltr}4:{col_ltr}12)"
        for col_idx, col_ltr in [
            (22, "V"), (23, "W"), (24, "X"),
            (25, "Y"), (26, "Z"), (27, "AA"),
            (28, "AB"), (29, "AC"), (30, "AD"),
        ]:
            ws_sum.Cells(13, col_idx).Formula = f"=SUM({col_ltr}4:{col_ltr}12)/9"

        # Best-effort refresh of side pivot tables on WH Stock Position / Pallet Working / WH Summary
        try:
            new_src_wh = f"'WH Stock Position'!R1C1:R{end_row}C35"
            for pt in ws_pw.PivotTables():
                pt.SourceData = new_src_wh
                pt.PivotCache().Refresh()
        except Exception:
            pass

        xl.Calculate()
        self.log(f"Synced Pallet Working ({len(pw_rows):,} rows, SIT KG=0), SIT ({len(sit_rows):,} rows, CSE=0) & WH Summary ({updated_dcs} DCs, Row 13 SUM/9).", "SUCCESS")

    # -----------------------------------------------------------------------
    # STEP 4: SYNC DASHBOARD & SAVE STATUS TIMESTAMPS
    # -----------------------------------------------------------------------
    def sync_dashboard(self):
        if self.simulate:
            self.log("[SIM] Would run sync_dashboard_data.py -> update index.html and write refresh_status.json.")
            self.results["dashboard_synced"] = True
            return

        import sync_dashboard_data
        sync_dashboard_data.main()
        self.results["dashboard_synced"] = True

    def save_status(self, attempt_status="SUCCESS"):
        prev = {}
        if os.path.exists(STATUS_JSON):
            try:
                with open(STATUS_JSON, "r", encoding="utf-8") as f:
                    prev = json.load(f)
            except Exception:
                prev = {}

        now_str = datetime.datetime.now().strftime("%d-%b-%Y %I:%M %p")
        prev["last_attempt_at"] = now_str
        prev["last_attempt_schedule"] = self.schedule
        prev["last_attempt_status"] = attempt_status
        self.results["attempt_status"] = attempt_status

        if attempt_status == "SUCCESS":
            if self.schedule == "morning" and self.results["stock_updated"]:
                prev["stock_last_refreshed"] = now_str
            if self.results["sales_updated"] or self.results["ewb_updated"]:
                prev["sales_dispatch_last_refreshed"] = now_str
            prev["last_schedule"] = self.schedule
        prev["last_result"] = self.results

        with open(STATUS_JSON, "w", encoding="utf-8") as f:
            json.dump(prev, f, indent=2)
        self.log(f"Saved refresh status ({attempt_status}) -> {STATUS_JSON}")

    def run(self):
        if not self._acquire_lock():
            self.results["errors"].append("Skipped: another pipeline run is currently in progress.")
            self.save_status(attempt_status="SKIPPED_LOCK")
            return self.results

        try:
            self.log(f"=== STARTING {self.schedule.upper()} SCHEDULE ===")
            stock_path = None
            if self.schedule == "morning" and (self.stock_file or not self.refresh_wh_from_sheet):
                stock_path = self.fetch_all_india_stock_mail()
            elif self.refresh_wh_from_sheet:
                self.log("Mode '--refresh-wh-from-sheet': Using existing 'WH Stock Position' sheet (skipping Outlook & SAP).")
            else:
                self.log(f"Schedule '{self.schedule}': Retaining Morning Stock & Warehouse Utilization.")

            sales_path, eway_path = (None, None) if self.refresh_wh_from_sheet else self.fetch_sap_sales_and_ewb()
            if not self.simulate and not self.refresh_wh_from_sheet and not (stock_path or sales_path or eway_path):
                self.log("No valid new dumps fetched; preserving previous workbook & dashboard snapshot.", "WARN")
                self.save_status(attempt_status="SKIPPED_NO_DATA")
                self.log(f"=== {self.schedule.upper()} SCHEDULE SKIPPED (PRIOR DATA RETAINED) | Summary: {json.dumps(self.results)} ===")
                return self.results

            self.update_tracker_workbook(stock_path, sales_path, eway_path)
            self.sync_dashboard()
            status = "PARTIAL" if self.results["errors"] else "SUCCESS"
            self.save_status(attempt_status=status)

            self.log(f"=== {self.schedule.upper()} SCHEDULE {status} | Summary: {json.dumps(self.results)} ===")
            return self.results
        except Exception as ex:
            self.log(f"FATAL {self.schedule.upper()} error (last successful timestamps preserved): {ex}", "ERROR")
            self.results["errors"].append(f"Fatal error: {ex}")
            self.save_status(attempt_status="FAILED")
            raise
        finally:
            self._release_lock()


def run_verification():
    """Pure-Python PASS/FAIL verification of workbook, dumps, XLOOKUPs, and refresh_status.json."""
    import pyxlsb
    checks = []

    # 1. Workbook exists & sheets present
    if not os.path.exists(TRACKER_XLSB):
        print(f"[FAIL] Workbook missing: {TRACKER_XLSB}")
        return 1

    with pyxlsb.open_workbook(TRACKER_XLSB) as wb:
        req_sheets = ["WH Stock Position", "Pallet Working", "SIT", "WH Summary", "Sales Dump", "Sales Base File", "EWB Dump", "RD Master", "Material Master"]
        missing = [s for s in req_sheets if s not in wb.sheets]
        checks.append(("Workbook Sheets (9 required)", len(missing) == 0, f"Missing: {missing}" if missing else "All 9 sheets present (Sales MTD removed)"))

        # 2. WH Stock Position South depots
        wsp_cnt = 0
        with wb.get_sheet("WH Stock Position") as sh:
            for i, r in enumerate(sh.rows()):
                if i > 0 and r[0].v and _norm_code(r[0].v) in SOUTH_WH_CODES:
                    wsp_cnt += 1
        checks.append(("WH Stock Position (South rows)", wsp_cnt > 0, f"{wsp_cnt} rows"))

        # 3. WH Summary 7 South depots + all 9 DCs Current Utilization % populated (no #N/A)
        wh_dcs, wh_na_cells, wh_cur_util_nz = [], 0, 0
        with wb.get_sheet("WH Summary") as sh:
            for i, r in enumerate(sh.rows()):
                if 3 <= i <= 11:
                    dc_v = _norm_code(r[0].v) if r[0].v else ""
                    if dc_v in SOUTH_7_CODES:
                        wh_dcs.append(dc_v)
                    for ci in (6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20):
                        if ci < len(r) and _is_excel_err_or_blank(r[ci].v):
                            wh_na_cells += 1
                    if dc_v in SOUTH_WH_CODES and len(r) > 23 and _to_num(r[23].v) > 0:
                        wh_cur_util_nz += 1
        checks.append(("WH Summary (7 South depots)", len(wh_dcs) == 7, f"Depots: {sorted(wh_dcs)}"))
        checks.append(("WH Summary Util % (9 DCs, 0 #N/A)", wh_cur_util_nz == 9 and wh_na_cells == 0, f"{wh_cur_util_nz}/9 DCs populated | #N/A cells={wh_na_cells}"))

        # 4. Sales Base File & XLOOKUP (Cols W & X) + Exact Duplicate Check
        sbf_rows, disp_cnt, dates_seen, sbf_keys, sbf_dups = 0, 0, set(), set(), 0
        with wb.get_sheet("Sales Base File") as sh:
            for i, r in enumerate(sh.rows()):
                if i <= 6:
                    continue
                dc = _norm_code(r[1].v)
                if dc in SOUTH_7_CODES:
                    sbf_rows += 1
                    k = (_norm_code(r[4].v), _norm_code(r[8].v), _norm_code(r[3].v), _to_num(r[10].v), round(_to_num(r[11].v), 2))
                    if k in sbf_keys:
                        sbf_dups += 1
                    else:
                        sbf_keys.add(k)
                    if r[5].v is not None:
                        dates_seen.add(str(r[5].v).strip())
                    ewb = r[22].v
                    if ewb is not None and str(ewb).strip() not in ("", "#N/A", "None", "0x2a"):
                        disp_cnt += 1
        checks.append(("Sales Base File rows", sbf_rows > 0, f"{sbf_rows} rows across {len(dates_seen)} date(s)"))
        checks.append(("Sales Base File exact-row uniqueness", sbf_dups == 0, f"{sbf_dups} exact duplicate rows"))
        checks.append(("EWB XLOOKUP (Col W populated)", disp_cnt > 0, f"{disp_cnt}/{sbf_rows} dispatched"))

        # 5. EWB Dump rows
        ewb_cnt = 0
        with wb.get_sheet("EWB Dump") as sh:
            for i, r in enumerate(sh.rows()):
                if i > 0 and r[1].v and _norm_code(r[1].v) in SOUTH_WH_CODES:
                    ewb_cnt += 1
        checks.append(("EWB Dump rows", ewb_cnt > 0, f"{ewb_cnt} records"))

    # 6. refresh_status.json & missing_masters_alert.json
    st_ok = os.path.exists(STATUS_JSON)
    checks.append(("refresh_status.json", st_ok, "Present" if st_ok else "Not generated yet"))

    print("\n=== MONDELEZ PIPELINE VERIFICATION REPORT ===")
    all_ok = True
    for name, ok, detail in checks:
        status = "PASS" if ok else "FAIL"
        if not ok:
            all_ok = False
        print(f"  [{status}] {name:<35} | {detail}")
    print("============================================\n")
    return 0 if all_ok else 1


def detect_schedule_by_time():
    hr = datetime.datetime.now().hour
    if hr < 13:
        return "morning"
    elif hr < 17:
        return "afternoon"
    return "evening"


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Mondelez South 3-Schedule Live Dashboard Pipeline")
    parser.add_argument("--schedule", choices=["morning", "afternoon", "evening", "auto"], default="auto")
    parser.add_argument("--simulate", action="store_true", help="Simulate pipeline without SAP/Outlook/Excel COM")
    parser.add_argument("--stock-file", help="Path to local All India Stock file (.xlsb/.xlsx/.xls)")
    parser.add_argument("--sales-file", help="Path to local SAP Sales Dump file (.xls/.xlsx)")
    parser.add_argument("--eway-file", help="Path to local SAP EWB Dump file (.xls/.xlsx)")
    parser.add_argument("--replace-sales-base", action="store_true", help="Clear existing Sales Base File before loading sales dump")
    parser.add_argument("--refresh-wh-from-sheet", action="store_true", help="Auto-resolve missing SKUs & rebuild Pallet Working, SIT, and WH Summary from existing WH Stock Position")
    parser.add_argument("--no-dialog", action="store_true", help="Suppress Tkinter popup (still prints & writes JSON alert)")
    parser.add_argument("--verify", action="store_true", help="Run PASS/FAIL verification on workbook & status")
    args = parser.parse_args()

    if args.verify:
        sys.exit(run_verification())

    sched = detect_schedule_by_time() if args.schedule == "auto" else args.schedule
    pipeline = MondelezLivePipeline(
        schedule=sched,
        simulate=args.simulate,
        stock_file=args.stock_file,
        sales_file=args.sales_file,
        eway_file=args.eway_file,
        replace_sales_base=args.replace_sales_base,
        no_dialog=args.no_dialog,
        refresh_wh_from_sheet=args.refresh_wh_from_sheet,
    )
    pipeline.run()
