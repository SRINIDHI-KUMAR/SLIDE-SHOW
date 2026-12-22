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
ALL_INDIA_MAIL_KEYWORDS = ["all india", "yotc_cs_stk", "stock position", "accenture"]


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
    def __init__(self, schedule="morning", simulate=False, stock_file=None, sales_file=None, eway_file=None, replace_sales_base=False, no_dialog=False):
        self.schedule = schedule.lower()
        self.simulate = simulate
        self.stock_file = stock_file
        self.sales_file = sales_file
        self.eway_file = eway_file
        self.replace_sales_base = replace_sales_base
        self.no_dialog = no_dialog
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
        eway_path = self.eway_file or os.path.join(DUMPS_DIR, f"eway_{today_dot}.XLSX")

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
    # MASTER VALIDATION (RD Master & Material Master)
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

        for r in (stock_rows or []):
            mat_code, mat_desc = _norm_code(r[3]), str(r[6] or "").strip()
            if mat_code and mat_code not in known_skus:
                missing_skus[mat_code] = mat_desc

        self.results["missing_rds_count"] = len(missing_rds)
        self.results["missing_skus_count"] = len(missing_skus)

        if missing_rds or missing_skus:
            self.log(f"MASTER ALERT: {len(missing_rds)} new RDs, {len(missing_skus)} new Products/SKUs missing from Masters!", "WARN")
            if not self.no_dialog:
                show_master_alert_dialog(missing_rds, missing_skus)
        else:
            self.log("Master Check PASSED: All RDs and Products exist in RD Master & Material Master.", "SUCCESS")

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
            self.log("[SIM] Replacing 'Sales Dump' (C:O + A:B formulas), upserting 'Sales MTD' & 'Sales Base File' (B:O + P:Y formulas), updating 'EWB Dump' + 'EWB History', and recalculating XLOOKUPs.")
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

        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()

        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False
        wb = xl.Workbooks.Open(TRACKER_XLSB)

        try:
            # 0. Check Masters first and alert mentor via Dialog Box if new RD / Product appears
            self.check_masters(wb, stock_rows, sales_rows)

            # 1. Morning Stock -> WH Stock Position (A:AH) + AI formula + Pallet Working / SIT
            if stock_rows:
                ws_wsp = wb.Worksheets("WH Stock Position")
                last_r = ws_wsp.Cells(ws_wsp.Rows.Count, 1).End(-4162).Row
                if last_r > 1:
                    ws_wsp.Range(f"A2:AI{last_r}").ClearContents()
                ws_wsp.Range(ws_wsp.Cells(2, 1), ws_wsp.Cells(1 + len(stock_rows), 34)).Value = stock_rows
                # Fill Col AI formula (=VLOOKUP(D2,'Material Master'!A:K,11,0))
                ws_wsp.Range(f"AI2:AI{1 + len(stock_rows)}").Formula = "=VLOOKUP(D2,'Material Master'!A:K,11,0)"
                self.log(f"Updated WH Stock Position with {len(stock_rows)} South depot rows.", "SUCCESS")

            # 2. Sales Dump + Sales MTD + Sales Base File (Phase 1: Transaction-Key Upsert)
            if sales_rows:
                def _cell_date_str(v):
                    if isinstance(v, (datetime.datetime, datetime.date)):
                        return v.strftime("%d.%m.%Y")
                    if isinstance(v, (int, float)) and v > 30000:
                        return (datetime.datetime(1899, 12, 30) + datetime.timedelta(days=float(v))).strftime("%d.%m.%Y")
                    return _fmt_sap_date(v) if v else ""

                def _base_tx_key(inv_no, sku_code, so_no):
                    return (_norm_code(inv_no), _norm_code(sku_code), _norm_code(so_no))

                # Assign deterministic occurrence index per (Inv. No, SKU Code, Sales order No)
                # so SAP batch-split lines on the same invoice+SKU are all preserved without loss,
                # while cumulative 10 AM -> 3 PM -> 6 PM dumps upsert 1-to-1 with zero duplicates.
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
                target_ym = next((f"{r[5].split('.')[1]}.{r[5].split('.')[2]}" for _, r in clean_sales if len(r[5].split(".")) == 3), None)

                # 2A. Sales Dump (Temporary): clear C2:O, write C2:O, preserve A & B formulas
                ws_sd = wb.Worksheets("Sales Dump")
                sd_last = ws_sd.Cells(ws_sd.Rows.Count, 3).End(-4162).Row
                if sd_last > 1:
                    ws_sd.Range(f"A2:O{sd_last}").ClearContents()
                sd_co = [r[2:15] for _, r in clean_sales]
                ws_sd.Range(ws_sd.Cells(2, 3), ws_sd.Cells(1 + len(sd_co), 15)).Value = sd_co
                ws_sd.Range(f"A2:A{1 + len(sd_co)}").Formula = "=MID(C2,1,4)"
                ws_sd.Range(f"B2:B{1 + len(sd_co)}").Formula = "=VLOOKUP(A2,'RD Master'!G:H,2,0)"

                # 2B. Sales MTD (Monthly): month-rollover check + unique transaction-key upsert
                if "Sales MTD" in [s.Name for s in wb.Worksheets]:
                    ws_mtd = wb.Worksheets("Sales MTD")
                    mtd_last = ws_mtd.Cells(ws_mtd.Rows.Count, 5).End(-4162).Row
                    if mtd_last >= 2 and target_ym:
                        first_mtd_dt = _cell_date_str(ws_mtd.Cells(2, 6).Value)
                        parts_dt = first_mtd_dt.split(".")
                        if len(parts_dt) == 3 and f"{parts_dt[1]}.{parts_dt[2]}" != target_ym:
                            import csv
                            arch_path = os.path.join(BASE_DIR, "backups", f"Sales_MTD_{parts_dt[2]}_{parts_dt[1]}.csv")
                            existing_all = ws_mtd.Range(f"A1:O{mtd_last}").Value or ()
                            with open(arch_path, "w", newline="", encoding="utf-8") as af:
                                csv.writer(af).writerows(existing_all)
                            ws_mtd.Range(f"A2:O{mtd_last}").ClearContents()
                            mtd_last = 1
                            self.log(f"Archived previous month Sales MTD to {os.path.basename(arch_path)} and reset for {target_ym}.", "INFO")

                    mtd_idx, mtd_occ = {}, {}
                    if mtd_last >= 2:
                        mtd_vals = ws_mtd.Range(f"A2:O{mtd_last}").Value or ()
                        for offset, row_v in enumerate(mtd_vals):
                            bk = _base_tx_key(row_v[4], row_v[8], row_v[3])
                            if bk[0] and bk[1]:
                                occ = mtd_occ.get(bk, 0)
                                mtd_occ[bk] = occ + 1
                                mtd_idx[bk + (occ,)] = 2 + offset

                    mtd_upd, mtd_ins = 0, []
                    for k, r in clean_sales:
                        if k in mtd_idx:
                            row_num = mtd_idx[k]
                            ws_mtd.Range(ws_mtd.Cells(row_num, 1), ws_mtd.Cells(row_num, 15)).Value = [r]
                            mtd_upd += 1
                        else:
                            mtd_ins.append(r)
                    if mtd_ins:
                        mtd_insert = max(2, mtd_last + 1)
                        ws_mtd.Range(ws_mtd.Cells(mtd_insert, 1), ws_mtd.Cells(mtd_insert + len(mtd_ins) - 1, 15)).Value = mtd_ins
                    self.log(f"Sales MTD upsert: {len(mtd_ins)} inserted, {mtd_upd} updated (0 duplicates).", "SUCCESS")

                # 2C. Sales Base File (Persistent Ledger): Cols B:O data + P:Y formulas, transaction-key upsert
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
                    # Preserve exact P:Y formulas for newly appended rows
                    ws_sbf.Range(f"P{insert_start}:P{end_r}").Formula = f'=K{insert_start}/IFERROR((XLOOKUP(I{insert_start},\'Material Master\'!$Q:$Q,\'Material Master\'!$AF:$AF)),"")'
                    ws_sbf.Range(f"Q{insert_start}:Q{end_r}").Formula = f"=L{insert_start}"
                    ws_sbf.Range(f"R{insert_start}:R{end_r}").Formula = f"=XLOOKUP(G{insert_start},'RD Master'!A:A,'RD Master'!L:L)"
                    ws_sbf.Range(f"S{insert_start}:S{end_r}").Formula = f"=XLOOKUP(I{insert_start},'Material Master'!A:A,'Material Master'!G:G)"
                    ws_sbf.Range(f"T{insert_start}:T{end_r}").Formula = f"=XLOOKUP(I{insert_start},'Material Master'!A:A,'Material Master'!H:H)"
                    ws_sbf.Range(f"U{insert_start}:U{end_r}").Formula = f"=VLOOKUP(G{insert_start},'RD Master'!A:M,13,0)"
                    ws_sbf.Range(f"V{insert_start}:V{end_r}").Formula = f"=VLOOKUP(G{insert_start},'RD Master'!A:E,5,0)"
                    ws_sbf.Range(f"W{insert_start}:W{end_r}").Formula = f"=XLOOKUP($E{insert_start},'EWB History'!$D:$D,'EWB History'!$L:$L)"
                    ws_sbf.Range(f"X{insert_start}:X{end_r}").Formula = f"=XLOOKUP($E{insert_start},'EWB History'!$D:$D,'EWB History'!$M:$M)"
                    ws_sbf.Range(f"Y{insert_start}:Y{end_r}").Formula = f'=IFERROR(IF(OR(AND(M{insert_start}<>"",ISNUMBER(--M{insert_start})),AND(N{insert_start}<>"",ISNUMBER(--N{insert_start}))),"Canceled",IF(OR(W{insert_start}="",W{insert_start}=0,X{insert_start}="",X{insert_start}=0),"Pending","Dispatched")),"Pending")'

                self.results["sales_inserted"] = len(sbf_ins)
                self.results["sales_updated"] = sbf_upd
                self.log(f"Sales Base File upsert: {len(sbf_ins)} inserted, {sbf_upd} updated (dates={sorted(dump_dates)}, P:Y formulas preserved).", "SUCCESS")

            # 3. EWB Dump (Cols A:AA) + EWB History Upsert + Historical Pending Reconciliation
            if eway_rows:
                ws_ewb = wb.Worksheets("EWB Dump")
                ewb_last = ws_ewb.Cells(ws_ewb.Rows.Count, 2).End(-4162).Row
                ewb_hdr = ws_ewb.Range("A1:AA1").Value

                # Create 'EWB History' if missing and seed from existing EWB Dump first
                sheet_names = [s.Name for s in wb.Worksheets]
                if "EWB History" not in sheet_names:
                    ws_hist = wb.Worksheets.Add(After=ws_ewb)
                    ws_hist.Name = "EWB History"
                    ws_hist.Range("A1:AA1").Value = ewb_hdr
                    if ewb_last > 1:
                        seed_vals = ws_ewb.Range(f"A2:AA{ewb_last}").Value
                        if seed_vals:
                            ws_hist.Range(ws_hist.Cells(2, 1), ws_hist.Cells(1 + len(seed_vals), 27)).Value = seed_vals
                    self.log("Created 'EWB History' sheet and seeded from existing EWB Dump.", "INFO")
                else:
                    ws_hist = wb.Worksheets("EWB History")

                # Replace temporary EWB Dump with latest extraction
                if ewb_last > 1:
                    ws_ewb.Range(f"A2:AA{ewb_last}").ClearContents()
                ws_ewb.Range(ws_ewb.Cells(2, 1), ws_ewb.Cells(1 + len(eway_rows), 27)).Value = eway_rows

                # Deduplicate incoming EWB rows by Invoice document No. (Col D / idx 3)
                ewb_dedup = {}
                for er in eway_rows:
                    inv_k = _norm_code(er[3])
                    if inv_k:
                        ewb_dedup[inv_k] = er

                # Upsert into EWB History (update existing invoice EWB, append new invoice EWBs)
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

                # Reconcile ALL rows in Sales Base File against EWB History + priority status formula
                ws_sbf = wb.Worksheets("Sales Base File")
                sbf_last_all = ws_sbf.Cells(ws_sbf.Rows.Count, 5).End(-4162).Row
                if sbf_last_all >= 8:
                    ws_sbf.Range(f"W8:W{sbf_last_all}").Formula = "=XLOOKUP($E8,'EWB History'!$D:$D,'EWB History'!$L:$L)"
                    ws_sbf.Range(f"X8:X{sbf_last_all}").Formula = "=XLOOKUP($E8,'EWB History'!$D:$D,'EWB History'!$M:$M)"
                    ws_sbf.Range(f"Y8:Y{sbf_last_all}").Formula = '=IFERROR(IF(OR(AND(M8<>"",ISNUMBER(--M8)),AND(N8<>"",ISNUMBER(--N8))),"Canceled",IF(OR(W8="",W8=0,X8="",X8=0),"Pending","Dispatched")),"Pending")'

                self.results["ewb_history_inserted"] = len(hist_ins)
                self.results["ewb_history_updated"] = hist_upd
                self.log(f"Replaced EWB Dump ({len(eway_rows)}) | EWB History upsert: {len(hist_ins)} inserted, {hist_upd} updated | Reconciled Sales Base File W:Y.", "SUCCESS")

            # 4. Refresh Pivots & Warehouse Summary (Morning) or Calculate (Afternoon/Evening)
            if self.schedule == "morning" and (stock_rows or stock_path):
                wb.RefreshAll()
                xl.CalculateUntilAsyncQueriesDone()
                self._sync_pallet_and_sit_tables(wb, xl)
                wb.RefreshAll()
                xl.CalculateUntilAsyncQueriesDone()
                self.results["warehouse_refreshed"] = True
                self.log("Morning Warehouse Pivots, Pallet Working, SIT & WH Summary refreshed.", "SUCCESS")
            else:
                xl.Calculate()

            wb.Save()
            self.log("Saved Dispatch working tracker_South.xlsb cleanly.", "SUCCESS")
        finally:
            wb.Close(SaveChanges=False)
            xl.Quit()

    def _sync_pallet_and_sit_tables(self, wb, xl):
        """
        Copies refreshed Pivot values from Pallet Working (A:H) -> (L:S) and fills T:V formulas,
        and builds SIT grouped rows (SIT > 0) into SIT (A:H) with I:K formulas so WH Summary updates.
        """
        ws_pw = wb.Worksheets("Pallet Working")
        try:
            for pt in ws_pw.PivotTables():
                pt.RefreshTable()
        except Exception:
            pass
        piv_last = ws_pw.Cells(ws_pw.Rows.Count, 1).End(-4162).Row
        pw_rows = []
        last_dc, last_desc = "", ""
        for r in range(2, piv_last + 1):
            dc = str(ws_pw.Cells(r, 1).Value or "").strip()
            if dc in SOUTH_WH_CODES:
                last_dc = dc
            elif dc.lower().startswith("grand total") or "total" in dc.lower():
                continue
            elif not dc:
                dc = last_dc
            desc = str(ws_pw.Cells(r, 2).Value or "").strip()
            if desc:
                last_desc = desc
            else:
                desc = last_desc
            mat = _norm_code(ws_pw.Cells(r, 3).Value)
            if not mat or not mat.isdigit():
                continue
            pw_rows.append([
                dc, desc, int(mat), str(ws_pw.Cells(r, 4).Value or ""),
                _norm_code(ws_pw.Cells(r, 5).Value), str(ws_pw.Cells(r, 6).Value or ""),
                _to_num(ws_pw.Cells(r, 7).Value), _to_num(ws_pw.Cells(r, 8).Value)
            ])
        if pw_rows:
            old_last = ws_pw.Cells(ws_pw.Rows.Count, 12).End(-4162).Row
            if old_last >= 2:
                ws_pw.Range(f"L2:V{old_last}").ClearContents()
            end_r = 1 + len(pw_rows)
            ws_pw.Range(f"L2:S{end_r}").Value = pw_rows
            ws_pw.Range(f"T2:T{end_r}").Formula = "=VLOOKUP(CONCATENATE(L2,Q2),AH:AI,2,0)"
            ws_pw.Range(f"U2:U{end_r}").Formula = '=IFERROR(IF($T2="R",VLOOKUP(N2,$Z:$AB,3,0),IF($T2="B",VLOOKUP(N2,$Z:$AB,3,0),0)),0)'
            ws_pw.Range(f"V2:V{end_r}").Formula = "=IFERROR(ROUNDUP((S2/U2)*105%,0),0)"
        self.results["pallet_rows"] = len(pw_rows)

        # SIT sheet from WH Stock Position (SIT in CSE > 0)
        ws_wsp = wb.Worksheets("WH Stock Position")
        wsp_last = ws_wsp.Cells(ws_wsp.Rows.Count, 1).End(-4162).Row
        sit_rows = []
        if wsp_last >= 2:
            wsp_data = ws_wsp.Range(f"A2:AI{wsp_last}").Value
            sit_grp = {}
            for row in wsp_data:
                sit_cse = _to_num(row[11])
                if sit_cse <= 0:
                    continue
                dc = _norm_code(row[0])
                mat = _norm_code(row[3])
                key = (dc, mat)
                if key not in sit_grp:
                    sit_grp[key] = [
                        dc, str(row[1] or ""), int(mat) if mat.isdigit() else mat,
                        str(row[6] or ""), _norm_code(row[8]), str(row[34] or "DRY"),
                        0.0, 0.0
                    ]
                sit_grp[key][6] += _to_num(row[12])  # SIT in KG
                sit_grp[key][7] += sit_cse            # SIT in CSE
            sit_rows = list(sit_grp.values())
            ws_sit = wb.Worksheets("SIT")
            old_sit = ws_sit.Cells(ws_sit.Rows.Count, 1).End(-4162).Row
            if old_sit >= 3:
                ws_sit.Range(f"A3:K{old_sit}").ClearContents()
            if sit_rows:
                end_s = 2 + len(sit_rows)
                ws_sit.Range(f"A3:H{end_s}").Value = sit_rows
                ws_sit.Range(f"I3:I{end_s}").Formula = "=VLOOKUP(CONCATENATE(A3,F3),S:T,2,0)"
                ws_sit.Range(f"J3:J{end_s}").Formula = '=IFERROR(IF($I3="R",VLOOKUP(C3,$M:$O,3,0),IF($I3="B",VLOOKUP(C3,$M:$O,3,0),0)),0)'
                ws_sit.Range(f"K3:K{end_s}").Formula = "=IFERROR(ROUNDUP((H3/J3)*105%,0),0)"
        self.results["sit_rows"] = len(sit_rows)
        self.log(f"Synced Pallet Working ({len(pw_rows):,} rows) & SIT ({len(sit_rows):,} rows).", "SUCCESS")
        xl.Calculate()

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
            if self.schedule == "morning":
                stock_path = self.fetch_all_india_stock_mail()
            else:
                self.log(f"Schedule '{self.schedule}': Retaining Morning Stock & Warehouse Utilization.")

            sales_path, eway_path = self.fetch_sap_sales_and_ewb()
            if not self.simulate and not (stock_path or sales_path or eway_path):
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
        req_sheets = ["WH Stock Position", "Pallet Working", "SIT", "WH Summary", "Sales Dump", "Sales MTD", "Sales Base File", "EWB Dump", "RD Master", "Material Master"]
        missing = [s for s in req_sheets if s not in wb.sheets]
        checks.append(("Workbook Sheets (10 required)", len(missing) == 0, f"Missing: {missing}" if missing else "All 10 sheets present"))

        # 2. WH Stock Position South depots
        wsp_cnt = 0
        with wb.get_sheet("WH Stock Position") as sh:
            for i, r in enumerate(sh.rows()):
                if i > 0 and r[0].v and _norm_code(r[0].v) in SOUTH_WH_CODES:
                    wsp_cnt += 1
        checks.append(("WH Stock Position (South rows)", wsp_cnt > 0, f"{wsp_cnt} rows"))

        # 3. WH Summary 7 South depots
        wh_dcs = []
        with wb.get_sheet("WH Summary") as sh:
            for i, r in enumerate(sh.rows()):
                if 3 <= i <= 12 and r[0].v and _norm_code(r[0].v) in SOUTH_7_CODES:
                    wh_dcs.append(_norm_code(r[0].v))
        checks.append(("WH Summary (7 South depots)", len(wh_dcs) == 7, f"Depots: {sorted(wh_dcs)}"))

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
    )
    pipeline.run()
