"""
Office Laptop Preflight Check — Mondelez South Live Dynamic Dashboard
======================================================================
Verifies corporate Windows environment readiness without modifying data:
  - Python version & bitness
  - Required approved Python packages (pywin32, openpyxl, pyxlsb)
  - Project files & folders (workbook, HTML, map asset, scripts)
  - Excel Desktop COM availability
  - Outlook Classic COM availability
  - SAP GUI Scripting & authenticated session status
  - Windows Task Scheduler access (non-destructive query)
"""

import os
import sys
import struct
import subprocess

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RESULTS = []


def record(name, ok, detail, warn=False):
    RESULTS.append((name, ok, warn, detail))


def check_python():
    bits = struct.calcsize("P") * 8
    ver = f"{sys.version_info.major}.{sys.version_info.minor}.{sys.version_info.micro}"
    record("Python Version", sys.version_info >= (3, 9), f"{ver} ({bits}-bit)")


def check_packages():
    for pkg, mod in [("pywin32", "win32com.client"), ("openpyxl", "openpyxl"), ("pyxlsb", "pyxlsb")]:
        try:
            __import__(mod)
            record(f"Package: {pkg}", True, "Installed")
        except ImportError as e:
            record(f"Package: {pkg}", False, f"Missing ({e})")


def check_files():
    req = [
        "Dispatch working tracker_South.xlsb",
        "index.html",
        os.path.join("assets", "south_india_map.jpg"),
        "mondelez_live_pipeline.py",
        "sap_sales_eway_dumper.py",
        "sync_dashboard_data.py",
        "setup_schedules.py",
        "Run_Live_Dashboard_Update.bat",
        "Run_Scheduled_Refresh.bat",
    ]
    missing = [f for f in req if not os.path.exists(os.path.join(BASE_DIR, f))]
    record("Project Files", len(missing) == 0, "All required files present" if not missing else f"Missing: {missing}")

    for folder in ["sap_dumps", "all_india_mail", "backups", "logs", "live_dashboard"]:
        p = os.path.join(BASE_DIR, folder)
        os.makedirs(p, exist_ok=True)
    record("Working Folders", True, "sap_dumps, all_india_mail, backups, logs, live_dashboard ready")


def check_excel_com():
    try:
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        xl = win32com.client.DispatchEx("Excel.Application")
        ver = xl.Version
        xl.Quit()
        record("Excel Desktop COM", True, f"Available (v{ver})")
    except Exception as ex:
        record("Excel Desktop COM", False, str(ex))


def check_outlook_com():
    try:
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        ol = win32com.client.Dispatch("Outlook.Application")
        _ = ol.GetNamespace("MAPI").GetDefaultFolder(6)
        record("Outlook Classic COM", True, "Inbox accessible")
    except Exception as ex:
        record("Outlook Classic COM", False, f"Unavailable/not open: {ex}", warn=True)


def check_sap_gui():
    try:
        from sap_sales_eway_dumper import SAPSalesEwayDumper
        dumper = SAPSalesEwayDumper()
        dumper.connect_sap_session()
        record("SAP GUI Scripting & Auth", True, "Active authenticated session detected")
    except Exception as ex:
        record("SAP GUI Scripting & Auth", False, str(ex), warn=True)


def check_task_scheduler():
    try:
        proc = subprocess.run(["schtasks", "/Query", "/FO", "CSV"], capture_output=True, text=True, timeout=10)
        ok = proc.returncode == 0
        record("Windows Task Scheduler", ok, "Query permitted" if ok else (proc.stderr.strip() or "Access denied"), warn=not ok)
    except Exception as ex:
        record("Windows Task Scheduler", False, str(ex), warn=True)


def main():
    check_python()
    check_packages()
    check_files()
    check_excel_com()
    check_outlook_com()
    check_sap_gui()
    check_task_scheduler()

    print("\n=== MONDELEZ OFFICE LAPTOP PREFLIGHT CHECK ===")
    hard_fail = False
    for name, ok, warn, detail in RESULTS:
        tag = "PASS" if ok else ("WARN" if warn else "FAIL")
        if not ok and not warn:
            hard_fail = True
        print(f"  [{tag}] {name:<28} | {detail}")
    print("=============================================\n")
    return 1 if hard_fail else 0


if __name__ == "__main__":
    sys.exit(main())
