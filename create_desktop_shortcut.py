"""
Creates the Windows Desktop shortcut:
  MONDELEZ LIVE DASHBOARD – START AUTOMATION.lnk
pointing to Run_Live_Dashboard_Update.bat in this project folder.
"""

import os
import sys

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TARGET_BAT = os.path.join(BASE_DIR, "Run_Live_Dashboard_Update.bat")
SHORTCUT_NAME = "MONDELEZ LIVE DASHBOARD – START AUTOMATION.lnk"


def create_shortcut():
    if not os.path.exists(TARGET_BAT):
        print(f"[FAIL] Target launcher missing: {TARGET_BAT}")
        return 1

    try:
        import win32com.client
    except ImportError:
        print("[FAIL] pywin32 is required to create shortcut. Run: python -m pip install pywin32")
        return 1

    shell = win32com.client.Dispatch("WScript.Shell")
    desktop = shell.SpecialFolders("Desktop")
    lnk_path = os.path.join(desktop, SHORTCUT_NAME)

    sc = shell.CreateShortCut(lnk_path)
    sc.TargetPath = TARGET_BAT
    sc.WorkingDirectory = BASE_DIR
    sc.Description = "Start Mondelez South Region Live Dashboard Morning Refresh & Schedule 3 PM / 6 PM"
    sc.WindowStyle = 1
    sc.IconLocation = "shell32.dll,23"
    sc.Save()

    print(f"[SUCCESS] Created Desktop shortcut: {lnk_path}")
    return 0


if __name__ == "__main__":
    sys.exit(create_shortcut())
