"""
Windows Task Scheduler Helper — Mondelez South Live Dashboard
=============================================================
Registers/checks/removes the two unattended interactive-session tasks
using built-in Windows `schtasks.exe` (no admin rights required for current user):
  1. Mondelez_Live_Dashboard_Afternoon_3PM  -> Daily at 15:00 (Sales + EWB)
  2. Mondelez_Live_Dashboard_Evening_6PM    -> Daily at 18:00 (Sales + EWB)

Usage:
  python setup_schedules.py --install
  python setup_schedules.py --status
  python setup_schedules.py --remove
  python setup_schedules.py --install --dry-run
"""

import os
import sys
import subprocess
import argparse

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RUNNER_BAT = os.path.join(BASE_DIR, "Run_Scheduled_Refresh.bat")

TASKS = [
    ("Mondelez_Live_Dashboard_Afternoon_3PM", "15:00", "afternoon"),
    ("Mondelez_Live_Dashboard_Evening_6PM", "18:00", "evening"),
]


def _run_cmd(cmd, dry_run=False, quiet=False):
    if dry_run:
        print("[DRY-RUN]", " ".join(cmd))
        return 0, "", ""
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if not quiet:
        if proc.stdout.strip():
            print(proc.stdout.strip())
        if proc.returncode != 0 and proc.stderr.strip():
            print(proc.stderr.strip())
    return proc.returncode, proc.stdout, proc.stderr


def install_tasks(dry_run=False, quiet=False):
    ok = True
    for name, start_time, sched in TASKS:
        tr = f'cmd.exe /c ""{RUNNER_BAT}" {sched}"'
        cmd = [
            "schtasks", "/Create",
            "/TN", name,
            "/TR", tr,
            "/SC", "DAILY",
            "/ST", start_time,
            "/IT",          # Interactive user session (required for SAP GUI & Excel COM)
            "/F",           # Overwrite if already exists
        ]
        rc, _, _ = _run_cmd(cmd, dry_run=dry_run, quiet=quiet)
        if rc == 0:
            if not quiet:
                print(f"[OK] Registered '{name}' daily at {start_time} ({sched})")
        else:
            ok = False
            if not quiet:
                print(f"[WARN] Could not register '{name}' (check IT policy for Task Scheduler).")
    return 0 if ok else 1


def show_status(dry_run=False):
    ok = True
    for name, start_time, _ in TASKS:
        rc, out, _ = _run_cmd(["schtasks", "/Query", "/TN", name, "/FO", "LIST", "/V"], dry_run=dry_run, quiet=True)
        if dry_run:
            continue
        if rc == 0:
            status_line = next((l.strip() for l in out.splitlines() if l.strip().startswith("Status:")), "Status: Unknown")
            next_line = next((l.strip() for l in out.splitlines() if l.strip().startswith("Next Run Time:")), "")
            last_res = next((l.strip() for l in out.splitlines() if l.strip().startswith("Last Result:")), "")
            print(f"[REGISTERED] {name} ({start_time}) | {status_line} | {next_line} | {last_res}")
        else:
            ok = False
            print(f"[MISSING]    {name} ({start_time})")
    return 0 if ok else 1


def remove_tasks(dry_run=False):
    for name, _, _ in TASKS:
        _run_cmd(["schtasks", "/Delete", "/TN", name, "/F"], dry_run=dry_run)
    return 0


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Manage Mondelez 3 PM & 6 PM Task Scheduler jobs")
    parser.add_argument("--install", action="store_true", help="Create/update 3 PM & 6 PM scheduled tasks")
    parser.add_argument("--status", action="store_true", help="Show status of both scheduled tasks")
    parser.add_argument("--remove", action="store_true", help="Remove both scheduled tasks")
    parser.add_argument("--dry-run", action="store_true", help="Print commands without executing")
    parser.add_argument("--quiet", action="store_true", help="Suppress verbose output")
    args = parser.parse_args()

    if args.remove:
        sys.exit(remove_tasks(dry_run=args.dry_run))
    if args.status:
        sys.exit(show_status(dry_run=args.dry_run))
    sys.exit(install_tasks(dry_run=args.dry_run, quiet=args.quiet))
