# -*- coding: utf-8 -*-
"""Demo runner: reset clean state, then walk through morning -> process --mock -> report.
Pauses between steps so you can record + narrate at your own pace.
"""
import shutil
import subprocess
import sys
from pathlib import Path

BASE = Path(__file__).parent
CLEAN_XLSX = BASE / "backup" / "leads_乾淨起始版_2026-07-06.xlsx"
LEADS_XLSX = BASE / "leads.xlsx"

STEPS = [
    ("morning", ["morning"]),
    ("process --mock", ["process", "--mock"]),
    ("report", ["report"]),
]


def pause(label):
    input(f"\n>>> Press Enter to run: {label} ...")


def main():
    print("=== Reset to clean demo state ===")
    shutil.copy(CLEAN_XLSX, LEADS_XLSX)
    print(f"OK: {LEADS_XLSX.name} reset from {CLEAN_XLSX.name}")

    for label, args in STEPS:
        pause(label)
        subprocess.run([sys.executable, str(BASE / "agent.py"), *args])

    print("\n=== Demo done ===")


if __name__ == "__main__":
    main()
