#!/usr/bin/env python3
"""download.py 的含重測版 (每個板子一份完整 Excel)"""
import os, sys

import download as dl
from fpy_all import fetch_all
import board_report

dl.fetch_table = fetch_all
dl.ONEDRIVE_DAILY_DIR = os.environ.get("OUT_DIR") or os.path.expanduser("~/Desktop/CDP/daily_all")

if __name__ == "__main__":
    if len(sys.argv) > 1:
        dl.main()
    else:
        try:
            board_report.main("board_report_all.py")
        except (KeyboardInterrupt, EOFError):
            sys.exit("\n已取消")
