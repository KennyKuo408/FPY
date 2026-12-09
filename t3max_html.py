#!/usr/bin/env python3
"""輸出 T3MAX 今日 FPY 的 HTML 表格 (stdout) 與 csv 路徑 (stderr)。失敗時 exit 1。"""
import csv, glob, os, sys, html
from datetime import datetime, timedelta, timezone

today = datetime.now(timezone(timedelta(hours=8)))
base = os.path.join(os.path.dirname(os.path.abspath(__file__)), "T3MAX")
folder = next((p for f in ("%Y-%m-%d", "%Y%m%d", "%Y_%m_%d")
               if os.path.isdir(p := os.path.join(base, today.strftime(f)))), None)
if not folder:
    sys.exit(f"找不到 T3MAX/{today:%Y-%m-%d} 資料夾")
files = sorted(glob.glob(os.path.join(folder, "*.csv")))
if not files:
    sys.exit(f"{folder} 內沒有 csv")
COLS = ["Site","Project","Board","Input Qty","Output Qty","Failure Qty","FPY (%)","VPY (%)","NDF","P10 (sec)","P50 (sec)","P90 (sec)"]
TXT = COLS[:3]
rows = list(csv.DictReader(open(files[0], encoding="utf-8-sig")))
def fmt(c, v):
    if c in TXT: return html.escape(v)
    x = float(v)
    if c == "FPY (%)" or c == "VPY (%)": return f"{x*100:.1f}" if x <= 1 else f"{x:.1f}"
    return f"{x:.2f}" if c.startswith("P") else f"{x:g}"
a = lambda c: "left" if c in TXT else "right"
out = ['<table border="1" cellpadding="4" cellspacing="0" style="border-collapse:collapse"><thead><tr>']
out += [f'<th align="{a(c)}">{c}</th>' for c in COLS] + ["</tr></thead><tbody>"]
for r in rows:
    out.append("<tr>" + "".join(f'<td align="{a(c)}">{fmt(c, r[c])}</td>' for c in COLS) + "</tr>")
out.append("</tbody></table>")
print("".join(out))
print(f"CSV: {os.path.relpath(files[0], os.path.dirname(base))}", file=sys.stderr)
