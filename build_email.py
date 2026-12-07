#!/usr/bin/env python3
"""LoB FPY 郵件產生器（取代 /lob-fpy-report-unified 中的資料處理邏輯）

用法：
  python build_email.py [--sections daily,weekly,monthly] [--test]
      → out/meta.json、out/email.html，stdout 印出 meta（精簡 JSON）
  python build_email.py --links '{"daily":"<web_url>","weekly":"<web_url>"}'
      → 把雲端連結填進 out/email.html，未給連結的區段移除連結行
"""
import argparse, csv, json, os, sys
from datetime import datetime, timedelta, date
from zoneinfo import ZoneInfo

ROOT = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(ROOT, "out")
KENNY = "Kenny_Kuo@wiwynn.com"
TO = ["Will_Fang@wiwynn.com"]
CC = ["Jim_Lai@wiwynn.com", "Diarmuid_Chang@wiwynn.com",
      "Kelly_Tsai@wiwynn.com", "Kevin_KM_Liu@wiwynn.com"]
ORDER = ["daily", "weekly", "monthly"]

LOB1 = {"YV4", "NL", "GC", "EMR T3", "OLPC 2"}
LOB2 = {"C41A8", "M1120", "C219B", "S2295", "C2195", "S229B"}
LOB3 = {"NANAKA", "GOSHIN11", "TETON2", "TETON3", "TETON3PDS", "TETON2PDS", "T3I"}

STYLE = ("<style>"
         "table.f{border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:12px}"
         ".f th{background:#1f3864;color:#fff;border:1px solid #999;padding:4px 8px;text-align:center}"
         ".f td{border:1px solid #999;padding:4px 8px;text-align:right}"
         ".f td.t{text-align:left}"
         ".f td.g{background:#e7e6e6;font-weight:bold;text-align:left}"
         ".f td.o{background:#ffc000;color:#000}"
         ".f td.r{background:#f00;color:#fff;font-weight:bold}"
         "p.h{font-size:16px;font-weight:bold;color:#1f3864}"
         "hr{border:0;border-top:2px solid #1f3864;margin:28px 0}"
         "</style>")


def esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def norm(s):
    return (s or "").strip().upper()


def lob_of(project):
    p = norm(project)
    if p in LOB1:
        return 1
    if p in LOB2:
        return 2
    return 3


def standard(site, project, board):
    """回傳 (標準, 是否為預設標準)"""
    s, p, b = norm(site), norm(project), norm(board)
    lob = lob_of(project)
    if lob == 1:
        if p == "YV4":
            return 92, False
        if s == "WYMY" and p == "GC" and b in ("FDPB", "RDPB"):
            return 93, False
        return 91, True
    if lob == 2:
        return 95, False
    if p in ("TETON2PDS", "TETON3PDS"):
        return 96, False
    return 90, True


def num(v):
    v = (v or "").strip().rstrip("%").strip()
    try:
        return float(v)
    except ValueError:
        return None


def fpy_color(v, std):
    x = num(v)
    if x is None:
        return ""
    if x < std - 3:
        return "r"
    if x < std:
        return "o"
    return ""


def ndf_color(v):
    x = num(v)
    if x is None:
        return ""
    if x > 5:
        return "r"
    if x > 3:
        return "o"
    return ""


def pct(v):
    v = (v or "").strip()
    return v if v.endswith("%") else v + "%"


def section_defs(today):
    y = today - timedelta(days=1)
    dow = today.isoweekday()
    ws, we = today - timedelta(days=dow + 6), today - timedelta(days=dow)
    first = today.replace(day=1)
    lm = (first - timedelta(days=1)).replace(day=1)
    ym = lm.strftime("%Y%m")
    return {
        "daily": dict(
            folder=f"reports/{y:%Y%m%d}/", data="summary.csv", lob="LoB.xlsx", lob_required=True,
            cloud=f"LoB_{y:%Y%m%d}.xlsx", sub=f"Daily FPY {y:%Y-%m-%d}",
            fail="Daily LoB1 FPY 未寄出", label="每日報告 Daily",
            title=f"{y:%Y-%m-%d} Executive Summary", cover="當日", none="本日",
            period=f"{y:%Y-%m-%d}"),
        "weekly": dict(
            folder=f"reports/weekly/{ws:%Y%m%d}/", data="weekly_summary.csv",
            lob="weekly_summary.xlsx", lob_required=True,
            cloud=f"LoB_weekly_{ws:%Y%m%d}.xlsx", sub=f"Weekly FPY {ws:%m/%d}-{we:%m/%d}",
            fail="Weekly LoB1 FPY 未寄出", label="每週報告 Weekly",
            title=f"{ws:%Y-%m-%d} ~ {we:%Y-%m-%d} Executive Summary", cover="當周", none="本週",
            period=f"{ws:%Y-%m-%d} ~ {we:%Y-%m-%d}"),
        "monthly": dict(
            folder=f"reports/monthly/{ym}/", data="monthly_summary.csv", lob="LoB.xlsx",
            lob_required=False, cloud=f"LoB_monthly_{ym}.xlsx", sub=f"Monthly FPY {lm:%Y-%m}",
            fail="Monthly LoB1 FPY 未寄出", label="每月報告 Monthly",
            title=f"{lm:%Y-%m} Executive Summary", cover="當月", none="本月",
            period=f"{lm:%Y-%m}"),
    }


def read_csv(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = [r for r in csv.reader(f) if any(c.strip() for c in r)]
    if not rows:
        return [], []
    return rows[0], rows[1:]


def build_section(key, d):
    """回傳 (html 或 None, report, notify 或 None, skip_reason 或 None)"""
    data_path = os.path.join(ROOT, d["folder"] + d["data"])
    lob_path = os.path.join(ROOT, d["folder"] + d["lob"])
    rel_data, rel_lob = d["folder"] + d["data"], d["folder"] + d["lob"]
    rep = {"section": key, "period": d["period"], "data_file": rel_data}

    if not os.path.isfile(data_path):
        reason = f"找不到資料檔 {rel_data}"
        return None, rep, {"subject": d["fail"], "body": f"{reason}（查找路徑：{rel_data}）"}, reason
    header, rows = read_csv(data_path)
    h = [c.strip() for c in header]
    ix = lambda name, default: h.index(name) if name in h else default
    iS, iP, iB = ix("Site", 0), ix("Project", 1), ix("Board", 2)
    iF, iN = ix("FPY (%)", 6), ix("NDF", 8)
    ncol = len(h)
    keep = [i for i, c in enumerate(h) if not c.lower().startswith("top issue")]
    rows = [r + [""] * (ncol - len(r)) for r in rows]
    kept = [r for r in rows if norm(r[iB]) != "UNKNOWN"]
    rep["rows"], rep["ignored_unknown"] = len(kept), len(rows) - len(kept)
    if not kept:
        reason = f"{rel_data} 沒有資料列（忽略 Unknown Board 後）"
        return None, rep, {"subject": d["fail"], "body": f"{reason}（查找路徑：{rel_data}）"}, reason

    notify = None
    has_lob = os.path.isfile(lob_path)
    rep["lob_file"] = rel_lob if has_lob else None
    rep["lob_size"] = os.path.getsize(lob_path) if has_lob else None
    if not has_lob and d["lob_required"]:
        notify = {"subject": d["fail"], "body": f"缺少 {rel_lob}（資料檔 {rel_data} 存在），本區段無雲端附件"}
    if not has_lob and not d["lob_required"]:
        rep["lob_note"] = "無 LoB.xlsx，未附檔"

    groups = {1: [], 2: [], 3: []}
    unknown_proj, defaults = [], []
    cnt = {"fpy_r": 0, "fpy_o": 0, "ndf_r": 0, "ndf_o": 0}
    reds = {1: [], 2: [], 3: []}
    for r in kept:
        site, proj, board = r[iS].strip(), r[iP].strip(), r[iB].strip()
        lob = lob_of(proj)
        p = norm(proj)
        if lob == 3 and p not in LOB3 and proj not in unknown_proj:
            unknown_proj.append(proj)
        std, is_def = standard(site, proj, board)
        if is_def and [site, proj, board, std] not in defaults:
            defaults.append([site, proj, board, std])
        fc, nc = fpy_color(r[iF], std), ndf_color(r[iN])
        if fc:
            cnt["fpy_" + fc] += 1
        if nc:
            cnt["ndf_" + nc] += 1
        if fc == "r":
            reds[lob].append(f"{site} / {proj} / {board}：FPY {pct(r[iF])}（標準 {std}%）")
        tds = []
        for i in keep:
            v = esc(r[i].strip())
            cls = "t" if i in (iS, iP, iB) else (fc if i == iF else nc if i == iN else "")
            tds.append(f"<td class={cls}>{v}</td>" if cls else f"<td>{v}</td>")
        groups[lob].append("<tr>" + "".join(tds) + "</tr>")

    # Executive Summary
    lob_cnt = {k: len(v) for k, v in groups.items()}
    n_combo = len({(norm(r[iS]), norm(r[iP]), norm(r[iB])) for r in kept})
    li = [f"{d['cover']}涵蓋 {n_combo} 個 Site/Project/Board 組合；"
          + "、".join(f"LoB {k}：{v} 列" for k, v in lob_cnt.items() if v)]
    if any(reds.values()):
        for k in (1, 2, 3):
            if reds[k]:
                li.append(f"LoB {k}：" + "；".join(esc(x) for x in reds[k]))
    else:
        li.append(f"{d['none']}無 FPY 紅色異常項目")

    th = "<tr>" + "".join(f"<th>{esc(h[i])}</th>" for i in keep) + "</tr>"
    body = []
    for k in (1, 2, 3):
        if groups[k]:
            body.append(f"<tr><td class=g colspan={len(keep)}>LoB {k}</td></tr>")
            body.extend(groups[k])
    html = (f"<p class=h>{d['label']}</p><p>{d['title']}</p>"
            "<ul>" + "".join(f"<li>{x}</li>" for x in li) + "</ul><br>"
            "<table class=f>" + th + "".join(body) + "</table>"
            + (f"<!--LINK:{key}-->" if has_lob else ""))

    rep.update({"lob_rows": lob_cnt, **cnt, "unknown_projects": unknown_proj,
                "default_standard": defaults})
    return html, rep, notify, None


def cmd_build(args):
    today = datetime.now(ZoneInfo("Asia/Taipei")).date()
    if args.sections:
        secs = [s for s in ORDER if s in {x.strip().lower() for x in args.sections.split(",")}]
        mode = "manual"
    else:
        secs = ["daily"]
        if today.isoweekday() == 1:
            secs.append("weekly")
        if today.day == 1:
            secs.append("monthly")
        mode = "auto"
    defs = section_defs(today)

    parts, reports, notifies, skipped, uploads, subs = [], [], [], [], [], []
    abort = False
    for s in secs:
        d = defs[s]
        html, rep, notify, skip = build_section(s, d)
        reports.append(rep)
        if notify:
            notifies.append(notify)
        if skip:
            skipped.append({"section": s, "reason": skip})
            if s == "daily":
                abort = True
                break
            continue
        parts.append(html)
        subs.append(d["sub"])
        if rep.get("lob_file"):
            uploads.append({"section": s, "path": rep["lob_file"], "cloud_name": d["cloud"],
                            "fail_subject": d["fail"]})

    meta = {"mode": mode, "test": args.test, "today": today.isoformat(), "sections": secs,
            "abort": abort, "notify_kenny": notifies, "skipped": skipped, "report": reports}
    if not abort and parts:
        subject = " ＋ ".join(subs)
        meta.update({
            "subject": ("[測試] " if args.test else "") + subject,
            "to": [KENNY] if args.test else TO,
            "cc": [] if args.test else CC,
            "uploads": uploads,
            "email_html": "out/email.html",
        })
        os.makedirs(OUT, exist_ok=True)
        with open(os.path.join(OUT, "email.html"), "w", encoding="utf-8") as f:
            f.write(STYLE + "<hr>".join(parts))
    else:
        meta["abort"] = True
    os.makedirs(OUT, exist_ok=True)
    with open(os.path.join(OUT, "meta.json"), "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False, indent=1)
    brief = json.loads(json.dumps(meta))
    for r in brief["report"]:
        if "default_standard" in r:
            r["default_standard"] = len(r["default_standard"])
    print(json.dumps(brief, ensure_ascii=False, separators=(",", ":")))


def cmd_links(args):
    links = json.loads(args.links)
    with open(os.path.join(OUT, "meta.json"), encoding="utf-8") as f:
        meta = json.load(f)
    p = os.path.join(OUT, "email.html")
    with open(p, encoding="utf-8") as f:
        html = f.read()
    att = []
    for u in meta.get("uploads", []):
        s, name = u["section"], u["cloud_name"]
        url = links.get(s)
        if url:
            rep = (f"<p>詳細資料請見雲端連結 {name}</p>"
                   f"<p>雲端檔案連結：<a href=\"{esc(url)}\">{name}（OneDrive）</a></p>")
            att.append({"filename": name, "web_url": url})
        else:
            rep = ""
        html = html.replace(f"<!--LINK:{s}-->", rep)
    with open(p, "w", encoding="utf-8") as f:
        f.write(html)
    print(json.dumps({"attachments": att, "bytes": len(html.encode())}, ensure_ascii=False))


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--sections", help="daily,weekly,monthly（不給則自動判斷）")
    ap.add_argument("--test", action="store_true")
    ap.add_argument("--links", help='JSON，例如 {"daily":"https://..."}')
    a = ap.parse_args()
    cmd_links(a) if a.links else cmd_build(a)
