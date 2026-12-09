#!/usr/bin/env python3
"""
FPY 直出版:查資料 -> 直接算 FPY/VPY/Cycle Time -> 只輸出「一份彙總檔」,
不再為每個板子產生一份大 Excel。

跟 download.py 的關係:
  - 查詢、板子分類、job 選擇、檔名規則、彙總表格式 全部沿用 download.py(同資料夾,import 使用)
  - 差別只有: 每板不寫 Excel(沒有公式、沒有 wb.save 反覆存檔),所以快很多、檔案也少
  - 全跑時彙總檔名跟 download.py 一樣是 <日期>.xlsx,可直接取代 download.py 當每日流程,
    內容是原本彙總表 + 一個新分頁「Fail明細」(Fail SN 清單、testCase、fixtureId)

輸出:
  <日期>.xlsx          彙總 / LoB 分頁 + Fail明細
  <日期>.csv           同一份彙總的純數字版(給信件/其他程式直接讀,不用解析 Excel)

需要看某板完整明細時:
  --detail                 每個板子都另外產生完整 Excel(= 原本 download.py 的輸出)
  --detail-below 0.95      只有 FPY 低於 95% 的板子才產生完整 Excel

用法(job/lob/日期參數跟 download.py 完全一樣):
    python3 fpy_summary.py
    python3 fpy_summary.py --start 2026-09-13 --end 2026-09-14
    python3 fpy_summary.py --job WYMY:YV4:MB --job WYMTN:NL:MB
    python3 fpy_summary.py --job WYMY:GOSHIN11:E-Load
    python3 fpy_summary.py --lob "LoB 1" --detail-below 0.95

只算指定 upn(完整比對、不分大小寫,可重複或逗號分隔;沒給 --job 就是全跑再依 upn 篩):
    python3 fpy_summary.py --job WYMY:YV4:MB --upn B91.10H10.0054
    python3 fpy_summary.py --job YV4:MB --upn B91.10H10.0054,B91.10H10.003G
    python3 fpy_summary.py --upn B91.10H10.0054
  指定 upn 時視為自訂範圍,檔名會加 _UPN-<upn> 後綴,不會蓋掉全跑的 <日期>.xlsx。

任意欄位篩選 --where(可重複,多個條件同時成立;欄位名稱不分大小寫) 與 --mo 捷徑:
    --mo 000010228359                       等同 --where mo=000010228359
    --where mo=000010228359,000010228360    完全相符(不分大小寫、忽略前後空白),逗號 = 或
    --where "fixtureId~T3MAX_CPU_003%"      模糊比對,只有 % 是萬用字元(底線當一般字元)
    --where failureFlag=A99 --where mfgType=XXX
  欄位不存在會印警告並跳過該 job。model/testStage 直接用 --job site:model:testStage。
  篩選條件會加進檔名後綴(_MO-... / _WHERE-...),視為自訂範圍。

每日 FPY 趨勢(--start ~ --end 依 24 小時切成每天,每天各算一次,只輸出一個檔):
    python3 fpy_summary.py --daily --start 2026-12-01 --end 2026-12-08
    python3 fpy_summary.py --daily --start 2026-12-01 --end 2026-12-08 --job YV4:MB --upn B91.10H10.0054
  輸出 <區間>_DAILY[_範圍].xlsx: 每日FPY(長表) / FPY矩陣 / Input矩陣 / Fail明細。
  期間合計用加權計算 (總Input-總Fail)/總Input。每天各查一次,長區間建議搭配 --job / --lob。
"""

import os
import re
import sys
from datetime import timedelta

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

import download as dl
from download import (
    sql, TABLES, SUMMARY_HEADERS, STD_LOOKUP, SITE_MODEL_TO_LOB, ONEDRIVE_DAILY_DIR,
    fetch_table, classify_board, get_connection_params, build_parser, resolve_jobs,
    get_window, window_tag, summary_out_path, board_out_path, build_summary,
    run_fpy_analysis, stringify_like_csv, resolve_times,
)

# fpy_summary 專用輸出位置(不影響 download.py)
dl.ONEDRIVE_DAILY_DIR = ONEDRIVE_DAILY_DIR = os.path.expanduser("~/Desktop/CDP/fpy_summary")


# ---------- 純計算(邏輯對照 download.run_fpy_analysis,不碰 Excel) ----------

def compute_metrics(df: pd.DataFrame, model: str = None, testStage: str = None):
    """回傳 (metrics, fail_detail_df)。metrics 的 key 跟 run_fpy_analysis 回傳的完全一樣。"""
    df = stringify_like_csv(df)
    df["tresult"] = df["tresult"].astype(str).str.strip()
    df = df.sort_values(by="usn", kind="stable").reset_index(drop=True)

    # ---- cycleTime: 每個 SN 一個值 ----
    _start_dt = resolve_times(df, "startTime", "startTimeLocal")
    _end_dt = resolve_times(df, "endTime", "endTimeLocal")
    _row_duration = (_end_dt - _start_dt).dt.total_seconds()

    _bad = int(_row_duration.isna().sum())
    if _bad:
        print(f"  [警告] {_bad}/{len(df)} 列的開始/結束時間無法解析,這些列不計入 cycleTime")

    cycle_map = (
        pd.DataFrame({"usn": df["usn"], "_dur": _row_duration})
        .groupby("usn")["_dur"].sum(min_count=1).round(3)
    )
    _zero_sn = int((cycle_map == 0).sum())
    if _zero_sn:
        print(f"  [警告] {_zero_sn}/{len(cycle_map)} 個 SN 的 cycleTime 恆為 0,已改為空白,不納入 CT 統計")
        cycle_map = cycle_map.where(cycle_map != 0)

    # ---- YV4/MB: PI+TD 合併成一個 cycle time ----
    pitd_both_usn = None
    pi_only_usn = []
    if model == "YV4" and testStage == "MB":
        _stage_sets = df.groupby("usn")["stage"].apply(lambda s: set(s.dropna().unique()))
        _both = _stage_sets[_stage_sets.apply(lambda s: {"PI", "TD"}.issubset(s))].index
        _pi_only = _stage_sets[_stage_sets.apply(lambda s: "PI" in s and "TD" not in s)].index
        _pi_start = (
            df.loc[df["stage"] == "PI"].assign(_s=_start_dt[df["stage"] == "PI"])
            .groupby("usn")["_s"].min()
        )
        _td_end = (
            df.loc[df["stage"] == "TD"].assign(_e=_end_dt[df["stage"] == "TD"])
            .groupby("usn")["_e"].max()
        )
        _pitd_cycle = (_td_end - _pi_start).dt.total_seconds().round(3)
        cycle_map.loc[_both] = _pitd_cycle.loc[_both]
        pitd_both_usn = set(_both)
        pi_only_usn = list(_pi_only)

    # ---- Fail / Pass 分組 ----
    sn_has_zero = set(df.loc[df["tresult"] == "0", "usn"])
    sheet2_df = df[df["usn"].isin(sn_has_zero)].copy()
    sheet2_df = sheet2_df.sort_values(["usn", "startTime"], kind="stable").reset_index(drop=True)
    sheet3_df = df[~df["usn"].isin(sn_has_zero)]

    only_zero_usn_series = sheet2_df.groupby("usn")["tresult"].apply(lambda x: (x == "0").all())
    only_zero_usn = sorted(set(only_zero_usn_series[only_zero_usn_series].index.tolist()))
    only_zero_usn_count = len(only_zero_usn)
    pi_only_not_output = set(pi_only_usn) - set(only_zero_usn)

    fail_sn_count = sheet2_df["usn"].nunique()
    pass_sn_count = sheet3_df["usn"].nunique()
    base_input_qty = fail_sn_count + pass_sn_count
    base_output_qty = base_input_qty - only_zero_usn_count - len(pi_only_not_output)

    if fail_sn_count > 0:
        _grp = sheet2_df.groupby("usn")["tresult"]
        _has0 = _grp.apply(lambda s: (s == "0").any())
        _has1 = _grp.apply(lambda s: (s == "1").any())
        ndf_count = int((_has0 & _has1).sum())
    else:
        ndf_count = 0

    fpy = (base_input_qty - fail_sn_count) / base_input_qty if base_input_qty else None
    vpy = (base_input_qty - fail_sn_count + ndf_count) / base_input_qty if base_input_qty else None
    ndf_rate = (vpy - fpy) if (fpy is not None and vpy is not None) else None

    _valid_ct = cycle_map.drop(index=[u for u in only_zero_usn if u in cycle_map.index], errors="ignore").dropna()
    if pitd_both_usn is not None:
        _valid_ct = _valid_ct[_valid_ct.index.isin(pitd_both_usn)]
    if len(_valid_ct) > 0:
        p10_sec = _valid_ct.quantile(0.1)
        p50_sec = _valid_ct.quantile(0.5)
        p90_sec = _valid_ct.quantile(0.9)
        spread_sec = p90_sec - p10_sec
    else:
        p10_sec = p50_sec = p90_sec = spread_sec = None

    # ---- Top issues: testCase 發生在幾個 usn ----
    top_issues = []
    if "testCase" in sheet2_df.columns and len(sheet2_df) > 0:
        _f = sheet2_df.loc[sheet2_df["tresult"] == "0", ["usn", "testCase"]].dropna()
        _f["testCase"] = _f["testCase"].astype(str).str.strip()
        _f = _f[_f["testCase"] != ""]
        _cnt = _f.groupby("testCase")["usn"].nunique().sort_values(ascending=False, kind="stable")
        top_issues = [(name, int(n)) for name, n in _cnt.head(3).items()]

    metrics = {
        "top_issues": top_issues,
        "base_input_qty": base_input_qty,
        "base_output_qty": base_output_qty,
        "failure_qty": fail_sn_count,
        "pass_qty": pass_sn_count,
        "ndf_count": ndf_count,
        "fpy": fpy,
        "vpy": vpy,
        "ndf_rate": ndf_rate,
        "p10_sec": p10_sec,
        "p50_sec": p50_sec,
        "p90_sec": p90_sec,
        "spread_sec": spread_sec,
    }
    return metrics, _fail_detail(sheet2_df, set(only_zero_usn))


def _fail_detail(sheet2_df, only_zero_set):
    """每個 Fail SN 一列: 類型、fail 的 testCase、fixtureId、第一次 fail 時間。"""
    cols = ["usn", "類型", "Fail次數", "Fail testCase", "fixtureId", "upn", "第一次Fail時間"]
    if sheet2_df.empty:
        return pd.DataFrame(columns=cols)

    rows = []
    for usn, g in sheet2_df.groupby("usn", sort=False):
        f = g[g["tresult"] == "0"]
        first = f.iloc[0]
        tcs = []
        if "testCase" in f.columns:
            for t in f["testCase"].dropna().astype(str).str.strip():
                if t and t not in tcs:
                    tcs.append(t)
        rows.append({
            "usn": usn,
            "類型": "只有Fail" if usn in only_zero_set else "複測後Pass(NDF)",
            "Fail次數": len(f),
            "Fail testCase": "; ".join(tcs),
            "fixtureId": first.get("fixtureId"),
            "upn": first.get("upn"),
            "第一次Fail時間": first.get("startTime"),
        })
    return pd.DataFrame(rows, columns=cols)


# ---------- 查詢 + 分板(跟 download.main 同一套規則) ----------

def parse_where(specs):
    """['col=v1,v2', 'col~pat%'] -> [(col, op, [值...])];格式錯誤直接結束。"""
    conds = []
    for spec in specs:
        m = re.match(r"^\s*([A-Za-z_][A-Za-z0-9_]*)\s*([=~])\s*(.+?)\s*$", spec)
        if not m:
            print(f"[錯誤] --where 格式不對: '{spec}' (用 欄位=值1,值2 或 欄位~樣式%)")
            sys.exit(1)
        col, op, raw = m.groups()
        vals = [v.strip() for v in raw.split(",") if v.strip()]
        if not vals:
            print(f"[錯誤] --where 沒有值: '{spec}'")
            sys.exit(1)
        conds.append((col, op, vals))
    return conds


def _like_regex(pattern):
    """只有 % 是萬用字元,其餘(含底線)都當一般字元。"""
    return re.compile(".*".join(re.escape(x) for x in pattern.split("%")), re.IGNORECASE | re.DOTALL)


def filter_where(df, conds):
    """依 --where 條件篩選(多個條件 AND;同一條件多個值 OR)。欄位不存在回傳空表。"""
    if not conds:
        return df
    out = df
    for col, op, vals in conds:
        real = next((c for c in out.columns if c.lower() == col.lower()), None)
        if real is None:
            print(f"  [警告] 資料沒有 {col} 欄位,跳過這個 job")
            return df.iloc[0:0]
        series = out[real].fillna("").astype(str).str.strip()
        if op == "=":
            wanted = {v.upper() for v in vals}
            mask = series.str.upper().isin(wanted)
        else:
            rxs = [_like_regex(v) for v in vals]
            mask = series.apply(lambda x: any(r.fullmatch(x) for r in rxs))
        before = len(out)
        out = out[mask].copy()
        print(f"  where {real}{op}{','.join(vals)}: {before} -> {len(out)} 筆")
    return out


def where_scope_tag(conds):
    parts = []
    for col, op, vals in conds:
        first = vals[0][:20] + (f"+{len(vals) - 1}" if len(vals) > 1 else "")
        if col.lower() == "mo" and op == "=":
            parts.append("MO-" + first)
        else:
            parts.append("WHERE-" + col + ("" if op == "=" else "LIKE") + "-" + first)
    return "_".join(parts[:3]) + (f"+{len(parts) - 3}" if len(parts) > 3 else "")


def filter_upn(df, upns):
    """只留 upn 完全相符的列(不分大小寫)。沒給 upns 就原樣回傳。"""
    if not upns:
        return df
    if "upn" not in df.columns:
        print("  [警告] 資料沒有 upn 欄位,跳過這個 job")
        return df.iloc[0:0]
    out = df[df["upn"].astype(str).str.strip().str.upper().isin(upns)].copy()
    print(f"  upn 篩選: {len(df)} -> {len(out)} 筆")
    return out


def split_boards(df, site, model, testStage):
    """回傳 [(board, group_df)]。"""
    if (model, testStage) != ("YV4", "MB"):
        df = df[df["stage"] == "TD"].copy()
        if df.empty:
            return []
    df["board"] = df.apply(
        lambda r: classify_board(site, model, testStage, r.get("upn"), r.get("fixtureId")), axis=1)
    if (model, testStage) == ("YV4", "MB"):
        sn_board = (df[df["stage"] == "TD"].sort_values("endTimeLocal").groupby("usn")["board"].last())
        df["board"] = df["usn"].map(sn_board).fillna(df["board"])
    return [(b, g) for b, g in df.groupby("board")]


# ---------- 輸出 ----------

def _style_header(ws):
    for c in ws[1]:
        c.font = Font(name="Arial", bold=True, color="FFFFFF")
        c.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        c.alignment = Alignment(horizontal="center")
    for col in range(1, ws.max_column + 1):
        width = max(len(str(ws.cell(row=r, column=col).value or "")) for r in range(1, min(ws.max_row, 200) + 1))
        ws.column_dimensions[get_column_letter(col)].width = min(width + 4, 60)
    ws.freeze_panes = "A2"


def add_fail_sheet(summary_path, fail_frames):
    """fail_frames: [((site, model, board), fail_df)] -> summary 檔加「Fail明細」分頁。"""
    parts = []
    for (site, model, board), fdf in fail_frames:
        if fdf is None or fdf.empty:
            continue
        x = fdf.copy()
        x.insert(0, "Board", board)
        x.insert(0, "Project", model)
        x.insert(0, "Site", site)
        parts.append(x)
    wb = openpyxl.load_workbook(summary_path)
    ws = wb.create_sheet("Fail明細")
    if parts:
        big = pd.concat(parts, ignore_index=True)
        ws.append(list(big.columns))
        for row in big.itertuples(index=False):
            ws.append([None if pd.isna(v) else v for v in row])
    else:
        ws.append(["本次範圍沒有 Fail SN"])
    _style_header(ws)
    wb.save(summary_path)


def write_csv(results, csv_path):
    rows = []
    for (site, model, board), m in results.items():
        if m is None:
            continue
        tops = list(m.get("top_issues") or [])
        inp = m.get("base_input_qty") or 0
        top_txt = [f"{n} ({c}, {c / inp:.1%})" if inp else f"{n} ({c})" for n, c in tops]
        top_txt += [""] * (3 - len(top_txt))
        rows.append({
            "Site": site, "LoB": SITE_MODEL_TO_LOB.get((site, model), ""), "Project": model, "Board": board,
            "Input Qty": m["base_input_qty"], "Output Qty": m["base_output_qty"], "Failure Qty": m["failure_qty"],
            "FPY": m["fpy"], "VPY": m["vpy"], "NDF": m["ndf_rate"],
            "P10 (sec)": m["p10_sec"], "P50 (sec)": m["p50_sec"], "P90 (sec)": m["p90_sec"],
            "Std (sec)": STD_LOOKUP.get((site, model, board)),
            "Top Issue 1": top_txt[0], "Top Issue 2": top_txt[1], "Top Issue 3": top_txt[2],
        })
    pd.DataFrame(rows).to_csv(csv_path, index=False, encoding="utf-8-sig")


# ---------- 每日 FPY(--daily) ----------

DAILY_HEADERS = ["Date", "LoB", "Site", "Project", "Board", "Input Qty", "Output Qty",
                 "Failure Qty", "FPY (%)", "VPY (%)", "NDF", "P50 (sec)"]


def daily_windows(start_dt, end_dt):
    """[(窗口起, 窗口迄, 標籤)]。從 start 起每 24 小時一段,最後一段不足 24 小時就截到 end。"""
    wins, cur = [], start_dt
    while cur < end_dt:
        nxt = min(cur + timedelta(days=1), end_dt)
        label = cur.strftime("%Y-%m-%d") + ("" if nxt - cur == timedelta(days=1) else " (partial)")
        wins.append((cur, nxt, label))
        cur = nxt
    return wins


def _key_order(k):
    return (dl._JOB_ORDER.get((k[0], k[1]), 9999), k[0], k[1], k[2])


def _fmt_matrix(ws, n_label_cols, pct):
    for row in ws.iter_rows(min_row=2, min_col=n_label_cols + 1):
        for c in row:
            if isinstance(c.value, (int, float)):
                c.number_format = "0.00%" if pct else "0"
            c.alignment = Alignment(horizontal="center")


TOP_HEADERS = ["Top Issue 1", "Top Issue 2", "Top Issue 3"]


def _top_texts(m, empty=""):
    """固定回傳 3 格: testCase (SN數, 占Input比例)"""
    inp = m.get("base_input_qty") or 0
    txt = [f"{n} ({c}, {c / inp:.1%})" if inp else f"{n} ({c})" for n, c in (m.get("top_issues") or [])]
    return (txt + [empty] * 3)[:3]


def write_daily_xlsx(path, labels, rows):
    """rows: [{label, site, model, board, m}]"""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    li = {lb: i for i, lb in enumerate(labels)}
    lob_of = lambda site, model: SITE_MODEL_TO_LOB.get((site, model), "")

    # 每日FPY(長表)
    ws = wb.create_sheet("每日FPY")
    ws.append(list(DAILY_HEADERS) + TOP_HEADERS)
    for r in sorted(rows, key=lambda r: (li[r["label"]], _key_order((r["site"], r["model"], r["board"])))):
        m = r["m"]
        ws.append([r["label"], lob_of(r["site"], r["model"]), r["site"], r["model"], r["board"],
                   m["base_input_qty"], m["base_output_qty"], m["failure_qty"],
                   m["fpy"], m["vpy"], m["ndf_rate"], m["p50_sec"]] + _top_texts(m, "-"))
        for col, fmt in ((9, "0.00%"), (10, "0.00%"), (11, "0.00%"), (12, "0.00")):
            ws.cell(row=ws.max_row, column=col).number_format = fmt
    _style_header(ws)
    for col in range(len(DAILY_HEADERS) + 1, len(DAILY_HEADERS) + 4):
        ws.column_dimensions[get_column_letter(col)].width = 45

    # 矩陣
    cell = {(r["label"], (r["site"], r["model"], r["board"])): r["m"] for r in rows}
    keys = sorted({(r["site"], r["model"], r["board"]) for r in rows}, key=_key_order)
    for title, pct in (("FPY矩陣", True), ("Input矩陣", False)):
        ws = wb.create_sheet(title)
        ws.append(["LoB", "Site", "Project", "Board"] + labels + ["期間合計"])
        for k in keys:
            vals, tin, tfail = [], 0, 0
            for lb in labels:
                m = cell.get((lb, k))
                if m is None:
                    vals.append("-")
                    continue
                tin += m["base_input_qty"]
                tfail += m["failure_qty"]
                vals.append(m["fpy"] if pct and m["fpy"] is not None else
                            (m["base_input_qty"] if not pct else "-"))
            total = ((tin - tfail) / tin if tin else "-") if pct else tin
            ws.append([lob_of(k[0], k[1]), k[0], k[1], k[2]] + vals + [total])
        _style_header(ws)
        _fmt_matrix(ws, 4, pct)
    wb.save(path)


def write_daily_csv(path, rows):
    out = []
    for r in rows:
        m = r["m"]
        out.append({"Date": r["label"], "LoB": SITE_MODEL_TO_LOB.get((r["site"], r["model"]), ""),
                    "Site": r["site"], "Project": r["model"], "Board": r["board"],
                    "Input Qty": m["base_input_qty"], "Output Qty": m["base_output_qty"],
                    "Failure Qty": m["failure_qty"], "FPY": m["fpy"], "VPY": m["vpy"],
                    "NDF": m["ndf_rate"], "P50 (sec)": m["p50_sec"],
                    **dict(zip(TOP_HEADERS, _top_texts(m)))})
    pd.DataFrame(out).to_csv(path, index=False, encoding="utf-8-sig")


# ---------- 查詢迴圈 ----------

def iter_boards(connection, jobs, overrides, upns, start_str, end_str, conds=None):
    """依序查每個 job / override,逐板 yield (site, model, testStage, board, group_df, slot)。"""
    for site, model, testStage in jobs:
        print(f"=== site={site}  model={model}  testStage={testStage} ===")
        df = fetch_table(connection, TABLES[site], model, testStage, start_str, end_str)
        print(f"  取得 {len(df)} 筆資料")
        df = filter_where(filter_upn(df, upns), conds)
        if df.empty:
            print("  沒有資料,跳過")
            continue
        for board, g in split_boards(df, site, model, testStage):
            yield site, model, testStage, board, g, (site, model, testStage)

    for site, model, testStage, override_stage, board_label in overrides:
        print(f"=== site={site} model={model} teststage={testStage} stage={override_stage} -> board={board_label} ===")
        df = fetch_table(connection, TABLES[site], model, testStage, start_str, end_str,
                         stages=(override_stage,))
        print(f"  取得 {len(df)} 筆資料")
        df = filter_where(filter_upn(df, upns), conds)
        if df.empty:
            print("  沒有資料,跳過")
            continue
        yield site, model, testStage, board_label, df, (site, model, board_label)


# ---------- main ----------

def main():
    parser = build_parser()
    parser.add_argument("--detail", action="store_true",
                        help="每個板子都另外產生完整 Excel(原本 download.py 的輸出)")
    parser.add_argument("--detail-below", type=float, default=None, metavar="FPY",
                        help="只有 FPY 低於此值(例如 0.95)的板子才產生完整 Excel")
    parser.add_argument("--no-csv", action="store_true", help="不輸出 csv")
    parser.add_argument("--upn", action="append", default=[], metavar="UPN",
                        help="只算這些 upn(可重複或逗號分隔),例如 B91.10H10.0054")
    parser.add_argument("--where", action="append", default=[], metavar="COL=VAL",
                        help="任意欄位篩選,可重複(同時成立)。欄位=值1,值2 完全相符;欄位~樣式%% 模糊比對。"
                             "例如 --where mo=000010228359 --where \"fixtureId~T3MAX_CPU_003%%\"")
    parser.add_argument("--mo", action="append", default=[], metavar="MO",
                        help="--where mo=... 的捷徑,可重複或逗號分隔")
    parser.add_argument("--daily", action="store_true",
                        help="列出 --start~--end 區間內每天的 FPY(每 24 小時一段,需同時給 --start/--end)")
    args = parser.parse_args()

    sel = resolve_jobs(args)
    upns = [u.strip().upper() for item in args.upn for u in item.split(",") if u.strip()]
    where_specs = list(args.where)
    for item in args.mo:
        mos = [x.strip() for x in item.split(",") if x.strip()]
        if mos:
            where_specs.append("mo=" + ",".join(mos))
    conds = parse_where(where_specs)

    extra_tags = []
    if upns:
        extra_tags.append("UPN-" + "-".join(upns[:2]) + (f"+{len(upns) - 2}" if len(upns) > 2 else ""))
    if conds:
        extra_tags.append(where_scope_tag(conds))
    if extra_tags:
        sel["custom"] = True
        sel["scope"] = ((sel["scope"] + "_") if sel["scope"] else "ALL_") + "_".join(extra_tags)
        sel["scope"] = "".join(c for c in sel["scope"] if c.isalnum() or c in "_+-.")
    if args.daily:
        if not (args.start and args.end):
            print("[錯誤] --daily 需要同時給 --start 和 --end")
            sys.exit(1)
        sel["custom"] = True
        sel["scope"] = "DAILY" + (("_" + sel["scope"]) if sel["scope"] else "")
        if args.detail or args.detail_below is not None:
            print("[提醒] --daily 模式不產生各板明細,--detail/--detail-below 忽略")

    jobs, overrides = sel["normal"], sel["overrides"]

    os.makedirs(ONEDRIVE_DAILY_DIR, exist_ok=True)
    start_dt, end_dt = get_window(args)
    start_str = start_dt.strftime("%Y-%m-%d %H:%M:%S")
    end_str = end_dt.strftime("%Y-%m-%d %H:%M:%S")
    date_tag = window_tag(start_dt, end_dt)

    print(f"查詢窗口: {start_str}  ~  {end_str}")
    print(f"模式: {'自訂範圍 ' + sel['scope'] if sel['custom'] else '全跑'}")
    if upns:
        print(f"upn 篩選: {upns}")
    if conds:
        where_txt = [c + o + ",".join(v) for c, o, v in conds]
        print(f"where 篩選: {where_txt}")

    host, http_path, token = get_connection_params()
    print("連線 Databricks SQL Warehouse ...")
    connection = sql.connect(server_hostname=host, http_path=http_path, access_token=token)

    # ---- 每日模式 ----
    if args.daily:
        wins = daily_windows(start_dt, end_dt)
        labels = [w[2] for w in wins]
        print(f"每日模式: {len(wins)} 個窗口 x {len(jobs) + len(overrides)} 個 job = "
              f"約 {len(wins) * (len(jobs) + len(overrides))} 次查詢")
        rows, fail_frames = [], []
        try:
            for ws_dt, we_dt, label in wins:
                print(f"##### {label}: {ws_dt:%Y-%m-%d %H:%M} ~ {we_dt:%Y-%m-%d %H:%M} #####")
                for site, model, testStage, board, g, _slot in iter_boards(
                        connection, jobs, overrides, upns,
                        ws_dt.strftime("%Y-%m-%d %H:%M:%S"), we_dt.strftime("%Y-%m-%d %H:%M:%S"), conds):
                    m, fdf = compute_metrics(g.copy(), model, testStage)
                    rows.append({"label": label, "site": site, "model": model, "board": board, "m": m})
                    if not fdf.empty:
                        fdf = fdf.copy()
                        fdf.insert(0, "Date", label)
                        fail_frames.append(((site, model, board), fdf))
                    fpy = m["fpy"]
                    print(f"  [{board}] Input={m['base_input_qty']} Fail={m['failure_qty']} "
                          f"FPY={'-' if fpy is None else f'{fpy:.2%}'}")
        finally:
            connection.close()

        out_path = summary_out_path(date_tag, sel)
        print(f"產生每日 FPY -> {out_path}")
        write_daily_xlsx(out_path, labels, rows)
        add_fail_sheet(out_path, fail_frames)
        print(f"已存成: {out_path}")
        if not args.no_csv:
            csv_path = os.path.splitext(out_path)[0] + ".csv"
            write_daily_csv(csv_path, rows)
            print(f"已存成: {csv_path}")
        return

    # ---- 一般模式(單一窗口) ----
    results = {}
    fail_frames = []
    hit_slots = set()   # 有資料的 slot,指定 upn 且沒給 --job 時用來限縮彙總表列

    try:
        for site, model, testStage, board, g, slot in iter_boards(
                connection, jobs, overrides, upns, start_str, end_str, conds):
            hit_slots.add(slot)
            metrics, fail_df = compute_metrics(g.copy(), model, testStage)
            results[(site, model, board)] = metrics
            fail_frames.append(((site, model, board), fail_df))
            fpy = metrics["fpy"]
            print(f"  [{board}] Input={metrics['base_input_qty']} Fail={metrics['failure_qty']} "
                  f"FPY={'-' if fpy is None else f'{fpy:.2%}'}")
            want_detail = args.detail or (
                args.detail_below is not None and fpy is not None and fpy < args.detail_below)
            if want_detail:
                out_path = board_out_path(site, date_tag, model, board, sel)
                run_fpy_analysis(g.copy(), out_path, model, testStage)
                print(f"    明細已存成: {out_path}")
    finally:
        connection.close()

    summary_path = summary_out_path(date_tag, sel)
    print(f"產生彙總表 -> {summary_path}")
    allowed = sel["allowed"]
    if (upns or conds) and allowed is None:
        allowed = hit_slots   # 全跑 + upn 篩選: 只列有資料的板子,不要一堆 '-' 列
    build_summary(results, summary_path, allowed)
    add_fail_sheet(summary_path, fail_frames)
    print(f"已存成: {summary_path}")

    if not args.no_csv:
        csv_path = os.path.splitext(summary_path)[0] + ".csv"
        write_csv(results, csv_path)
        print(f"已存成: {csv_path}")


if __name__ == "__main__":
    main()
