#!/usr/bin/env python3
"""fpy_summary.py 的互動選單: 問條件 -> 列出有生產的板子 -> 組參數執行"""
import os, re, shlex, subprocess, sys, unicodedata
from argparse import Namespace

from download import TABLES, STAGE_OVERRIDE_JOBS, sql, get_connection_params, get_window

HERE = os.path.dirname(os.path.abspath(__file__))
LOBS = {"1": "FIONA", "2": "MONICA", "3": "AMBER"}
SITES = {"1": "WYMTN", "2": "WYMY", "3": "WMX"}
DAY_START = "07:00"   # 只填日期時的預設時間


def ask(prompt):
    # 全形數字/逗號/空白自動轉半形
    return unicodedata.normalize("NFKC", input(f"{prompt}: ")).strip()


def split(text):
    return [x for x in re.split(r"[,\s]+", text) if x]


def ask_multi(prompt, valid, alias=None):
    while True:
        picked = [x.upper() for x in split(ask(prompt))]
        picked = [c for x in picked for c in (x if x.isdigit() else [x])]   # 123 = 1,2,3
        picked = [(alias or {}).get(x, x) for x in picked]                  # 名稱 -> 編號
        if all(x in valid for x in picked):
            return list(dict.fromkeys(picked)) or list(valid)
        print("  輸入錯誤,可用:", ", ".join(valid))


def fix_date(text):
    """20261130 1900 -> 2026-11-30 19:00"""
    text = re.sub(r"^(\d{4})(\d{2})(\d{2})(?!\d)", r"\1-\2-\3", text)
    return re.sub(r"\s+(\d{2})(\d{2})$", r" \1:\2", text)


def ask_window():
    while True:
        start = fix_date(ask("--start (YYYYMMDD [HHMM], 預設 0700)"))
        end = fix_date(ask("--end   (YYYYMMDD [HHMM], 預設 0700)"))
        if bool(start) == bool(end):
            try:
                return get_window(Namespace(start=start, end=end, time=DAY_START))
            except (ValueError, SystemExit):
                pass
        print("  請重填 (兩個都填,或兩個都 Enter 用預設區間)")


def override_label(site, model, test_stage, stage):
    """符合 E-Load 這類特殊 job 就回傳名稱,否則 None"""
    for o_site, o_model, o_test_stage, o_stage, label in STAGE_OVERRIDE_JOBS:
        if (site == o_site and test_stage.upper() == o_test_stage.upper()
                and (stage or "").upper() == o_stage.upper()
                and re.search(f"(^|[^A-Z0-9]){o_model.upper()}($|[^A-Z0-9])", model.upper())):
            return o_model, label
    return None


def find_boards(sites, lobs, start, end):
    host, http_path, token = get_connection_params()
    params = {"start": start, "end": end}
    likes = []
    for n in lobs:
        params[f"c{n}"] = f"%{LOBS[n]}%"
        likes.append(f"UPPER(customer) LIKE %(c{n})s")
    boards = {}

    def add(model, name, site):
        found = boards.setdefault((model, name), [])
        if site not in found:
            found.append(site)

    with sql.connect(server_hostname=host, http_path=http_path, access_token=token) as conn:
        with conn.cursor() as cur:
            for site in sites:
                print(f"查詢 {site} ...")
                cur.execute(f"""
                    SELECT model, testStage, stage FROM {TABLES[site]}
                    WHERE ({' OR '.join(likes)})
                      AND startTime >= %(start)s AND startTime < %(end)s
                    GROUP BY model, testStage, stage""", params)
                for model, test_stage, stage in cur.fetchall():
                    if not (model and test_stage):
                        continue
                    model, test_stage = model.strip(), test_stage.strip()
                    add(model.upper(), test_stage.upper(), site)
                    special = override_label(site, model, test_stage, stage)
                    if special:
                        add(special[0], special[1], site)
    return sorted(boards.items())


def ask_numbers(count):
    while True:
        picked, ok = [], True
        for part in split(ask("板子編號 (例 1,3,5-8; Enter=全部)")):
            m = re.fullmatch(r"(\d+)(?:-(\d+))?", part)
            a, b = (int(m[1]), int(m[2] or m[1])) if m else (0, 0)
            ok = ok and 1 <= a <= b <= count
            if ok:
                picked += range(a - 1, b)
        if ok:
            return list(dict.fromkeys(picked)) or list(range(count))
        print(f"  請輸入 1~{count}")


def main(script="fpy_summary.py"):
    start_dt, end_dt = ask_window()
    start, end = (d.strftime("%Y-%m-%d %H:%M") for d in (start_dt, end_dt))
    print(f"區間: {start} ~ {end}")

    lobs = ask_multi("LoB 1=Fiona 2=Monica 3=Amber (Enter=全部)", list(LOBS))
    picked = ask_multi("工廠 1=WYMTN 2=WYMY 3=WMX (可多選; Enter=全部)", list(SITES),
                       {name: no for no, name in SITES.items()})
    sites = [SITES[no] for no in picked]

    boards = find_boards(sites, lobs, start, end)
    if not boards:
        sys.exit("這段時間沒有生產資料")
    for i, ((model, name), found) in enumerate(boards, 1):
        print(f"{i:>3}. {model:<12} {name:<14} [{','.join(found)}]")

    cmd = ["--start", start, "--end", end]
    for i in ask_numbers(len(boards)):
        (model, name), found = boards[i]
        for site in found:
            cmd += ["--job", f"{site}:{model}:{name}"]

    print("以下條件 Enter=忽略; 多個值用逗號; % 為模糊比對")
    print("注意: tresult / testCase 會先篩資料再算,FPY 會失真")
    for col in ("tresult", "fixtureId", "testCase"):
        value = ask(f"--{col}")
        if value:
            cmd += ["--where", f"{col}{'~' if '%' in value else '='}{value}"]
    for flag in ("--upn", "--mo"):
        value = ask(flag)
        if value:
            cmd += [flag, value]
    if ask("--daily? (y/N)").lower() == "y":
        cmd.append("--daily")

    print(f"\npython3 {script}", shlex.join(cmd))
    ask("Enter 開始執行, Ctrl+C 取消")
    sys.exit(subprocess.call([sys.executable, os.path.join(HERE, script)] + cmd))


if __name__ == "__main__":
    try:
        main()
    except (KeyboardInterrupt, EOFError):
        sys.exit("\n已取消")
