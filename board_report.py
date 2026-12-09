#!/usr/bin/env python3
"""download.py 的互動選單 (每個板子一份完整 Excel), 選擇流程沿用 fpy_menu.py"""
import os, shlex, subprocess, sys

from fpy_menu import HERE, LOBS, SITES, ask, ask_multi, ask_numbers, ask_window, find_boards


def main(script="download.py"):
    start_dt, end_dt = ask_window()
    start, end = (d.strftime("%Y-%m-%d %H:%M") for d in (start_dt, end_dt))
    print(f"區間: {start} ~ {end}")

    lobs = ask_multi("LoB 1=Fiona 2=Monica 3=Amber (Enter=全部)", list(LOBS))
    picked = ask_multi("工廠 1=WYMTN 2=WYMY 3=WMX (可多選; Enter=全部)", list(SITES),
                       {name: no for no, name in SITES.items()})

    boards = find_boards([SITES[no] for no in picked], lobs, start, end)
    if not boards:
        sys.exit("這段時間沒有生產資料")
    for i, ((model, name), found) in enumerate(boards, 1):
        print(f"{i:>3}. {model:<12} {name:<14} [{','.join(found)}]")

    cmd = ["--start", start, "--end", end]
    for i in ask_numbers(len(boards)):
        (model, name), found = boards[i]
        for site in found:
            cmd += ["--job", f"{site}:{model}:{name}"]

    for flag in ("--upn", "--mo"):
        value = ask(f"{flag} (多個用逗號; Enter=忽略)")
        if value:
            cmd += [flag, value]

    print(f"\npython3 {script}", shlex.join(cmd))
    ask("Enter 開始執行, Ctrl+C 取消")
    sys.exit(subprocess.call([sys.executable, os.path.join(HERE, script)] + cmd))


if __name__ == "__main__":
    try:
        main()
    except (KeyboardInterrupt, EOFError):
        sys.exit("\n已取消")
