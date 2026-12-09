#!/usr/bin/env python3
"""fpy_summary 的含重測版: 區間內有測試就計入, 不排除以前測過的 SN"""
import os, sys

import pandas as pd

import download as dl
import fpy_summary as fs
import fpy_menu


def fetch_all(connection, table_name, model, testStage, start_str, end_str, stages=("TD", "PI")):
    """同 download.fetch_table, 只拿掉 NOT EXISTS 條件"""
    stage_list_sql = ",".join(f"'{s}'" for s in stages)
    query = f"""
        SELECT * FROM {table_name} AS t
        WHERE UPPER(t.model) RLIKE %(model)s
            AND UPPER(t.testStage) LIKE %(testStage)s
            AND t.stage IN ({stage_list_sql})
            AND UPPER(t.fixtureId) NOT LIKE '%DOA%'
            AND t.startTime >= %(start)s
            AND t.startTime <  %(end)s
        ORDER BY t.endTimeLocal ASC
    """
    cursor = connection.cursor()
    cursor.execute(query, {
        "model": f"(^|[^A-Z0-9]){model.upper()}($|[^A-Z0-9])",
        "testStage": testStage.upper(),
        "start": start_str,
        "end": end_str,
    })
    columns = [d[0] for d in cursor.description]
    return pd.DataFrame(cursor.fetchall(), columns=columns)


fs.fetch_table = fetch_all
dl.ONEDRIVE_DAILY_DIR = fs.ONEDRIVE_DAILY_DIR = (
    os.environ.get("OUT_DIR") or os.path.expanduser("~/Desktop/CDP/fpy_all"))

if __name__ == "__main__":
    if len(sys.argv) > 1:
        fs.main()
    else:
        try:
            fpy_menu.main("fpy_all.py")
        except (KeyboardInterrupt, EOFError):
            sys.exit("\n已取消")
