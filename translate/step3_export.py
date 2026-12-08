# -*- coding: utf-8 -*-
r"""
step3: 导出结果
===============

分批 SELECT (不含"大字段"列) -> 流式写文件:
  默认 xlsx (xlsxwriter constant_memory，18 万行内存可控)
  --csv 则输出 CSV(更快，Excel 可直接打开)

导出列: 流程编码 / 流程模板名称 / 流程模板ID / 流程标题 / 流程实例ID / 流程说明
注意: Excel 单元格上限 32767 字符，超长自动截断并记录。

用法:
  python step3_export.py
  python step3_export.py --csv
  python step3_export.py --out D:\xxx\result.xlsx
"""

import os
import sys
import time
import argparse

import pymysql

from db_common import DATABASE, TABLE, OUT_XLSX, OUT_CSV, log, get_conn

EXPORT_COLUMNS = ["流程编码", "流程模板名称", "流程模板ID", "流程标题", "流程实例ID", "流程说明"]
FETCH = 10000          # 每批取数行数
MAX_CELL = 32767       # Excel 单元格字符上限


def iter_rows(cur, chunk: int):
    """分批取数生成器(服务端游标，避免一次拉全量)。"""
    sql = f"SELECT `{'`, `'.join(EXPORT_COLUMNS)}` FROM `{TABLE}` ORDER BY `id`"
    cur.execute(sql)
    while True:
        rows = cur.fetchmany(chunk)
        if not rows:
            break
        for r in rows:
            yield r


def open_xlsx_writer(path: str, header: list):
    """返回 (write_row, close)。优先 xlsxwriter，缺失则降级 openpyxl。"""
    try:
        import xlsxwriter
    except ImportError:
        xlsxwriter = None

    if xlsxwriter:
        wb = xlsxwriter.Workbook(path, {"constant_memory": True})
        ws = wb.add_worksheet("Sheet1")
        bold = wb.add_format({"bold": True})
        wrap = wb.add_format({"text_wrap": True, "valign": "top"})
        ws.write_row(0, 0, header, bold)
        ws.set_column(0, len(header) - 2, 22)
        ws.set_column(len(header) - 1, len(header) - 1, 60)

        def write_row(i, vals):
            for c, v in enumerate(vals):
                if v is None:
                    continue
                ws.write(i, c, v, wrap if c == len(header) - 1 else None)

        def close():
            wb.close()

        log("写入引擎: xlsxwriter (constant_memory)")
        return write_row, close

    from openpyxl import Workbook
    wb = Workbook(write_only=True)
    ws = wb.create_sheet("Sheet1")
    ws.append(header)

    def write_row(i, vals):
        ws.append(list(vals))

    def close():
        wb.save(path)

    log("写入引擎: openpyxl (write_only)")
    return write_row, close


def export_xlsx(path: str) -> int:
    conn, cur = get_conn()
    write_row, close = open_xlsx_writer(path, EXPORT_COLUMNS)
    t0 = time.time()
    n = trunc = 0
    try:
        for row in iter_rows(cur, FETCH):
            vals = []
            for v in row:
                if v is None:
                    vals.append("")
                elif len(v) > MAX_CELL:
                    trunc += 1
                    vals.append(v[:MAX_CELL])
                else:
                    vals.append(v)
            write_row(n + 1, vals)
            n += 1
            if n % 50000 == 0:
                log(f"  已写 {n} 行, 用时 {time.time() - t0:.0f}s")
    finally:
        close()
        conn.close()
    log(f"导出 {n} 行, 超长截断 {trunc} 处, 用时 {time.time() - t0:.0f}s")
    return n


def export_csv(path: str) -> int:
    import csv
    conn, cur = get_conn()
    t0 = time.time()
    n = 0
    try:
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(EXPORT_COLUMNS)
            for row in iter_rows(cur, FETCH):
                w.writerow(["" if v is None else v for v in row])
                n += 1
                if n % 50000 == 0:
                    log(f"  已写 {n} 行, 用时 {time.time() - t0:.0f}s")
    finally:
        conn.close()
    log(f"导出 {n} 行, 用时 {time.time() - t0:.0f}s")
    return n


def main() -> int:
    ap = argparse.ArgumentParser(description="step3 导出")
    ap.add_argument("--csv", action="store_true", help="导出 CSV 而非 xlsx")
    ap.add_argument("--out", default=None, help="输出路径")
    a = ap.parse_args()

    log("=" * 50)
    log("step3 start")
    if a.csv:
        path = a.out or OUT_CSV
        n = export_csv(path)
    else:
        path = a.out or OUT_XLSX
        n = export_xlsx(path)
    log(f"输出: {path} ({n} 行)")
    log("step3 完成")
    return 0


if __name__ == "__main__":
    sys.exit(main())
