# -*- coding: utf-8 -*-
# 导出 MySQL `ai search database`.`2yearooc_tbfx` 全表 → xlsx (流式写入)
import os
import time

import pymysql
import openpyxl

DB = dict(
    host="localhost", port=3306, user="root",
    password="morelove2", charset="utf8mb4",
)
DATABASE = "ai search database"
TABLE = "2yearooc_tbfx"
OUT = r"D:\sandbox\analysis\2year ooc\data\2yearooc_tbfx_导出.xlsx"
CHUNK = 10000

t0 = time.time()

conn = pymysql.connect(
    host=DB["host"], port=DB["port"], user=DB["user"],
    password=DB["password"], database=DATABASE, charset=DB["charset"],
    cursorclass=pymysql.cursors.SSCursor,  # 流式游标，避免一次性拉入内存
    connect_timeout=30, read_timeout=7200, write_timeout=7200,
)
cur = conn.cursor()

cur.execute(f"SELECT COUNT(*) FROM `{TABLE}`")
total = cur.fetchone()[0]
print(f"[{TABLE}] 总行数: {total:,}", flush=True)

cur.execute(f"SELECT * FROM `{TABLE}`")

wb = openpyxl.Workbook(write_only=True)
ws = wb.create_sheet(title=TABLE)

# 写入表头
headers = [d[0] for d in cur.description]
ws.append(headers)

cnt = 0
while True:
    rows = cur.fetchmany(CHUNK)
    if not rows:
        break
    for r in rows:
        ws.append(list(r))
    cnt += len(rows)
    if cnt % 50000 == 0:
        print(f"  已写出 {cnt:,}/{total:,} 行  ({time.time()-t0:.0f}s)", flush=True)

cur.close()
conn.close()

wb.save(OUT)
print(f"完成: 共 {cnt:,} 行, {len(headers)} 列", flush=True)
print(f"文件: {OUT}", flush=True)
print(f"大小: {os.path.getsize(OUT):,} 字节, 耗时 {time.time()-t0:.1f}s", flush=True)
