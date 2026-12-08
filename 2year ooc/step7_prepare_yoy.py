# -*- coding: utf-8 -*-
# 第七步：将同比分析和去年数据复制到 to database，仅保留目标 sheet
# 文件1: 2年以上欠费去化-同比分析.xlsx → 仅保留"底数"
# 文件2: 科技提供-去年.xlsx → 仅保留"总表"
import os
import time
import openpyxl

BASE = r"D:\sandbox\analysis\2year ooc"
DB_DIR = os.path.join(BASE, "to database")

TASKS = [
    ("2年以上欠费去化-同比分析.xlsx", "底数"),
    ("科技提供-去年.xlsx",           "总表"),
]


def copy_sheet_only(src_path, dst_name, sheet_name):
    dst_path = os.path.join(DB_DIR, dst_name)
    t0 = time.time()
    print(f"\n[处理] {os.path.basename(src_path)} -> 仅保留 [{sheet_name}]", flush=True)
    print(f"       源: {src_path}", flush=True)
    print(f"       目标: {dst_path}", flush=True)

    src_wb = openpyxl.load_workbook(src_path, read_only=True, data_only=True)
    print(f"       源 sheets: {src_wb.sheetnames}", flush=True)
    src_ws = src_wb[sheet_name]
    n = src_ws.max_row
    print(f"       [{sheet_name}] 行数: {n}, 列数: {src_ws.max_column}", flush=True)

    dst_wb = openpyxl.Workbook(write_only=True)
    dst_ws = dst_wb.create_sheet(title=sheet_name)

    cnt = 0
    for row in src_ws.iter_rows(values_only=True):
        dst_ws.append(list(row))
        cnt += 1
        if cnt % 50000 == 0:
            print(f"       已写入 {cnt}/{n} 行  ({time.time()-t0:.0f}s)", flush=True)

    src_wb.close()
    print(f"       开始写盘... ({time.time()-t0:.0f}s)", flush=True)
    dst_wb.save(dst_path)
    print(f"       已保存, 文件大小: {os.path.getsize(dst_path):,} 字节, 耗时: {time.time()-t0:.1f}s", flush=True)


for filename, sheet in TASKS:
    copy_sheet_only(os.path.join(BASE, filename), filename, sheet)

print(f"\n全部完成!", flush=True)
