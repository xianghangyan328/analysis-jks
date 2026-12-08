# -*- coding: utf-8 -*-
# 第三步：将父目录的 2年以上欠费去化.xlsx 复制到 to database，且只保留“明细数”sheet
# 使用 openpyxl write_only 模式：边读边写盘，内存占用极低、速度快
import os
import time

import openpyxl

BASE = r"D:\sandbox\analysis\2year ooc"
DB_DIR = os.path.join(BASE, "to database")

def copy_sheet_only(src_path, dst_name, sheet_name):
    """将 src_path 中指定 sheet 流式写入 DB_DIR/dst_name，只保留该 sheet"""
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

# ---- 任务 1: 2年以上欠费去化.xlsx → 仅保留"明细数" ----
copy_sheet_only(
    os.path.join(BASE, "2年以上欠费去化.xlsx"),
    "2年以上欠费去化.xlsx",
    "明细数"
)

# ---- 任务 2: 科技提供-今年.xlsx → 仅保留"总表" ----
copy_sheet_only(
    os.path.join(BASE, "科技提供-今年.xlsx"),
    "科技提供-今年.xlsx",
    "总表"
)

print(f"\n全部完成!", flush=True)
