"""
step2_add_project_house.py — 第二步：追加 PreinctNameAndHouseName 列（普通模式·保证可打开）

在 科技提供-今年.xlsx / 科技提供-去年.xlsx 的 "总表" sheet 末尾，
追加一列 "PreinctNameAndHouseName"，值 = PreinctName + HouseName（字符串直接拼接）。

说明:
  - 采用普通 load_workbook（非 write_only）：保证生成的文件能被 Excel 正常打开，
    并保留原单元格格式。此前 write_only 流式方案曾导致文件损坏无法打开，已弃用。
  - 读取用 ws.iter_rows(values_only=True) 批量流式读取（快），仅把新列值
    逐格写回最后一列（只一列，开销可控）。
  - 写回前对值做清洗：NaN/inf 转 None，字符串去除 Excel/XML 非法控制字符，
    防止生成损坏文件。
  - 实时进度：每 PROGRESS_STEP 行打印 当前文件/已处理/百分比/剩余。
  - 直接写在 Step1 复制过来的根目录副本上。
"""

import os
import math
import re
import traceback

from openpyxl import load_workbook

import config as cfg

# 参与本步的两张表（基础数据表，也是后续目标表源头）
TARGET_FILES = [cfg.KEJI_JIN, cfg.KEJI_QU]

# 源列（按用户给定名称原样匹配）
SRC_PRE = "PreinctName"
SRC_HOUSE = "HouseName"
# 新列名
NEW_COL = "PreinctNameAndHouseName"

# 进度刷新间隔（行）
PROGRESS_STEP = 100

# 去除 Excel/XML 非法控制字符（保留 \t \n \r）
_ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _clean(v):
    """清洗单元格值，确保能被 openpyxl 安全写出。"""
    if v is None:
        return None
    if isinstance(v, float):
        if math.isnan(v) or math.isinf(v):
            return None
        return v
    if isinstance(v, str):
        return _ILLEGAL.sub("", v)
    return v


def run() -> bool:
    """对两张 科技提供 表的总表追加 PreinctNameAndHouseName 列。成功返回 True。"""
    print("=" * 64)
    print("Step2: 总表追加 PreinctNameAndHouseName 列（普通模式，可正常打开）")
    print("=" * 64)
    ok = True
    for path in TARGET_FILES:
        if not _process_file(path):
            ok = False
    return ok


def _process_file(path: str) -> bool:
    fn = os.path.basename(path)
    if not os.path.exists(path):
        print(f"  [ERROR] 文件不存在: {path}", flush=True)
        return False

    print(f"\n[Step2] >>> 开始处理: {fn}", flush=True)
    try:
        wb = load_workbook(path)
        if cfg.SHEET_ZONG not in wb.sheetnames:
            print(f"  [ERROR] {fn} 无 '{cfg.SHEET_ZONG}' sheet", flush=True)
            wb.close()
            return False
        ws = wb[cfg.SHEET_ZONG]

        # 表头（第 1 行）
        header = [c.value for c in ws[1]]
        try:
            i_pre = header.index(SRC_PRE)
            i_house = header.index(SRC_HOUSE)
        except ValueError as e:
            print(f"  [ERROR] {fn} 总表缺少源列: {e}", flush=True)
            wb.close()
            return False

        has_new = NEW_COL in header
        if has_new:
            out_col = header.index(NEW_COL) + 1
            print(f"[Step2] {fn} 新列已存在，覆盖第 {out_col} 列", flush=True)
        else:
            out_col = ws.max_column + 1
            ws.cell(row=1, column=out_col, value=NEW_COL)
            print(f"[Step2] {fn} 新增列至第 {out_col} 列", flush=True)

        total = ws.max_row - 1
        print(f"[Step2] {fn} 总表数据行数={total}", flush=True)
        if total <= 0:
            wb.save(path)
            wb.close()
            print(f"[Step2] <<< 完成(无数据行): {fn}", flush=True)
            return True

        # 批量流式读取两源列，计算新列值（仅存一列，内存可控）
        new_vals = []
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True):
            pre = row[i_pre]
            house = row[i_house]
            pre = "" if pre is None else str(pre)
            house = "" if house is None else str(house)
            new_vals.append(_clean(pre + house))

        # 逐格写回新列（仅一列）
        done = 0
        for i, nv in enumerate(new_vals):
            ws.cell(row=i + 2, column=out_col, value=nv)
            done += 1
            if done % PROGRESS_STEP == 0 or done == total:
                remain = total - done
                pct = done * 100 // total
                print(f"[Step2] {fn} 进度 {done}/{total} ({pct}%) 剩余 {remain}", flush=True)

        wb.save(path)
        wb.close()
        print(f"[Step2] <<< 完成: {fn}, 已写入 {total} 行 {NEW_COL}", flush=True)
        return True
    except Exception as e:
        print(f"  [ERROR] {fn} 处理异常: {e}", flush=True)
        traceback.print_exc()
        return False


if __name__ == "__main__":
    run()
