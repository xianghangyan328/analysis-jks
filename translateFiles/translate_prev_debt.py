# -*- coding: utf-8 -*-
r"""
前年欠费明细数据转换脚本 (Step 3.5)
====================================

数据源目录: D:\sandbox\analysis\profit\translation\datasource
源文件:     前年欠费明细.xlsx (每月新增，默认/第一个 sheet 名不固定，自动取第一个)

处理逻辑与 data_translate.py (Step 3) 完全一致:
  - 以立项台账 (D:\sandbox\analysis\profit\translation\立项台账.xlsx)
    的"政企、住宅表" sheet 为基准
  - 用"立项编码"列关联匹配项目
  - 匹配成功: 在数据源 sheet 最后面追加 3 列
      * 项目状态     <- 立项台账"更新后项目状态"(G列)
      * 进场时间     <- 立项台账"实际进场时间"(AR列)
      * 撤场时间     <- 立项台账"撤场时间"(BG列)
  - 若存在"考核属性"列，用"接管后服务团队"覆盖（与原值不同时标黄）

输出: D:\sandbox\analysis\profit\translation\output\前年欠费明细.xlsx
日志: D:\sandbox\analysis\profit\translation\logs\前年欠费明细立项台账匹配.txt
"""

import os
import shutil
import sys
import openpyxl
from datetime import datetime

# 复用 data_translate.py 的处理函数
SCRIPT_DIR = r"C:\Users\admin\CodeBuddy\AI Analysis\translateFiles"
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)
import data_translate as dt

TRANSLATION_DIR = r"D:\sandbox\analysis\profit\translation"
DATASOURCE_DIR = os.path.join(TRANSLATION_DIR, "datasource")
OUTPUT_DIR = os.path.join(TRANSLATION_DIR, "output")
LOG_DIR = os.path.join(TRANSLATION_DIR, "logs")
LOG_FILE = os.path.join(LOG_DIR, "前年欠费明细立项台账匹配.txt")

SRC_FILE = os.path.join(DATASOURCE_DIR, "前年欠费明细.xlsx")
OUT_FILE = os.path.join(OUTPUT_DIR, "前年欠费明细.xlsx")


def main():
    print("=" * 70)
    print("前年欠费明细数据转换 - 立项台账匹配 (Step 3.5)")
    print("=" * 70)
    start_time = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    print("开始时间: " + start_time)

    log_lines = []
    log_lines.append("=" * 80)
    log_lines.append("操作: 前年欠费明细 立项台账匹配")
    log_lines.append("开始时间: " + start_time)
    log_lines.append("=" * 80)
    log_lines.append("")
    log_lines.append("数据源目录: " + DATASOURCE_DIR)
    log_lines.append("输出目录: " + OUTPUT_DIR)
    log_lines.append("参考表: " + dt.REFERENCE_FILE)
    log_lines.append("匹配键: 立项编码")
    log_lines.append("新增列: 项目状态 / 进场时间 / 撤场时间")
    log_lines.append("")

    # 1. 检查源文件是否存在
    if not os.path.exists(SRC_FILE):
        msg = "[WARN] 源文件不存在，跳过: " + SRC_FILE
        print(msg)
        log_lines.append(msg)
        _write_log(log_lines)
        return

    # 2. 复制源文件到 output 目录
    print("")
    print("=== 复制源文件到 output 目录 ===")
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    try:
        shutil.copy2(SRC_FILE, OUT_FILE)
        print("  [OK] 前年欠费明细.xlsx -> " + OUT_FILE)
    except Exception as e:
        print("  [ERROR] 复制失败: " + str(e))
        log_lines.append("[ERROR] 复制失败: " + str(e))
        _write_log(log_lines)
        return
    log_lines.append("[复制] 源文件 -> " + OUT_FILE)

    # 3. 加载参考表（立项台账）
    ref_sheet_name, ref_header_row, ref_cols, ref_data = dt.load_reference_table()
    if ref_data is None:
        print("[ERROR] 参考表加载失败，终止")
        return
    log_lines.append("参考表: " + dt.REFERENCE_FILE + " -> " + str(ref_sheet_name))
    log_lines.append("  表头行: " + str(ref_header_row))
    log_lines.append("  收集参考数据: " + str(len(ref_data)) + " 条")
    log_lines.append("")

    # 4. 取第一个 sheet（默认 sheet 名每月可能变化）
    try:
        wb = openpyxl.load_workbook(OUT_FILE, read_only=True)
        first_sheet = wb.sheetnames[0] if wb.sheetnames else None
        wb.close()
    except Exception as e:
        print("  [WARN] 读取 sheet 失败: " + str(e))
        log_lines.append("[ERROR] 读取 sheet 失败: " + str(e))
        _write_log(log_lines)
        return

    if first_sheet is None:
        print("  [WARN] 文件无 sheet，跳过")
        log_lines.append("[结果] 文件无 sheet，跳过")
        _write_log(log_lines)
        return
    print("  处理 sheet: " + first_sheet)

    # 5. 执行匹配处理（追加项目状态/进场时间/撤场时间）
    dt.process_source_sheet(OUT_FILE, first_sheet, ref_data, log_lines)

    # 6. 写日志
    _write_log(log_lines)
    print("")
    print("=== 完成 ===")


def _write_log(log_lines):
    os.makedirs(LOG_DIR, exist_ok=True)
    with open(LOG_FILE, "w", encoding="utf-8") as f:
        f.write("\n".join(log_lines))
    print("")
    print("=== 日志已写入: " + LOG_FILE + " ===")


if __name__ == "__main__":
    main()
