# -*- coding: utf-8 -*-
r"""
去年欠费明细-目标月 数据转换脚本 (Step 3.7)
==========================================

数据源目录: D:\sandbox\analysis\profit\translation\datasource
源文件:     去年欠费明细-目标月.xlsx (基础数文件，默认/第一个 sheet 名不固定，自动取第一个)

处理逻辑在 data_translate.py (Step 3) 基础上扩展（不影响 Step 3）:
  - 以立项台账 (D:\sandbox\analysis\profit\translation\立项台账.xlsx)
    的"政企、住宅表" sheet 为基准
  - 用"立项编码"列关联匹配项目
  - 匹配成功: 在数据源 sheet 最后面追加 4 列
      * 项目状态     <- 立项台账"更新后项目状态"(G列)
      * 进场时间     <- 立项台账"实际进场时间"(AR列)
      * 撤场时间     <- 立项台账"撤场时间"(BG列)
      * 业权属性     <- 立项台账"业权属性"(AY列)  【本步骤新增，Step 3 不含此列】
  - 若存在"考核属性"列，用"接管后服务团队"覆盖（与原值不同时标黄）

输出: D:\sandbox\analysis\profit\translation\output\去年欠费明细-目标月.xlsx
日志: D:\sandbox\analysis\profit\translation\logs\去年欠费明细-目标月立项台账匹配.txt
"""

import os
import shutil
import sys
import openpyxl
from datetime import datetime
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

# 复用 data_translate.py 的基础函数（不调用其 process_source_sheet，避免影响 Step 3）
SCRIPT_DIR = r"C:\Users\admin\CodeBuddy\AI Analysis\translateFiles"
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)
import data_translate as dt

TRANSLATION_DIR = r"D:\sandbox\analysis\profit\translation"
DATASOURCE_DIR = os.path.join(TRANSLATION_DIR, "datasource")
OUTPUT_DIR = os.path.join(TRANSLATION_DIR, "output")
LOG_DIR = os.path.join(TRANSLATION_DIR, "logs")
LOG_FILE = os.path.join(LOG_DIR, "去年欠费明细-目标月立项台账匹配.txt")

SRC_FILE = os.path.join(DATASOURCE_DIR, "去年欠费明细-目标月.xlsx")
OUT_FILE = os.path.join(OUTPUT_DIR, "去年欠费明细-目标月.xlsx")

# 立项台账中要额外读取的列（按表头名匹配）
REF_OWNER_COL = "业权属性"  # 写入数据源的"业权属性"列

# 本步骤数据源新增的 4 列表头
NEW_COL_HEADERS = ["项目状态", "进场时间", "撤场时间", "业权属性"]


def load_owner_attr_map(log_lines):
    """从立项台账读取 {立项编码: 业权属性}，返回 (列名, 字典)"""
    owner_map = {}
    if not os.path.exists(dt.REFERENCE_FILE):
        log_lines.append("[WARN] 立项台账不存在，无法读取'%s'" % REF_OWNER_COL)
        return REF_OWNER_COL, owner_map

    wb = openpyxl.load_workbook(dt.REFERENCE_FILE, data_only=False)
    try:
        sheet_name = dt.find_sheet_by_keyword(wb, dt.REFERENCE_SHEET_KEYWORD)
        if sheet_name is None:
            sheet_name = wb.sheetnames[0] if wb.sheetnames else None
        if sheet_name is None:
            return REF_OWNER_COL, owner_map
        ws = wb[sheet_name]

        header_row = dt.find_header_row(ws, [dt.REF_CODE_COL])
        if header_row is None:
            log_lines.append("[WARN] 立项台账未找到'%s'表头行" % dt.REF_CODE_COL)
            return REF_OWNER_COL, owner_map

        code_col = dt.find_col_by_header(ws, header_row, dt.REF_CODE_COL)
        owner_col = dt.find_col_by_header(ws, header_row, REF_OWNER_COL)
        if code_col is None or owner_col is None:
            log_lines.append("[WARN] 立项台账未找到'%s'列，跳过该列" % REF_OWNER_COL)
            return REF_OWNER_COL, owner_map

        for r in range(header_row + 1, ws.max_row + 1):
            code_val = ws.cell(row=r, column=code_col).value
            if code_val is None:
                continue
            code = str(code_val).strip()
            if not code:
                continue
            raw = ws.cell(row=r, column=owner_col).value
            owner_map[code] = dt.resolve_formula_value(raw, ws, r, owner_col) if raw is not None else None

        log_lines.append("业权属性: 立项台账 '%s' 第 %d 列, 读取 %d 条"
                         % (REF_OWNER_COL, owner_col, len(owner_map)))
        print("  业权属性列: 第 %d 列, 读取 %d 条" % (owner_col, len(owner_map)))
    finally:
        wb.close()

    return REF_OWNER_COL, owner_map


def process_source_sheet_4cols(filepath, sheet_name, ref_data, owner_map, log_lines):
    """
    处理单个数据源 sheet（本步骤专用，追加 4 列）:
    1. 加载
    2. 用"立项编码"匹配参考表
    3. 在最后面新增 4 列(项目状态/进场时间/撤场时间/业权属性)
    4. 写入匹配数据 + 覆盖"考核属性"
    5. 保存
    """
    file_basename = os.path.basename(filepath)
    print("")
    print("--- 处理: %s -> %s ---" % (file_basename, sheet_name))
    log_lines.append("")
    log_lines.append("=" * 80)
    log_lines.append("[文件] " + filepath)
    log_lines.append("[Sheet] " + sheet_name)
    log_lines.append("=" * 80)

    wb = openpyxl.load_workbook(filepath, data_only=False)
    if sheet_name not in wb.sheetnames:
        print("  [WARN] sheet 不存在: " + sheet_name)
        log_lines.append("[结果] sheet 不存在，跳过")
        wb.close()
        return
    ws = wb[sheet_name]

    header_row = dt.find_header_row(ws, ["立项编码"])
    if header_row is None:
        print("  [WARN] 未找到'立项编码'表头行，跳过")
        log_lines.append("[结果] 未找到'立项编码'表头行，跳过")
        wb.close()
        return
    log_lines.append("[表头行] Row %d" % header_row)
    print("  表头行: Row %d" % header_row)

    code_col = dt.find_col_by_header(ws, header_row, "立项编码")
    if code_col is None:
        print("  [WARN] 无'立项编码'列，跳过")
        log_lines.append("[结果] 无'立项编码'列，跳过")
        wb.close()
        return
    log_lines.append("[匹配键列] %s列 ('立项编码')" % get_column_letter(code_col))
    print("  '立项编码'列: " + get_column_letter(code_col))

    assess_col = dt.find_col_by_header(ws, header_row, "考核属性")
    if assess_col is None:
        log_lines.append("[考核属性] 无此列，跳过覆盖")
    else:
        log_lines.append("[考核属性列] %s列 (将被'接管后服务团队'覆盖)" % get_column_letter(assess_col))

    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    # 匹配
    matched_rows = []
    not_matched_codes = []
    for r in range(header_row + 1, ws.max_row + 1):
        code_val = ws.cell(row=r, column=code_col).value
        if code_val is None:
            continue
        code = str(code_val).strip()
        if not code:
            continue
        if code in ref_data:
            matched_rows.append((r, code))
        else:
            not_matched_codes.append((r, code))
    log_lines.append("[匹配] 命中 %d 行, 未命中 %d 行" % (len(matched_rows), len(not_matched_codes)))
    print("  命中: %d, 未命中: %d" % (len(matched_rows), len(not_matched_codes)))

    # 新增 4 列
    last_col = ws.max_column
    new_col_start = last_col + 1
    for i, header in enumerate(NEW_COL_HEADERS):
        ws.cell(row=header_row, column=new_col_start + i, value=header)
    new_col_letters = "%s-%s" % (get_column_letter(new_col_start),
                                 get_column_letter(new_col_start + len(NEW_COL_HEADERS) - 1))
    log_lines.append("[新增列] %s (列号 %d-%d)" % (new_col_letters, new_col_start,
                                                 new_col_start + len(NEW_COL_HEADERS) - 1))
    log_lines.append("         表头: " + " | ".join(NEW_COL_HEADERS))
    print("  新增列位置: " + new_col_letters)

    written_count = 0
    assess_changed_count = 0
    owner_filled_count = 0
    changed_details = []
    for r, code in matched_rows:
        status, entry, exit_, team = ref_data[code]
        owner = owner_map.get(code) if owner_map else None

        ws.cell(row=r, column=new_col_start, value=status)
        ws.cell(row=r, column=new_col_start + 1, value=entry)
        ws.cell(row=r, column=new_col_start + 2, value=exit_)
        ws.cell(row=r, column=new_col_start + 3, value=owner)
        if owner is not None and str(owner).strip():
            owner_filled_count += 1

        if assess_col is not None:
            old_assess = ws.cell(row=r, column=assess_col).value
            old_assess_str = str(old_assess).strip() if old_assess is not None else ""
            new_assess_str = str(team).strip() if team is not None else ""
            if old_assess_str != new_assess_str:
                ws.cell(row=r, column=assess_col, value=team)
                ws.cell(row=r, column=assess_col).fill = yellow_fill
                assess_changed_count += 1
                changed_details.append(
                    "  %-8d%-22s%-12s%-12s%-12s%-14s%-14s%-12s" % (
                        r, code, old_assess_str, new_assess_str,
                        str(status) if status is not None else "",
                        str(entry) if entry is not None else "",
                        str(exit_) if exit_ is not None else "",
                        str(owner) if owner is not None else ""))
            else:
                ws.cell(row=r, column=assess_col, value=team)

        written_count += 1

    if changed_details:
        log_lines.append("[考核属性变更明细] (共 %d 行标黄):" % assess_changed_count)
        log_lines.append("  %-8s%-22s%-12s%-12s%-12s%-14s%-14s%-12s" % (
            "目标行", "立项编码", "原考核属性", "新考核属性", "项目状态", "进场时间", "撤场时间", "业权属性"))
        log_lines.append("  " + "-" * 100)
        log_lines.extend(changed_details)
        log_lines.append("  " + "-" * 100)
    else:
        log_lines.append("[考核属性变更] 无变更，0 行标黄")

    log_lines.append("[写入汇总] 新增列写入 %d 行, '考核属性'修改 %d 行, '业权属性'有值 %d 行"
                     % (written_count, assess_changed_count, owner_filled_count))
    print("  写入数据行数: %d, 考核属性变更: %d, 业权属性有值: %d"
          % (written_count, assess_changed_count, owner_filled_count))

    if not_matched_codes:
        log_lines.append("[未命中] 前 10 条: %s" % [(r, c) for r, c in not_matched_codes[:10]])

    wb.save(filepath)
    wb.close()
    log_lines.append("[保存] " + filepath)
    log_lines.append("[结果] %s/%s: 命中%d, 写入%d, 考核属性修改%d, 新增列%s"
                     % (file_basename, sheet_name, len(matched_rows), written_count,
                        assess_changed_count, new_col_letters))
    print("  [OK] 已保存: " + filepath)


def main():
    print("=" * 70)
    print("去年欠费明细-目标月 数据转换 - 立项台账匹配 (Step 3.7)")
    print("=" * 70)
    start_time = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    print("开始时间: " + start_time)

    log_lines = []
    log_lines.append("=" * 80)
    log_lines.append("操作: 去年欠费明细-目标月 立项台账匹配 (Step 3.7)")
    log_lines.append("开始时间: " + start_time)
    log_lines.append("=" * 80)
    log_lines.append("")
    log_lines.append("数据源目录: " + DATASOURCE_DIR)
    log_lines.append("输出目录: " + OUTPUT_DIR)
    log_lines.append("参考表: " + dt.REFERENCE_FILE)
    log_lines.append("匹配键: 立项编码")
    log_lines.append("新增列: " + " / ".join(NEW_COL_HEADERS))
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
        print("  [OK] 去年欠费明细-目标月.xlsx -> " + OUT_FILE)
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
        log_lines.append("[ERROR] 参考表加载失败，终止")
        _write_log(log_lines)
        return
    log_lines.append("参考表: " + dt.REFERENCE_FILE + " -> " + str(ref_sheet_name))
    log_lines.append("  表头行: " + str(ref_header_row))
    log_lines.append("  收集参考数据: " + str(len(ref_data)) + " 条")

    # 4. 额外加载"业权属性"
    owner_label, owner_map = load_owner_attr_map(log_lines)

    # 5. 取第一个 sheet（默认 sheet 名每月可能变化）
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

    # 6. 执行匹配处理（覆盖考核属性 + 追加项目状态/进场时间/撤场时间/业权属性）
    process_source_sheet_4cols(OUT_FILE, first_sheet, ref_data, owner_map, log_lines)

    # 7. 写日志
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
