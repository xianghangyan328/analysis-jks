# -*- coding: utf-8 -*-
r"""
待撤场台账匹配立项台账
======================

数据源:
  - 待撤场台账.xlsx   (1 个 sheet, 无论叫什么名字都取第一个)
  - 立项台账.xlsx     (3 个 sheet, 操作"政企、住宅表")

匹配规则:
  - 用"立项编码"列关联
  - 在"待撤场台账"中找到的立项编码,
    在"立项台账"的"政企、住宅表"中查找匹配行
  - 找到后:
      * 把"更新后项目状态"(G列) 改为"待撤场"
      * 颜色标记:
          - 之前已经是"待撤场" → 紫色
          - 之前不是"待撤场"(新变更) → 蓝色
      * 记录到日志

输出:
  - 立项台账.xlsx 原位修改并保存
  - 自动备份: 立项台账_bak.xlsx (位于同目录, 仅在备份不存在时创建)
  - 日志: D:\sandbox\analysis\profit\translation\logs\待撤场台账匹配立项台账.txt
"""

import os
import openpyxl
from openpyxl.styles import PatternFill
from datetime import datetime

# ============================================================
# 路径配置
# ============================================================
TRANSLATION_DIR = r"D:\sandbox\analysis\profit\translation"
SOURCE_DEBT_FILE = os.path.join(TRANSLATION_DIR, "待撤场台账.xlsx")
TARGET_FILE = os.path.join(TRANSLATION_DIR, "立项台账.xlsx")
TARGET_SHEET_KEYWORD = ("住宅、政企", "政企、住宅")   # 立项台账中要操作的 sheet 关键字（sheet 名每月可能变序）
LOG_DIR = os.path.join(TRANSLATION_DIR, "logs")
LOG_FILE = os.path.join(LOG_DIR, "待撤场台账匹配立项台账.txt")

# 表头列名（中文）
SOURCE_PROJECT_CODE_COL = "立项编码"        # 待撤场台账中的立项编码列
TARGET_PROJECT_CODE_COL = "立项编码"        # 立项台账中的立项编码列
TARGET_STATUS_COL = "项目状态"                # 立项台账中读取原状态的列（F列）
TARGET_UPDATE_COL = "更新后项目状态"    # 立项台账中要修改的列（G列）

# 变更后的状态
NEW_STATUS = "待撤场"

# 颜色填充
# 紫色: 之前已经是"待撤场"的（无需变更，只标记）
PURPLE_FILL = PatternFill(start_color="800080", end_color="800080", fill_type="solid")
# 蓝色: 之前不是"待撤场"、本次新变更的
BLUE_FILL = PatternFill(start_color="0000FF", end_color="0000FF", fill_type="solid")


# ============================================================
# 工具函数
# ============================================================
def find_first_sheet(wb):
    """取工作簿的第一个 sheet 名称（不依赖名称）"""
    if not wb.sheetnames:
        return None
    return wb.sheetnames[0]


def find_sheet_by_keyword(wb, keyword):
    """
    根据关键字模糊匹配 sheet 名称（包含关系）。
    keyword 可为字符串或字符串序列；都匹配不到时，回退为
    "同时包含'政企'和'住宅'且不等于'原表'"的 sheet
    （数据 sheet 名每月可能变化，如 '住宅、政企项目' / '政企、住宅' / '政企、住宅表'）。
    """
    keywords = [keyword] if isinstance(keyword, str) else list(keyword)
    for kw in keywords:
        for sn in wb.sheetnames:
            if kw in sn:
                return sn
    for sn in wb.sheetnames:
        if "政企" in sn and "住宅" in sn and sn != "原表":
            return sn
    return None


def find_header_row(ws, header_col_names, max_scan_rows=10):
    """
    在前 max_scan_rows 行中扫描，找到包含所有指定表头名的行号。
    返回: header_row (1-based) 或 None
    """
    for r in range(1, max_scan_rows + 1):
        row_values = [
            str(ws.cell(row=r, column=c).value).strip()
            if ws.cell(row=r, column=c).value is not None else ""
            for c in range(1, ws.max_column + 1)
        ]
        # 拼接整行文本，便于子串匹配
        row_text = "|".join(row_values)
        if all(h in row_text for h in header_col_names):
            return r
    return None


def build_col_index(ws, header_row):
    """
    根据表头行构建列名→列索引(1-based)的映射。
    """
    col_index = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=header_row, column=c).value
        if v is not None:
            col_index[str(v).strip()] = c
    return col_index


# ============================================================
# 主流程
# ============================================================
def main():
    print("=" * 70)
    print("待撤场台账匹配立项台账")
    print("=" * 70)
    print(f"开始时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")

    # ========== 1. 加载待撤场台账（取第一个 sheet） ==========
    print(f"\n[1/4] 加载待撤场台账: {SOURCE_DEBT_FILE}")
    if not os.path.exists(SOURCE_DEBT_FILE):
        print(f"  [ERROR] 文件不存在: {SOURCE_DEBT_FILE}")
        return
    wb_src = openpyxl.load_workbook(SOURCE_DEBT_FILE, data_only=False)
    src_sheet_name = find_first_sheet(wb_src)
    if src_sheet_name is None:
        print("  [ERROR] 文件无 sheet")
        wb_src.close()
        return
    print(f"  第一个 sheet: {src_sheet_name}")
    ws_src = wb_src[src_sheet_name]

    # 找表头行
    src_header_row = find_header_row(ws_src, [SOURCE_PROJECT_CODE_COL])
    if src_header_row is None:
        print(f"  [ERROR] 未找到包含'{SOURCE_PROJECT_CODE_COL}'的表头行")
        wb_src.close()
        return
    print(f"  表头行: Row {src_header_row}")

    src_cols = build_col_index(ws_src, src_header_row)
    src_code_col = src_cols.get(SOURCE_PROJECT_CODE_COL)
    if src_code_col is None:
        print(f"  [ERROR] 表头中没有'{SOURCE_PROJECT_CODE_COL}'列")
        wb_src.close()
        return
    from openpyxl.utils import get_column_letter
    print(f"  '{SOURCE_PROJECT_CODE_COL}'列: {get_column_letter(src_code_col)} (列号 {src_code_col})")

    # 收集待撤场台账的立项编码集合
    src_codes = set()
    for r in range(src_header_row + 1, ws_src.max_row + 1):
        v = ws_src.cell(row=r, column=src_code_col).value
        if v is not None:
            code = str(v).strip()
            if code:
                src_codes.add(code)
    print(f"  收集到立项编码数量: {len(src_codes)}")
    wb_src.close()

    # ========== 2. 加载立项台账（按关键字匹配 sheet） ==========
    print(f"\n[2/4] 加载立项台账: {TARGET_FILE}")
    if not os.path.exists(TARGET_FILE):
        print(f"  [ERROR] 文件不存在: {TARGET_FILE}")
        return

    # === 先备份原文件（如果备份不存在） ===
    import shutil
    BACKUP_FILE = os.path.join(TRANSLATION_DIR, "立项台账_bak.xlsx")
    if os.path.exists(BACKUP_FILE):
        print(f"  [备份] 备份文件已存在，跳过: {BACKUP_FILE}")
    else:
        try:
            shutil.copy2(TARGET_FILE, BACKUP_FILE)
            print(f"  [备份] 已创建备份: {BACKUP_FILE}")
        except Exception as e:
            print(f"  [WARN] 创建备份失败: {e}")

    wb_tgt = openpyxl.load_workbook(TARGET_FILE, data_only=False)

    # 优先用关键字匹配，找不到就用第一个 sheet（保底）
    tgt_sheet_name = find_sheet_by_keyword(wb_tgt, TARGET_SHEET_KEYWORD)
    if tgt_sheet_name is None:
        print(f"  [WARN] 未找到包含'{TARGET_SHEET_KEYWORD}'的 sheet，改用第一个 sheet")
        tgt_sheet_name = find_first_sheet(wb_tgt)
    if tgt_sheet_name is None:
        print("  [ERROR] 文件无 sheet")
        wb_tgt.close()
        return
    print(f"  操作 sheet: {tgt_sheet_name}")
    ws_tgt = wb_tgt[tgt_sheet_name]

    # 立项台账表头在第 1 行
    tgt_header_row = find_header_row(ws_tgt, [TARGET_PROJECT_CODE_COL, TARGET_STATUS_COL])
    if tgt_header_row is None:
        print(f"  [ERROR] 未找到包含'{TARGET_PROJECT_CODE_COL}'和'{TARGET_STATUS_COL}'的表头行")
        wb_tgt.close()
        return
    print(f"  表头行: Row {tgt_header_row}")

    tgt_cols = build_col_index(ws_tgt, tgt_header_row)
    tgt_code_col = tgt_cols.get(TARGET_PROJECT_CODE_COL)
    tgt_status_col = tgt_cols.get(TARGET_STATUS_COL)        # F列"项目状态"（读原状态）
    tgt_update_col = tgt_cols.get(TARGET_UPDATE_COL)        # G列"更新后项目状态"（要修改）
    if tgt_code_col is None or tgt_status_col is None or tgt_update_col is None:
        print(f"  [ERROR] 表头缺少必要列（立项编码={tgt_code_col}, 项目状态={tgt_status_col}, 更新后项目状态={tgt_update_col}）")
        wb_tgt.close()
        return
    print(f"  '{TARGET_PROJECT_CODE_COL}'列: {get_column_letter(tgt_code_col)} (列号 {tgt_code_col})")
    print(f"  '{TARGET_STATUS_COL}'列(读): {get_column_letter(tgt_status_col)} (列号 {tgt_status_col})")
    print(f"  '{TARGET_UPDATE_COL}'列(写): {get_column_letter(tgt_update_col)} (列号 {tgt_update_col})")

    # 提取项目名称列（如果存在）
    tgt_name_col = tgt_cols.get("项目名称")
    tgt_region_col = tgt_cols.get("区域公司")
    tgt_area_col = tgt_cols.get("片区")

    # ========== 3. 匹配立项编码并修改 ==========
    print(f"\n[3/4] 匹配并修改'更新后项目状态'列(G列)...")
    change_log = []  # [(行号, 项目名, 立项编码, 区域, 片区, 原状态, 新状态, 说明)]
    matched_rows = 0
    not_matched_count = 0

    for r in range(tgt_header_row + 1, ws_tgt.max_row + 1):
        code_val = ws_tgt.cell(row=r, column=tgt_code_col).value
        if code_val is None:
            continue
        code = str(code_val).strip()
        if not code or code not in src_codes:
            continue

        # 找到匹配行
        matched_rows += 1

        # 读 F 列"项目状态"作为原状态（这是实际值，不是公式）
        f_status_cell = ws_tgt.cell(row=r, column=tgt_status_col)
        old_status = str(f_status_cell.value).strip() if f_status_cell.value is not None else ""

        # 写 G 列"更新后项目状态"（这是要变更的列）
        g_update_cell = ws_tgt.cell(row=r, column=tgt_update_col)

        # 收集附加信息
        project_name = str(ws_tgt.cell(row=r, column=tgt_name_col).value).strip() if tgt_name_col and ws_tgt.cell(row=r, column=tgt_name_col).value is not None else ""
        region = str(ws_tgt.cell(row=r, column=tgt_region_col).value).strip() if tgt_region_col and ws_tgt.cell(row=r, column=tgt_region_col).value is not None else ""
        area = str(ws_tgt.cell(row=r, column=tgt_area_col).value).strip() if tgt_area_col and ws_tgt.cell(row=r, column=tgt_area_col).value is not None else ""

        if old_status == NEW_STATUS:
            # 之前已经是"待撤场" → 写纯文本值 + 标记紫色（覆盖原公式，让 G 列固定下来）
            g_update_cell.value = NEW_STATUS
            g_update_cell.fill = PURPLE_FILL
            change_log.append((r, project_name, code, region, area, old_status, NEW_STATUS, "已是待撤场，写纯文本+标紫色"))
        else:
            # 之前不是"待撤场" → 写纯文本值"待撤场" + 标记蓝色（覆盖原公式）
            g_update_cell.value = NEW_STATUS
            g_update_cell.fill = BLUE_FILL
            change_log.append((r, project_name, code, region, area, old_status, NEW_STATUS, "新变更，写纯文本+标蓝色"))
            print(f"  Row {r}: {code} ({project_name}) F列'{old_status}' → G列'{NEW_STATUS}' [蓝色]")

    # ========== 4. 保存文件 + 写日志 ==========
    print(f"\n[4/4] 保存文件和日志...")
    wb_tgt.save(TARGET_FILE)
    wb_tgt.close()
    print(f"  [OK] 已保存: {TARGET_FILE}")
    print(f"  匹配命中行数: {matched_rows}")

    # 写日志
    os.makedirs(LOG_DIR, exist_ok=True)
    with open(LOG_FILE, "w", encoding="utf-8") as f:
        f.write("=" * 80 + "\n")
        f.write("操作: 待撤场台账匹配立项台账\n")
        f.write(f"开始时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write("=" * 80 + "\n\n")
        f.write(f"源文件: {SOURCE_DEBT_FILE}\n")
        f.write(f"目标文件: {TARGET_FILE}\n")
        f.write(f"目标 sheet: {tgt_sheet_name}\n")
        f.write(f"待撤场台账立项编码数: {len(src_codes)}\n")
        f.write(f"匹配命中行数: {matched_rows}\n")
        f.write("\n" + "-" * 80 + "\n")
        f.write("变更明细:\n")
        f.write("-" * 80 + "\n")
        if not change_log:
            f.write("（无变更）\n")
        else:
            # 表头
            f.write(f"{'行号':<8}{'立项编码':<22}{'项目名称':<30}{'区域':<10}{'片区':<10}{'原状态':<12}{'新状态':<12}{'说明':<20}\n")
            f.write("-" * 130 + "\n")
            for r, name, code, region, area, old, new, desc in change_log:
                # 截断过长的项目名
                name_display = name[:28] if len(name) > 28 else name
                f.write(f"{r:<8}{code:<22}{name_display:<30}{region:<10}{area:<10}{old:<12}{new:<12}{desc:<20}\n")

    print(f"  [OK] 日志已写入: {LOG_FILE}")
    print(f"\n=== 完成 ===")


if __name__ == "__main__":
    main()
