# -*- coding: utf-8 -*-
r"""
数据转换脚本
=======================

数据源目录: D:\sandbox\analysis\profit\translation\datasource

本流程操作的 4 个数据源 + 6 个 sheet：

| 文件                          | sheet 1                       | sheet 2                          |
|-------------------------------|-------------------------------|----------------------------------|
| 今年纯净表.xlsx               | 权责收支明细表                 | 半收付收支明细表                 |
| 去年纯净表.xlsx               | 权责收支明细表                 | 半收付收支明细表                 |
| 去年欠费明细.xlsx             | (取第一个 sheet)               | (无)                             |
| 今年欠费明细.xlsx             | (取第一个 sheet)               | (无)                             |

匹配规则:
  - 用"立项编码"列关联
  - 数据源: 4 个文件 + 6 个 sheet
  - 参考表: D:\sandbox\analysis\profit\translation\立项台账.xlsx
           的"政企、住宅表"sheet
  - 匹配成功: 在数据源 sheet 最后面新增 3 列
      * 项目状态     ← 立项台账 G 列"更新后项目状态"
      * 进场时间     ← 立项台账 AR 列"实际进场时间"
      * 撤场时间     ← 立项台账 BG 列"撤场时间"

备份:
  - 操作前自动备份 4 个数据源文件为 *_bak.xlsx (仅备份不存在时创建)

日志:
  - 路径: D:\sandbox\analysis\profit\translation\logs\
  - 文件: 数据源立项台账匹配.txt
"""

import os
import shutil
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill
from datetime import datetime

# ============================================================
# 路径配置
# ============================================================
TRANSLATION_DIR = r"D:\sandbox\analysis\profit\translation"
DATASOURCE_DIR = os.path.join(TRANSLATION_DIR, "datasource")
OUTPUT_DIR = os.path.join(TRANSLATION_DIR, "output")
LOG_DIR = os.path.join(TRANSLATION_DIR, "logs")
LOG_FILE = os.path.join(LOG_DIR, "数据源立项台账匹配.txt")

# 4 个核心数据源文件 (源) - 需要做匹配 + 新增列
FILE_THIS_YEAR_SRC = os.path.join(DATASOURCE_DIR, "今年纯净表.xlsx")
FILE_LAST_YEAR_SRC = os.path.join(DATASOURCE_DIR, "去年纯净表.xlsx")
FILE_LAST_DEBT_SRC = os.path.join(DATASOURCE_DIR, "去年欠费明细.xlsx")
FILE_THIS_DEBT_SRC = os.path.join(DATASOURCE_DIR, "今年欠费明细.xlsx")

# 4 个核心数据源文件 (输出) - 与源同名
FILE_THIS_YEAR = os.path.join(OUTPUT_DIR, "今年纯净表.xlsx")
FILE_LAST_YEAR = os.path.join(OUTPUT_DIR, "去年纯净表.xlsx")
FILE_LAST_DEBT = os.path.join(OUTPUT_DIR, "去年欠费明细.xlsx")
FILE_THIS_DEBT = os.path.join(OUTPUT_DIR, "今年欠费明细.xlsx")

# 辅助数据源文件 (源 → 输出) - 仅复制，不处理
FILE_AC_SRC = os.path.join(DATASOURCE_DIR, "AC表.xlsx")
FILE_E_CANTEEN_SRC = os.path.join(DATASOURCE_DIR, "E团餐数据公示.xlsx")
FILE_AC = os.path.join(OUTPUT_DIR, "AC表.xlsx")
FILE_E_CANTEEN = os.path.join(OUTPUT_DIR, "E团餐数据公示.xlsx")

# 源文件 -> 输出文件 映射 (用于拷贝)
SOURCE_FILES = [
    (FILE_THIS_YEAR_SRC, FILE_THIS_YEAR, "今年纯净表.xlsx"),
    (FILE_LAST_YEAR_SRC, FILE_LAST_YEAR, "去年纯净表.xlsx"),
    (FILE_LAST_DEBT_SRC, FILE_LAST_DEBT, "去年欠费明细.xlsx"),
    (FILE_THIS_DEBT_SRC, FILE_THIS_DEBT, "今年欠费明细.xlsx"),
    (FILE_AC_SRC, FILE_AC, "AC表.xlsx"),
    (FILE_E_CANTEEN_SRC, FILE_E_CANTEEN, "E团餐数据公示.xlsx"),
]

# 立项台账（参考表）
REFERENCE_FILE = os.path.join(TRANSLATION_DIR, "立项台账.xlsx")
# 参考表数据 sheet 关键字（sheet 名每月可能变序，如 '住宅、政企项目' / '政企、住宅' / '政企、住宅表'）
REFERENCE_SHEET_KEYWORD = ("住宅、政企", "政企、住宅")

# 要操作的 sheet 名称
# 纯净表有 2 个固定 sheet；欠费表无论叫什么名字，本流程都只取第一个 sheet
SHEET_NAMES = {
    "this_year_pure": ["权责收支明细表", "半收付收支明细表"],  # 今年纯净表
    "last_year_pure": ["权责收支明细表", "半收付收支明细表"],  # 去年纯净表
    "last_year_debt": None,  # 去年欠费明细（取第一个 sheet）
    "this_year_debt": None,  # 今年欠费明细（取第一个 sheet）
}

# 立项台账中要读取的列（按表头名匹配）
REF_CODE_COL = "立项编码"           # 匹配键（C列）
REF_STATUS_COL = "更新后项目状态"  # 写入数据源的"项目状态"列（G列）
REF_ENTRY_COL = "实际进场时间"       # 写入数据源的"进场时间"列（AR列）
REF_EXIT_COL = "撤场时间"           # 写入数据源的"撤场时间"列（BG列）
REF_TEAM_COL = "接管后服务团队"     # 覆盖数据源的"考核属性"列（AP列）

# 数据源新增的 3 列表头
NEW_COL_HEADERS = ["项目状态", "进场时间", "撤场时间"]


# ============================================================
# 数据加载
# ============================================================
def load_sheet(filepath, sheet_name, header_row=1):
    """
    加载指定 sheet 的全部数据（值+公式）
    返回: (headers, rows)
        headers: list of str, 表头行的列名（已 strip）
        rows: list of dict, 每行 {col_letter: value}
    """
    wb = openpyxl.load_workbook(filepath, data_only=False)
    ws = wb[sheet_name]

    # 读取表头
    headers = []
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=header_row, column=c).value
        headers.append(str(v).strip() if v is not None else "")

    # 读取数据行（表头行之后）
    rows = []
    for r in range(header_row + 1, ws.max_row + 1):
        row_data = {}
        has_data = False
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            col_letter = get_column_letter(c)
            if v is not None:
                has_data = True
            row_data[col_letter] = v
        if has_data:
            row_data["_row"] = r  # 记录原始行号
            rows.append(row_data)

    wb.close()
    return headers, rows


def find_header_row(ws, header_col_names, max_scan_rows=10):
    """
    在前 max_scan_rows 行中扫描，找到包含所有指定表头名的行号。
    """
    for r in range(1, max_scan_rows + 1):
        row_values = [
            str(ws.cell(row=r, column=c).value).strip()
            if ws.cell(row=r, column=c).value is not None else ""
            for c in range(1, ws.max_column + 1)
        ]
        row_text = "|".join(row_values)
        if all(h in row_text for h in header_col_names):
            return r
    return None


def find_col_by_header(ws, header_row, header_name):
    """
    在表头行中查找指定列名，返回 1-based 列号（找不到返回 None）。
    """
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=header_row, column=c).value
        if v is not None and str(v).strip() == header_name:
            return c
    return None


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


def copy_source_to_output():
    """
    把 datasource 下的 4 个文件复制到 output 目录
    output 目录的文件将被后续处理
    """
    print(f"\n=== 复制源文件到 output 目录 ===")
    print(f"  目标目录: {OUTPUT_DIR}")
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    for src, dst, name in SOURCE_FILES:
        if not os.path.exists(src):
            print(f"  [WARN] 源文件不存在: {src}")
            continue
        try:
            shutil.copy2(src, dst)
            print(f"  [OK] {name} -> {dst}")
        except Exception as e:
            print(f"  [ERROR] 复制 {name} 失败: {e}")


def resolve_formula_value(cell_value, ws, r, c):
    """
    解析单元格的值：
    - 如果是公式（如 '=F2'），尝试从同 sheet 的对应单元格取值
    - 如果是普通值，直接返回

    支持的简单公式：=F2、=F列引用本行其他列
    """
    if cell_value is None:
        return None
    if not isinstance(cell_value, str):
        return cell_value
    if not cell_value.startswith('='):
        return cell_value

    # 解析公式: =F2 这种格式
    formula = cell_value[1:].strip()  # 去掉 '='
    import re
    m = re.match(r'^([A-Z]+)(\d+)$', formula)
    if m:
        col_letter = m.group(1)
        ref_row = int(m.group(2))
        from openpyxl.utils import column_index_from_string
        ref_col = column_index_from_string(col_letter)
        # 从 ws 取对应单元格的值
        ref_val = ws.cell(row=ref_row, column=ref_col).value
        return ref_val

    # 更复杂的公式暂时不处理
    return cell_value


def load_reference_table():
    """
    加载参考表"立项台账.xlsx" → "政企、住宅表"

    重要:
      - G列"更新后项目状态" 是公式 =F2，用 data_only 读不到真实值
      - 解决方案：手动解析公式，从同 sheet 取真实单元格值
      - 进场时间/撤场时间 也可能是公式，同样用 resolve_formula_value 处理

    返回: (ref_sheet_name, header_row, (code_col, status_col, entry_col, exit_col), ref_data)
        ref_data: dict[立项编码] -> (项目状态, 进场时间, 撤场时间)
    """
    print(f"\n=== 加载参考表: {REFERENCE_FILE} ===")
    if not os.path.exists(REFERENCE_FILE):
        print(f"  [ERROR] 文件不存在: {REFERENCE_FILE}")
        return None, None, None, {}

    wb = openpyxl.load_workbook(REFERENCE_FILE, data_only=False)

    # 关键字匹配 sheet
    ref_sheet_name = find_sheet_by_keyword(wb, REFERENCE_SHEET_KEYWORD)
    if ref_sheet_name is None:
        print(f"  [WARN] 未找到包含'{REFERENCE_SHEET_KEYWORD}'的 sheet，使用第一个")
        ref_sheet_name = wb.sheetnames[0] if wb.sheetnames else None
    if ref_sheet_name is None:
        wb.close()
        return None, None, None, {}

    print(f"  操作 sheet: {ref_sheet_name}")
    ws = wb[ref_sheet_name]

    # 找表头行
    header_row = find_header_row(ws, [REF_CODE_COL, REF_STATUS_COL])
    if header_row is None:
        print(f"  [ERROR] 未找到含'{REF_CODE_COL}'和'{REF_STATUS_COL}'的表头")
        wb.close()
        return None, None, None, {}

    code_col = find_col_by_header(ws, header_row, REF_CODE_COL)
    status_col = find_col_by_header(ws, header_row, REF_STATUS_COL)
    entry_col = find_col_by_header(ws, header_row, REF_ENTRY_COL)
    exit_col = find_col_by_header(ws, header_row, REF_EXIT_COL)
    team_col = find_col_by_header(ws, header_row, REF_TEAM_COL)
    print(f"  表头行: Row {header_row}")
    print(f"  '{REF_CODE_COL}'列: {get_column_letter(code_col) if code_col else '?'}")
    print(f"  '{REF_STATUS_COL}'列: {get_column_letter(status_col) if status_col else '?'}")
    print(f"  '{REF_ENTRY_COL}'列: {get_column_letter(entry_col) if entry_col else '?'}")
    print(f"  '{REF_EXIT_COL}'列: {get_column_letter(exit_col) if exit_col else '?'}")
    print(f"  '{REF_TEAM_COL}'列: {get_column_letter(team_col) if team_col else '?'}")

    # 收集参考数据（手动解析公式）
    ref_data = {}
    for r in range(header_row + 1, ws.max_row + 1):
        code_val = ws.cell(row=r, column=code_col).value
        if code_val is None:
            continue
        code = str(code_val).strip()
        if not code:
            continue

        # 项目状态: 用 resolve_formula_value 解析公式
        status_raw = ws.cell(row=r, column=status_col).value if status_col else None
        status = resolve_formula_value(status_raw, ws, r, status_col) if status_col else None

        # 进场时间
        entry_raw = ws.cell(row=r, column=entry_col).value if entry_col else None
        entry = resolve_formula_value(entry_raw, ws, r, entry_col) if entry_col else None

        # 撤场时间
        exit_raw = ws.cell(row=r, column=exit_col).value if exit_col else None
        exit_ = resolve_formula_value(exit_raw, ws, r, exit_col) if exit_col else None

        # 接管后服务团队
        team_raw = ws.cell(row=r, column=team_col).value if team_col else None
        team = resolve_formula_value(team_raw, ws, r, team_col) if team_col else None

        ref_data[code] = (status, entry, exit_, team)

    print(f"  收集到参考数据: {len(ref_data)} 条")

    # 打印前 3 条示例
    sample_count = 0
    for code, (s, e, ex, t) in ref_data.items():
        if sample_count >= 3:
            break
        print(f"    示例[{code}]: 状态={repr(s)}, 进场={repr(e)}, 撤场={repr(ex)}, 团队={repr(t)}")
        sample_count += 1

    wb.close()
    return ref_sheet_name, header_row, (code_col, status_col, entry_col, exit_col, team_col), ref_data


def load_all_sources():
    """
    加载全部 4 个数据源文件 → 6 个 sheet 的数据

    纯净表按 sheet 名加载，欠费表自动取第一个 sheet（不受名称变化影响）。

    返回 dict:
        {
            "this_year_pure": {
                "权责收支明细表": (headers, rows),
                "半收付收支明细表": (headers, rows),
            },
            "last_year_pure": {
                "权责收支明细表": (headers, rows),
                "半收付收支明细表": (headers, rows),
            },
            "last_year_debt": {
                "<实际第一个sheet名>": (headers, rows),
            },
            "this_year_debt": {
                "<实际第一个sheet名>": (headers, rows),
            },
        }
    """
    sources = {}

    source_files = [
        ("this_year_pure", FILE_THIS_YEAR, SHEET_NAMES["this_year_pure"]),
        ("last_year_pure", FILE_LAST_YEAR, SHEET_NAMES["last_year_pure"]),
        ("last_year_debt", FILE_LAST_DEBT, SHEET_NAMES["last_year_debt"]),
        ("this_year_debt", FILE_THIS_DEBT, SHEET_NAMES["this_year_debt"]),
    ]

    for key, fp, sheet_list in source_files:
        print(f"\n[加载] {key}: {os.path.basename(fp)}")
        if not os.path.exists(fp):
            print(f"  [WARN] 文件不存在: {fp}")
            sources[key] = {}
            continue

        sources[key] = {}

        # 情况 1: sheet_list 为 None → 自动取第一个 sheet
        if sheet_list is None:
            try:
                wb = openpyxl.load_workbook(fp, read_only=True)
                first_sheet = wb.sheetnames[0] if wb.sheetnames else None
                wb.close()
                if first_sheet is None:
                    print(f"  [WARN] 文件无 sheet")
                    continue
                headers, rows = load_sheet(fp, first_sheet)
                sources[key][first_sheet] = (headers, rows)
                print(f"  [OK] 第一个 sheet '{first_sheet}': {len(rows)} 行, {len(headers)} 列")
            except Exception as e:
                print(f"  [WARN] 加载第一个 sheet 失败: {e}")
            continue

        # 情况 2: 指定了 sheet 名称列表
        for sn in sheet_list:
            try:
                headers, rows = load_sheet(fp, sn)
                sources[key][sn] = (headers, rows)
                print(f"  [OK] {sn}: {len(rows)} 行, {len(headers)} 列")
            except Exception as e:
                print(f"  [WARN] 加载 sheet '{sn}' 失败: {e}")
                sources[key][sn] = ([], [])

    return sources


# ============================================================
# 主流程
# ============================================================
def process_source_sheet(filepath, sheet_name, ref_data, log_lines):
    """
    处理单个数据源 sheet：
    1. 加载
    2. 用"立项编码"匹配参考表
    3. 在最后面新增 3 列(项目状态/进场时间/撤场时间)
    4. 写入匹配数据
    5. 保存
    """
    file_basename = os.path.basename(filepath)
    print(f"\n--- 处理: {file_basename} → {sheet_name} ---")
    log_lines.append("")
    log_lines.append("=" * 80)
    log_lines.append(f"[文件] {filepath}")
    log_lines.append(f"[Sheet] {sheet_name}")
    log_lines.append("=" * 80)

    # 1. 加载
    print("  [1/4] 加载 sheet...")
    wb = openpyxl.load_workbook(filepath, data_only=False)
    if sheet_name not in wb.sheetnames:
        print(f"  [WARN] sheet 不存在: {sheet_name}")
        log_lines.append(f"[结果] sheet 不存在，跳过")
        wb.close()
        return
    ws = wb[sheet_name]

    # 找表头行
    header_row = find_header_row(ws, ["立项编码"])
    if header_row is None:
        print(f"  [WARN] 未找到'立项编码'表头行，跳过")
        log_lines.append(f"[结果] 未找到'立项编码'表头行，跳过")
        wb.close()
        return
    log_lines.append(f"[表头行] Row {header_row}")
    print(f"  表头行: Row {header_row}")

    code_col = find_col_by_header(ws, header_row, "立项编码")
    if code_col is None:
        print(f"  [WARN] 无'立项编码'列，跳过")
        log_lines.append(f"[结果] 无'立项编码'列，跳过")
        wb.close()
        return
    log_lines.append(f"[匹配键列] {get_column_letter(code_col)}列 ('立项编码')")
    print(f"  '立项编码'列: {get_column_letter(code_col)}")

    # 找"考核属性"列（要被覆盖的列）
    assess_col = find_col_by_header(ws, header_row, "考核属性")
    if assess_col is None:
        print(f"  [WARN] 无'考核属性'列，跳过覆盖")
        log_lines.append(f"[考核属性] 无此列，跳过覆盖")
    else:
        log_lines.append(f"[考核属性列] {get_column_letter(assess_col)}列 (将被'接管后服务团队'覆盖)")
        print(f"  '考核属性'列: {get_column_letter(assess_col)}")

    # 黄色填充
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    # 2. 匹配
    print("  [2/4] 匹配立项编码...")
    matched_rows = []  # [(row_num, code)]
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
    matched_count = len(matched_rows)
    not_matched_count = len(not_matched_codes)
    log_lines.append(f"[匹配] 命中 {matched_count} 行, 未命中 {not_matched_count} 行")
    print(f"  命中: {matched_count}, 未命中: {not_matched_count}")

    # 3. 在最后新增 3 列
    print("  [3/4] 新增 3 列(项目状态/进场时间/撤场时间)...")
    last_col = ws.max_column
    new_col_start = last_col + 1
    for i, header in enumerate(NEW_COL_HEADERS):
        ws.cell(row=header_row, column=new_col_start + i, value=header)
    new_col_letters = f"{get_column_letter(new_col_start)}-{get_column_letter(new_col_start + 2)}"
    log_lines.append(f"[新增列] {new_col_letters} (列号 {new_col_start}-{new_col_start + 2})")
    log_lines.append(f"         表头: {NEW_COL_HEADERS[0]} | {NEW_COL_HEADERS[1]} | {NEW_COL_HEADERS[2]}")
    print(f"  新增列位置: {new_col_letters}")

    # 4. 写入匹配数据
    print("  [4/4] 写入匹配数据...")
    log_lines.append("-" * 80)

    written_count = 0
    assess_changed_count = 0
    changed_details = []  # 只收集考核属性有变化的行
    for r, code in matched_rows:
        status, entry, exit_, team = ref_data[code]
        # 写入新增 3 列
        ws.cell(row=r, column=new_col_start, value=status)
        ws.cell(row=r, column=new_col_start + 1, value=entry)
        ws.cell(row=r, column=new_col_start + 2, value=exit_)

        # 覆盖"考核属性"列 + 标黄
        if assess_col is not None:
            old_assess = ws.cell(row=r, column=assess_col).value
            old_assess_str = str(old_assess).strip() if old_assess is not None else ""
            new_assess_str = str(team).strip() if team is not None else ""
            if old_assess_str != new_assess_str:
                ws.cell(row=r, column=assess_col, value=team)
                ws.cell(row=r, column=assess_col).fill = yellow_fill
                assess_changed_count += 1
                # 记录变更明细
                status_str = str(status) if status is not None else ""
                entry_str = str(entry) if entry is not None else ""
                exit_str = str(exit_) if exit_ is not None else ""
                changed_details.append(
                    f"  {r:<8}{code:<22}{old_assess_str:<12}{new_assess_str:<12}{status_str:<12}{entry_str:<14}{exit_str:<14}"
                )
            else:
                # 值未变，仍写一次（保持一致性）
                ws.cell(row=r, column=assess_col, value=team)

        written_count += 1

    # 只展示考核属性有变化的行（标黄行）
    if changed_details:
        log_lines.append(f"[考核属性变更明细] (共 {assess_changed_count} 行标黄):")
        log_lines.append(f"  {'目标行':<8}{'立项编码':<22}{'原考核属性':<12}{'新考核属性':<12}{'项目状态':<12}{'进场时间':<14}{'撤场时间':<14}")
        log_lines.append("  " + "-" * 90)
        for detail in changed_details:
            log_lines.append(detail)
        log_lines.append("  " + "-" * 90)
    else:
        log_lines.append("[考核属性变更] 无变更，0 行标黄")

    log_lines.append(f"[写入汇总] 新增列写入 {written_count} 行, '考核属性'实际修改 {assess_changed_count} 行 (值有变化)")
    print(f"  写入数据行数: {written_count}, 考核属性变更: {assess_changed_count}")

    # 未命中的（前 10 条）
    if not_matched_codes:
        log_lines.append(f"[未命中] 前 10 条: {[(r, c) for r, c in not_matched_codes[:10]]}")

    # 保存
    wb.save(filepath)
    wb.close()
    log_lines.append(f"[保存] {filepath}")
    log_lines.append(f"[结果] {file_basename}/{sheet_name}: 命中{matched_count}, 写入{written_count}, 考核属性修改{assess_changed_count}, 新增列{new_col_letters}")
    print(f"  [OK] 已保存: {filepath}")


def main():
    print("=" * 70)
    print("数据转换脚本 - 数据源立项台账匹配")
    print("=" * 70)
    print(f"开始时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")

    log_lines = []
    log_lines.append("=" * 80)
    log_lines.append("操作: 数据源 4 文件 6 sheet 立项台账匹配")
    log_lines.append(f"开始时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    log_lines.append("=" * 80)
    log_lines.append("")
    log_lines.append(f"数据源目录: {DATASOURCE_DIR}")
    log_lines.append(f"输出目录: {OUTPUT_DIR}")
    log_lines.append(f"参考表: {REFERENCE_FILE}")
    log_lines.append(f"匹配键: 立项编码")
    log_lines.append(f"新增列: {NEW_COL_HEADERS[0]} ({REF_STATUS_COL}) / {NEW_COL_HEADERS[1]} ({REF_ENTRY_COL}) / {NEW_COL_HEADERS[2]} ({REF_EXIT_COL})")
    log_lines.append("")

    # 1. 先把源文件复制到 output 目录
    copy_source_to_output()
    log_lines.append(f"[复制] 源文件 -> {OUTPUT_DIR}")

    # 2. 加载参考表
    ref_sheet_name, ref_header_row, ref_cols, ref_data = load_reference_table()
    if ref_data is None:
        print("[ERROR] 参考表加载失败，终止")
        return
    log_lines.append(f"参考表: {REFERENCE_FILE} → {ref_sheet_name}")
    log_lines.append(f"  表头行: {ref_header_row}")
    log_lines.append(f"  收集参考数据: {len(ref_data)} 条")
    log_lines.append("")

    # 3. 加载所有数据源 (从 output 目录)
    print("\n=== 加载数据源 ===")
    sources = load_all_sources()

    log_lines.append("=" * 80)
    log_lines.append("各 sheet 处理结果:")
    log_lines.append("=" * 80)

    # 4. 处理每个数据源 sheet
    source_file_map = {
        "this_year_pure": FILE_THIS_YEAR,
        "last_year_pure": FILE_LAST_YEAR,
        "last_year_debt": FILE_LAST_DEBT,
        "this_year_debt": FILE_THIS_DEBT,
    }
    for key, sheets in sources.items():
        if not sheets:
            log_lines.append(f"\n[{key}] 无 sheet 数据，跳过")
            continue
        fp = source_file_map.get(key)
        for sn in sheets.keys():
            process_source_sheet(fp, sn, ref_data, log_lines)

    # 4. 写日志
    os.makedirs(LOG_DIR, exist_ok=True)
    with open(LOG_FILE, "w", encoding="utf-8") as f:
        f.write("\n".join(log_lines))
    print(f"\n=== 日志已写入: {LOG_FILE} ===")
    print(f"\n=== 完成 ===")


if __name__ == "__main__":
    main()
