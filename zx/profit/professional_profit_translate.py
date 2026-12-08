# -*- coding: utf-8 -*-
r"""
专业公司区域公司利润成表 - 数据填充程序
读取 CBGZ-FZY.xlsx 中黄色底色单元格的规则，从数据源提取数据填充到对应单元格。

模板: D:\sandbox\analysis\profit\test\rules\CBGZ-FZY.xlsx
输出: D:\sandbox\analysis\profit\test\当月专业公司区域公司利润成表.xlsx
"""

import pandas as pd
import openpyxl
from openpyxl.utils import get_column_letter
import os
import re

TEMPLATE_FILE = r"D:\sandbox\analysis\profit\test\rules\CBGZ-FZY.xlsx"
DATA_DIR = r"D:\sandbox\analysis\profit\test"
DETAIL_SDATA_DIR = r"D:\sandbox\analysis\profit\test\detailSdata"
OUTPUT_FILE = os.path.join(DATA_DIR, "当月专业公司区域公司利润成表.xlsx")

FILE_MAP = {
    # 汇总表（detailSdata目录）
    '当年收支汇总表': '当年收支汇总表.xlsx',
    '当年收支汇总表.xlsx': '当年收支汇总表.xlsx',
    '去年收支汇总表': '去年收支汇总表.xlsx',
    '去年收支汇总表.xlsx': '去年收支汇总表.xlsx',
    # 团餐
    'E团餐数据公示': 'E团餐数据公示.xlsx',
    # AC表
    'AC表': 'AC表.xlsx',
    'AC表.xlsx': 'AC表.xlsx',
}

# 哪些数据源的 xlsx 文件在 detailSdata 子目录下
DETAIL_SDATA_SOURCES = {
    '当年收支汇总表', '当年收支汇总表.xlsx',
    '去年收支汇总表', '去年收支汇总表.xlsx',
}


def col_letter_to_idx(col_letter):
    """列字母 -> 0-based列索引"""
    col_letter = col_letter.upper()
    idx = 0
    for ch in col_letter:
        idx = idx * 26 + (ord(ch) - ord('A') + 1)
    return idx - 1


def cell_ref_to_row_col(cell_ref):
    """'C6' -> (0-based行, 0-based列)"""
    m = re.match(r'^([A-Z]+)(\d+)$', cell_ref.upper())
    if m:
        return int(m.group(2)) - 1, col_letter_to_idx(m.group(1))
    return None, None


def safe_float(val):
    if val is None:
        return None
    if isinstance(val, (int, float)):
        if pd.isna(val):
            return None
        return float(val)
    try:
        return float(val)
    except (ValueError, TypeError):
        return None


def load_data():
    """加载所有数据文件，返回 {short_name: {sheet_name: DataFrame}}"""
    data = {}
    for short_name, filename in FILE_MAP.items():
        # 优先在 detailSdata 目录查找
        if short_name in DETAIL_SDATA_SOURCES:
            fp = os.path.join(DETAIL_SDATA_DIR, filename)
        else:
            fp = os.path.join(DATA_DIR, filename)

        if not os.path.exists(fp):
            # 回退到 DATA_DIR
            fp2 = os.path.join(DATA_DIR, filename)
            if os.path.exists(fp2):
                fp = fp2
            else:
                print(f"  [WARN] 文件不存在: {fp}")
                continue
        try:
            xls = pd.ExcelFile(fp)
            sheets = {}
            for sn in xls.sheet_names:
                try:
                    df = pd.read_excel(xls, sheet_name=sn, header=None)
                    sheets[sn] = df
                except Exception as e:
                    print(f"  [WARN] Sheet读取失败 {sn}: {e}")
            data[short_name] = sheets
            print(f"  [OK] {short_name} -> {filename}")
        except Exception as e:
            print(f"  [ERROR] {filename}: {e}")
    return data


def parse_yellow_rule(rule_text):
    """
    解析黄底单元格规则文本。
    格式A: 数据源："xxx"，\n，取C7数据 (逗号后可能有空格)
    格式B: 数据源："xxx"，\n，取C7数据，没数则标记0
    格式C: 数据源：xxx，sheet：xxx\n，取C12数据
    格式D: 用本行X列-本行Y列，再用结果除以Y列，如果Y列的数字为负，则分母的Y列取绝对值
          (新增的计算公式型规则)
    """
    if not rule_text or not isinstance(rule_text, str):
        return None
    rule_text = rule_text.strip()

    # 提取"没数则标记0"标志
    mark_zero = '没数则标记0' in rule_text

    # 清理换行符，统一格式（处理\r\n和\n）
    rule_text = rule_text.replace('\r\n', '\n')

    # 定义中文引号字符
    quote_chars = '\u201c\u201d"\''

    # 格式D: 公式型 - "用本行X列-本行Y列，再用结果除以Y列，如果Y列的数字为负，则分母的Y列取绝对值"
    # 同时支持 "用本行X列-本行Y列，再用结果除以X列..."
    # 支持"先用本行"（多了一个"先"字）的格式
    if '本行' in rule_text and '除以' in rule_text and '取绝对值' in rule_text:
        # 提取分子X（前面"除以"那项）- 支持"用本行"或"先用本行"
        m_num = re.search(r'先?用本行([A-Z]+)列-本行([A-Z]+)列，再用结果除以([A-Z]+)列', rule_text)
        if m_num:
            return {
                'type': 'formula_diff_ratio',
                'num_col1': m_num.group(1).upper(),
                'num_col2': m_num.group(2).upper(),
                'den_col': m_num.group(3).upper(),
                'mark_zero': mark_zero,
                'raw': rule_text,
            }

    # 格式C: 有 sheet - 数据源：xxx，sheet：xxx\n，取XX数据
    # 注意：逗号后可能有空格，然后是换行符
    m = re.match(r'数据源[：:]\s*(.+?)\s*[，,]\s*sheet[：:]\s*(.+?)\s*\r?\n[，,]?\s*(.+)', rule_text, re.DOTALL)
    if m:
        source_name = m.group(1).strip().strip(quote_chars)
        sheet_name = m.group(2).strip().strip(quote_chars)
        logic = m.group(3).strip()
        logic = logic.replace('，没数则标记0', '').replace('没数则标记0', '').strip()

        base = {'source': source_name, 'sheet': sheet_name, 'mark_zero': mark_zero}
        cell_m = re.search(r'取([A-Z]+\d+)数据', logic)
        if cell_m:
            return {**base, 'type': 'cell_ref', 'cell': cell_m.group(1).upper()}
        return {**base, 'type': 'unknown', 'raw': logic}

    # 格式A/B: 无 sheet - 数据源：xxx，\n，取XX数据
    # 关键点：逗号后可能有空格，然后是换行符
    m = re.match(r'数据源[：:]\s*(.+?)[，,]\s*\r?\n[，,]?\s*(.+)', rule_text, re.DOTALL)
    if m:
        source_name = m.group(1).strip().strip(quote_chars)
        logic = m.group(2).strip()
        logic = logic.replace('，没数则标记0', '').replace('没数则标记0', '').strip()

        base = {'source': source_name, 'sheet': '', 'mark_zero': mark_zero}
        cell_m = re.search(r'取([A-Z]+\d+)数据', logic)
        if cell_m:
            return {**base, 'type': 'cell_ref', 'cell': cell_m.group(1).upper()}
        return {**base, 'type': 'unknown', 'raw': logic}

    return None


def match_source(source_name, data):
    """模糊匹配数据源名称"""
    source_name = source_name.strip()
    if source_name in data:
        return source_name
    # 去掉 .xlsx 后缀再匹配
    clean_name = source_name.replace('.xlsx', '').replace('.XLSX', '')
    if clean_name in data:
        return clean_name
    for k in data:
        if source_name in k or k in source_name or clean_name in k or k in clean_name:
            return k
    return None


def match_sheet(sheet_name, sheets):
    """模糊匹配sheet名称"""
    if sheet_name in sheets:
        return sheet_name
    for s in sheets:
        if sheet_name in s or s in sheet_name:
            return s
        # 去掉特殊字符后再匹配
        clean_rule = sheet_name.replace('_', '').replace('-', '').replace(' ', '')
        clean_s = s.replace('_', '').replace('-', '').replace(' ', '')
        if clean_rule in clean_s or clean_s in clean_rule:
            return s
    return None


def execute_cell_ref(rule, data):
    """执行单元格引用规则"""
    # 兜底：确保 match_sheet 在当前作用域可见（防止某些环境下出现 NameError）
    global match_sheet
    if 'match_sheet' not in dir() or match_sheet is None:
        def match_sheet(sheet_name, sheets):
            if sheet_name in sheets:
                return sheet_name
            for s in sheets:
                if sheet_name in s or s in sheet_name:
                    return s
            return None

    source_key = match_source(rule['source'], data)
    if not source_key:
        print(f"  [WARN] 数据源未找到: {rule['source']}")
        return None

    sheets = data[source_key]
    sheet_name = rule.get('sheet', '')

    # 如果 yellow 规则没有 sheet（如 当年收支汇总表），默认用数据源的第一个匹配 sheet
    if not sheet_name:
        # 尝试匹配 "收支汇总表-管理口径"
        matched_sheet = match_sheet('收支汇总表-管理口径', sheets)
        if not matched_sheet:
            # 回退到第一个sheet
            matched_sheet = list(sheets.keys())[0] if sheets else None
    else:
        matched_sheet = match_sheet(sheet_name, sheets)

    if not matched_sheet:
        print(f"  [WARN] Sheet未找到: {sheet_name or '(默认)'}")
        return None

    df = sheets[matched_sheet]
    row_idx, col_idx = cell_ref_to_row_col(rule['cell'])
    if row_idx is not None and col_idx is not None:
        if row_idx < len(df) and col_idx < len(df.columns):
            return safe_float(df.iloc[row_idx, col_idx])
    print(f"  [WARN] 单元格超出范围: {rule['cell']}")
    return None


def execute_conditional_sum(rule, data):
    """执行条件汇总规则"""
    # 兜底：确保 match_sheet 可见
    global match_sheet
    if 'match_sheet' not in dir() or match_sheet is None:
        def match_sheet(sheet_name, sheets):
            if sheet_name in sheets:
                return sheet_name
            for s in sheets:
                if sheet_name in s or s in sheet_name:
                    return s
            return None

    source_key = match_source(rule['source'], data)
    if not source_key:
        print(f"  [WARN] 数据源未找到: {rule['source']}")
        return None

    sheets = data[source_key]
    sheet_name = rule.get('sheet', '')
    matched_sheet = match_sheet(sheet_name, sheets)
    if not matched_sheet:
        print(f"  [WARN] Sheet未找到: {sheet_name}")
        return None

    df = sheets[matched_sheet]
    fc_idx = col_letter_to_idx(rule['filter_col'])
    sc_idx = col_letter_to_idx(rule['sum_col'])

    if fc_idx >= len(df.columns):
        return None

    col_data = df.iloc[:, fc_idx].astype(str)
    # 基础筛选：包含关键字，排除指定值
    mask = col_data.str.contains(rule['filter_val'], na=False) & \
        ~col_data.str.contains(rule['exclude_val'], na=False)
    # 额外排除汇总行（如"酒店达成"、"酒店目标"、"酒店达成率"）
    exclude_patterns = ['达成', '目标', '达成率']
    for pat in exclude_patterns:
        mask = mask & ~col_data.str.contains(pat, na=False)
    filtered = df[mask]

    if sc_idx < len(filtered.columns):
        total = pd.to_numeric(filtered.iloc[:, sc_idx], errors='coerce').sum()
        return total if pd.notna(total) else None
    return None


def execute_formula(rule, target_row, target_col, wb, data=None, data_only_wb=None):
    """
    执行公式型规则 (O/Q列新增规则)：
    "用本行X列-本行Y列，再用结果除以Y列（分母为负则取绝对值）"
    target_row/target_col: 当前要填充的目标单元格位置
    wb: openpyxl Workbook（公式形式）
    data: 数据源 dict
    data_only_wb: openpyxl Workbook（data_only=True，用于读公式缓存值）
    """
    ws = wb['专业公司  区域公司 数据']
    num_col1_idx = col_letter_to_idx(rule['num_col1']) + 1  # 1-based
    num_col2_idx = col_letter_to_idx(rule['num_col2']) + 1
    den_col_idx = col_letter_to_idx(rule['den_col']) + 1

    n1 = _resolve_dep_value(ws, data_only_wb, target_row, num_col1_idx)
    n2 = _resolve_dep_value(ws, data_only_wb, target_row, num_col2_idx)
    nd = _resolve_dep_value(ws, data_only_wb, target_row, den_col_idx)

    # 兜底：依赖列是公式（当前 ws 是字符串、数据源没缓存）时，用本列 3 到 target_row-1 行的黄底规则求和
    if data is not None:
        if n1 is None:
            n1 = _sum_col_yellow_rules(target_row, rule['num_col1'], data)
        if n2 is None:
            n2 = _sum_col_yellow_rules(target_row, rule['num_col2'], data)
        if nd is None:
            nd = _sum_col_yellow_rules(target_row, rule['den_col'], data)

    if n1 is None or n2 is None or nd is None:
        return None

    numerator = n1 - n2
    denominator = abs(nd) if nd < 0 else nd

    if denominator == 0:
        return None
    return numerator / denominator


def _is_valid_number(v):
    """判断是否为有效数字（不是 None、不是字符串、不是 NaN）"""
    if v is None:
        return False
    if isinstance(v, str):
        return False  # 公式字符串、规则文本等
    if isinstance(v, float):
        import math
        return not math.isnan(v)
    return True


def _resolve_dep_value(ws, data_only_wb, row, col_idx):
    """读取指定单元格的实际值。
    策略：data_only_wb 缓存的公式结果可能是陈旧的（0或None），
    所以优先看 ws 当前值（非字符串公式说明已被填值），
    否则尝试 data_only_wb（仅当非零），
    否则返回 None 走兜底。"""
    # 1. 看当前 ws 中的值（如果第一遍 cell_ref 已填过，会是数字）
    v = ws.cell(row=row, column=col_idx).value
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v) if v == v else None  # NaN 检查
    # 2. 退化到 data_only 缓存（如果值非零）
    if data_only_wb is not None:
        try:
            v2 = data_only_wb['专业公司  区域公司 数据'].cell(row=row, column=col_idx).value
            if isinstance(v2, (int, float)) and not isinstance(v2, bool) and v2 != 0:
                return float(v2)
        except Exception:
            pass
    return None  # 让调用方走兜底


def _sum_col_yellow_rules(target_row, col_letter, data):
    """
    兜底：当目标行某列是公式且无缓存时，
    用本列在 3-9 行的黄底规则对应的源数据值求和（模拟 SUM 行为）。
    """
    col_idx = col_letter_to_idx(col_letter) + 1
    total = 0.0
    found_any = False
    for r in range(3, target_row):  # 累加本列 3 到 target_row-1 行的黄底值
        dep_rule = wb_rules_cache.get((r, col_idx))
        if dep_rule and dep_rule['type'] == 'cell_ref':
            v = execute_cell_ref(dep_rule, data)
            if v is not None:
                if r in WAN_ROWS_GLOBAL:
                    v = v / 10000
                total += v
                found_any = True
    return total if found_any else None


def process():
    print("=" * 60)
    print("专业公司区域公司利润成表 - 数据填充")
    print("=" * 60)

    # 1. 加载数据
    print("\n=== 加载数据文件 ===")
    data = load_data()

    # 2. 读取模板，找到所有黄底单元格规则
    print("\n=== 读取模板规则 ===")
    wb = openpyxl.load_workbook(TEMPLATE_FILE)
    ws = wb['专业公司  区域公司 数据']

    # 额外加载一份 data_only=True 的 wb，用于读公式缓存值
    try:
        data_only_wb = openpyxl.load_workbook(TEMPLATE_FILE, data_only=True)
    except Exception as e:
        print(f"  [WARN] data_only 加载失败: {e}")
        data_only_wb = None

    rules = {}  # (row, col) -> parsed_rule
    for row in range(1, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=row, column=col)
            fill = cell.fill
            if fill and fill.start_color and fill.start_color.rgb:
                rgb = str(fill.start_color.rgb)
                if 'FFFF00' in rgb:
                    val = cell.value
                    if val and isinstance(val, str):
                        rule_text = str(val).strip()
                        rule = parse_yellow_rule(rule_text)
                        if rule:
                            rules[(row, col)] = rule
                            cl = get_column_letter(col)
                            print(f"  {cl}{row} ({cell.coordinate}): {rule['type']} cell={rule.get('cell','?')}")

    # 暴露给 execute_formula 使用的全局缓存（公式列依赖本行其他黄底规则）
    global wb_rules_cache, WAN_ROWS_GLOBAL
    wb_rules_cache = rules
    WAN_ROWS_GLOBAL = {12, 13, 14, 15, 16}

    # 3. 执行规则填充数据
    print("\n=== 执行规则填充数据 ===")

    # 公式类规则要等所有 cell_ref 填完后才能算
    cell_ref_count = sum(1 for r in rules.values() if r['type'] == 'cell_ref')
    formula_count = sum(1 for r in rules.values() if r['type'] == 'formula_diff_ratio')
    print(f"  共 {cell_ref_count} 个 cell_ref 规则，{formula_count} 个公式规则")

    # 第一遍：处理所有 cell_ref 规则
    # I-Q 列的数字格式：保留两位小数
    TWO_DEC_COLS = {'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q'}
    for (row, col), rule in rules.items():
        if rule['type'] != 'cell_ref':
            continue
        cl = get_column_letter(col)
        result = execute_cell_ref(rule, data)

        if result is not None:
            # 团餐/金令金匠/涪陵酒店 数据源是元，需转换为万元
            if row in WAN_ROWS_GLOBAL:
                result = result / 10000
            cell_obj = ws.cell(row=row, column=col)
            cell_obj.value = result
            if cl in TWO_DEC_COLS:
                cell_obj.number_format = '#,##0.00'
            print(f"  {cl}{row} = {result:,.2f}")
        elif rule.get('mark_zero'):
            cell_obj = ws.cell(row=row, column=col)
            cell_obj.value = 0
            if cl in TWO_DEC_COLS:
                cell_obj.number_format = '#,##0.00'
            print(f"  {cl}{row} = 0 (没数则标记0)")
        else:
            print(f"  [WARN] {cl}{row} 未获取到数据")

    # 第二遍：处理所有公式规则（依赖本行已填充/源数据中的值）
    for (row, col), rule in rules.items():
        if rule['type'] != 'formula_diff_ratio':
            continue
        cl = get_column_letter(col)
        result = execute_formula(rule, row, col, wb, data, data_only_wb)

        if result is not None:
            ws.cell(row=row, column=col).value = result
            # O/Q 列用百分比展示
            ws.cell(row=row, column=col).number_format = '0.00%'
            print(f"  {cl}{row} (公式) = {result:.4f}")
        elif rule.get('mark_zero'):
            ws.cell(row=row, column=col).value = 0
            ws.cell(row=row, column=col).number_format = '0.00%'
            print(f"  {cl}{row} = 0 (没数则标记0)")
        else:
            print(f"  [WARN] {cl}{row} 公式无足够数据")

    # 4. 保存（区域小计和合计行由Excel公式自动计算）
    print(f"\n=== 保存结果 ===")
    wb.save(OUTPUT_FILE)
    print(f"[OK] 已保存到: {OUTPUT_FILE}")
    print("\n=== 程序执行完成 ===")
    return wb


if __name__ == '__main__':
    process()
