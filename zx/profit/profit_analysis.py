"""
利润分析脚本
根据规则模板中黄色标注的单元格，从 当年S经营收支表.xlsx / 去年S经营收支表.xlsx
提取汇总数据并填充。只计算黄色单元格（从数据源汇总），其他不动。

颜色含义：
  FFFFFF00 (亮黄) = 从数据源汇总：读取源文件 -> 按条件筛选 -> SUM汇总
  FF00B050 (绿色) = 列汇总（已有公式，不动）
  无底色公式     = 已有公式（不动）

用法：
  python profit_analysis.py
"""

import os
import re
import openpyxl
from openpyxl.utils import get_column_letter
from copy import copy

# ============================================================
# 路径配置
# ============================================================
BASE_DIR = r"D:\sandbox\analysis\profit\test"
CURRENT_YEAR_FILE = os.path.join(BASE_DIR, "当年S经营收支表.xlsx")
LAST_YEAR_FILE = os.path.join(BASE_DIR, "去年S经营收支表.xlsx")
DATA_SHEET_NAME = "权责收支明细表"

# 半收付口径数据源（累计回收现金收入 / 考核净利润-未含管理费）
CURRENT_BSF_FILE = os.path.join(BASE_DIR, "当年半收付明细表.xlsx")
LAST_BSF_FILE = os.path.join(BASE_DIR, "去年半收付明细表.xlsx")
BSF_SHEET_NAME = "半收付收支明细表"

RULES_RESIDENTIAL = os.path.join(BASE_DIR, "rules", "profit_rules_residential.xlsx")
RULES_GOVERNMENT = os.path.join(BASE_DIR, "rules", "profit_rules_government.xlsx")

OUTPUT_RESIDENTIAL = os.path.join(BASE_DIR, "residential_analysis.xlsx")
OUTPUT_GOVERNMENT = os.path.join(BASE_DIR, "government_analysis.xlsx")

# 标记色
YELLOW_RGB = "FFFFFF00"


def is_yellow(fill):
    """判断单元格是否为亮黄色 (FFFFFF00)"""
    try:
        if fill and fill.fgColor:
            rgb = fill.fgColor.rgb
            if rgb:
                return str(rgb) == YELLOW_RGB
    except:
        pass
    return False


def load_data_source(filepath, sheet_name):
    """
    加载数据源，返回 (headers, rows)
    headers: list of col names from row 1
    rows: list of dicts [{col_letter: value}, ...] from row 2 onwards

    优先用 data_only=True 读取缓存值，如果值为 None 则用 data_only=False
    读公式并尝试手动计算（支持 =N-J 等简单公式）。
    """
    wb_data = openpyxl.load_workbook(filepath, data_only=True)
    ws_data = wb_data[sheet_name]

    wb_formula = openpyxl.load_workbook(filepath, data_only=False)
    ws_formula = wb_formula[sheet_name]

    # 读取表头（第1行）
    headers = []
    for c in range(1, ws_data.max_column + 1):
        v = ws_data.cell(row=1, column=c).value
        headers.append(str(v).replace("\n", "").replace("\r", "").strip() if v else "")

    # 读取数据行（第2行开始）
    rows = []
    for r in range(2, ws_data.max_row + 1):
        row_data = {}
        has_data = False
        for c in range(1, ws_data.max_column + 1):
            v = ws_data.cell(row=r, column=c).value
            col_letter = get_column_letter(c)

            # 如果 data_only 读不到值，尝试从公式计算
            if v is None:
                formula_cell = ws_formula.cell(row=r, column=c)
                if formula_cell.value and isinstance(formula_cell.value, str) and formula_cell.value.startswith('='):
                    v = _eval_formula(formula_cell.value, ws_data, r, c)

            if v is not None:
                has_data = True
            row_data[col_letter] = v
        if has_data:
            rows.append(row_data)

    wb_data.close()
    wb_formula.close()
    return headers, rows


def _eval_formula(formula_str, ws_data, row, col):
    """尝试手动计算简单公式，如 =N2-J2"""
    import re
    f = formula_str.lstrip('=')
    # 匹配 字母+数字 的单元格引用
    pattern = re.compile(r'([A-Z]+)(\d+)')
    parts = pattern.split(f)
    result_parts = []
    for part in parts:
        if re.match(r'^[A-Z]+$', part) and len(result_parts) > 0 and result_parts[-1] == '':
            # 这是列字母，等待后面的行号
            continue
        m = re.match(r'^(\d+)$', part)
        if m and len(result_parts) > 0 and re.match(r'^[A-Z]+$', result_parts[-1]):
            col_letter = result_parts.pop()
            ref_row = int(m.group(1))
            try:
                ref_col = openpyxl.utils.column_index_from_string(col_letter)
                val = ws_data.cell(row=ref_row, column=ref_col).value
                if val is not None:
                    result_parts.append(str(val))
                else:
                    result_parts.append('0')
            except:
                result_parts.append('0')
        else:
            result_parts.append(part)

    expr = ''.join(result_parts)
    try:
        return float(eval(expr))
    except:
        return None


def _eval_ws_formula(formula_str, ws, row, col):
    """在 worksheet 上下文中手动求值简单 Excel 公式。
    支持：=H3-G3（加减）、=C3/B3（除法）、=SUM(B3:B9)（区域求和）、=J3+K3（加法）
    """
    import re
    f = formula_str.lstrip('=').strip()
    
    # 处理 SUM 函数
    sum_match = re.match(r'^SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)$', f, re.IGNORECASE)
    if sum_match:
        col_start_letter, row_start, col_end_letter, row_end = sum_match.groups()
        col_start = openpyxl.utils.column_index_from_string(col_start_letter)
        col_end = openpyxl.utils.column_index_from_string(col_end_letter)
        row_start, row_end = int(row_start), int(row_end)
        total = 0.0
        for rr in range(row_start, row_end + 1):
            for cc in range(col_start, col_end + 1):
                v = ws.cell(row=rr, column=cc).value
                if v is not None:
                    try:
                        total += float(v)
                    except (ValueError, TypeError):
                        pass
        return total

    # 处理简单二元运算：=H3-G3、=J3+K3、=C3/B3
    # 匹配 字母+数字 的单元格引用
    cell_refs = re.findall(r'([A-Z]+)(\d+)', f)
    operators = re.findall(r'([+\-*/])', f)
    
    if len(cell_refs) == 2 and len(operators) == 1:
        try:
            col1 = openpyxl.utils.column_index_from_string(cell_refs[0][0])
            row1 = int(cell_refs[0][1])
            col2 = openpyxl.utils.column_index_from_string(cell_refs[1][0])
            row2 = int(cell_refs[1][1])
            v1 = ws.cell(row=row1, column=col1).value
            v2 = ws.cell(row=row2, column=col2).value
            if v1 is not None and v2 is not None:
                v1, v2 = float(v1), float(v2)
                if operators[0] == '+':
                    return v1 + v2
                elif operators[0] == '-':
                    return v1 - v2
                elif operators[0] == '*':
                    return v1 * v2
                elif operators[0] == '/':
                    if v2 != 0:
                        return v1 / v2
        except (ValueError, TypeError):
            pass

    return None


def sum_column(data_rows, filter_col, filter_val, sum_col):
    """
    从数据行中筛选并汇总。
    filter_col: 筛选列字母 (如 'E' 对应考核属性)
    filter_val: 筛选值 (如 '住宅服务')
    sum_col: 汇总列字母 (如 'G' 对应营业收入)
    返回数值。
    """
    total = 0.0
    for row in data_rows:
        cell_val = row.get(filter_col)
        if cell_val is not None and str(cell_val).strip() == filter_val:
            val = row.get(sum_col)
            if val is not None:
                try:
                    total += float(val)
                except (ValueError, TypeError):
                    pass
    return total


def parse_rule_text(rule_text):
    """
    解析黄色单元格的规则文本，提取参数。
    支持两种格式:
    1. 数据源："{file}"，sheet："{sheet}"\nE列筛选{val}，A列筛选{region}，进行{col}列汇总
    2. 数据源："{file}"，sheet："{sheet}"\n{col1}列筛选{val1}，{col2}列筛选{val2}，进行{col}列汇总

    返回 dict: {file, sheet, filter_col, filter_val, region_col, region_val, sum_col}
    """
    if not rule_text:
        return None

    text = str(rule_text).strip()

    # 提取数据源文件（支持中英文引号）
    file_match = re.search(r'数据源[：:]\s*[""\u201c]([^""\u201d]+)[""\u201d]', text)
    if not file_match:
        return None
    source_file = file_match.group(1)

    # 提取sheet
    sheet_match = re.search(r'sheet[：:]\s*[""\u201c]([^""\u201d]+)[""\u201d]', text)
    sheet_name = sheet_match.group(1) if sheet_match else "权责收支明细表"

    # 提取筛选条件："{列}列筛选{值}"（值以空白或中文逗号结尾）
    filter_matches = re.findall(r'([A-Z]+)列筛选([^\s，,]+)', text)
    filter_conditions = {}
    for col, val in filter_matches:
        filter_conditions[col] = val

    # 提取汇总列：进行{列}列汇总
    sum_match = re.search(r'进行([A-Z]+)列汇总', text)
    sum_col = sum_match.group(1) if sum_match else None

    return {
        "source_file": source_file,
        "sheet_name": sheet_name,
        "filter_col": list(filter_conditions.keys())[0] if filter_conditions else None,
        "filter_val": list(filter_conditions.values())[0] if filter_conditions else None,
        "region_col": list(filter_conditions.keys())[1] if len(filter_conditions) > 1 else None,
        "region_val": list(filter_conditions.values())[1] if len(filter_conditions) > 1 else None,
        "sum_col": sum_col,
    }


def process_template(template_path, output_path, current_data, last_data,
                     current_bsf=None, last_bsf=None):
    """
    处理单个规则模板，生成分析结果文件。

    流程：
    1. 打开模板
    2. 遍历所有单元格，找到黄色标注的
    3. 黄色：从数据源汇总填充数值
    4. 其他单元格不动（保留模板原有的公式和值）
    """
    # 加载模板（保留公式，用 data_only=False）
    wb = openpyxl.load_workbook(template_path)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        print(f"\n  处理 Sheet: {sheet_name}")

        yellow_count = 0
        errors = []

        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(row=r, column=c)
                fill = cell.fill

                if not is_yellow(fill):
                    continue

                # === 黄色单元格：从数据源汇总 ===
                rule_text = cell.value
                parsed = parse_rule_text(rule_text)

                if parsed is None:
                    errors.append(f"  ({r},{c}): 无法解析规则: {rule_text}")
                    continue

                source_file = parsed["source_file"]
                filter_col = parsed["filter_col"]
                filter_val = parsed["filter_val"]
                region_col = parsed["region_col"]
                region_val = parsed["region_val"]
                sum_col = parsed["sum_col"]

                if not sum_col:
                    errors.append(f"  ({r},{c}): 未找到汇总列")
                    continue

                # 选择数据源（半收付口径优先判断）
                if "半收付" in source_file:
                    data_rows = current_bsf if "当年" in source_file else last_bsf
                elif "当年" in source_file:
                    data_rows = current_data
                elif "去年" in source_file:
                    data_rows = last_data
                else:
                    data_rows = None

                if data_rows is None:
                    errors.append(f"  ({r},{c}): 数据源未加载: {source_file}")
                    continue

                # 双重筛选：filter_col=filter_val AND region_col=region_val
                total = 0.0
                for row in data_rows:
                    # 检查所有筛选条件
                    match = True
                    if filter_col and filter_val:
                        cv = row.get(filter_col)
                        if cv is None or str(cv).strip() != filter_val:
                            match = False
                    if region_col and region_val:
                        cv = row.get(region_col)
                        if cv is None or str(cv).strip() != region_val:
                            match = False
                    if match:
                        val = row.get(sum_col)
                        if val is not None:
                            try:
                                total += float(val)
                            except (ValueError, TypeError):
                                pass

                # 写入计算结果（转为万元，四舍五入保留两位小数）
                cell.value = round(total / 10000, 2)
                cell.number_format = '#,##0.00'
                # 去掉黄色底色
                from openpyxl.styles import PatternFill
                cell.fill = PatternFill(fill_type=None)
                yellow_count += 1

        # 给模板中已有的公式单元格求值并设置格式
        # 新规则中能耗净额(=H-G)、外包+自有(=J+K)、区域小计(=SUM(...)) 为公式，
        # 需要手动求值以确保 BI 脚本能读到数值
        # 政企成本分析：净利润率类列（表头含"率"，如 净利润率 / 净利润率 同比）用百分比格式
        # 动态识别列位置，避免模板增删列后列号写死导致错位
        is_gov = (sheet_name == '政企成本分析')
        percent_cols = set()
        if is_gov:
            HEADER_RATE_ROWS = (1, 2, 3)
            for c in range(1, ws.max_column + 1):
                for hr in HEADER_RATE_ROWS:
                    h = ws.cell(row=hr, column=c).value
                    if isinstance(h, str) and '率' in h:
                        percent_cols.add(c)
                        break
            if percent_cols:
                from openpyxl.utils import get_column_letter
                print(f"  百分比列: {sorted(get_column_letter(c) for c in percent_cols)}")
        formula_count = 0
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(row=r, column=c)
                if isinstance(cell.value, str) and cell.value.startswith('='):
                    # 手动求值简单公式
                    val = _eval_ws_formula(cell.value, ws, r, c)
                    if val is not None:
                        cell.value = round(val, 4)
                        formula_count += 1
                    # 政企净利润率列用百分比格式，其他用数值格式
                    if c in percent_cols:
                        cell.number_format = '0.00%'
                    else:
                        cell.number_format = '#,##0.00'

        # 所有单元格居中对齐 + 行高32
        from openpyxl.styles import Alignment
        for r in range(1, ws.max_row + 1):
            ws.row_dimensions[r].height = 32
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(row=r, column=c)
                if cell.value is not None:
                    cell.alignment = Alignment(horizontal='center', vertical='center')

        if errors:
            print("  解析错误:")
            for e in errors:
                print(f"    {e}")

        print(f"  黄色单元格计算: {yellow_count} 个，公式求值: {formula_count} 个")

    # 保存输出
    wb.save(output_path)
    wb.close()
    print(f"  已保存: {output_path}")


def main():
    print("=" * 60)
    print("利润分析脚本")
    print("=" * 60)

    # 加载数据源
    print("\n[1/4] 加载数据源...")
    print(f"  当年数据: {CURRENT_YEAR_FILE}")
    _, current_data = load_data_source(CURRENT_YEAR_FILE, DATA_SHEET_NAME)
    print(f"    行数: {len(current_data)}")

    print(f"  去年数据: {LAST_YEAR_FILE}")
    _, last_data = load_data_source(LAST_YEAR_FILE, DATA_SHEET_NAME)
    print(f"    行数: {len(last_data)}")

    # 半收付口径数据源（可选：不存在则不加载，相关规则会报错提示）
    current_bsf = last_bsf = None
    print(f"  当年半收付: {CURRENT_BSF_FILE}")
    if os.path.exists(CURRENT_BSF_FILE):
        _, current_bsf = load_data_source(CURRENT_BSF_FILE, BSF_SHEET_NAME)
        print(f"    行数: {len(current_bsf)}")
    else:
        print("    [警告] 文件不存在，已跳过")

    print(f"  去年半收付: {LAST_BSF_FILE}")
    if os.path.exists(LAST_BSF_FILE):
        _, last_bsf = load_data_source(LAST_BSF_FILE, BSF_SHEET_NAME)
        print(f"    行数: {len(last_bsf)}")
    else:
        print("    [警告] 文件不存在，已跳过")

    # 处理住宅模板
    print("\n[2/4] 处理住宅成本分析模板...")
    print(f"  模板: {RULES_RESIDENTIAL}")
    process_template(RULES_RESIDENTIAL, OUTPUT_RESIDENTIAL, current_data, last_data,
                     current_bsf, last_bsf)

    # 处理政企模板
    print("\n[3/4] 处理政企成本分析模板...")
    print(f"  模板: {RULES_GOVERNMENT}")
    process_template(RULES_GOVERNMENT, OUTPUT_GOVERNMENT, current_data, last_data,
                     current_bsf, last_bsf)

    print("\n[4/4] 完成!")
    print(f"  输出文件:")
    print(f"    {OUTPUT_RESIDENTIAL}")
    print(f"    {OUTPUT_GOVERNMENT}")


if __name__ == "__main__":
    main()
