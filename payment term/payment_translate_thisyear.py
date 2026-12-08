"""
payment_translate_thisyear.py
读取规则模板 thisyearRules.xlsx（sheet: 今年数据），解析黄色单元格中的规则文本，
从数据源 thisyear.xlsx 中自动匹配目标 sheet，按条件汇总数据，
将结果填入规则模板的黄色单元格，输出为结果文件。

每月运行一次，自动适配当月数据。
"""

import re
import os
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string

# ============ 路径配置 ============
RULES_DIR = r"D:\sandbox\analysis\paymentTerm\rules"
DATA_DIR = r"D:\sandbox\analysis\paymentTerm\puredata"
OUTPUT_DIR = r"D:\sandbox\analysis\paymentTerm\output"

RULES_FILE = os.path.join(RULES_DIR, "thisyearRules.xlsx")
DATA_FILE = os.path.join(DATA_DIR, "thisyear.xlsx")
OUTPUT_FILE = os.path.join(OUTPUT_DIR, "thisyear_result.xlsx")

YELLOW_RGB = "FFFFFF00"

# 匹配目标 sheet 所需的关键列（表头第3行的期望值）
TARGET_COLUMNS = {
    2: "区域",       # B列
    7: "考核属性",    # G列
    9: "业权属性",    # I列
    34: "大业主未到账期金额",  # AH列
}


def is_yellow_cell(cell):
    """判断单元格是否为黄色标记"""
    try:
        if cell.fill and cell.fill.fgColor:
            rgb = str(cell.fill.fgColor.rgb)
            return rgb == YELLOW_RGB
    except:
        pass
    return False


def find_target_sheet(filepath, header_row=3):
    """
    在数据源文件中自动匹配目标 sheet。
    返回 sheet 名称，找不到则返回 None。
    """
    wb = openpyxl.load_workbook(filepath, data_only=True)
    for sn in wb.sheetnames:
        ws = wb[sn]
        if ws.max_row < header_row + 1:
            continue
        match = True
        for col_idx, keyword in TARGET_COLUMNS.items():
            v = ws.cell(row=header_row, column=col_idx).value
            if v is None or keyword not in str(v):
                match = False
                break
        if match:
            wb.close()
            return sn
    wb.close()
    return None


def load_data_rows(filepath, sheet_name, header_row=3):
    """
    加载数据源，返回 [{col_letter: value}, ...]
    header_row: 表头所在行号
    """
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb[sheet_name]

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
            rows.append(row_data)

    wb.close()
    return rows


def parse_rule_text(rule_text):
    """
    解析黄色单元格规则文本。
    格式: 数据表：{file}\n{col}列筛选{val}，{col}列筛选{val}，取{col}列汇总

    返回: {source_file, filters: {col_letter: filter_value}, sum_col}
    """
    if not rule_text:
        return None

    text = str(rule_text).strip()

    # 提取数据表
    file_match = re.search(r'数据表[：:]\s*(.+)', text)
    if not file_match:
        return None
    source_file = file_match.group(1).strip()

    # 提取筛选条件："{列}列筛选{值}"
    filter_matches = re.findall(r'([A-Z]+)列筛选([^\s，,\n]+)', text)
    filters = {}
    for col, val in filter_matches:
        filters[col] = val

    # 提取汇总列：取{列}列汇总
    sum_match = re.search(r'取([A-Z]+)列汇总', text)
    sum_col = sum_match.group(1) if sum_match else None

    return {
        "source_file": source_file,
        "filters": filters,
        "sum_col": sum_col,
    }


def sum_filtered(data_rows, filters, sum_col):
    """
    从数据行中按条件筛选并汇总。
    filters: {col_letter: filter_value}
    sum_col: 汇总列字母
    """
    total = 0.0
    for row in data_rows:
        match = True
        for col, val in filters.items():
            cell_val = row.get(col)
            if cell_val is None or str(cell_val).strip() != val:
                match = False
                break
        if match:
            val = row.get(sum_col)
            if val is not None:
                try:
                    total += float(val)
                except (ValueError, TypeError):
                    pass
    return total


def main():
    # 1. 自动匹配数据源 sheet
    print("匹配数据源 sheet...")
    target_sheet = find_target_sheet(DATA_FILE, header_row=3)
    if not target_sheet:
        print("错误: 无法在 thisyear.xlsx 中找到匹配的 sheet")
        print(f"  需要 B列={TARGET_COLUMNS[2]}, G列={TARGET_COLUMNS[7]}, I列={TARGET_COLUMNS[9]}, AH列包含{TARGET_COLUMNS[34]}")
        return
    print(f"  匹配到 sheet: {target_sheet}")

    # 2. 加载数据源
    print("加载数据源...")
    data_rows = load_data_rows(DATA_FILE, target_sheet, header_row=3)
    print(f"  共 {len(data_rows)} 行数据")

    # 3. 打开规则模板
    print("处理规则模板...")
    wb = openpyxl.load_workbook(RULES_FILE)
    ws = wb["今年数据"]

    yellow_count = 0
    result_count = 0

    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            if is_yellow_cell(cell) and cell.value:
                yellow_count += 1
                rule = parse_rule_text(cell.value)
                if rule:
                    value = sum_filtered(
                        data_rows,
                        rule["filters"],
                        rule["sum_col"]
                    )
                    cell.value = round(value, 2)
                    result_count += 1
                    region = ws.cell(row=r, column=1).value
                    biz_type = ws.cell(row=r, column=2).value
                    print(f"  {region}-{biz_type}: {value:,.2f}")
                else:
                    print(f"  [警告] Row {r} Col {c}: 无法解析规则")

    print(f"\n共 {yellow_count} 个黄色单元格，成功计算 {result_count} 个")

    # 4. 格式设置
    from openpyxl.styles import Alignment, Font
    header_fill = openpyxl.styles.PatternFill(
        start_color="7030A0", end_color="7030A0", fill_type="solid"
    )
    header_font = Font(color="FFFFFF", bold=True)

    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            if cell.value is not None:
                cell.alignment = Alignment(horizontal='center', vertical='center')
            if r == 1:
                cell.fill = header_fill
                cell.font = header_font
            if c == 3 and r > 1 and isinstance(cell.value, (int, float)):
                cell.number_format = '#,##0.00'

    for r in range(1, ws.max_row + 1):
        ws.row_dimensions[r].height = 28

    # 5. 保存结果
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb.save(OUTPUT_FILE)
    print(f"\n结果已保存至: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
