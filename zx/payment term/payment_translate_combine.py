"""
payment_translate_combine.py
读取规则模板 combineRules.xlsx（sheet: 今年数据），解析黄色单元格中的规则文本，
从 lastyear.xlsx / thisyear.xlsx / 今年S经营收支表.xlsx 三个数据源中按条件汇总数据，
将结果填入模板的黄色单元格，公式列自动计算。

列说明：
  C (col3): 去年大业主未到账期 — lastyear.xlsx, B/F筛选 → M列汇总
  D (col4): 今年大业主未到账期 — thisyear.xlsx, B/G/I筛选 → AH列汇总
  E (col5): 差额 = D - C
  F (col6): 区域公司收支表半收付利润 — 今年S经营收支表.xlsx, B筛选区域 → AH列汇总
  G (col7): 区域公司收支表半收付利润（调整后）— 住宅行=F+E, 政企行留空
  H (col8): 项目端半收付利润（调整前）— 今年S经营收支表.xlsx, B筛选区域+G筛选业态 → AH列汇总
  I (col9): 项目端半收付利润（调整后）= H + E

每月运行一次，自动适配当月数据。
"""

import re
import os
import openpyxl
from openpyxl.utils import get_column_letter

# ============ 路径配置 ============
RULES_DIR = r"D:\sandbox\analysis\paymentTerm\rules"
DATA_DIR = r"D:\sandbox\analysis\paymentTerm\puredata"
OUTPUT_DIR = r"D:\sandbox\analysis\paymentTerm\output"

RULES_FILE = os.path.join(RULES_DIR, "combineRules.xlsx")
LASTYEAR_DATA_FILE = os.path.join(DATA_DIR, "lastyear.xlsx")
THISYEAR_DATA_FILE = os.path.join(DATA_DIR, "thisyear.xlsx")
SJSSZ_DATA_FILE = os.path.join(DATA_DIR, "今年S经营收支表.xlsx")
OUTPUT_FILE = os.path.join(OUTPUT_DIR, "combine_result.xlsx")

YELLOW_RGB = "FFFFFF00"

# 去年数据源：固定 sheet
LASTYEAR_SHEET = "P.Q--当年单一业未达账期"

# thisyear.xlsx 直接取第一个 sheet，不再做表头关键字匹配
THISYEAR_TARGET_COLUMNS = {}

# 今年S经营收支表.xlsx 匹配关键字（表头 Row 3）
# 注：数据源已替换为"月半收付收支明细表"，表头共32列，"考核净利润"在第29列(AC)
SJSSZ_TARGET_COLUMNS = {
    2: "区域",        # B列：区域
    7: "考核属性",     # G列：考核属性
    29: "考核净利润",   # AC列：考核净利润（原配置34/47列已过时，新版半收付收支明细表是29列）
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


def find_target_sheet(filepath, target_columns, header_row=3):
    """在数据源文件中自动匹配目标 sheet"""
    wb = openpyxl.load_workbook(filepath, data_only=True)
    for sn in wb.sheetnames:
        ws = wb[sn]
        if ws.max_row < header_row + 1:
            continue
        match = True
        for col_idx, keyword in target_columns.items():
            v = ws.cell(row=header_row, column=col_idx).value
            if v is None or keyword not in str(v):
                match = False
                break
        if match:
            wb.close()
            return sn
    wb.close()
    return None


def load_first_sheet(filepath):
    """取数据源文件中行数最多的 sheet（通常是真正的数据 sheet，跳过目录/封面）"""
    wb = openpyxl.load_workbook(filepath, data_only=True)
    if not wb.sheetnames:
        wb.close()
        return None
    # 选行数最多的 sheet（数据 sheet 通常最大，目录/封面 sheet 很小）
    best_sn = max(wb.sheetnames, key=lambda sn: wb[sn].max_row)
    wb.close()
    return best_sn


def load_data_rows(filepath, sheet_name, header_row=3):
    """
    加载数据源，返回 [{col_letter: value}, ...]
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
    格式: 数据表：{file}\n{col}列筛选{val}，...，取{col}列汇总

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

    # 提取筛选条件："{列}列筛选{值}" 或 "{列}筛选{值}"
    filter_matches = re.findall(r'([A-Z]+)列?筛选([^\s，,\n]+)', text)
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


def load_header_map(filepath, sheet_name, header_row=3):
    """读取表头行，返回 {col_letter: 表头文本}"""
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb[sheet_name]
    header_map = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=header_row, column=c).value
        if v is not None:
            header_map[get_column_letter(c)] = str(v).strip()
    wb.close()
    return header_map


def compat_filter_cols(header_map, data_rows, filters):
    """
    筛选列位漂移兼容（如 业权属性 在 H 列 / I 列之间变动）：
    规则指定列在数据源中匹配不到筛选值时，自动改用：
      1) 表头含「业权属性」的列；
      2) 任一取值能命中该筛选值的其他列。
    返回 (修正后的 filters, 兼容提示列表)
    """
    resolved = {}
    notes = []
    for col, val in filters.items():
        if any(str(r.get(col)).strip() == val for r in data_rows):
            resolved[col] = val
            continue
        alt = None
        # 1) 优先按表头找「业权属性」列
        for letter, name in header_map.items():
            if letter != col and "业权属性" in name:
                if any(str(r.get(letter)).strip() == val for r in data_rows):
                    alt = letter
                    break
        # 2) 兜底：找任一取值能命中的列
        if alt is None:
            for letter in header_map:
                if letter == col:
                    continue
                if any(str(r.get(letter)).strip() == val for r in data_rows):
                    alt = letter
                    break
        if alt:
            notes.append(
                f"筛选值「{val}」在 {col} 列无匹配"
                f"（{col} 列表头: {header_map.get(col, '?')}），"
                f"已自动改用 {alt} 列（表头: {header_map.get(alt, '?')}）"
            )
            resolved[alt] = val
        else:
            notes.append(f"筛选值「{val}」在 {col} 列及其他列均无匹配，保留原列")
            resolved[col] = val
    return resolved, notes


def sum_filtered(data_rows, filters, sum_col):
    """
    从数据行中按条件筛选并汇总。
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


def get_data_source(rule):
    """根据规则中的 source_file 返回对应的数据行和标签"""
    fname = rule["source_file"].lower()
    if "lastyear" in fname:
        return "lastyear", "去年"
    elif "thisyear" in fname and "经营收支表" not in fname:
        return "thisyear", "今年(欠费)"
    elif "经营收支表" in fname:
        return "sjssz", "今年S经营收支表"
    return None, None


def main():
    # ===== 1. 加载去年数据源 =====
    print("加载去年数据源...")
    lastyear_rows = load_data_rows(LASTYEAR_DATA_FILE, LASTYEAR_SHEET, header_row=3)
    print(f"  lastyear.xlsx [{LASTYEAR_SHEET}]: {len(lastyear_rows)} 行")

    # ===== 2. 加载今年数据源（thisyear.xlsx 直接取第一个 sheet） =====
    print("\n加载今年欠费数据源 sheet...")
    thisyear_sheet = load_first_sheet(THISYEAR_DATA_FILE)
    if not thisyear_sheet:
        print("错误: thisyear.xlsx 没有 sheet")
        return
    print(f"  使用 sheet（第一个）: {thisyear_sheet}")

    thisyear_rows = load_data_rows(THISYEAR_DATA_FILE, thisyear_sheet, header_row=3)
    print(f"  thisyear.xlsx [{thisyear_sheet}]: {len(thisyear_rows)} 行")

    # ===== 3. 匹配并加载今年S经营收支表数据源 =====
    print("\n匹配今年S经营收支表数据源 sheet...")
    sjssz_sheet = find_target_sheet(SJSSZ_DATA_FILE, SJSSZ_TARGET_COLUMNS, header_row=3)
    if not sjssz_sheet:
        print("错误: 无法在 今年S经营收支表.xlsx 中找到匹配的 sheet")
        return
    print(f"  匹配到 sheet: {sjssz_sheet}")

    print("加载今年S经营收支表数据源...")
    sjssz_rows = load_data_rows(SJSSZ_DATA_FILE, sjssz_sheet, header_row=3)
    print(f"  今年S经营收支表.xlsx [{sjssz_sheet}]: {len(sjssz_rows)} 行")

    # 数据源映射
    data_map = {
        "lastyear": lastyear_rows,
        "thisyear": thisyear_rows,
        "sjssz": sjssz_rows,
    }

    # 表头映射（用于筛选列位漂移兼容）
    header_map = {
        "lastyear": load_header_map(LASTYEAR_DATA_FILE, LASTYEAR_SHEET, header_row=3),
        "thisyear": load_header_map(THISYEAR_DATA_FILE, thisyear_sheet, header_row=3),
        "sjssz": load_header_map(SJSSZ_DATA_FILE, sjssz_sheet, header_row=3),
    }

    # ===== 4. 处理规则模板：黄色单元格 =====
    print("\n处理规则模板（黄色单元格）...")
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

                if not rule:
                    print(f"  [警告] Row {r} Col {c}: 无法解析规则")
                    continue

                source_key, source_label = get_data_source(rule)
                if not source_key:
                    print(f"  [警告] Row {r} Col {c}: 未知数据源 {rule['source_file']}")
                    continue

                data_rows = data_map[source_key]
                filters, notes = compat_filter_cols(header_map[source_key], data_rows, rule["filters"])
                for n in notes:
                    print(f"  [兼容] Row {r} Col {c}: {n}")
                value = sum_filtered(data_rows, filters, rule["sum_col"])
                cell.value = round(value, 2)
                result_count += 1

                region = ws.cell(row=r, column=1).value
                biz_type = ws.cell(row=r, column=2).value
                col_name = {3: "C(去年)", 4: "D(今年)", 6: "F(区域利润)", 8: "H(项目利润)"}.get(c, f"Col{c}")
                print(f"  {region}-{biz_type} {col_name} [{source_label}]: {value:,.2f}")

    print(f"\n共 {yellow_count} 个黄色单元格，成功计算 {result_count} 个")

    # ===== 5. 计算 E 列差额（=D-C） =====
    print("\n计算 E 列差额（今年-去年）...")
    for r in range(2, 16):
        c_val = ws.cell(row=r, column=3).value
        d_val = ws.cell(row=r, column=4).value
        if isinstance(c_val, (int, float)) and isinstance(d_val, (int, float)):
            diff = round(d_val - c_val, 2)
            ws.cell(row=r, column=5).value = diff
            region = ws.cell(row=r, column=1).value
            biz_type = ws.cell(row=r, column=2).value
            print(f"  {region}-{biz_type} E列: {diff:,.2f}")

    # ===== 6. 计算 G 列（区域公司收支表半收付利润 调整后） =====
    # 数组公式逻辑：住宅行 G = F + E，政企行留空
    print("\n计算 G 列（区域利润调整后 = F + E）...")
    for r in range(2, 16):
        biz_type = ws.cell(row=r, column=2).value
        if biz_type == "住宅服务":
            f_val = ws.cell(row=r, column=6).value
            e_val = ws.cell(row=r, column=5).value
            if isinstance(f_val, (int, float)) and isinstance(e_val, (int, float)):
                g_val = round(f_val + e_val, 2)
                ws.cell(row=r, column=7).value = g_val
                region = ws.cell(row=r, column=1).value
                print(f"  {region}-{biz_type} G列: {g_val:,.2f}")

    # ===== 7. 计算 I 列（项目端半收付利润 调整后 = H + E） =====
    print("\n计算 I 列（项目利润调整后 = H + E）...")
    for r in range(2, 16):
        h_val = ws.cell(row=r, column=8).value
        e_val = ws.cell(row=r, column=5).value
        if isinstance(h_val, (int, float)) and isinstance(e_val, (int, float)):
            i_val = round(h_val + e_val, 2)
            ws.cell(row=r, column=9).value = i_val
            region = ws.cell(row=r, column=1).value
            biz_type = ws.cell(row=r, column=2).value
            print(f"  {region}-{biz_type} I列: {i_val:,.2f}")

    # ===== 8. 计算合计行（Row 16） =====
    print("\n计算合计行...")
    # C/D/E/F/H 列：SUM(Row 2-15)
    for c in [3, 4, 5, 6, 8]:
        total = 0.0
        for r in range(2, 16):
            val = ws.cell(row=r, column=c).value
            if isinstance(val, (int, float)):
                total += val
        ws.cell(row=16, column=c).value = round(total, 2)
        col_letter = get_column_letter(c)
        col_name = {3: "C(去年)", 4: "D(今年)", 5: "E(差额)", 6: "F(区域利润)", 8: "H(项目利润)"}[c]
        print(f"  {col_letter}列 {col_name} 合计: {total:,.2f}")

    # G 列合计：SUM(G3:G14)（不含 Row 2 和 Row 15？按原公式）
    # 原公式 =SUM(G3:G14)，只含政企行（因为住宅行的 G 值也写入了）
    # 实际逻辑：G列只有住宅行有值，合计应该用 SUM(G2:G15)
    # 但原公式写的是 SUM(G3:G14)，我们按实际合理逻辑：SUM(G2:G15)
    g_total = 0.0
    for r in range(2, 16):
        val = ws.cell(row=r, column=7).value
        if isinstance(val, (int, float)):
            g_total += val
    ws.cell(row=16, column=7).value = round(g_total, 2)
    print(f"  G列 合计: {g_total:,.2f}")

    # I 列合计：=H16+E16
    h16 = ws.cell(row=16, column=8).value
    e16 = ws.cell(row=16, column=5).value
    if isinstance(h16, (int, float)) and isinstance(e16, (int, float)):
        i_total = round(h16 + e16, 2)
        ws.cell(row=16, column=9).value = i_total
        print(f"  I列 合计: {i_total:,.2f}")

    # ===== 9. 格式设置 =====
    from openpyxl.styles import Alignment, Font, PatternFill, Border, Side

    header_fill = PatternFill(start_color="7030A0", end_color="7030A0", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    center_align = Alignment(horizontal='center', vertical='center')
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin'),
    )

    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            cell.alignment = center_align
            cell.border = thin_border
            if r == 1:
                cell.fill = header_fill
                cell.font = header_font
            elif isinstance(cell.value, (int, float)):
                cell.number_format = '#,##0.00'

    for r in range(1, ws.max_row + 1):
        ws.row_dimensions[r].height = 28

    # 设置列宽
    ws.column_dimensions['A'].width = 10
    ws.column_dimensions['B'].width = 12
    for col_letter in ['C', 'D', 'E', 'F', 'G', 'H', 'I']:
        ws.column_dimensions[col_letter].width = 24

    # ===== 10. 保存结果 =====
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb.save(OUTPUT_FILE)
    print(f"\n结果已保存至: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
