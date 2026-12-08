r"""
拆分纯净表：
- 今年纯净表.xlsx → 当年收支汇总表.xlsx (sheet: 收支汇总表-管理口径)
                    + 当年S经营收支表底表.xlsx (sheet: 权责收支明细表)
- 去年纯净表.xlsx → 去年S经营收支表底表.xlsx (sheet: 权责收支明细表)
输出到 D:\sandbox\analysis\profit\test\detailSdata\

优化：用 pyarrow / pandas 快速读取数据，配合 openpyxl 写入 + 合并单元格，
      跳过逐格样式复制（大表样式复制太慢）。
"""
import openpyxl
from copy import copy
import os

PUREDATA_DIR = r"D:\sandbox\analysis\profit\test\puredata"
OUTPUT_DIR = r"D:\sandbox\analysis\profit\test\detailSdata"

os.makedirs(OUTPUT_DIR, exist_ok=True)


def copy_sheet_to_new_wb(src_path, sheet_name, dst_path):
    """将源文件中指定 sheet 的值、合并单元格、列宽复制到新 xlsx（不复制样式，速度快）"""
    import pandas as pd

    print(f"  读取 {sheet_name} ...")

    # 用 pandas 快速读取全部数据
    df = pd.read_excel(src_path, sheet_name=sheet_name, header=None)

    # 用 openpyxl 读取合并单元格和列宽信息
    src_wb = openpyxl.load_workbook(src_path)
    src_ws = src_wb[sheet_name]

    dst_wb = openpyxl.Workbook()
    dst_ws = dst_wb.active
    dst_ws.title = sheet_name

    # 写入数据（pandas DataFrame → openpyxl，一次全写）
    rows, cols = df.shape
    for r in range(rows):
        for c in range(cols):
            val = df.iloc[r, c]
            if pd.notna(val):
                dst_ws.cell(row=r + 1, column=c + 1, value=val)

    # 复制列宽
    for col_letter, col_dim in src_ws.column_dimensions.items():
        if col_dim.width:
            dst_ws.column_dimensions[col_letter].width = col_dim.width

    # 复制合并单元格
    for merged_range in src_ws.merged_cells.ranges:
        dst_ws.merge_cells(str(merged_range))

    dst_wb.save(dst_path)
    dst_wb.close()
    src_wb.close()
    print(f"  [OK] {os.path.basename(dst_path)} ({rows} 行 x {cols} 列)")


def copy_sheet_with_format(src_path, sheet_name, dst_path):
    """完整拷贝 sheet（保留所有格式：字体、边框、填充、对齐、合并单元格、列宽、行高等）"""
    print(f"  读取 {sheet_name}（保留完整格式）...")
    src_wb = openpyxl.load_workbook(src_path)
    src_ws = src_wb[sheet_name]

    dst_wb = openpyxl.Workbook()
    dst_ws = dst_wb.active
    dst_ws.title = sheet_name

    # 逐格复制，保留所有样式（字体、边框、填充、数字格式、对齐）
    for row in src_ws.iter_rows():
        for cell in row:
            new_cell = dst_ws.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                new_cell.font = copy(cell.font)
                new_cell.border = copy(cell.border)
                new_cell.fill = copy(cell.fill)
                new_cell.number_format = cell.number_format
                new_cell.protection = copy(cell.protection)
                new_cell.alignment = copy(cell.alignment)

    # 复制列宽
    for col_letter, col_dim in src_ws.column_dimensions.items():
        if col_dim.width:
            dst_ws.column_dimensions[col_letter].width = col_dim.width

    # 复制行高
    for row_num, row_dim in src_ws.row_dimensions.items():
        if row_dim.height:
            dst_ws.row_dimensions[row_num].height = row_dim.height

    # 复制合并单元格
    for merged_range in src_ws.merged_cells.ranges:
        dst_ws.merge_cells(str(merged_range))

    dst_wb.save(dst_path)
    dst_wb.close()
    src_wb.close()
    print(f"  [OK] {os.path.basename(dst_path)} ({src_ws.max_row} 行 x {src_ws.max_column} 列, 保留完整格式)")


# ========== 今年纯净表 ==========
print("处理 今年纯净表.xlsx ...")
this_year_path = os.path.join(PUREDATA_DIR, "今年纯净表.xlsx")

# 动态查找 sheet 名称
def find_sheet(wb_path, keyword):
    wb = openpyxl.load_workbook(wb_path, read_only=True)
    for sn in wb.sheetnames:
        if keyword in sn:
            wb.close()
            return sn
    wb.close()
    raise ValueError(f"未找到包含'{keyword}'的 sheet")

summary_sheet = find_sheet(this_year_path, "收支汇总表-管理口径")
detail_sheet = find_sheet(this_year_path, "权责收支明细表")

copy_sheet_to_new_wb(
    this_year_path,
    summary_sheet,
    os.path.join(OUTPUT_DIR, "当年收支汇总表.xlsx"),
)

copy_sheet_to_new_wb(
    this_year_path,
    detail_sheet,
    os.path.join(OUTPUT_DIR, "当年S经营收支表底表.xlsx"),
)

# 拷贝一份到 paymentTerm\puredata 目录，命名为"今年S经营收支表"
import shutil
PAYMENTTERM_PUREDATA_DIR = r"D:\sandbox\analysis\paymentTerm\puredata"
try:
    os.makedirs(PAYMENTTERM_PUREDATA_DIR, exist_ok=True)
    src_file = os.path.join(OUTPUT_DIR, "当年S经营收支表底表.xlsx")
    dst_file = os.path.join(PAYMENTTERM_PUREDATA_DIR, "今年S经营收支表.xlsx")
    shutil.copy2(src_file, dst_file)
    print(f"  [OK] 已拷贝到: {dst_file}")
except Exception as e:
    print(f"  [WARN] 拷贝到 paymentTerm 目录失败: {e}")

# ========== 处理"半收付收支明细表" sheet ==========
# 拆分第三个数据 sheet（"月半收付收支明细表"）为单独的 xlsx
# 注意：源sheet名称为"月半收付收支明细表"，但生成的xlsx中sheet名统一改为"半收付收支明细表"
print("\n处理 半收付收支明细表 ...")
try:
    half_payment_sheet = find_sheet(this_year_path, "半收付收支明细表")
    half_payment_output = os.path.join(OUTPUT_DIR, "当年半收付收支明细表.xlsx")

    # 自定义拆分：sheet名称统一为"半收付收支明细表"（去掉前缀"月"）
    import pandas as pd
    print(f"  读取 {half_payment_sheet} ...")
    df = pd.read_excel(this_year_path, sheet_name=half_payment_sheet, header=None)
    src_wb = openpyxl.load_workbook(this_year_path)
    src_ws = src_wb[half_payment_sheet]

    target_sheet_name = "半收付收支明细表"
    dst_wb = openpyxl.Workbook()
    dst_ws = dst_wb.active
    dst_ws.title = target_sheet_name

    rows, cols = df.shape
    for r in range(rows):
        for c in range(cols):
            val = df.iloc[r, c]
            if pd.notna(val):
                dst_ws.cell(row=r + 1, column=c + 1, value=val)

    # 复制列宽
    for col_letter, col_dim in src_ws.column_dimensions.items():
        if col_dim.width:
            dst_ws.column_dimensions[col_letter].width = col_dim.width

    # 复制合并单元格
    for merged_range in src_ws.merged_cells.ranges:
        dst_ws.merge_cells(str(merged_range))

    dst_wb.save(half_payment_output)
    dst_wb.close()
    src_wb.close()
    print(f"  [OK] {os.path.basename(half_payment_output)} ({rows} 行 x {cols} 列, sheet名='{target_sheet_name}')")

    # 拷贝一份到 paymentTerm\puredata 目录，覆盖"今年S经营收支表.xlsx"
    try:
        half_payment_dst = os.path.join(PAYMENTTERM_PUREDATA_DIR, "今年S经营收支表.xlsx")
        shutil.copy2(half_payment_output, half_payment_dst)
        print(f"  [OK] 已覆盖拷贝到: {half_payment_dst}")
    except Exception as e:
        print(f"  [WARN] 拷贝半收付收支明细表到 paymentTerm 目录失败: {e}")
except Exception as e:
    print(f"  [WARN] 处理半收付收支明细表失败: {e}")

# ========== 去年纯净表 ==========
print("处理 去年纯净表.xlsx ...")
last_year_path = os.path.join(PUREDATA_DIR, "去年纯净表.xlsx")

# 动态查找包含"权责收支明细表"的 sheet 名称
_last_wb = openpyxl.load_workbook(last_year_path, read_only=True)
_last_sheet = None
for sn in _last_wb.sheetnames:
    if "权责收支明细表" in sn:
        _last_sheet = sn
        break
_last_wb.close()
if not _last_sheet:
    raise ValueError(f"去年纯净表.xlsx 中未找到包含'权责收支明细表'的 sheet，现有 sheet: {list(openpyxl.load_workbook(last_year_path, read_only=True).sheetnames)}")

copy_sheet_to_new_wb(
    last_year_path,
    _last_sheet,
    os.path.join(OUTPUT_DIR, "去年S经营收支表底表.xlsx"),
)

# 额外提取"收支汇总表-管理口径"（保留完整格式）
last_year_summary_sheet = find_sheet(last_year_path, "收支汇总表-管理口径")
copy_sheet_with_format(
    last_year_path,
    last_year_summary_sheet,
    os.path.join(OUTPUT_DIR, "去年收支汇总表.xlsx"),
)

# 额外提取"半收付收支明细表" sheet
print("\n处理 去年半收付收支明细表 ...")
try:
    last_half_payment_sheet = find_sheet(last_year_path, "半收付收支明细表")
    last_half_payment_output = os.path.join(OUTPUT_DIR, "去年半收付收支明细表.xlsx")

    import pandas as pd
    print(f"  读取 {last_half_payment_sheet} ...")
    df = pd.read_excel(last_year_path, sheet_name=last_half_payment_sheet, header=None)
    src_wb = openpyxl.load_workbook(last_year_path)
    src_ws = src_wb[last_half_payment_sheet]

    target_sheet_name = "半收付收支明细表"
    dst_wb = openpyxl.Workbook()
    dst_ws = dst_wb.active
    dst_ws.title = target_sheet_name

    rows, cols = df.shape
    for r in range(rows):
        for c in range(cols):
            val = df.iloc[r, c]
            if pd.notna(val):
                dst_ws.cell(row=r + 1, column=c + 1, value=val)

    for col_letter, col_dim in src_ws.column_dimensions.items():
        if col_dim.width:
            dst_ws.column_dimensions[col_letter].width = col_dim.width

    for merged_range in src_ws.merged_cells.ranges:
        dst_ws.merge_cells(str(merged_range))

    dst_wb.save(last_half_payment_output)
    dst_wb.close()
    src_wb.close()
    print(f"  [OK] {os.path.basename(last_half_payment_output)} ({rows} 行 x {cols} 列, sheet名='{target_sheet_name}')")
except Exception as e:
    print(f"  [WARN] 处理去年半收付收支明细表失败: {e}")

# ========== 最后：拷贝欠费明细源文件到 paymentTerm 目录 ==========
# - 去年欠费明细.xlsx → D:\sandbox\analysis\paymentTerm\puredata\lastyear.xlsx
# - 今年欠费明细.xlsx → D:\sandbox\analysis\paymentTerm\puredata\thisyear.xlsx
print("\n拷贝欠费明细源文件到 paymentTerm 目录 ...")
SOURCE_DATA_DIR = r"D:\sandbox\analysis\profit\data"
debt_files_mapping = {
    "去年欠费明细.xlsx": "lastyear.xlsx",
    "今年欠费明细.xlsx": "thisyear.xlsx",
}
for src_filename, dst_filename in debt_files_mapping.items():
    src_path = os.path.join(SOURCE_DATA_DIR, src_filename)
    dst_path = os.path.join(PAYMENTTERM_PUREDATA_DIR, dst_filename)
    if not os.path.exists(src_path):
        print(f"  [WARN] 源文件不存在，跳过: {src_path}")
        continue
    try:
        os.makedirs(PAYMENTTERM_PUREDATA_DIR, exist_ok=True)
        shutil.copy2(src_path, dst_path)
        print(f"  [OK] {src_filename} -> {dst_path}")
    except Exception as e:
        print(f"  [WARN] 拷贝 {src_filename} 失败: {e}")

print("\n全部完成！输出目录:", OUTPUT_DIR)
