"""make_single_sheet.py — 从 科技提供-今年.xlsx 提取「总表」单 sheet，另存到 to database"""
import openpyxl

SRC = r"D:\sandbox\analysis\2year ooc\科技提供-今年.xlsx"
DST = r"D:\sandbox\analysis\2year ooc\to database\科技提供-今年.xlsx"

print("读取源文件...")
wb = openpyxl.load_workbook(SRC, read_only=True, data_only=True)
print("源 sheets:", wb.sheetnames)
ws = wb["总表"]

nwb = openpyxl.Workbook(write_only=True)
nws = nwb.create_sheet("总表")
n = 0
for row in ws.iter_rows(values_only=True):
    nws.append(row)
    n += 1
    if n % 100000 == 0:
        print("  已写入", n, "行")
nwb.save(DST)
wb.close()
print("完成：写出", n, "行（含表头）到", DST)
