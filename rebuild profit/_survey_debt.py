# -*- coding: utf-8 -*-
"""第3步盘点①：4 张欠费明细表的字段结构扫描（只读）"""
import sys, io, os
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
import openpyxl

DS = r"D:\sandbox\analysis\profit\translation\datasource"
FILES = ["今年欠费明细.xlsx", "去年欠费明细.xlsx", "前年欠费明细.xlsx", "去年欠费明细-目标月.xlsx"]

def clean(h):
    return str(h or "").replace("\n", "").replace("\r", "").strip()

for fn in FILES:
    path = os.path.join(DS, fn)
    print("=" * 78)
    print(f"◆ {fn}")
    if not os.path.exists(path):
        print("  [文件不存在]")
        continue
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    print(f"  sheets: {wb.sheetnames}")
    ws = wb[wb.sheetnames[0]]
    rows = []
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=12, values_only=True), 1):
        rows.append(row)
    wb.close()
    # 找表头行: 含"立项编码"或"区域"或"项目名称"
    hdr_i = None
    for i, row in enumerate(rows):
        cells = [clean(c) for c in row]
        if any("立项编码" in c for c in cells) or ("区域" in cells and any(c for c in cells)):
            hdr_i = i
            break
    if hdr_i is None:
        hdr_i = 0
    print(f"  表头行: 第{hdr_i + 1}行  总列数: {len(rows[hdr_i])}")
    for j, c in enumerate(rows[hdr_i], 1):
        c2 = clean(c)
        # 补充第二行表头(合并列)信息
        sub = clean(rows[hdr_i + 1][j - 1]) if hdr_i + 1 < len(rows) and rows[hdr_i + 1][j - 1] is not None else ""
        print(f"    {j:>2}. {c2}{'  ｜' + sub if sub and sub != c2 else ''}")
