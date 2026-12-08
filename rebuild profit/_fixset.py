import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
import openpyxl

P = r"C:\Users\admin\CodeBuddy\AI Analysis\rebuild profit\rules\ac_rules.xlsx"
wb = openpyxl.load_workbook(P)
ws = wb["\u8bbe\u7f6e"]
for r in range(1, ws.max_row + 1):
    for c in range(1, ws.max_column + 1):
        ws.cell(r, c).value = None
ws["A1"], ws["B1"], ws["C1"] = "\u952e", "\u503c", "\u8bf4\u660e"
ws["A2"], ws["B2"], ws["C2"] = "\u5904\u7406\u6708", None, \
    "\u7559\u7a7a=\u4e0a\u4e00\u81ea\u7136\u6708\uff1b\u4e5f\u53ef\u586b YYYYMM \u8986\u76d6\uff08\u6216\u8fd0\u884c\u811a\u672c\u65f6\u4f20\u53c2\u6570\uff09"
ws["A4"] = ("\u8bf4\u660e\uff1a\u6570\u636e\u6708\u4efd\u6309\u5904\u7406\u6708\u6253\u6807\uff08\u4e0e\u5168\u6d41\u6c34\u7ebf\u4e00\u81f4\u3001"
            "\u4ecd\u4e3a\u5f53\u6708\u6570\u636e\u6e90\uff09\uff0c\u8868\u5185\u300c\u6708\u4efd\u300d\u884c\u4ec5\u4f5c\u6bd4\u5bf9\u63d0\u793a\u3002")
wb.save(P)
print("设置 sheet 已更新")
