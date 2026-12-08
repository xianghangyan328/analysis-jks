import openpyxl

wb = openpyxl.load_workbook(r'D:\sandbox\analysis\profit\test\rules\CBGZ-FZY.xlsx', data_only=False)
ws = wb['专业公司  区域公司 数据']
print('=== I/J/K/L 列 Row 3 的规则 ===')
for col_letter, col_num in [('I',9),('J',10),('K',11),('L',12)]:
    v = ws.cell(row=3, column=col_num).value
    print(f'  {col_letter}列: {v}')

# 解析出取数据的列
print('\n=== 解析取数据的列 ===')
import re
for col_letter, col_num in [('I',9),('J',10),('K',11),('L',12)]:
    v = ws.cell(row=3, column=col_num).value
    if v:
        m = re.search(r'取([A-Z]+\d+)数据', str(v))
        if m:
            print(f'  {col_letter}列: 取 {m.group(1)}')
wb.close()
