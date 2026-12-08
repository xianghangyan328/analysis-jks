import openpyxl
from openpyxl.utils import get_column_letter

wb = openpyxl.load_workbook(r'D:\sandbox\analysis\profit\translation\立项台账.xlsx', data_only=False)
ws = wb['政企、住宅表']

# 找"接管后服务团队"列
print('=== 找"接管后服务团队"列 ===')
for c in range(1, ws.max_column+1):
    v = ws.cell(row=1, column=c).value
    if v and '接管后服务团队' in str(v):
        print(f'  列{c} ({get_column_letter(c)}): {v}')
        # 打印前 5 行示例
        for r in range(2, 7):
            code = ws.cell(row=r, column=3).value
            team = ws.cell(row=r, column=c).value
            print(f'    Row {r}: 编码={code}, 团队={team}')
        break
wb.close()
