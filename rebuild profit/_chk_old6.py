# -*- coding: utf-8 -*-
import sys, io, openpyxl
from collections import defaultdict
from itertools import combinations
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
OLD = 3662646217.0
p = r"D:\sandbox\analysis\profit\std\pure_split\去年权责收支明细.xlsx"
wb = openpyxl.load_workbook(p, data_only=True)
ws = wb.active
HDR = 3
COL_REG, COL_STAT, COL_REV, COL_NET = 2, 10, 18, 14

def collect(col_rev):
    g, tot = defaultdict(float), 0.0
    for r in range(HDR + 1, ws.max_row + 1):
        reg = str(ws.cell(row=r, column=COL_REG).value or "").strip()
        stat = str(ws.cell(row=r, column=COL_STAT).value or "").strip()
        v = ws.cell(row=r, column=col_rev).value
        try:
            x = float(v) if v is not None else 0.0
        except (TypeError, ValueError):
            x = 0.0
        g[(reg, stat)] += x
        tot += x
    return g, tot

# 假设B：列14（剔除内部交易后收入）
g14, t14 = collect(COL_NET)
print(f"假设B 列14「剔除内部交易后收入」全表 SUM = {round(t14,2)}  vs 老流程 {OLD}  差 {round(t14-OLD,2)}")

# 假设A：列18 + 源表自带状态筛选组合
g18, t18 = collect(COL_REV)
print(f"列18全表 = {round(t18,2)}（对照）")
print("\n源表状态分布:", {k[1]: round(v,2) for k,v in g18.items() if k[0]==''} if False else "")
stats = sorted({k[1] for k in g18})
print("状态取值:", stats)
# 枚举 区域×状态(源表) 子集找老流程值
ks = list(g18)
found = []
for n in range(1, len(ks)):
    for c in combinations(ks, n):
        if abs(sum(g18[k] for k in c) - OLD) < 1:
            found.append(c)
    if found:
        break
if found:
    print("命中组合(区域×源表状态):", [f"{a}×{b}" for a, b in found[0]])
else:
    print("列18×源表状态 子集无精确命中")
# 列14 + 状态筛选组合
found2 = []
for n in range(1, len(ks)):
    for c in combinations(ks, n):
        if abs(sum(g14[k] for k in c) - OLD) < 1:
            found2.append(c)
    if found2:
        break
if found2:
    print("列14 命中组合(区域×源表状态):", [f"{a}×{b}" for a, b in found2[0]])
else:
    print("列14×源表状态 子集无精确命中")
wb.close()
