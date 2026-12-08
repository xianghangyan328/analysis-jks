import os, glob
import pandas as pd
from config import CONFIG_TARGET, CONFIG_SHEET

d = os.path.dirname(CONFIG_TARGET)
cands = sorted(glob.glob(os.path.join(d, "*_computed_*.xlsx")), key=os.path.getmtime, reverse=True)
latest = cands[0]
out = [f"computed file = {os.path.basename(latest)}"]
# header=None 读取双层表头
df = pd.read_excel(latest, sheet_name=CONFIG_SHEET, header=None)
# 第1行(索引0)找 '截止6月欠费数据'
block_start = None
for c in range(df.shape[1]):
    v = df.iloc[0, c]
    s = "" if pd.isna(v) else str(v)
    if "截止6月欠费数据" in s:
        block_start = c
        break
subs = [df.iloc[1, block_start + i] for i in range(8)]
out.append(f"6月块起始列(0-based) = {block_start}")
out.append(f"子列 = {subs}")
for target in ["D3020210830301G", "P30202411002601G"]:
    col3 = df.iloc[:, 3].apply(lambda x: "" if pd.isna(x) else str(x).strip())
    hit = df[col3 == target]
    if len(hit):
        r = hit.index[0]
        vals = [df.iloc[r, block_start + i] for i in range(8)]
        out.append(f"{target} (row {r}): {list(zip(subs, vals))}")
    else:
        out.append(f"{target}: NOT FOUND")
open("_v_out.txt", "w", encoding="utf-8").write("\n".join(out))
