import os, glob
from openpyxl import load_workbook
from config import CONFIG_TARGET, CONFIG_SHEET

d = os.path.dirname(CONFIG_TARGET)
targets = ["D3020210830301G", "P30202411002601G"]

files = {
    "CONFIG_TARGET(原文件)": CONFIG_TARGET,
    "最新_fill": sorted(glob.glob(os.path.join(d, "*_fill_*.xlsx")), key=os.path.getmtime, reverse=True)[0],
    "最新_computed": sorted(glob.glob(os.path.join(d, "*_computed_*.xlsx")), key=os.path.getmtime, reverse=True)[0],
}
out = []
for name, path in files.items():
    out.append(f"\n=== {name}: {os.path.basename(path)} ===")
    if not os.path.exists(path):
        out.append("  (不存在)")
        continue
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[CONFIG_SHEET]
    for t in targets:
        hit = None
        for r in range(3, ws.max_row + 1):
            v = ws.cell(row=r, column=4).value
            if v is not None and str(v).strip() == t:
                hit = (r, repr(v), ws.cell(row=r, column=5).value)
                break
        if hit:
            out.append(f"  {t}: 找到 row={hit[0]}, col4={hit[1]}, col5新增时间={hit[2]}")
        else:
            out.append(f"  {t}: NOT FOUND")
open("_v2_out.txt", "w", encoding="utf-8").write("\n".join(out))
