import pandas as pd
import json
import os

# === 配置 ===
EXCEL_PATH = r"D:\sandbox\analysis\profit\test\residential_analysis.xlsx"
OUTPUT_DIR = r"D:\sandbox\analysis\profit\test"
OUTPUT_HTML = os.path.join(OUTPUT_DIR, "住宅能耗净额占营收比.html")
REGION_ORDER = ["重庆", "华中", "渝西", "东部", "云贵", "四川", "华北"]

# === 读取 Excel 数据（住宅表格：数据行 2~8，0-based） ===
df_raw = pd.read_excel(EXCEL_PATH, header=None)

data = {}
for i in range(2, 9):
    region = str(df_raw.iloc[i, 0]).strip()
    if region in ('', '区域小计'):
        continue
    data[region] = {
        "营收": float(df_raw.iloc[i, 1]),       # B列: 营业收入
        "能耗净额": float(df_raw.iloc[i, 8])     # I列: 住宅能耗（能耗成本-能耗收入）
    }

regions = [r for r in REGION_ORDER if r in data]
revenues = [data[r]["营收"] for r in regions]
energy_nets = [data[r]["能耗净额"] for r in regions]
ratios = [round(e / rev * 100, 2) for e, rev in zip(energy_nets, revenues)]

avg_ratio = round(sum(ratios) / len(ratios), 2)
avg_en = round(sum(energy_nets) / len(energy_nets), 2)
avg_rev = round(sum(revenues) / len(revenues), 2)
total_rev = round(sum(revenues), 2)
total_en = round(sum(energy_nets), 2)

# === 生成数据明细行 ===
rows_html = ""
for i, r in enumerate(regions):
    diff = round(ratios[i] - avg_ratio, 2)
    diff_sign = "+" if diff > 0 else ""
    diff_color = "#333"
    rows_html += f"""
          <tr>
            <td><span class="region-tag">{r}</span></td>
            <td>{revenues[i]:,.2f}</td>
            <td>{energy_nets[i]:,.2f}</td>
            <td>{ratios[i]:.2f}%</td>
            <td style="color:{diff_color};font-weight:600;">{diff_sign}{diff:.2f}%</td>
          </tr>"""

# === 读取 HTML 模板 ===
template_path = os.path.join(os.path.dirname(__file__), "kanban_template.html")
with open(template_path, "r", encoding="utf-8") as f:
    html = f.read()

# === 替换占位符 ===
replacements = {
    "{{TOTAL_REV}}": f"{total_rev:,.2f}",
    "{{TOTAL_EN}}": f"{total_en:,.2f}",
    "{{AVG_RATIO}}": f"{avg_ratio:.2f}",
    "{{REGION_COUNT}}": str(len(regions)),
    "{{AVG_REV_STR}}": f"{avg_rev:,.2f}",
    "{{AVG_EN_STR}}": f"{avg_en:,.2f}",
    "{{AVG_RATIO_STR}}": f"{avg_ratio:.2f}",
    "{{ROWS}}": rows_html,
    "{{REGIONS}}": json.dumps(regions, ensure_ascii=False),
    "{{RATIOS}}": json.dumps(ratios),
    "{{ENERGY_NETS}}": json.dumps(energy_nets),
    "{{REVENUES}}": json.dumps(revenues),
    "{{AVG_EN}}": str(avg_en),
    "{{AVG_REV}}": str(avg_rev),
    # 新表格占位符（按REGION_ORDER顺序：重庆、华中、渝西、东部、云贵、四川、华北）
    "{{REGION_HEADER_1}}": regions[0] if len(regions) > 0 else "",
    "{{REGION_HEADER_2}}": regions[1] if len(regions) > 1 else "",
    "{{REGION_HEADER_3}}": regions[2] if len(regions) > 2 else "",
    "{{REGION_HEADER_4}}": regions[3] if len(regions) > 3 else "",
    "{{REGION_HEADER_5}}": regions[4] if len(regions) > 4 else "",
    "{{REGION_HEADER_6}}": regions[5] if len(regions) > 5 else "",
    "{{REGION_HEADER_7}}": regions[6] if len(regions) > 6 else "",
    "{{RATIO_VAL_1}}": f"{ratios[0]:.2f}" if len(ratios) > 0 else "0.00",
    "{{RATIO_VAL_2}}": f"{ratios[1]:.2f}" if len(ratios) > 1 else "0.00",
    "{{RATIO_VAL_3}}": f"{ratios[2]:.2f}" if len(ratios) > 2 else "0.00",
    "{{RATIO_VAL_4}}": f"{ratios[3]:.2f}" if len(ratios) > 3 else "0.00",
    "{{RATIO_VAL_5}}": f"{ratios[4]:.2f}" if len(ratios) > 4 else "0.00",
    "{{RATIO_VAL_6}}": f"{ratios[5]:.2f}" if len(ratios) > 5 else "0.00",
    "{{RATIO_VAL_7}}": f"{ratios[6]:.2f}" if len(ratios) > 6 else "0.00",
}
for k, v in replacements.items():
    html = html.replace(k, v)

# === 输出 ===
os.makedirs(OUTPUT_DIR, exist_ok=True)
with open(OUTPUT_HTML, "w", encoding="utf-8") as f:
    f.write(html)

print(f"[OK] 看板已生成: {OUTPUT_HTML}")
