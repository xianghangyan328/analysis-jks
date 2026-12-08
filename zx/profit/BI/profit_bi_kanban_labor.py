import pandas as pd
import json
import os

# === 配置 ===
EXCEL_PATH = r"D:\sandbox\analysis\profit\test\residential_analysis.xlsx"
OUTPUT_DIR = r"D:\sandbox\analysis\profit\test"
OUTPUT_HTML = os.path.join(OUTPUT_DIR, "住宅人力成本复合分解图.html")
REGION_ORDER = ["重庆", "华中", "渝西", "东部", "云贵", "四川", "华北"]

# === 读取 Excel 数据（住宅表格：数据行 2~8，0-based） ===
df_raw = pd.read_excel(EXCEL_PATH, header=None)

data = {}
for i in range(2, 9):
    region = str(df_raw.iloc[i, 0]).strip()
    if region in ('', '区域小计'):
        continue
    outsource = float(df_raw.iloc[i, 9])   # J列: 业务外包成本
    self_labor = float(df_raw.iloc[i, 10]) # K列: 项目自有人力
    data[region] = {
        "营收": float(df_raw.iloc[i, 1]),       # B列: 营业收入
        "业务外包": outsource,
        "自有人力": self_labor,
        "总人力": outsource + self_labor        # L列为公式，用J+K计算
    }

regions = [r for r in REGION_ORDER if r in data]
revenues = [data[r]["营收"] for r in regions]
outsourcing = [data[r]["业务外包"] for r in regions]
self_labor = [data[r]["自有人力"] for r in regions]
total_labor = [data[r]["总人力"] for r in regions]

# 计算三个占比
ratios_total = [round(t / rev * 100, 2) for t, rev in zip(total_labor, revenues)]
ratios_outsource = [round(o / rev * 100, 2) for o, rev in zip(outsourcing, revenues)]
ratios_self = [round(s / rev * 100, 2) for s, rev in zip(self_labor, revenues)]

# 均线
avg_total = round(sum(ratios_total) / len(ratios_total), 2)
avg_outsource = round(sum(ratios_outsource) / len(ratios_outsource), 2)
avg_self = round(sum(ratios_self) / len(ratios_self), 2)

# 汇总
total_rev = round(sum(revenues), 2)
total_total_labor = round(sum(total_labor), 2)
total_outsource = round(sum(outsourcing), 2)
total_self = round(sum(self_labor), 2)

# === 生成数据明细行 ===
rows_html = ""
for i, r in enumerate(regions):
    diff_total = round(ratios_total[i] - avg_total, 2)
    diff_outsource = round(ratios_outsource[i] - avg_outsource, 2)
    diff_self = round(ratios_self[i] - avg_self, 2)
    
    def diff_html(d):
        if d > 0:
            return f'<span style="color:#333;font-weight:600;">+{d:.2f}%</span>'
        elif d < 0:
            return f'<span style="color:#333;font-weight:600;">{d:.2f}%</span>'
        else:
            return '<span style="color:#333;">0.00%</span>'
    
    rows_html += f"""
          <tr>
            <td><span class="region-tag">{r}</span></td>
            <td>{revenues[i]:,.2f}</td>
            <td>{total_labor[i]:,.2f}</td>
            <td>{ratios_total[i]:.2f}%</td>
            <td>{diff_html(diff_total)}</td>
            <td>{outsourcing[i]:,.2f}</td>
            <td>{ratios_outsource[i]:.2f}%</td>
            <td>{diff_html(diff_outsource)}</td>
            <td>{self_labor[i]:,.2f}</td>
            <td>{ratios_self[i]:.2f}%</td>
            <td>{diff_html(diff_self)}</td>
          </tr>"""

# === 读取 HTML 模板 ===
template_path = os.path.join(os.path.dirname(__file__), "kanban_template_labor.html")
with open(template_path, "r", encoding="utf-8") as f:
    html = f.read()

# === 替换占位符 ===
replacements = {
    "{{TOTAL_REV}}": f"{total_rev:,.2f}",
    "{{TOTAL_TOTAL_LABOR}}": f"{total_total_labor:,.2f}",
    "{{TOTAL_OUTSOURCE}}": f"{total_outsource:,.2f}",
    "{{TOTAL_SELF}}": f"{total_self:,.2f}",
    "{{AVG_TOTAL}}": f"{avg_total:.2f}",
    "{{AVG_OUTSOURCE}}": f"{avg_outsource:.2f}",
    "{{AVG_SELF}}": f"{avg_self:.2f}",
    "{{REGION_COUNT}}": str(len(regions)),
    "{{AVG_REV_STR}}": f"{round(total_rev/len(regions), 2):,.2f}",
    "{{AVG_TOTAL_LABOR_STR}}": f"{round(total_total_labor/len(regions), 2):,.2f}",
    "{{AVG_OUTSOURCE_STR}}": f"{round(total_outsource/len(regions), 2):,.2f}",
    "{{AVG_SELF_STR}}": f"{round(total_self/len(regions), 2):,.2f}",
    "{{ROWS}}": rows_html,
    "{{REGIONS}}": json.dumps(regions, ensure_ascii=False),
    "{{RATIOS_TOTAL}}": json.dumps(ratios_total),
    "{{RATIOS_OUTSOURCE}}": json.dumps(ratios_outsource),
    "{{RATIOS_SELF}}": json.dumps(ratios_self),
    "{{AVG_TOTAL}}": str(avg_total),
    "{{AVG_OUTSOURCE}}": str(avg_outsource),
    "{{AVG_SELF}}": str(avg_self),
    # 新表格占位符（按REGION_ORDER顺序：重庆、华中、渝西、东部、云贵、四川、华北）
    "{{REGION_HEADER_1}}": regions[0] if len(regions) > 0 else "",
    "{{REGION_HEADER_2}}": regions[1] if len(regions) > 1 else "",
    "{{REGION_HEADER_3}}": regions[2] if len(regions) > 2 else "",
    "{{REGION_HEADER_4}}": regions[3] if len(regions) > 3 else "",
    "{{REGION_HEADER_5}}": regions[4] if len(regions) > 4 else "",
    "{{REGION_HEADER_6}}": regions[5] if len(regions) > 5 else "",
    "{{REGION_HEADER_7}}": regions[6] if len(regions) > 6 else "",
    # 总人力占比
    "{{RATIO_TOTAL_1}}": f"{ratios_total[0]:.2f}" if len(ratios_total) > 0 else "0.00",
    "{{RATIO_TOTAL_2}}": f"{ratios_total[1]:.2f}" if len(ratios_total) > 1 else "0.00",
    "{{RATIO_TOTAL_3}}": f"{ratios_total[2]:.2f}" if len(ratios_total) > 2 else "0.00",
    "{{RATIO_TOTAL_4}}": f"{ratios_total[3]:.2f}" if len(ratios_total) > 3 else "0.00",
    "{{RATIO_TOTAL_5}}": f"{ratios_total[4]:.2f}" if len(ratios_total) > 4 else "0.00",
    "{{RATIO_TOTAL_6}}": f"{ratios_total[5]:.2f}" if len(ratios_total) > 5 else "0.00",
    "{{RATIO_TOTAL_7}}": f"{ratios_total[6]:.2f}" if len(ratios_total) > 6 else "0.00",
    # 业务外包占比
    "{{RATIO_OUTSOURCE_1}}": f"{ratios_outsource[0]:.2f}" if len(ratios_outsource) > 0 else "0.00",
    "{{RATIO_OUTSOURCE_2}}": f"{ratios_outsource[1]:.2f}" if len(ratios_outsource) > 1 else "0.00",
    "{{RATIO_OUTSOURCE_3}}": f"{ratios_outsource[2]:.2f}" if len(ratios_outsource) > 2 else "0.00",
    "{{RATIO_OUTSOURCE_4}}": f"{ratios_outsource[3]:.2f}" if len(ratios_outsource) > 3 else "0.00",
    "{{RATIO_OUTSOURCE_5}}": f"{ratios_outsource[4]:.2f}" if len(ratios_outsource) > 4 else "0.00",
    "{{RATIO_OUTSOURCE_6}}": f"{ratios_outsource[5]:.2f}" if len(ratios_outsource) > 5 else "0.00",
    "{{RATIO_OUTSOURCE_7}}": f"{ratios_outsource[6]:.2f}" if len(ratios_outsource) > 6 else "0.00",
    # 自有人力占比
    "{{RATIO_SELF_1}}": f"{ratios_self[0]:.2f}" if len(ratios_self) > 0 else "0.00",
    "{{RATIO_SELF_2}}": f"{ratios_self[1]:.2f}" if len(ratios_self) > 1 else "0.00",
    "{{RATIO_SELF_3}}": f"{ratios_self[2]:.2f}" if len(ratios_self) > 2 else "0.00",
    "{{RATIO_SELF_4}}": f"{ratios_self[3]:.2f}" if len(ratios_self) > 3 else "0.00",
    "{{RATIO_SELF_5}}": f"{ratios_self[4]:.2f}" if len(ratios_self) > 4 else "0.00",
    "{{RATIO_SELF_6}}": f"{ratios_self[5]:.2f}" if len(ratios_self) > 5 else "0.00",
    "{{RATIO_SELF_7}}": f"{ratios_self[6]:.2f}" if len(ratios_self) > 6 else "0.00",
}
for k, v in replacements.items():
    html = html.replace(k, v)

# === 输出 ===
os.makedirs(OUTPUT_DIR, exist_ok=True)
with open(OUTPUT_HTML, "w", encoding="utf-8") as f:
    f.write(html)

print(f"[OK] 看板已生成: {OUTPUT_HTML}")
