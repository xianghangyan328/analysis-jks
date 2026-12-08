# -*- coding: utf-8 -*-
"""
专业公司营收与半收付净利润看板生成程序
基于"当月专业公司区域公司利润成表.xlsx"生成专业公司柱状图看板。
关注的维度：营业收入(C列)、半收付净利润(G列)
专业公司范围：金易房、金令金匠、团餐、安保
"""

import pandas as pd
import json
import os


def to_num(v):
    """数值容错转换：非数值（如残留的规则文本）按 0 处理"""
    try:
        return float(v) if pd.notna(v) else 0
    except (ValueError, TypeError):
        return 0

# === 配置 ===
EXCEL_PATH = r"D:\sandbox\analysis\profit\test\当月专业公司区域公司利润成表.xlsx"
OUTPUT_DIR = r"D:\sandbox\analysis\profit\test"
OUTPUT_HTML = os.path.join(OUTPUT_DIR, "专业公司营收与半收付净利润.html")

# 专业公司配置：显示名称 -> Excel中的行号(1-based)
# 当前Excel中: 安保(11)、团餐(12)、金令金匠(13)、涪陵酒店(14)、金易房(15)
# 注意：第15行的"金易房"数据从AC表总裁会数据K列获取(已是万元)
# 第16行是"集团整体"，不在我们的专业公司范围
PROFESSIONAL_COMPANIES = [
    {"name": "金易房", "row": 15},          # AC表K列数据(已是万元)
    {"name": "金令金匠", "row": 13},        # AC表L列(需转万元)
    {"name": "团餐", "row": 12},            # E团餐数据公示(需转万元)
    {"name": "涪陵酒店", "row": 14},        # 涪陵酒店数据
    {"name": "安保", "row": 11},            # 当年收支汇总表(已是万元)
]

# === 读取 Excel 数据 ===
# 使用 header=None 确保所有行都作为数据读取
# 营业收入在C列（index 2），半收付净利润在G列（index 6）
# 行号: Excel中是1-based, DataFrame中是0-based
df_raw = pd.read_excel(EXCEL_PATH, header=None)

data = []
for company in PROFESSIONAL_COMPANIES:
    name = company["name"]
    row_1based = company["row"]  # 1-based行号
    row_0based = row_1based - 1 if row_1based else None  # 转为0-based
    
    if row_0based is None or row_0based >= len(df_raw):
        # 公司不存在或行号超出范围
        rev_val = 0
        net_val = 0
        print(f"  [WARN] {name}: 数据不存在，使用0填充")
    else:
        # 读取营业收入 (C列, 0-based index 2)
        rev_cell = df_raw.iloc[row_0based, 2]
        # 读取半收付净利润 (G列, 0-based index 6)
        net_cell = df_raw.iloc[row_0based, 6]
        
        rev_val = to_num(rev_cell)
        net_val = to_num(net_cell)
    
    # 注意：行12-14(团餐/金令金匠/涪陵酒店)和行15(金易房)的数据源是元
    # 已在 professional_profit_translate.py 中除以10000转换为万元
    # 这里的Excel文件已经是万元单位，直接读取即可
    
    data.append({
        "name": name,
        "revenue": rev_val,
        "net_profit": net_val
    })

companies = [d["name"] for d in data]
revenues = [d["revenue"] for d in data]
net_profits = [d["net_profit"] for d in data]

total_rev = sum(revenues)
total_net = sum(net_profits)
avg_rev = total_rev / len(revenues) if revenues else 0

# === 生成数据明细行 ===
rows_html = ""
for i, d in enumerate(data):
    ratio = round(d["net_profit"] / d["revenue"] * 100, 2) if d["revenue"] != 0 else 0
    rev_share = round(d["revenue"] / total_rev * 100, 2) if total_rev != 0 else 0
    
    # 统一使用黑色字体
    cell_color = "#333"
    
    rows_html += f"""
          <tr>
            <td><span class="company-tag">{d["name"]}</span></td>
            <td style="color:{cell_color};">{d["revenue"]:,.2f}</td>
            <td style="color:{cell_color};font-weight:600;">{d["net_profit"]:,.2f}</td>
            <td style="color:{cell_color};font-weight:600;">{ratio:.2f}%</td>
            <td style="color:{cell_color};">{rev_share:.2f}%</td>
          </tr>"""

# 总净利率
total_ratio = round(total_net / total_rev * 100, 2) if total_rev != 0 else 0

# === 读取 HTML 模板 ===
template_path = os.path.join(os.path.dirname(__file__), "kanban_template_professional.html")
with open(template_path, "r", encoding="utf-8") as f:
    html = f.read()

# === 替换占位符 ===
# 数据顺序：按"金易房"、"金令金匠"、"团餐"、"安保"排列
# PROFESSIONAL_COMPANIES 列表已经是这个顺序
replacements = {
    "{{TOTAL_REV}}": f"{total_rev:,.2f}",
    "{{TOTAL_REV_STR}}": f"{total_rev:,.2f}",
    "{{TOTAL_NET}}": f"{total_net:,.2f}",
    "{{TOTAL_NET_STR}}": f"{total_net:,.2f}",
    "{{TOTAL_NET_VAL}}": str(round(total_net, 2)),
    "{{TOTAL_REV_VAL}}": str(round(total_rev, 2)),
    "{{AVG_REV}}": f"{avg_rev:,.2f}",
    "{{AVG_REV_VAL}}": str(round(avg_rev, 2)),
    "{{COMPANY_COUNT}}": str(len(data)),
    "{{TOTAL_RATIO}}": f"{total_ratio:.2f}",
    "{{ROWS}}": rows_html,
    "{{COMPANIES}}": json.dumps(companies, ensure_ascii=False),
    "{{REVENUES}}": json.dumps([round(r, 2) for r in revenues]),
    "{{NET_PROFITS}}": json.dumps([round(n, 2) for n in net_profits]),
    # 新对比表格占位符（按"金易房、金令金匠、团餐、涪陵酒店、安保"顺序）
    "{{COMPANY_HEADER_1}}": data[0]["name"] if len(data) > 0 else "",
    "{{COMPANY_HEADER_2}}": data[1]["name"] if len(data) > 1 else "",
    "{{COMPANY_HEADER_3}}": data[2]["name"] if len(data) > 2 else "",
    "{{COMPANY_HEADER_4}}": data[3]["name"] if len(data) > 3 else "",
    "{{COMPANY_HEADER_5}}": data[4]["name"] if len(data) > 4 else "",
    "{{REV_VAL_1}}": f"{data[0]['revenue']:,.2f}" if len(data) > 0 else "0.00",
    "{{REV_VAL_2}}": f"{data[1]['revenue']:,.2f}" if len(data) > 1 else "0.00",
    "{{REV_VAL_3}}": f"{data[2]['revenue']:,.2f}" if len(data) > 2 else "0.00",
    "{{REV_VAL_4}}": f"{data[3]['revenue']:,.2f}" if len(data) > 3 else "0.00",
    "{{REV_VAL_5}}": f"{data[4]['revenue']:,.2f}" if len(data) > 4 else "0.00",
    "{{NET_VAL_1}}": f"{data[0]['net_profit']:,.2f}" if len(data) > 0 else "0.00",
    "{{NET_VAL_2}}": f"{data[1]['net_profit']:,.2f}" if len(data) > 1 else "0.00",
    "{{NET_VAL_3}}": f"{data[2]['net_profit']:,.2f}" if len(data) > 2 else "0.00",
    "{{NET_VAL_4}}": f"{data[3]['net_profit']:,.2f}" if len(data) > 3 else "0.00",
    "{{NET_VAL_5}}": f"{data[4]['net_profit']:,.2f}" if len(data) > 4 else "0.00",
    # 净利润颜色（负数红色，正数深灰）
    "{{NET_COLOR_1}}": "#f56c6c" if (len(data) > 0 and data[0]['net_profit'] < 0) else "#606266",
    "{{NET_COLOR_2}}": "#f56c6c" if (len(data) > 1 and data[1]['net_profit'] < 0) else "#606266",
    "{{NET_COLOR_3}}": "#f56c6c" if (len(data) > 2 and data[2]['net_profit'] < 0) else "#606266",
    "{{NET_COLOR_4}}": "#f56c6c" if (len(data) > 3 and data[3]['net_profit'] < 0) else "#606266",
    "{{NET_COLOR_5}}": "#f56c6c" if (len(data) > 4 and data[4]['net_profit'] < 0) else "#606266",
}

for k, v in replacements.items():
    html = html.replace(k, v)

# === 输出 ===
os.makedirs(OUTPUT_DIR, exist_ok=True)
with open(OUTPUT_HTML, "w", encoding="utf-8") as f:
    f.write(html)

print(f"[OK] 看板已生成: {OUTPUT_HTML}")
print(f"\n=== 数据汇总 ===")
print(f"专业公司数: {len(data)}")
print(f"总营业收入: {total_rev:,.2f} 万元")
print(f"总半收付净利润: {total_net:,.2f} 万元")
print(f"总净利率: {total_ratio:.2f}%")
print("\n各公司详情:")
for d in data:
    print(f"  {d['name']}: 营收 {d['revenue']:,.2f} 万元, 净利润 {d['net_profit']:,.2f} 万元")
