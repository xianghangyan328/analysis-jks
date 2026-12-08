"""对比 AI算.xlsx vs 手算.xlsx 的欠费数据差异（自动识别月份与列位置）
用法：python compare_ai_manual.py
输入：check/AI算.xlsx 和 check/手算.xlsx
输出：check/对比清单.xlsx

说明：月份和字段列均从表头行自动识别，
      AI算/手算 列结构不一致（如是否含"新增时间"列）也能正确对比。
"""

import openpyxl
import os
import re
import sys
sys.stdout.reconfigure(encoding='utf-8')

# ============ 配置 ============
DIR = r"D:\sandbox\analysis\payment collection\check"
AI_FILE     = os.path.join(DIR, "AI算.xlsx")
MANUAL_FILE = os.path.join(DIR, "手算.xlsx")
OUT_FILE    = os.path.join(DIR, "对比清单.xlsx")

AI_SHEET     = "撤场项目欠费清单-取数口径"
MANUAL_SHEET = "Sheet4"
COL_CODE     = 4    # 立项编码列
MONTH_ROW    = 2    # 表头行
DATA_START   = 3    # 数据起始行

# 要对比的字段（按表头字段名匹配；"总欠费/回款金额/新增欠费"自动匹配"X月总欠费"等）
FIELD_NAMES = [
    "小业主",
    "大业主",
    "其中：示范区",
    "总欠费",
    "回款金额",
    "大业主回款",
    "小业主回款",
    "新增欠费",
]

# 需要带月份前缀显示的字段
MONTH_PREFIXED = {"总欠费", "回款金额", "新增欠费"}


def display_name(name, month):
    """字段的展示名，如 ('总欠费', '7') -> '7月总欠费'"""
    if month and name in MONTH_PREFIXED:
        return f"{month}月{name}"
    return name


def safe_float(v):
    if v is None:
        return None
    try:
        return round(float(v), 2)
    except (ValueError, TypeError):
        return None


def detect_month(ws):
    """从表头行识别月份，如 '7月总欠费' -> '7'，找不到返回 None"""
    for c in range(1, ws.max_column + 1):
        v = str(ws.cell(row=MONTH_ROW, column=c).value or "")
        m = re.search(r"(\d+)月总欠费", v)
        if m:
            return m.group(1)
    return None


def build_col_map(ws, month):
    """根据表头行构建 {字段名: 列号}，月份字段匹配 'X月XXX' 形式"""
    headers = [str(ws.cell(row=MONTH_ROW, column=c).value or "").strip()
               for c in range(1, ws.max_column + 1)]
    col_map = {}
    # 精确匹配
    for name in FIELD_NAMES:
        if name not in MONTH_PREFIXED and name in headers:
            col_map[name] = headers.index(name) + 1
    # 月份字段匹配：X月总欠费 / X月回款金额 / X月新增欠费
    if month:
        for base in MONTH_PREFIXED:
            pat = re.compile(rf"^{re.escape(month)}月{re.escape(base)}$")
            for i, h in enumerate(headers):
                if h and pat.match(h):
                    col_map[base] = i + 1
                    break
    return col_map


def read_data(path, sheet, label):
    """读取xlsx数据，返回 (month, {立项编码: {project, finance, 字段名: 值}})"""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet]
    month = detect_month(ws)
    col_map = build_col_map(ws, month)
    print(f"  {label}: 识别月份={month}月, 字段列={col_map}")
    missing = [n for n in FIELD_NAMES if n not in col_map]
    if missing:
        print(f"  [WARN] {label} 未匹配到字段列: {missing}")
    data = {}
    for r in range(DATA_START, ws.max_row + 1):
        code = str(ws.cell(row=r, column=COL_CODE).value or "").strip()
        if not code:
            continue
        project = str(ws.cell(row=r, column=2).value or "").strip()
        finance = str(ws.cell(row=r, column=3).value or "").strip()
        row_vals = {"project": project, "finance": finance}
        for name in FIELD_NAMES:
            c = col_map.get(name)
            row_vals[name] = safe_float(ws.cell(row=r, column=c).value) if c else None
        data[code] = row_vals
    wb.close()
    print(f"  {label}: {len(data)} 个项目")
    return month, data


def generate_report(ai_data, man_data, month):
    ai_codes   = set(ai_data.keys())
    man_codes  = set(man_data.keys())
    both       = ai_codes & man_codes
    only_ai    = ai_codes - man_codes
    only_man   = man_codes - ai_codes

    # 统计差异
    match_list = []
    diff_list  = []
    field_diff_stats = {name: 0 for name in FIELD_NAMES}

    for code in sorted(both):
        ai  = ai_data[code]
        man = man_data[code]
        has_diff = False
        for name in FIELD_NAMES:
            if ai[name] != man[name]:
                has_diff = True
                field_diff_stats[name] += 1
        if has_diff:
            diff_list.append(code)
        else:
            match_list.append(code)

    # ====== 生成 Excel ======
    wb = openpyxl.Workbook()

    # ---- Sheet1: 差异明细 ----
    ws1 = wb.active
    ws1.title = "差异明细"
    headers1 = ["序号", "立项编码", "项目名称", "差异字段", "AI算", "手算", "差值(AI-手算)"]
    for c, h in enumerate(headers1, 1):
        ws1.cell(row=1, column=c, value=h)

    row = 2
    seq = 0
    for code in sorted(diff_list):
        ai = ai_data[code]
        man = man_data[code]
        for name in FIELD_NAMES:
            a = ai[name]
            m = man[name]
            if a != m:
                seq += 1
                diff = round(a - m, 2) if (a is not None and m is not None) else None
                ws1.cell(row=row, column=1, value=seq)
                ws1.cell(row=row, column=2, value=code)
                ws1.cell(row=row, column=3, value=ai["project"])
                ws1.cell(row=row, column=4, value=display_name(name, month))
                ws1.cell(row=row, column=5, value=a if a is not None else "N/A")
                ws1.cell(row=row, column=6, value=m if m is not None else "N/A")
                ws1.cell(row=row, column=7, value=diff if diff is not None else "N/A")
                row += 1

    # ---- Sheet2: 按项目汇总 ----
    ws2 = wb.create_sheet("按项目汇总")
    headers2 = ["立项编码", "项目名称", "人工核对"]
    for name in FIELD_NAMES:
        disp = display_name(name, month)
        headers2.append(f"AI-{disp}")
        headers2.append(f"手算-{disp}")
        headers2.append("差值")
    for c, h in enumerate(headers2, 1):
        ws2.cell(row=1, column=c, value=h)

    row = 2
    for code in sorted(diff_list):
        ai = ai_data[code]
        man = man_data[code]
        ws2.cell(row=row, column=1, value=code)
        ws2.cell(row=row, column=2, value=ai["project"])
        ws2.cell(row=row, column=3, value="")
        col_offset = 4
        for name in FIELD_NAMES:
            a = ai[name]
            m = man[name]
            ws2.cell(row=row, column=col_offset, value=a)
            ws2.cell(row=row, column=col_offset + 1, value=m)
            diff = round(a - m, 2) if (a is not None and m is not None) else None
            ws2.cell(row=row, column=col_offset + 2, value=diff)
            col_offset += 3
        row += 1

    # ---- Sheet3: 完全一致 ----
    ws3 = wb.create_sheet("完全一致")
    headers3 = ["序号", "立项编码", "项目名称"]
    for c, h in enumerate(headers3, 1):
        ws3.cell(row=1, column=c, value=h)
    for i, code in enumerate(sorted(match_list), 1):
        ws3.cell(row=i + 1, column=1, value=i)
        ws3.cell(row=i + 1, column=2, value=code)
        ws3.cell(row=i + 1, column=3, value=ai_data[code]["project"])

    # ---- Sheet4: 仅一方有的项目 ----
    ws4 = wb.create_sheet("仅一方有的项目")
    headers4 = ["立项编码", "项目名称", "来源"]
    for c, h in enumerate(headers4, 1):
        ws4.cell(row=1, column=c, value=h)
    row = 2
    for code in sorted(only_ai):
        ws4.cell(row=row, column=1, value=code)
        ws4.cell(row=row, column=2, value=ai_data[code]["project"])
        ws4.cell(row=row, column=3, value="仅AI有")
        row += 1
    for code in sorted(only_man):
        ws4.cell(row=row, column=1, value=code)
        ws4.cell(row=row, column=2, value=man_data[code]["project"])
        ws4.cell(row=row, column=3, value="仅手算有")
        row += 1

    # ---- Sheet5: 汇总统计 ----
    ws5 = wb.create_sheet("汇总统计")
    stats = [
        ("AI算项目数", len(ai_codes)),
        ("手算项目数", len(man_codes)),
        ("两方都有", len(both)),
        ("仅AI有", len(only_ai)),
        ("仅手算有", len(only_man)),
        ("完全一致", len(match_list)),
        ("存在差异", len(diff_list)),
        ("", ""),
        ("各字段差异次数:", ""),
    ]
    for name in FIELD_NAMES:
        stats.append((f"  {display_name(name, month)}", field_diff_stats[name]))
    for i, (k, v) in enumerate(stats, 1):
        ws5.cell(row=i, column=1, value=k)
        ws5.cell(row=i, column=2, value=v)

    # 调整列宽
    for ws in [ws1, ws2, ws3, ws4, ws5]:
        for col_cells in ws.columns:
            max_len = 0
            for cell in col_cells:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 4, 40)

    wb.save(OUT_FILE)

    # 控制台输出
    print(f"\n{'='*60}")
    print("【项目清单对比】")
    print(f"  AI算: {len(ai_codes)}  手算: {len(man_codes)}  交集: {len(both)}")
    print(f"  仅AI有: {len(only_ai)}  仅手算有: {len(only_man)}")

    if only_ai:
        print(f"\n  仅AI有的项目:")
        for code in sorted(only_ai):
            print(f"    {code}  {ai_data[code]['project']}")
    if only_man:
        print(f"\n  仅手算有的项目:")
        for code in sorted(only_man):
            print(f"    {code}  {man_data[code]['project']}")

    print(f"\n{'='*60}")
    print("【数值差异总览】")
    print(f"  完全一致: {len(match_list)}  存在差异: {len(diff_list)}")
    for name, cnt in field_diff_stats.items():
        print(f"    {display_name(name, month)}: {cnt} 处差异")

    print(f"\n清单已生成: {OUT_FILE}")


if __name__ == "__main__":
    print("=" * 40)
    print("  AI算 vs 手算 — 欠费数据对比（自动识别月份）")
    print("=" * 40)
    print("\n读取数据...")
    ai_month, ai  = read_data(AI_FILE,     AI_SHEET,     "AI算")
    man_month, man = read_data(MANUAL_FILE, MANUAL_SHEET, "手算")
    month = ai_month or man_month
    if ai_month and man_month and ai_month != man_month:
        print(f"  [WARN] AI算月份({ai_month}) 与 手算月份({man_month}) 不一致！")
    print(f"\n本次对比月份: {month}月")
    generate_report(ai, man, month)
