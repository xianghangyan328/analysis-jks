# -*- coding: utf-8 -*-
"""
阶段1 前置勘查：扫描利润流水线所有数据表的 sheet 结构与表头列名。
输出：D:\rebuild profit\survey_tables.txt
只读操作，不修改任何数据文件。
"""
import os
import sys
import io
import json
from openpyxl import load_workbook

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

SRC = r"D:\sandbox\analysis\profit\translation\datasource"
DATA = r"D:\sandbox\analysis\profit\data"
TEST = r"D:\sandbox\analysis\profit\test"
OUT = r"D:\rebuild profit\survey_tables.txt"

# (文件绝对路径, 关注的 sheet 名列表, None=全部 sheet)
TARGETS = [
    (os.path.join(SRC, "立项台账.xlsx"), None, "原始-立项台账"),
    (os.path.join(SRC, "待撤场台账.xlsx"), None, "原始-待撤场台账"),
    (os.path.join(SRC, "今年纯净表.xlsx"), None, "原始-今年纯净表"),
    (os.path.join(SRC, "去年纯净表.xlsx"), None, "原始-去年纯净表"),
    (os.path.join(SRC, "今年欠费明细.xlsx"), None, "原始-今年欠费明细"),
    (os.path.join(SRC, "去年欠费明细.xlsx"), None, "原始-去年欠费明细"),
    (os.path.join(SRC, "前年欠费明细.xlsx"), None, "原始-前年欠费明细"),
    (os.path.join(SRC, "去年欠费明细-目标月.xlsx"), None, "原始-去年欠费明细-目标月"),
    (os.path.join(SRC, "AC表.xlsx"), None, "原始-AC表"),
    (os.path.join(SRC, "E团餐数据公示.xlsx"), None, "原始-E团餐数据公示"),
    (os.path.join(TEST, "当年S经营收支表.xlsx"), None, "中间-当年S经营收支表"),
    (os.path.join(TEST, "去年S经营收支表.xlsx"), None, "中间-去年S经营收支表"),
    (os.path.join(TEST, "当年半收付明细表.xlsx"), None, "中间-当年半收付明细表"),
    (os.path.join(TEST, "去年半收付明细表.xlsx"), None, "中间-去年半收付明细表"),
    (os.path.join(TEST, "当月专业公司区域公司利润成表.xlsx"), None, "成品-专业公司区域公司利润成表"),
    (os.path.join(TEST, "residential_analysis.xlsx"), None, "成品-住宅成本分析"),
    (os.path.join(TEST, "government_analysis.xlsx"), None, "成品-政企成本分析"),
    (os.path.join(TEST, "据项目状态分析表.xlsx"), ["数据"], "成品-据项目状态分析表"),
]

MAX_SCAN_ROWS = 20  # 表头可能在第1~N行，扫描前20行


def nonempty(v):
    return v is not None and str(v).strip() != ""


def survey_sheet(ws):
    """找到表头行（首个非空单元格数>=4 的行），输出列清单 + 首条数据行样例。"""
    header_row_idx = None
    for r in range(1, min(ws.max_row, MAX_SCAN_ROWS) + 1):
        cnt = sum(1 for c in range(1, min(ws.max_column, 80) + 1)
                  if nonempty(ws.cell(row=r, column=c).value))
        if cnt >= 4:
            header_row_idx = r
            break
    if header_row_idx is None:
        return "  (未找到表头行)"
    cols = []
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=header_row_idx, column=c).value
        if nonempty(v):
            cols.append((c, str(v).strip()))
    lines = []
    lines.append(f"  表头行: 第{header_row_idx}行, 非空列数: {len(cols)}, 总列数: {ws.max_column}, 总行数: {ws.max_row}")
    lines.append("  列清单 (列号|列名):")
    lines.append("    " + " | ".join(f"{c}:{n}" for c, n in cols))
    # 首条数据样例
    for r in range(header_row_idx + 1, min(header_row_idx + 3, ws.max_row) + 1):
        vals = [str(ws.cell(row=r, column=c).value)[:20] if nonempty(ws.cell(row=r, column=c).value) else ""
                for c, _ in cols]
        if any(nonempty(x) for x in vals):
            lines.append(f"  样例行(第{r}行): " + " | ".join(vals))
            break
    return "\n".join(lines)


def main():
    out = io.StringIO()
    for path, sheets, label in TARGETS:
        out.write(f"\n{'='*70}\n【{label}】 {path}\n")
        if not os.path.exists(path):
            out.write("  (文件不存在)\n")
            continue
        wb = load_workbook(path, read_only=True, data_only=True)
        names = wb.sheetnames if sheets is None else [s for s in wb.sheetnames if s in sheets]
        out.write(f"  sheets: {wb.sheetnames}\n")
        for sname in names:
            ws = wb[sname]
            out.write(f"  --- sheet「{sname}」 ---\n")
            try:
                out.write(survey_sheet(ws) + "\n")
            except Exception as e:
                out.write(f"  (扫描出错: {e})\n")
        wb.close()
    text = out.getvalue()
    with open(OUT, "w", encoding="utf-8") as f:
        f.write(text)
    print(text)
    print(f"\n[OK] 勘查结果已写入 {OUT}")


if __name__ == "__main__":
    main()
