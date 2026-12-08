# -*- coding: utf-8 -*-
"""
S经营收支表底表 → 模板格式转换脚本

功能：
  将 detailSdata/ 下的「当年S经营收支表底表.xlsx」和「去年S经营收支表底表.xlsx」
  按照 rules/profit_analysis_template.xlsx 的列结构进行转换，
  分别生成「当年S经营收支表.xlsx」和「去年S经营收支表.xlsx」

核心设计：
  - 通过列名关键词自动匹配模板列与底表列的对应关系
  - 即使底表列位置/列名发生部分变化，也能自动适应
  - "能耗成本-能源服务收入"作为公式列自动计算
  - 保留模板的列宽和表头样式
"""

import os
import re
import openpyxl
from openpyxl.utils import get_column_letter
from copy import copy

# ── 路径配置 ──
BASE_DIR = r"D:\sandbox\analysis\profit\test"
DETAIL_DIR = os.path.join(BASE_DIR, "detailSdata")
TEMPLATE_PATH = os.path.join(BASE_DIR, "rules", "profit_analysis_template.xlsx")
OUTPUT_DIR = BASE_DIR
SOURCE_SHEET = "权责收支明细表"

# ── 模板列定义（顺序与模板一致） ──
TEMPLATE_COLS = [
    "区域",
    "立项编码",
    "考核项目",
    "折让金额",
    "考核属性",
    "业权属性",
    "营业收入",
    "其中：月租停车收入",
    "其中：临停收入",
    "其中：能源服务收入",
    "其中：业务外包成本",
    "其中：项目自有人力",
    "其中：工程费用",
    "其中：能耗成本",
    "能耗成本-能源服务收入",   # 公式列，不参与映射
    "管理费用",
    "考核净利润\n未含管理费",
    "项目状态",
    "进场时间",
    "撤场时间",
]

# ── 列映射关键词 ──
# key = 模板列名, value = [候选关键词列表]
# 关键词按优先级排列，越精确越靠前
COL_KEYWORDS = {
    "区域":                       ["区域"],
    "立项编码":                   ["立项编码"],
    "考核项目":                   ["考核项目"],
    "折让金额":                   ["折让金额"],
    "考核属性":                   ["考核属性"],
    "业权属性":                   ["业权属性"],
    "营业收入":                   ["营业收入"],
    "其中：月租停车收入":         ["月租停车收入"],
    "其中：临停收入":             ["临停收入"],
    "其中：能源服务收入":         ["能源服务收入"],
    "其中：业务外包成本":         ["业务外包成本"],
    "其中：项目自有人力":         ["项目自有人力"],
    "其中：工程费用":             ["工程费用"],
    "其中：能耗成本":             ["能耗成本"],
    "管理费用":                   ["管理费用"],
    "考核净利润\n未含管理费":     ["考核净利润\n未含管理费", "考核净利润未含管理费"],
    "项目状态":                   ["项目状态"],
    "进场时间":                   ["进场时间"],
    "撤场时间":                   ["撤场时间"],
}

# ── 需要"取最后一列"的列名（这些列在底表中可能出现多次） ──
TAKE_LAST_COLS = {"项目状态", "进场时间", "撤场时间"}


def clean_name(name):
    """清洗列名：去换行、去首尾空格、去括号内注释"""
    if name is None:
        return ""
    s = str(name).replace("\n", "").replace("\r", "").strip()
    s = re.sub(r"[（(][^)）]*[)）]", "", s).strip()
    return s


def find_header_row(ws):
    """在 sheet 前 20 行中定位表头行（包含"序号"和"区域"的行）"""
    for r in range(1, min(ws.max_row + 1, 20)):
        vals = [str(ws.cell(row=r, column=c).value or "") for c in range(1, min(ws.max_column + 1, 5))]
        if "序号" in vals and "区域" in vals:
            return r
    return None


def match_columns(src_headers):
    """
    将底表列名与模板列名进行匹配。

    匹配策略（逐级降级）：
      1. 原始字符串完全一致
      2. clean_name 后完全一致
      3. clean_name 后关键词包含在源列名中（带排除规则避免误匹配）

    返回: dict {模板列名: 底表列索引(0-based)}
    """
    raw_headers = [str(h or "") for h in src_headers]
    clean_headers = [clean_name(h) for h in src_headers]

    mapping = {}

    for tmpl_col in TEMPLATE_COLS:
        keywords = COL_KEYWORDS.get(tmpl_col, [])
        if not keywords:
            continue  # 公式列

        tmpl_raw = tmpl_col.replace("\n", "").replace("\r", "").strip()
        tmpl_clean = clean_name(tmpl_col)
        found = None
        search_reverse = tmpl_col in TAKE_LAST_COLS

        # --- 确定搜索顺序 ---
        if search_reverse:
            idx_range = range(len(raw_headers) - 1, -1, -1)  # 从右往左
        else:
            idx_range = range(len(raw_headers))               # 从左往右

        # --- 第1级：原始字符串精确匹配 ---
        for idx in idx_range:
            if raw_headers[idx].replace("\n", "").replace("\r", "").strip() == tmpl_raw:
                found = idx
                break

        # --- 第2级：clean_name 精确匹配 ---
        if found is None:
            for kw in keywords:
                kw_clean = clean_name(kw)
                for idx in idx_range:
                    if clean_headers[idx] == kw_clean or clean_headers[idx] == tmpl_clean:
                        found = idx
                        break
                if found is not None:
                    break

        # --- 第3级：包含匹配（带排除规则） ---
        if found is None:
            for kw in keywords:
                kw_clean = clean_name(kw)
                if not kw_clean:
                    continue
                for idx in idx_range:
                    if kw_clean in clean_headers[idx]:
                        # 排除规则
                        if _should_exclude(tmpl_col, clean_headers[idx]):
                            continue
                        found = idx
                        break
                if found is not None:
                    break

        if found is not None:
            mapping[tmpl_col] = found

    return mapping


def _should_exclude(tmpl_col, src_clean):
    """判断某次包含匹配是否应该被排除（防止误匹配）"""
    # "管理费用" 不能匹配 "总部管理费" / "管理费用（其中人力）" / "销售费用"
    if tmpl_col == "管理费用":
        if "总部管理费" in src_clean or "其中人力" in src_clean or "销售费用" in src_clean:
            return True
    # "营业收入" 不能匹配子项（包含"其中"的列）
    if tmpl_col == "营业收入" and "其中" in src_clean:
        return True
    # "业权属性" 不能匹配 "服务权属"
    if tmpl_col == "业权属性" and "服务权属" in src_clean:
        return True
    return False


def copy_cell_style(src_cell, dst_cell):
    """复制单元格样式"""
    if src_cell.font:
        dst_cell.font = copy(src_cell.font)
    if src_cell.fill:
        dst_cell.fill = copy(src_cell.fill)
    if src_cell.alignment:
        dst_cell.alignment = copy(src_cell.alignment)
    if src_cell.border:
        dst_cell.border = copy(src_cell.border)
    if src_cell.number_format and src_cell.number_format != "General":
        dst_cell.number_format = src_cell.number_format


def convert(source_path, output_path):
    """
    执行单个文件的转换。

    Args:
        source_path: 底表 .xlsx 路径
        output_path: 输出 .xlsx 路径
    """
    print(f"[读取] {os.path.basename(source_path)}")
    src_wb = openpyxl.load_workbook(source_path, data_only=True)
    src_ws = src_wb[SOURCE_SHEET]

    # 1. 定位表头和数据
    header_row = find_header_row(src_ws)
    if header_row is None:
        raise RuntimeError(f"未找到表头行: {source_path}")
    data_start = header_row + 1
    src_headers = [src_ws.cell(row=header_row, column=c).value
                   for c in range(1, src_ws.max_column + 1)]

    print(f"  表头行=第{header_row}行, 数据起始=第{data_start}行, 底表列数={len(src_headers)}")

    # 2. 建立列映射
    col_map = match_columns(src_headers)
    mapped = len(col_map)
    total = len([c for c in TEMPLATE_COLS if COL_KEYWORDS.get(c)])
    print(f"  列映射: {mapped}/{total} 已匹配")

    unmapped = [c for c in TEMPLATE_COLS if COL_KEYWORDS.get(c) and c not in col_map]
    if unmapped:
        print(f"  [警告] 未匹配: {unmapped}")

    # 打印逆向列匹配结果
    for tmpl_col in TAKE_LAST_COLS:
        if tmpl_col in col_map:
            idx = col_map[tmpl_col]
            print(f"    '{tmpl_col}' → 底表第{idx + 1}列 (取最后出现)")

    # 3. 创建输出工作簿
    out_wb = openpyxl.Workbook()
    out_ws = out_wb.active
    out_ws.title = SOURCE_SHEET

    # 4. 写入表头 + 复制模板样式
    for ci, col_name in enumerate(TEMPLATE_COLS, 1):
        out_ws.cell(row=1, column=ci, value=col_name)

    if os.path.exists(TEMPLATE_PATH):
        tpl_wb = openpyxl.load_workbook(TEMPLATE_PATH)
        tpl_ws = tpl_wb[SOURCE_SHEET]
        for ci in range(1, len(TEMPLATE_COLS) + 1):
            cl = get_column_letter(ci)
            if cl in tpl_ws.column_dimensions:
                out_ws.column_dimensions[cl].width = tpl_ws.column_dimensions[cl].width
            copy_cell_style(tpl_ws.cell(row=1, column=ci), out_ws.cell(row=1, column=ci))
        tpl_wb.close()

    # 5. 逐行转换数据
    # 公式列对应的输出列号（引用输出文件自身）
    ENERGY_COST_OUT_COL = TEMPLATE_COLS.index("其中：能耗成本") + 1      # 14 → N
    ENERGY_SVC_OUT_COL   = TEMPLATE_COLS.index("其中：能源服务收入") + 1  # 10 → J
    FORMULA_OUT_COL      = TEMPLATE_COLS.index("能耗成本-能源服务收入") + 1  # 15

    energy_letter = get_column_letter(ENERGY_COST_OUT_COL)
    svc_letter = get_column_letter(ENERGY_SVC_OUT_COL)

    out_row = 2
    skipped = 0

    for src_row in range(data_start, src_ws.max_row + 1):
        # 跳过真正的空行：序号列（第1列）和区域列（第2列）都为空
        # （底表"序号"列可能整列为空，因此必须用"区域"列作为有效数据判断）
        first_val = src_ws.cell(row=src_row, column=1).value
        second_val = src_ws.cell(row=src_row, column=2).value
        if first_val is None and second_val is None:
            skipped += 1
            continue

        for out_col, tmpl_col in enumerate(TEMPLATE_COLS, 1):
            # 公式列
            if out_col == FORMULA_OUT_COL:
                out_ws.cell(row=out_row, column=out_col,
                            value=f"={energy_letter}{out_row}-{svc_letter}{out_row}")
                continue

            # 普通列：从底表取值
            src_col_idx = col_map.get(tmpl_col)
            if src_col_idx is not None:
                src_cell = src_ws.cell(row=src_row, column=src_col_idx + 1)
                dst_cell = out_ws.cell(row=out_row, column=out_col)
                dst_cell.value = src_cell.value
                copy_cell_style(src_cell, dst_cell)

        out_row += 1

    # 6. 保存
    out_wb.save(output_path)
    src_wb.close()

    data_rows = out_row - 2
    print(f"  输出: {os.path.basename(output_path)} → {data_rows} 行数据 (跳过 {skipped} 行)")
    print(f"  完成!\n")


def main():
    """主入口：转换当年和去年两张底表"""
    tasks = [
        ("当年S经营收支表底表.xlsx", "当年S经营收支表.xlsx"),
        ("去年S经营收支表底表.xlsx", "去年S经营收支表.xlsx"),
    ]

    for src_name, out_name in tasks:
        src_path = os.path.join(DETAIL_DIR, src_name)
        out_path = os.path.join(OUTPUT_DIR, out_name)

        if not os.path.exists(src_path):
            print(f"[跳过] 文件不存在: {src_name}")
            continue

        try:
            convert(src_path, out_path)
        except Exception as e:
            print(f"[错误] {src_name}: {e}")

    print("全部转换完成。")


if __name__ == "__main__":
    main()
