# -*- coding: utf-8 -*-
"""
半收付收支明细表 → 模板格式转换脚本

功能：
  将 detailSdata/ 下的「当年半收付收支明细表.xlsx」和「去年半收付收支明细表.xlsx」
  按照 rules/bsf_analysis_template.xlsx 的列结构进行转换，
  分别生成「当年半收付明细表.xlsx」和「去年半收付明细表.xlsx」

特殊处理：
  - "项目状态"、"进场时间"、"撤场时间" 列可能有重复（data_translate 追加的），
    取最后出现的列（列号最大）为准
"""

import os
import re
import openpyxl
from openpyxl.utils import get_column_letter
from copy import copy

# ── 路径配置 ──
BASE_DIR = r"D:\sandbox\analysis\profit\test"
DETAIL_DIR = os.path.join(BASE_DIR, "detailSdata")
TEMPLATE_PATH = os.path.join(BASE_DIR, "rules", "bsf_analysis_template.xlsx")
OUTPUT_DIR = BASE_DIR
SOURCE_SHEET = "半收付收支明细表"

# ── 模板列定义（顺序与 bsf_analysis_template.xlsx 一致） ──
TEMPLATE_COLS = [
    "区域",
    "立项编码",
    "考核项目",
    "考核属性",
    "项目状态",
    "进场时间",
    "撤场时间",
    "累计回收现金收入（不含税）",
    "累计回收现金收入（含税）",
    "考核净利润\n未含管理费",
]

# ── 列映射关键词 ──
COL_KEYWORDS = {
    "区域":                             ["区域"],
    "立项编码":                         ["立项编码"],
    "考核项目":                         ["考核项目"],
    "考核属性":                         ["考核属性"],
    "项目状态":                         ["项目状态"],
    "进场时间":                         ["进场时间"],
    "撤场时间":                         ["撤场时间"],
    "累计回收现金收入（不含税）":       ["累计回收现金收入（不含税）"],
    "累计回收现金收入（含税）":         ["累计回收现金收入（含税）"],
    "考核净利润\n未含管理费":           ["考核净利润\n未含管理费", "考核净利润未含管理费"],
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

    对于 TAKE_LAST_COLS 中的列（项目状态/进场时间/撤场时间），
    从右往左搜索取最后一列；其余列从左往右按常规逻辑匹配。

    返回: dict {模板列名: 底表列索引(0-based)}
    """
    raw_headers = [str(h or "") for h in src_headers]
    clean_headers = [clean_name(h) for h in src_headers]

    mapping = {}

    for tmpl_col in TEMPLATE_COLS:
        keywords = COL_KEYWORDS.get(tmpl_col, [])
        if not keywords:
            continue

        tmpl_raw = tmpl_col.replace("\n", "").replace("\r", "").strip()
        tmpl_clean = clean_name(tmpl_col)
        found = None
        search_reverse = tmpl_col in TAKE_LAST_COLS

        # --- 确定搜索顺序 ---
        if search_reverse:
            idx_range = range(len(raw_headers) - 1, -1, -1)  # 从右往左
        else:
            idx_range = range(len(raw_headers))               # 从左往右

        # --- 第1级：原始值精确匹配（先去换行首尾空格） ---
        if found is None:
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
    # "立项编码" 不能匹配 "属地化匹配立项编码"
    if tmpl_col == "立项编码" and "属地化" in src_clean:
        return True
    # "考核项目" 不能匹配 "考核项目--套表" 等变体
    # (精确匹配已优先处理，如果走到包含匹配，基本不算误匹配)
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
    total = len(TEMPLATE_COLS)
    print(f"  列映射: {len(col_map)}/{total} 已匹配")

    unmapped = [c for c in TEMPLATE_COLS if c not in col_map]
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
    out_row = 2
    skipped = 0

    for src_row in range(data_start, src_ws.max_row + 1):
        # 跳过空行：第1列（序号）和第2列（区域）都为空
        first_val = src_ws.cell(row=src_row, column=1).value
        second_val = src_ws.cell(row=src_row, column=2).value
        if first_val is None and second_val is None:
            skipped += 1
            continue

        for out_col, tmpl_col in enumerate(TEMPLATE_COLS, 1):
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
        ("当年半收付收支明细表.xlsx", "当年半收付明细表.xlsx"),
        ("去年半收付收支明细表.xlsx", "去年半收付明细表.xlsx"),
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
            import traceback
            traceback.print_exc()

    print("全部转换完成。")


if __name__ == "__main__":
    main()
