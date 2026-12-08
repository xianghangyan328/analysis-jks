# -*- coding: utf-8 -*-
"""
按项目状态分组的利润分析计算脚本

功能：
  读取 profit_project_status_rules.xlsx 模板，解析黄色底色单元格中的计算规则，
  从对应的数据源文件中筛选数据并汇总，写入模板的数值区域。

模板结构：
  - A 列=业态，B 列=项目状态，C 列=时间公式（如"进场日期>=2024-12-31"）
  - 合计行无项目状态筛选条件
  - 黄色单元格 = 需要从数据源读取的计算规则（筛选条件含项目状态、区域等）

数据源文件：
  - 当年/去年S经营收支表.xlsx（权责收支明细表 sheet）
  - 当年/去年半收付明细表.xlsx（半收付收支明细表 sheet）
  - 今年/去年欠费明细.xlsx（data 目录）

特殊处理：
  - "项目状态"、"进场时间"、"撤场时间"、"考核属性" 可能有多列，取最后出现的列
  - 欠费明细的"调整后的业权属性"筛选逻辑
"""

import os
import re
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.filters import FilterColumn, Filters
from copy import copy
from datetime import datetime

# ── 路径配置 ──
BASE_DIR = r"D:\sandbox\analysis\profit\test"
DATA_DIR = r"D:\sandbox\analysis\profit\data"
TEMPLATE_PATH = os.path.join(BASE_DIR, "rules", "profit_project_status_rules.xlsx")
OUTPUT_PATH = os.path.join(BASE_DIR, "据项目状态分析表.xlsx")

# ── 数据源文件映射 ──
SOURCE_FILE_PATHS = {
    "去年S经营收支表":       os.path.join(BASE_DIR, "去年S经营收支表.xlsx"),
    "当年S经营收支表":       os.path.join(BASE_DIR, "当年S经营收支表.xlsx"),
    "去年半收付明细表":       os.path.join(BASE_DIR, "去年半收付明细表.xlsx"),
    "当年半收付明细表":       os.path.join(BASE_DIR, "当年半收付明细表.xlsx"),
    "去年欠费明细":           os.path.join(DATA_DIR, "去年欠费明细.xlsx"),
    "今年欠费明细":           os.path.join(DATA_DIR, "今年欠费明细.xlsx"),
    "前年欠费明细":           os.path.join(DATA_DIR, "前年欠费明细.xlsx"),
}

# ── 各数据源文件的 sheet 名称 ──
SOURCE_SHEET_NAMES = {
    "去年S经营收支表":       "权责收支明细表",
    "当年S经营收支表":       "权责收支明细表",
    "去年半收付明细表":       "半收付收支明细表",
    "当年半收付明细表":       "半收付收支明细表",
    "去年欠费明细":           None,  # 需要自动发现
    "今年欠费明细":           None,  # 需要自动发现
    "前年欠费明细":           None,  # 需要自动发现
}

# ── 白底公式列保留区（不参与 Python 求值，保留 Excel 公式由 Excel 自动计算）──
# AD(30)及以后为新增的自动计算列：AD 去年半收付净利润(调整账期后)、
# AE 当年半收付净利润(调整账期后)、AF/AG 成本汇总、AH 成本同比数
KEEP_FORMULA_COL_START = 30

# ── 「前年欠费明细」业权属性筛选口径 ──
# 该文件 sheet 名为「24年单一业权未达账期」，数据源会随月份更新，须以实际文件为准。
# 当前版本「业权属性」列(M列)已含明确"单一业权"标记(269 行)，另有"多业权"(10)、
# "金匠"(1)、"安保"(12)、空(1)。模板 AC 列规则文本为"业权属性筛选：单一业权"，
# 故默认严格按"单一业权"筛选。
#   "strict"  — 严格按规则文本筛选"单一业权"（默认，与模板 AC 列规则一致）
#   "exclude" — 数据无"单一业权"标记时备用：仅排除明确标记为「多业权」的行
#   "ignore"  — 忽略业权属性筛选，整表计入（仅当确认整表均为单一业权口径时使用）
QIANNIAN_OWNERSHIP_MODE = "strict"
QIANNIAN_OWNERSHIP_EXCLUDE = {"多业权"}

# ── 需要取最后一列的列名（在底表中可能重复出现） ──
TAKE_LAST_COLS = {"项目状态", "进场时间", "撤场时间", "考核属性"}


# ============================================================
#  工具函数
# ============================================================

def clean_name(name):
    """清洗列名：去换行、去首尾空格、去括号内注释"""
    if name is None:
        return ""
    s = str(name).replace("\n", "").replace("\r", "").strip()
    s = re.sub(r"[（(][^)）]*[)）]", "", s).strip()
    return s


def is_yellow(cell):
    """判断单元格是否为黄色底色"""
    fill = cell.fill
    if fill and fill.fgColor:
        rgb = str(fill.fgColor.rgb) if fill.fgColor.rgb else ""
        return "FFFF00" in rgb or "FFC000" in rgb or "FFCC00" in rgb
    return False


def find_header_row(ws):
    """在前 20 行中定位表头行"""
    for r in range(1, min(ws.max_row + 1, 20)):
        vals = [str(ws.cell(row=r, column=c).value or "")
                for c in range(1, min(ws.max_column + 1, 5))]
        if "序号" in vals or "区域" in vals:
            return r
    return None


def find_column_index(ws, header_row, col_name):
    """
    在 sheet 中查找匹配 col_name 的列索引（1-based）。
    如果匹配到多列，取最后一列的索引。
    """
    raw_headers = [str(ws.cell(row=header_row, column=c).value or "")
                   for c in range(1, ws.max_column + 1)]
    clean_headers = [clean_name(h) for h in raw_headers]

    target_clean = clean_name(col_name)
    target_raw = col_name.replace("\n", "").replace("\r", "").strip()

    # 对于 TAKE_LAST_COLS 中的列，从右往左搜索
    reverse = col_name in TAKE_LAST_COLS

    def _match_indices(order_reverse):
        """按指定方向返回匹配的列索引列表"""
        indexes = range(len(raw_headers) - 1, -1, -1) if order_reverse else range(len(raw_headers))
        results = []
        for idx in indexes:
            rn = raw_headers[idx].replace("\n", "").replace("\r", "").strip()
            if rn == target_raw:
                results.append((idx + 1, 1))  # (col_1based, priority)
                continue
            if clean_headers[idx] == target_clean:
                results.append((idx + 1, 2))
                continue
            if target_clean and target_clean in clean_headers[idx]:
                if col_name == "考核属性" and "调整后" in clean_headers[idx]:
                    continue
                results.append((idx + 1, 3))
        return results

    if reverse:
        # 反向优先匹配，但若反向匹配列的填充率远低于正向匹配列，则回退
        matches_rev = _match_indices(order_reverse=True)
        if matches_rev:
            col_idx_rev = matches_rev[0][0]
            # 同样检查正向是否有同名列
            matches_fwd = _match_indices(order_reverse=False)
            if matches_fwd:
                fwd_col = matches_fwd[0][0]
                if fwd_col != col_idx_rev:
                    # 计算两列在数据行中的非空填充率
                    def _col_fill_rate(col):
                        non_empty = 0
                        total = 0
                        for r in range(header_row + 1, ws.max_row + 1):
                            a = ws.cell(row=r, column=1).value
                            b = ws.cell(row=r, column=2).value
                            if a is None and b is None:
                                continue
                            total += 1
                            v = ws.cell(row=r, column=col).value
                            if v is not None and str(v).strip() != "":
                                non_empty += 1
                        return non_empty / max(total, 1)
                    rev_rate = _col_fill_rate(col_idx_rev)
                    fwd_rate = _col_fill_rate(fwd_col)
                    # 正向列填充率更高且差距明显（>2x），则回退到正向
                    if fwd_rate > rev_rate * 2 and fwd_rate > 0.5:
                        return fwd_col
            return col_idx_rev
        return None
    else:
        # 正向匹配
        for idx in range(len(raw_headers)):
            rn = raw_headers[idx].replace("\n", "").replace("\r", "").strip()
            if rn == target_raw:
                return idx + 1
        for idx in range(len(raw_headers)):
            if clean_headers[idx] == target_clean:
                return idx + 1
        for idx in range(len(raw_headers)):
            if target_clean and target_clean in clean_headers[idx]:
                if col_name == "考核属性" and "调整后" in clean_headers[idx]:
                    continue
                return idx + 1
        return None


def load_data_frame(file_key):
    """
    加载数据源文件，返回 (ws, header_row, col_map) 元组。
    col_map: {列名: 列号(1-based)}
    """
    fp = SOURCE_FILE_PATHS.get(file_key)
    if not fp or not os.path.exists(fp):
        raise FileNotFoundError(f"数据源文件不存在: {file_key} → {fp}")

    wb = openpyxl.load_workbook(fp, data_only=True)

    # 确定 sheet
    sheet_name = SOURCE_SHEET_NAMES.get(file_key)
    if sheet_name is None:
        # 自动发现：取第一个 sheet
        sheet_name = wb.sheetnames[0]
    if sheet_name not in wb.sheetnames:
        # fallback: 模糊匹配
        for sn in wb.sheetnames:
            if sheet_name[:4] in sn or sn[:4] in sheet_name:
                sheet_name = sn
                break
        if sheet_name not in wb.sheetnames:
            wb.close()
            raise ValueError(f"Sheet '{sheet_name}' not found in {file_key}")

    ws = wb[sheet_name]
    header_row = find_header_row(ws)
    if header_row is None:
        wb.close()
        raise RuntimeError(f"未找到表头行: {file_key} / {sheet_name}")

    # 建立常用列映射（取最后出现）
    col_map = {}
    for col_name in ["区域", "考核属性", "项目状态", "进场时间", "撤场时间", "业权属性"]:
        ci = find_column_index(ws, header_row, col_name)
        if ci:
            col_map[col_name] = ci

    return wb, ws, header_row, col_map


# ============================================================
#  规则解析
# ============================================================

def parse_yellow_rule(cell_text):
    """
    解析黄色单元格中的计算规则。

    格式示例:
      excel：去年S经营收支表.xlsx；
      考核属性筛选：住宅服务；
      区域筛选：重庆；
      项目状态筛选：已撤场；
      值取G列汇总

    特殊格式（欠费明细）:
      excel：去年欠费明细.xlsx；
      调整后的业权属性筛选：单一业权；
      考核属性筛选：政企服务；
      区域筛选：重庆；
      项目状态筛选：已撤场；
      值取M列汇总

    返回: dict 或 None
    """
    text = str(cell_text).replace('\n', '；').replace('\r', '')
    if 'excel' not in text and '值取' not in text:
        return None

    result = {}

    # 提取文件名
    m = re.search(r'excel[：:]\s*([^；;]+)', text)
    if m:
        fname = m.group(1).strip().replace('.xlsx', '').replace('.xls', '')
        result['source'] = fname

    # 提取各筛选条件
    # NOTE: 长键「调整后的业权属性筛选」排在前面先生效；短键「业权属性筛选」
    # 只用于兜底解析新增 AC 列（该列规则写的是"业权属性筛选：单一业权"），
    # 且不允许覆盖长键已解析出的结果，避免误改既有 AA/AB 列的口径。
    conditions_map = {
        '调整后的业权属性筛选': 'adj_ownership',
        '业权属性筛选': 'adj_ownership',
        '考核属性筛选': 'assess_attr',
        '区域筛选': 'region',
        '项目状态筛选': 'project_status',
    }

    for key, field in conditions_map.items():
        m = re.search(rf'{key}[：:]\s*([^；;]+)', text)
        if not m:
            continue
        if field == 'adj_ownership' and 'adj_ownership' in result:
            continue
        result[field] = m.group(1).strip()

    # 提取取值列
    m = re.search(r'值取\s*([A-Za-z]+)\s*列', text)
    if m:
        result['value_col'] = m.group(1).upper()

    return result if result.get('source') else None


def parse_section_header(text):
    """
    解析项目状态分组标题，提取筛选条件。

    示例:
      "项目状态：已撤场" → {"项目状态": "已撤场"}
      "已进场，进场时间为2024年12月31日以前（存量在管）"
          → {"项目状态": "已进场", "进场时间": ("<=", "2024-12-31")}
      "已进场，进场时间为2026年1月1日进场至今 在管项目"
          → {"项目状态": "已进场", "进场时间": (">=", "2026-01-01")}
      "项目状态：待撤场项目" → {"项目状态": "待撤场"}

    返回: dict
    """
    text = str(text).strip()
    filters = {}

    # 项目状态筛选
    if "已撤场" in text:
        filters["项目状态"] = "已撤场"
    elif "待撤场" in text:
        filters["项目状态"] = "待撤场"
    elif "已进场" in text:
        filters["项目状态"] = "已进场"

    # 进场时间筛选
    # "2024年12月31日以前"
    m = re.search(r'(\d{4})年(\d{1,2})月(\d{1,2})日以前', text)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        filters["进场时间"] = ("<=", f"{y:04d}-{mo:02d}-{d:02d}")

    # "2026年1月1日进场至今" 或 "2025年1月1日进场至今"
    m = re.search(r'(\d{4})年(\d{1,2})月(\d{1,2})日进场至今', text)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        filters["进场时间"] = (">=", f"{y:04d}-{mo:02d}-{d:02d}")

    # 区间："2025年1月1日至2025年12月31日"
    m = re.search(r'(\d{4})年(\d{1,2})月(\d{1,2})日至(\d{4})年(\d{1,2})月(\d{1,2})日', text)
    if m:
        y1, mo1, d1 = int(m.group(1)), int(m.group(2)), int(m.group(3))
        y2, mo2, d2 = int(m.group(4)), int(m.group(5)), int(m.group(6))
        filters["进场时间"] = [
            (">=", f"{y1:04d}-{mo1:02d}-{d1:02d}"),
            ("<=", f"{y2:04d}-{mo2:02d}-{d2:02d}"),
        ]

    return filters


def apply_date_filter(value, op, threshold):
    """对日期值应用比较运算。value 可能是 datetime/date/str。"""
    if value is None:
        return False
    if isinstance(value, datetime):
        dt = value
    elif isinstance(value, str):
        try:
            dt = datetime.strptime(value[:10], "%Y-%m-%d")
        except ValueError:
            return False
    else:
        return False

    th = datetime.strptime(threshold, "%Y-%m-%d")
    if op == "<=":
        return dt <= th
    elif op == ">=":
        return dt >= th
    return False


def apply_date_filters(value, dt_filters):
    """
    对日期值应用一个或多个比较条件（AND 关系）。

    dt_filters 可以是：
      - 单个 tuple: (op, threshold)，如 ("<=", "2024-12-31")
      - list of tuple: [(op1, th1), (op2, th2), ...]，区间条件，
        如 [(">=", "2025-1-1"), ("<=", "2025-12-31")]
    所有条件均满足才返回 True。
    """
    if dt_filters is None:
        return True
    if isinstance(dt_filters, tuple):
        dt_filters = [dt_filters]
    if not isinstance(dt_filters, (list, tuple)) or len(dt_filters) == 0:
        return True
    for op, threshold in dt_filters:
        if not apply_date_filter(value, op, threshold):
            return False
    return True


# ============================================================
#  数据查询
# ============================================================

def query_sum(data_cache, file_key, filters, value_col_letter, return_details=False):
    """
    从数据源中筛选数据并返回指定列的总和。

    Args:
        data_cache: 已加载的数据源缓存 dict
        file_key: 数据源标识
        filters: 筛选条件 dict
        value_col_letter: 取值列字母
        return_details: 是否返回明细数据行

    Returns:
        float 或 (float, list) — return_details=True 时返回 (total, detail_rows)
        detail_rows: list of dict, 每条记录包含来源行各列的值
    """
    wb, ws, header_row, col_map = data_cache[file_key]

    # 取值列号
    value_col = column_index_from_string(value_col_letter)

    # 筛选列的列号
    filter_cols = {}
    for fname in ["区域", "考核属性", "项目状态", "进场时间", "撤场时间", "业权属性"]:
        if fname in col_map:
            filter_cols[fname] = col_map[fname]

    # 构建表头映射（用于明细数据输出）
    header_map = {}
    for c in range(1, ws.max_column + 1):
        raw = ws.cell(row=header_row, column=c).value
        if raw:
            header_map[c] = clean_name(str(raw))

    total = 0.0
    matched = 0
    detail_rows = []

    for r in range(header_row + 1, ws.max_row + 1):
        # 跳过空行
        first_val = ws.cell(row=r, column=1).value
        second_val = ws.cell(row=r, column=2).value
        if first_val is None and second_val is None:
            continue

        match = True

        # 区域筛选
        if "region" in filters and filters["region"]:
            col = filter_cols.get("区域")
            if col:
                val = str(ws.cell(row=r, column=col).value or "").strip()
                if val != filters["region"]:
                    match = False

        # 考核属性筛选
        if match and "assess_attr" in filters and filters["assess_attr"]:
            col = filter_cols.get("考核属性")
            if col:
                val = str(ws.cell(row=r, column=col).value or "").strip()
                if val != filters["assess_attr"]:
                    match = False

        # 项目状态筛选
        if match and "project_status" in filters and filters["project_status"]:
            col = filter_cols.get("项目状态")
            if col:
                val = str(ws.cell(row=r, column=col).value or "").strip()
                if val != filters["project_status"]:
                    match = False

        # 进场时间筛选（日期比较，支持单条件或区间多条件）
        if match and "进场时间" in filters:
            dt_filter = filters["进场时间"]  # tuple 或 list of tuple
            col = filter_cols.get("进场时间")
            if col:
                val = ws.cell(row=r, column=col).value
                if not apply_date_filters(val, dt_filter):
                    match = False

        # 业权属性筛选（用于欠费明细的"调整后的业权属性"）
        if match and "adj_ownership" in filters and filters["adj_ownership"]:
            col = filter_cols.get("业权属性")
            if col:
                val = str(ws.cell(row=r, column=col).value or "").strip()
                if val != filters["adj_ownership"]:
                    match = False

        # 业权属性排除筛选（前年欠费明细：整表已是单一业权口径，仅剔除明确标记的行）
        if match and "adj_ownership_exclude" in filters and filters["adj_ownership_exclude"]:
            col = filter_cols.get("业权属性")
            if col:
                val = str(ws.cell(row=r, column=col).value or "").strip()
                if val in filters["adj_ownership_exclude"]:
                    match = False

        if match:
            val = ws.cell(row=r, column=value_col).value
            val_num = None
            if val is not None:
                try:
                    val_num = float(val)
                    total += val_num
                except (ValueError, TypeError):
                    pass
            matched += 1

            # 记录明细行
            if return_details:
                row_data = {}
                for c in range(1, ws.max_column + 1):
                    cleaned_name = header_map.get(c, f"Col{c}")
                    cell_val = ws.cell(row=r, column=c).value
                    row_data[cleaned_name] = cell_val
                # 额外记录取值列的值
                row_data["_value_col_letter"] = value_col_letter
                row_data["_value_col_name"] = header_map.get(value_col, value_col_letter)
                row_data["_value"] = val_num
                detail_rows.append(row_data)

    if return_details:
        return total, detail_rows
    return total


# ============================================================
#  主计算逻辑
# ============================================================

def get_metric_header(ws, left_col, right_col):
    """从模板行 1-3 提取指标标题，用于下钻表分组标识"""
    # Row 1: 合并单元格大标题，如 "一、主营收入类"
    row1_val = ""
    for mr in ws.merged_cells.ranges:
        if mr.min_row == 1 and mr.max_row == 1 and mr.min_col <= left_col <= mr.max_col:
            row1_val = clean_name(str(ws.cell(row=1, column=mr.min_col).value or ""))
            break
    if not row1_val:
        row1_val = clean_name(str(ws.cell(row=1, column=left_col).value or ""))

    # Rows 2/3: 子标题（去年/今年等）
    row2 = clean_name(str(ws.cell(row=2, column=left_col).value or ""))
    row3 = clean_name(str(ws.cell(row=3, column=left_col).value or ""))

    parts = [p for p in [row1_val, row2, row3] if p and p != "None"]
    header = " | ".join(parts)
    return header if header else f"{get_column_letter(left_col)}+{get_column_letter(right_col)}"


def _build_comparison_table(left_meta, right_meta):
    """构建"去年 vs 今年"对比明细：按项目名称配对，只保留基础信息 + 对比数值。

    Args:
        left_meta:  去年单元格的 calc_cell_meta（含 detail_rows, _value 等）
        right_meta: 今年单元格的 calc_cell_meta

    Returns:
        list[dict]: keys = 项目名称, 区域, 考核属性, 项目状态,
                           去年值(万元), 今年值(万元), 差异
    """
    left_rows = left_meta.get("detail_rows", []) if left_meta else []
    right_rows = right_meta.get("detail_rows", []) if right_meta else []

    def _project_name(row):
        for kn in ["项目名称", "项目"]:
            v = row.get(kn)
            if v is not None and str(v).strip():
                return str(v).strip()
        return None

    # 按项目名称建索引
    left_by_name = {}
    for r in left_rows:
        nm = _project_name(r)
        if nm:
            left_by_name[nm] = r

    right_by_name = {}
    for r in right_rows:
        nm = _project_name(r)
        if nm:
            right_by_name[nm] = r

    all_names = sorted(set(list(left_by_name.keys()) + list(right_by_name.keys())))

    result = []
    for name in all_names:
        lr = left_by_name.get(name, {})
        rr = right_by_name.get(name, {})
        combined = lr if lr else rr  # 基础信息从有数据的那侧取

        l_val = lr.get("_value")
        r_val = rr.get("_value")
        diff = round((r_val or 0) - (l_val or 0), 2) if (l_val is not None or r_val is not None) else None

        result.append({
            "项目名称": name,
            "区域": combined.get("区域", ""),
            "考核属性": combined.get("考核属性", ""),
            "项目状态": combined.get("项目状态", ""),
            "去年值(万元)": l_val if l_val is not None else "-",
            "今年值(万元)": r_val if r_val is not None else "-",
            "差异": diff if diff is not None else "-",
        })

    return result


def main():
    print("=" * 60)
    print("利润项目状态分析计算 (v2)")
    print("=" * 60)
    print(f"前年欠费明细业权属性口径: {QIANNIAN_OWNERSHIP_MODE}"
          f"（ignore=整表视为单一业权 / exclude=排除多业权 / strict=严格按规则文本）")

    # ── 1. 读取模板 ──
    print(f"\n[1/8] 读取模板: {os.path.basename(TEMPLATE_PATH)}")
    tpl_wb = openpyxl.load_workbook(TEMPLATE_PATH)
    tpl_ws = tpl_wb.active

    # ── 1a. 预加载所有数据源 ──
    print(f"\n[2/8] 预加载数据源...")
    data_cache = {}
    for file_key, fp in SOURCE_FILE_PATHS.items():
        if not os.path.exists(fp):
            print(f"  [WARN] 文件不存在: {file_key} ({fp})")
            continue
        try:
            data = load_data_frame(file_key)
            data_cache[file_key] = data
            print(f"  [OK] {file_key} (header_row={data[2]})")
        except Exception as e:
            print(f"  [FAIL] {file_key}: {e}")

    # ── 2. 遍历模板，找出所有黄色单元格并执行计算 ──
    print(f"\n[3/8] 执行计算...")
    section_filters = {}  # 当前节的筛选条件
    calc_count = 0
    formula_count = 0
    calc_cell_meta = {}  # (row, col) → {source_file, merged_filters, value_col, detail_rows, total}

    for r in range(1, tpl_ws.max_row + 1):
        # B列=项目状态, C列=时间公式（合计行除外，不设筛选条件）
        b_val = str(tpl_ws.cell(row=r, column=2).value or "").strip()
        c_val = str(tpl_ws.cell(row=r, column=3).value or "").strip()

        if "合计" in b_val:
            section_filters = {}  # 合计行：清空所有 section 级筛选
        else:
            # 只更新，不重置 — 保护前一行已设置的 section_filters
            # 从 B 列解析项目状态
            if "已撤场" in b_val:
                section_filters["项目状态"] = "已撤场"
            elif "待撤场" in b_val:
                section_filters["项目状态"] = "待撤场"
            elif "已进场" in b_val:
                section_filters["项目状态"] = "已进场"
            # 从 C 列解析时间筛选
            # 支持单个条件（"进场时间>=2025-1-1"）或区间条件（"进场时间>=2025-1-1且进场时间<=2025-12-31"）
            if c_val:
                conds = re.findall(r'([><]=)\s*(\d{4}-\d{1,2}-\d{1,2})', c_val)
                if conds:
                    if len(conds) == 1:
                        section_filters["进场时间"] = (conds[0][0], conds[0][1])
                    else:
                        section_filters["进场时间"] = [(op, d) for op, d in conds]

        # 遍历当前行的所有列
        for c in range(1, tpl_ws.max_column + 1):
            cell = tpl_ws.cell(row=r, column=c)
            val = cell.value

            if not is_yellow(cell):
                continue
            if val is None:
                continue

            rule = parse_yellow_rule(str(val))
            if rule is None:
                print(f"  [WARN] 无法解析规则: {cell.coordinate}")
                continue

            # 合并 section 筛选条件与规则筛选条件
            # NOTE: section_filters 用中文键名（"项目状态"/"进场时间"），
            # 必须先翻译为英文键名，query_sum() 和底表筛选才能正确读取
            merged_filters = {}
            section_key_map = {"项目状态": "project_status", "进场时间": "进场时间"}
            for cn, en in section_key_map.items():
                if cn in section_filters:
                    merged_filters[en] = section_filters[cn]
            for k in ["assess_attr", "region", "project_status", "adj_ownership"]:
                if k in rule:
                    merged_filters[k] = rule[k]

            source_file = rule.get("source", "")
            value_col = rule.get("value_col", "")

            # 查找实际数据源文件名
            matched_key = None
            for fk in SOURCE_FILE_PATHS:
                if fk == source_file:
                    matched_key = fk
                    break
                # 也尝试模糊匹配（去掉"去年/今年"前缀等）
                if source_file in fk or fk in source_file:
                    matched_key = fk
                    break

            if matched_key is None or matched_key not in data_cache:
                print(f"  [SKIP] {cell.coordinate}: 数据源不可用: {source_file}")
                continue

            # 「前年欠费明细」业权属性口径特殊处理：
            # strict 时保留规则中的"单一业权"条件直接筛选；
            # ignore/exclude 仅在数据源缺少"单一业权"标记时按备用口径调整
            if matched_key == "前年欠费明细" and QIANNIAN_OWNERSHIP_MODE != "strict":
                merged_filters.pop("adj_ownership", None)
                if QIANNIAN_OWNERSHIP_MODE == "exclude":
                    merged_filters["adj_ownership_exclude"] = QIANNIAN_OWNERSHIP_EXCLUDE

            try:
                result, detail_rows = query_sum(
                    data_cache, matched_key, merged_filters, value_col,
                    return_details=True
                )
                # 转换为万元，保留两位小数
                result = round(result / 10000, 2)
                tpl_ws.cell(row=r, column=c).value = result

                # 记录元信息：明细数据也转换为万元
                detail_rows_wan = []
                for d in detail_rows:
                    dd = dict(d)
                    if dd.get("_value") is not None:
                        dd["_value"] = round(dd["_value"] / 10000, 2)
                    detail_rows_wan.append(dd)

                calc_cell_meta[(r, c)] = {
                    "source_file": source_file,
                    "matched_key": matched_key,
                    "merged_filters": merged_filters,
                    "value_col": value_col,
                    "detail_rows": detail_rows_wan,
                    "total_wan": result,
                }
                calc_count += 1
            except Exception as e:
                print(f"  [ERR] {cell.coordinate} ({source_file}): {e}")
                continue

    # ── 3. 计算公式列 ──
    print(f"\n[4/8] 计算公式列...")
    print(f"  (AD 列及以后的白底自动计算列保留 Excel 公式，交由 Excel 计算)")
    keep_formula_count = 0
    # 公式模式（在原始模板中以 = 开头）
    for r in range(1, tpl_ws.max_row + 1):
        for c in range(1, tpl_ws.max_column + 1):
            cell = tpl_ws.cell(row=r, column=c)
            if is_yellow(cell):
                continue
            # 新增的白底自动计算列（AD 及以后）：保留公式，不做 Python 求值
            if c >= KEEP_FORMULA_COL_START:
                if isinstance(cell.value, str) and cell.value.startswith('='):
                    keep_formula_count += 1
                continue
            val = cell.value
            if val is None:
                continue
            val_str = str(val)
            if not val_str.startswith('='):
                continue
            # 去掉 = 号后得到 Excel 公式引用，如 "E8+G8"
            formula_expr = val_str[1:]

            # 解析公式并计算结果
            try:
                # 将 Excel 列字母+行号引用替换为实际值
                def replace_ref(m):
                    col_letter = m.group(1)
                    ref_row = int(m.group(2))
                    col_idx = column_index_from_string(col_letter)
                    ref_val = tpl_ws.cell(row=ref_row, column=col_idx).value
                    if ref_val is None:
                        ref_val = 0
                    return str(float(ref_val))

                expr_with_values = re.sub(r'([A-Za-z]+)(\d+)', replace_ref, formula_expr)
                result = eval(expr_with_values)
                # 万元格式，保留两位小数
                result = round(result, 2)
                tpl_ws.cell(row=r, column=c).value = result
                formula_count += 1
            except Exception as e:
                # 如果公式引用了还没计算的值，跳过
                pass

    # ── 4. 设置数字格式并保存 ──
    print(f"\n[5/8] 设置万元数字格式...")
    number_format_applied = 0
    for r in range(1, tpl_ws.max_row + 1):
        for c in range(1, tpl_ws.max_column + 1):
            cell = tpl_ws.cell(row=r, column=c)
            val = cell.value
            if val is None:
                continue
            if isinstance(val, (int, float)):
                if is_yellow(cell) or (isinstance(val, float)):
                    cell.number_format = '#,##0.00'
                    number_format_applied += 1
    print(f"  已设置 {number_format_applied} 个单元格格式")

    # 清除所有黄色单元格的背景色
    no_fill = PatternFill(fill_type=None)
    clear_count = 0
    for r in range(1, tpl_ws.max_row + 1):
        for c in range(1, tpl_ws.max_column + 1):
            cell = tpl_ws.cell(row=r, column=c)
            if is_yellow(cell):
                cell.fill = no_fill
                clear_count += 1
    print(f"  已清除 {clear_count} 个黄色单元格背景")

    # ── 5. 条件格式：根据 Row 1 规则对去年/今年列对标红 ──
    print(f"\n[6/8] 应用条件格式（标红）...")
    red_font = Font(color="FF0000", bold=True)

    # 解析 Row 1 合并单元格，确定每对列的类型
    pair_rules = []  # [(left_col, right_col, rule_type)]
    for mr in tpl_ws.merged_cells.ranges:
        if mr.min_row == 1 and mr.max_row == 1 and mr.min_col != mr.max_col:
            val = str(tpl_ws.cell(row=1, column=mr.min_col).value or "")
            if "收入类" in val:
                pair_rules.append((mr.min_col, mr.max_col, "收入"))
            elif "成本类" in val:
                pair_rules.append((mr.min_col, mr.max_col, "成本"))

    # 数据从第 4 行开始（1=规则, 2-3=表头）
    red_count = 0
    red_cells = []  # 记录标红的单元格坐标
    red_pair_info = {}  # (row, left_col) → (right_col, rule_type) 用于下钻
    for r in range(4, tpl_ws.max_row + 1):
        for left_col, right_col, rule_type in pair_rules:
            left_val = tpl_ws.cell(row=r, column=left_col).value
            right_val = tpl_ws.cell(row=r, column=right_col).value
            if left_val is None or right_val is None:
                continue
            if not isinstance(left_val, (int, float)) or not isinstance(right_val, (int, float)):
                continue

            trigger = False
            if rule_type == "收入" and right_val < left_val:
                trigger = True
            elif rule_type == "成本" and right_val > left_val:
                trigger = True

            if trigger:
                tpl_ws.cell(row=r, column=left_col).font = red_font
                tpl_ws.cell(row=r, column=right_col).font = red_font
                red_cells.append((r, left_col))
                red_cells.append((r, right_col))
                red_pair_info[(r, left_col)] = (right_col, rule_type)
                red_count += 1

    print(f"  已标红 {red_count} 个单元格（{len(pair_rules)} 组列对 × 触发行）")

    # ── 6. 按红格子筛选条件生成独立底表副本 ──
    print(f"\n[7/8] 按筛选条件复制底表副本...")
    detail_sheet_map = {}       # (row, col) → 专属底表 sheet_name
    filtered_sheet_map = {}     # (matched_key, filter_tuple) → sheet_name（去重复用）

    # 筛选字段 → 底表列名映射
    field_to_col = {
        "region": "区域",
        "assess_attr": "考核属性",
        "project_status": "项目状态",
        "adj_ownership": "业权属性",
    }

    sheet_value_cols = {}  # combo_key → set of value_col letters（用于在底表高亮求和列）

    for (r, c) in red_cells:
        meta = calc_cell_meta.get((r, c))
        if not meta:
            continue
        mk = meta.get("matched_key")
        if not mk or mk not in data_cache:
            continue

        filters = meta.get("merged_filters", {})
        # 构建筛选特征元组（含进场时间 & 取值列，确保一个下钻一张底表）
        filter_parts = []
        for fk in ["region", "assess_attr", "project_status", "adj_ownership"]:
            filter_parts.append(filters.get(fk, ""))
        # 进场时间是 tuple 类型 (op, threshold)，转为字符串纳入 key
        dt = filters.get("进场时间")
        filter_parts.append(str(dt) if dt else "")
        vc = meta.get("value_col", "")
        filter_parts.append(vc)
        ft = tuple(filter_parts)

        combo_key = (mk, ft)

        # 记录此 combo_key 对应的求和列（每个 combo_key 唯一对应一个 value_col）
        if vc:
            sheet_value_cols.setdefault(combo_key, set()).add(vc)

        if combo_key not in filtered_sheet_map:
            # ── 首次出现此组合 → 创建独立底表副本 ──
            _wb, _ws, _header_row, _col_map = data_cache[mk]

            # 生成安全的 sheet 名（含筛选信息）
            active_filters = []
            for fk, cn in field_to_col.items():
                fv = filters.get(fk)
                if fv:
                    active_filters.append(str(fv)[:4])
            filter_suffix = "_".join(active_filters) if active_filters else "全部"
            raw = f"底表_{mk}_{filter_suffix}"
            safe_name = re.sub(r'[\\/*?:\[\]]', '', raw)[:31]
            existing_names = [s.title for s in tpl_wb.worksheets]
            base_n = safe_name
            n_ctr = 1
            while safe_name in existing_names:
                safe_name = f"{base_n[:28]}_{n_ctr}"
                n_ctr += 1

            bs = tpl_wb.create_sheet(title=safe_name)
            max_r = _ws.max_row or 1
            max_c = _ws.max_column or 1

            # 逐行逐列复制底表数据
            for mr in range(1, max_r + 1):
                for mc in range(1, max_c + 1):
                    src = _ws.cell(row=mr, column=mc)
                    dst = bs.cell(row=mr, column=mc)
                    dst.value = src.value
                    if src.number_format and src.number_format != 'General':
                        dst.number_format = src.number_format

            # 列宽（粗略继承源表宽度）
            for mc in range(1, max_c + 1):
                cl = get_column_letter(mc)
                dim = _ws.column_dimensions.get(cl)
                if dim and dim.width:
                    bs.column_dimensions[cl].width = dim.width

            # 自动筛选范围 + 表头冻结
            if max_c >= 1 and _header_row:
                bs.auto_filter.ref = f"A{_header_row}:{get_column_letter(max_c)}{max_r}"
                bs.freeze_panes = f"A{_header_row + 1}"

            # ── 预应用本副本专属的筛选条件 ──
            # filter_rules: {col_index: expected_value(str)} for equality match
            # date_filter: (op, threshold) tuple for "进场时间" date comparison
            filter_rules = {}  # col_index → expected_value (str)
            date_filter = None  # (op, threshold) for 进场时间, or None
            date_filter_col = None  # col index for 进场时间
            fc_count = 0
            for fk, col_name in field_to_col.items():
                fv = filters.get(fk)
                if not fv:
                    continue
                abs_col = _col_map.get(col_name)
                if abs_col is None:
                    continue
                filter_rules[abs_col] = str(fv)  # 用于行隐藏
                # colId: A=0, B=1, ... （0-based，相对于 auto_filter.ref 起始列）
                col_id = abs_col - 1
                try:
                    fc = FilterColumn(colId=col_id)
                    fc.filters = Filters(filter=[str(fv)])
                    bs.auto_filter.filterColumn.append(fc)
                    fc_count += 1
                except Exception as e:
                    print(f"  [WARN] {safe_name} 筛选 {col_name}={fv} 失败: {e}")

            # 处理进场时间日期筛选（不在 field_to_col 中，单独处理）
            # entry_filter 可以是 tuple(单条件) 或 list of tuple(区间条件)
            entry_filter = filters.get("进场时间")
            if entry_filter and isinstance(entry_filter, (tuple, list)) and len(entry_filter) >= 1:
                dt_col = _col_map.get("进场时间")
                if dt_col:
                    date_filter = entry_filter
                    date_filter_col = dt_col

            # ── 物理隐藏不匹配的行（弥补 Excel 不自动执行 filterColumn 的问题）──
            hidden_count = 0
            if (filter_rules or date_filter) and _header_row:
                for data_r in range(_header_row + 1, max_r + 1):
                    match = True
                    # 等值筛选
                    for col_idx, expect_val in filter_rules.items():
                        cell_val = str(bs.cell(row=data_r, column=col_idx).value or "").strip()
                        if cell_val != expect_val:
                            match = False
                            break
                    # 日期筛选（支持单条件或区间多条件）
                    if match and date_filter:
                        cell_val = bs.cell(row=data_r, column=date_filter_col).value
                        if not apply_date_filters(cell_val, date_filter):
                            match = False
                    if not match:
                        bs.row_dimensions[data_r].hidden = True
                        hidden_count += 1
                if hidden_count > 0:
                    print(f"    隐藏 {hidden_count} 行不匹配数据（共 {max_r - _header_row} 行）")

            filtered_sheet_map[combo_key] = safe_name
            print(f"  [OK] {safe_name}：{max_r} 行 × {max_c} 列，筛选 {fc_count} 列")

        detail_sheet_map[(r, c)] = filtered_sheet_map[combo_key]

    print(f"  共生成 {len(filtered_sheet_map)} 张底表副本（覆盖 {len(red_cells)} 个红格子）")

    # ── 6b. 在底表副本中高亮求和列（黄色底色）──
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    hl_count = 0
    for combo_key, vc_set in sheet_value_cols.items():
        sheet_name = filtered_sheet_map.get(combo_key)
        if not sheet_name or not vc_set:
            continue
        bs = tpl_wb[sheet_name]
        max_row = bs.max_row or 1
        for vc_letter in vc_set:
            try:
                vc_idx = column_index_from_string(vc_letter)
            except Exception:
                continue
            for dr in range(1, max_row + 1):
                hcell = bs.cell(row=dr, column=vc_idx)
                hcell.fill = yellow_fill
            hl_count += 1
            print(f"  [HL] {sheet_name} 列 {vc_letter} 已标记黄色（求和列）")
    if hl_count > 0:
        print(f"  共高亮 {hl_count} 个求和列")

    # ── 7. 为标红单元格添加超链接（跳转到底表 Sheet） ──
    print(f"\n[8/8] 为标红单元格添加下钻超链接...")
    hyperlink_count = 0
    skipped_zero = 0
    for (r, c), sheet_name in detail_sheet_map.items():
        cell = tpl_ws.cell(row=r, column=c)
        # 值为 0 的单元格不需要下钻
        if cell.value is None or cell.value == 0:
            skipped_zero += 1
            continue
        # 取筛选条件用作提示
        meta = calc_cell_meta.get((r, c), {})
        filters = meta.get("merged_filters", {})
        tip_parts = [f"{k}={v}" for k, v in filters.items() if v]
        filter_tip = " | ".join(tip_parts) if tip_parts else "查看底表全部数据"
        hl = Hyperlink(ref=cell.coordinate, location=f"'{sheet_name}'!A1",
                       tooltip=f"→ {sheet_name}\n筛选：{filter_tip}")
        cell.hyperlink = hl
        cell.font = red_font
        hyperlink_count += 1

    print(f"  已添加 {hyperlink_count} 个下钻超链接（跳过 {skipped_zero} 个值为 0 的单元格）")

    tpl_wb.save(OUTPUT_PATH)
    tpl_wb.close()

    # 关闭所有数据源
    for wb, ws, hr, cm in data_cache.values():
        wb.close()

    # ── 输出后校验：检查底表 Sheet 中的 autoFilter 是否含有 filterColumn ──
    print(f"\n[校验] 检查底表筛选状态...")
    import zipfile
    with zipfile.ZipFile(OUTPUT_PATH, 'r') as zf:
        sheet_files = [s for s in zf.namelist() if s.startswith('xl/worksheets/')]
        for sf in sheet_files:
            with zf.open(sf) as f:
                xml_text = f.read().decode('utf-8')
            # 在每个 sheet XML 中查找 autoFilter 元素
            af_matches = re.findall(r'<autoFilter.*?</autoFilter>', xml_text, re.DOTALL)
            if not af_matches:
                # 也匹配自闭合的
                af_matches = re.findall(r'<autoFilter[^/>]*/>', xml_text)
            if af_matches:
                for af in af_matches:
                    ref_m = re.search(r'ref="([^"]*)"', af)
                    ref_str = ref_m.group(1) if ref_m else "?"
                    fc_count = af.count('<filterColumn')
                    # 提取筛选值
                    filter_vals = re.findall(r'filter val="([^"]*)"', af)
                    filter_info = ", ".join(filter_vals) if filter_vals else "无"
                    print(f"  {sf.split('/')[-1]}: ref={ref_str}, filterColumns={fc_count}, 筛选值=[{filter_info}]")
            # 不打印没有 autoFilter 的 sheet

    print(f"\n{'=' * 60}")
    print(f"完成! 数据计算: {calc_count} 个, 公式计算: {formula_count} 个")
    print(f"      保留 Excel 公式: {keep_formula_count} 个（AD 及以后白底自动计算列）")
    print(f"      前年欠费明细业权属性口径: {QIANNIAN_OWNERSHIP_MODE}")
    print(f"输出文件: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
