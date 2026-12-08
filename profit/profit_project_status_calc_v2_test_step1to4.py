# -*- coding: utf-8 -*-
"""
利润项目状态分析 —— 测试副本（仅保留第 1~4 步）

由 profit_project_status_calc_v2.py 精简而来，只用于功能测试：
  1. 读取模板 + 预加载数据源
  2. 解析黄色单元格规则并计算（不收集明细行，提速）
  3. 计算普通白底公式列（AD 列及以后保留 Excel 公式）
  4. 设置万元数字格式 + 清除黄色底 → 保存

已移除（正式版功能，测试无需）：
  - 第 5 步 同比标红
  - 第 6 步 为标红格生成独立底表副本 + 求和列高亮
  - 第 7 步 下钻超链接
  - 第 8 步 zip 后校验

输出文件与正式版分离，避免覆盖正式结果。
"""

import os
import re
import openpyxl
from openpyxl.utils import column_index_from_string
from openpyxl.styles import PatternFill
from datetime import datetime

# ── 路径配置 ──
BASE_DIR = r"D:\sandbox\analysis\profit\test"
DATA_DIR = r"D:\sandbox\analysis\profit\data"
TEMPLATE_PATH = os.path.join(BASE_DIR, "rules", "profit_project_status_rules.xlsx")
# 测试输出：独立文件名，避免覆盖正式版「据项目状态分析表.xlsx」
OUTPUT_PATH = os.path.join(BASE_DIR, "据项目状态分析表_测试_step1-4.xlsx")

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
KEEP_FORMULA_COL_START = 30

# ── 「前年欠费明细」业权属性筛选口径 ──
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

def query_sum(data_cache, file_key, filters, value_col_letter):
    """
    从数据源中筛选数据并返回指定列的总和。

    Args:
        data_cache: 已加载的数据源缓存 dict
        file_key: 数据源标识
        filters: 筛选条件 dict
        value_col_letter: 取值列字母

    Returns:
        float — 满足条件的行 value_col 求和（原始单位，非万元）
    """
    wb, ws, header_row, col_map = data_cache[file_key]

    # 取值列号
    value_col = column_index_from_string(value_col_letter)

    # 筛选列的列号
    filter_cols = {}
    for fname in ["区域", "考核属性", "项目状态", "进场时间", "撤场时间", "业权属性"]:
        if fname in col_map:
            filter_cols[fname] = col_map[fname]

    total = 0.0
    matched = 0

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
            if val is not None:
                try:
                    total += float(val)
                except (ValueError, TypeError):
                    pass
            matched += 1

    return total


# ============================================================
#  主计算逻辑（仅 1~4 步）
# ============================================================

def main():
    print("=" * 60)
    print("利润项目状态分析计算 (测试副本，仅 1~4 步，无标红/底表/超链接)")
    print("=" * 60)
    print(f"前年欠费明细业权属性口径: {QIANNIAN_OWNERSHIP_MODE}")

    # ── 1. 读取模板 ──
    print(f"\n[1/4] 读取模板: {os.path.basename(TEMPLATE_PATH)}")
    tpl_wb = openpyxl.load_workbook(TEMPLATE_PATH)
    tpl_ws = tpl_wb.active

    # ── 2. 预加载所有数据源 ──
    print(f"\n[2/4] 预加载数据源...")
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

    # ── 3. 遍历模板，找出所有黄色单元格并执行计算 ──
    print(f"\n[3/4] 执行黄色单元格计算...")
    section_filters = {}  # 当前节的筛选条件
    calc_count = 0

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

            # 「前年欠费明细」业权属性口径特殊处理
            if matched_key == "前年欠费明细" and QIANNIAN_OWNERSHIP_MODE != "strict":
                merged_filters.pop("adj_ownership", None)
                if QIANNIAN_OWNERSHIP_MODE == "exclude":
                    merged_filters["adj_ownership_exclude"] = QIANNIAN_OWNERSHIP_EXCLUDE

            try:
                result = query_sum(data_cache, matched_key, merged_filters, value_col)
                # 转换为万元，保留两位小数
                result = round(result / 10000, 2)
                tpl_ws.cell(row=r, column=c).value = result
                calc_count += 1
            except Exception as e:
                print(f"  [ERR] {cell.coordinate} ({source_file}): {e}")
                continue

    # ── 4. 计算公式列（仅保留普通白底公式列，AD 及以后不动） ──
    print(f"\n[4/4] 计算公式列...")
    formula_count = 0
    keep_formula_count = 0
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
            except Exception:
                # 如果公式引用了还没计算的值，跳过
                pass

    print(f"  黄色计算 {calc_count} 个 | 普通公式求值 {formula_count} 个 | "
          f"AD 起保留公式 {keep_formula_count} 个")

    # ── 5. 设置万元数字格式并保存 ──
    print(f"\n[保存] 设置万元数字格式...")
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

    tpl_wb.save(OUTPUT_PATH)
    tpl_wb.close()

    # 关闭所有数据源
    for wb, ws, hr, cm in data_cache.values():
        wb.close()

    print(f"\n{'=' * 60}")
    print(f"完成(测试副本)！黄色计算: {calc_count} 个, 普通公式计算: {formula_count} 个")
    print(f"输出文件: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
