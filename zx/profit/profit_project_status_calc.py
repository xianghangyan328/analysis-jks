# -*- coding: utf-8 -*-
"""
利润项目状态分析 —— 算数 + 下钻（去除标红，保留第 1~4 步 + 下钻）

由 profit_project_status_calc_v2.py 精简而来。当前保留：
  1. 读取模板 + 预加载数据源
  2. 解析黄色单元格规则并计算
  3. 计算普通白底公式列（AD 列及以后保留 Excel 公式）
  4. 下钻：为每个黄底计算单元格生成「命中明细」sheet，并在主表挂超链接
  5. 设置万元数字格式 + 清除黄色底 → 保存

已移除（与 v2 的差异）：
  - 同比标红（业务口径变更，不再需要）
  - v2 第 7 步「整表复制 + 隐藏不匹配行」的下钻方式

下钻方案说明（为什么要改 v2 的做法）：
  v2 的下钻是把【整张底表】复制到输出簿，再物理隐藏不匹配的行，且 sheet
  复用键里带了取值列 —— 实测 286 个标红格复制出近 300 张整表副本（大量
  _1~_7 的重复 sheet），产物体积与耗时都不可控。若按"每个黄底单元格都下钻"
  照搬，文件会直接爆掉。

  本版改为：
    a) sheet 复用键 = (数据源, 筛选条件含时间)，【不含】取值列；
       因为同一行的多个黄底列共用同一批命中行，只有求和列不同。
       3080 个黄底格按此去重后是 1120 张表（若把取值列也放进键里则是
       3080 张，等于没去重 —— 这正是 v2 会爆的原因）。
    b) 明细 sheet 只写【真正命中并参与求和的行】，不再是整表 + 隐藏；
    c) 表头区写清 数据源 / 筛选条件 / 取值列；
    d) 一张表可能被多个主表单元格引用，用「单元格 → 取值列 → 小计」对照表
       标明各自归属，取值列整列高亮；
    e) 末尾每个取值列一个 SUM 合计行，可直接核对"格子 = 这些行求和"。

输出文件与正式版分离，避免覆盖正式结果。
"""

from datetime import datetime
import os
import re

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

# ── 路径配置 ──
BASE_DIR = r"D:\sandbox\analysis\profit\test"
DATA_DIR = r"D:\sandbox\analysis\profit\data"
TEMPLATE_PATH = os.path.join(BASE_DIR, "rules", "profit_project_status_rules.xlsx")
# 正式输出：流程（Step 4.5 → 收集 → 打包）统一使用该文件名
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
    # 新增：AF 列「截至去年1月至目标月的未达账期」用
    "去年欠费明细-目标月":    os.path.join(DATA_DIR, "去年欠费明细-目标月.xlsx"),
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
    "去年欠费明细-目标月":    "欠费分类分关联方明细表-管理口径",
}

# ── 白底公式列保留区（不参与 Python 求值，保留 Excel 公式由 Excel 自动计算）──
KEEP_FORMULA_COL_START = 30

# ── 「前年欠费明细」业权属性筛选口径 ──
QIANNIAN_OWNERSHIP_MODE = "strict"
QIANNIAN_OWNERSHIP_EXCLUDE = {"多业权"}

# ── 需要取最后一列的列名（在底表中可能重复出现） ──
TAKE_LAST_COLS = {"项目状态", "进场时间", "撤场时间", "考核属性"}

# ── 折让列（AJ-AL）配置 ──
# AJ「去年折让金额」、AK「今年折让金额」为黄底规则列（需计算）；
# AL「折让同比」为模板公式列（=(AK-AJ)/AK），只保留公式、不参与 Python 计算。
FOLD_AMOUNT_HEADERS = ("去年折让金额", "今年折让金额")
FOLD_RATIO_HEADERS = ("折让同比",)

# ── 下钻配置 ──
ENABLE_DRILLDOWN = True        # False 时跳过整段下钻（想单纯提速算数可关闭）
SKIP_EMPTY_DETAIL = False      # 命中 0 行时是否跳过建表；排查口径差异建议 False（要看"为什么没命中"）
MAX_DETAIL_SHEETS = 1500       # 保险丝：明细 sheet 数量上限，超出后停止新建（防止模板异常导致文件爆炸）
                               # 当前模板实测去重后 1120 张，留有余量

# 明细表 / 超链接样式
DRILL_SHEET_PREFIX = "明细_"
DRILL_HEAD_FILL = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
DRILL_VALUE_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
DRILL_LINK_FONT = Font(color="0563C1", underline="single")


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
    加载数据源文件，返回 (wb, ws, header_row, col_map, rows) 元组。
    col_map: {列名: 列号(1-based)}
    rows:    list[tuple] —— 表头之后的全部数据行（一次性预读，避免反复访问 Cell 对象）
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

    # 全量表头映射（下钻明细 sheet 用：把 tuple 行还原成"列名 → 值"）
    header_map = {}
    for c in range(1, ws.max_column + 1):
        raw = ws.cell(row=header_row, column=c).value
        if raw is not None and str(raw).strip() != "":
            header_map[c] = clean_name(str(raw))

    # 一次性把所有数据行读成普通 tuple，后续求和直接走内存（比逐次 ws.cell 快一个量级）
    rows = [r for r in ws.iter_rows(min_row=header_row + 1, values_only=True)]

    return wb, ws, header_row, col_map, rows, header_map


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

    新模板格式（v2）：项目状态与时间条件合并在同一段，日期用「/」分隔，
    且新增「撤场时间」维度：
      excel：去年S经营收支表.xlsx；
      考核属性筛选：住宅服务；
      区域筛选：重庆；
      项目状态筛选：已进场；进场时间<=2024/12/31;
      值取G列汇总

      ...项目状态筛选：已撤场；撤场时间>=2025/1/1且撤场时间<=2025/12/31;
      ...项目项目状态筛选：未进场；；      （模板中存在的错别字「项目项目」，需容错）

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
        raw = m.group(1).strip()
        if field == 'project_status':
            # 新模板把时间条件拼在状态后面，如「已进场；进场时间<=2024/12/31;」
            # 这里只保留状态词本身
            ms = re.search(r'(已撤场|待撤场|已进场|未进场)', raw)
            raw = ms.group(1) if ms else raw.split('；')[0].split(';')[0].strip()
        result[field] = raw

    # 提取取值列
    m = re.search(r'值取\s*([A-Za-z]+)\s*列', text)
    if m:
        result['value_col'] = m.group(1).upper()

    # 提取时间条件（新模板：进场时间 / 撤场时间，日期分隔符可能是 - 或 /）
    time_conds = parse_time_conditions(text)
    if time_conds:
        result['time_conds'] = time_conds

    return result if result.get('source') else None


# 日期：「2024-12-31」或「2024/12/31」
_DATE_PAT = r'(\d{4})[-/](\d{1,2})[-/](\d{1,2})'


def parse_time_conditions(text):
    """
    从文本中解析时间筛选条件（新模板口径）。

    支持形式:
      "进场时间<=2024-12-31"
      "进场时间>=2025/1/1且进场时间<=2025/12/31"
      "撤场时间>=2026-1-1"

    返回: {"进场时间": [(op, "YYYY-MM-DD"), ...], "撤场时间": [...]}，无则返回 {}
    """
    res = {}
    if text is None:
        return res
    t = str(text)
    for field in ("进场时间", "撤场时间"):
        conds = []
        for m in re.finditer(rf'{field}\s*([><]=)\s*{_DATE_PAT}', t):
            y, mo, d = int(m.group(2)), int(m.group(3)), int(m.group(4))
            conds.append((m.group(1), f"{y:04d}-{mo:02d}-{d:02d}"))
        if conds:
            res[field] = conds
    return res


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

def resolve_source_key(source_file, data_cache):
    """
    把规则里写的源文件名解析成 SOURCE_FILE_PATHS 的 key。

    要点：新模板新增了「去年欠费明细-目标月」，它是「去年欠费明细」的超串，
    旧的最先匹配写法会把它误判成「去年欠费明细」，这里改为「最长匹配优先」。
    """
    if not source_file:
        return None
    if source_file in data_cache:
        return source_file
    best, best_score = None, 0
    for fk in data_cache:
        if fk in source_file or source_file in fk:
            score = min(len(fk), len(source_file))
            if score > best_score:
                best, best_score = fk, score
    return best


def _make_row_index(data_cache, file_key):
    """把数据源的筛选列映射成 0-based 行下标 dict。"""
    wb, ws, header_row, col_map, rows, header_map = data_cache[file_key]
    idx = {}
    for fname in ["区域", "考核属性", "项目状态", "进场时间", "撤场时间", "业权属性"]:
        if fname in col_map:
            idx[fname] = col_map[fname] - 1
    return idx


def _make_row_matcher(filters, idx):
    """构造「一行数据是否命中」的判定闭包。

    算数（query_sum）与下钻（iter_matched_rows）共用同一份判定逻辑，
    避免出现"明细行看着对、但求和值不一致"的口径分裂。
    """
    f_region = filters.get("region")
    f_assess = filters.get("assess_attr")
    f_status = filters.get("project_status")
    f_enter = filters.get("进场时间")
    f_exit = filters.get("撤场时间")
    f_own = filters.get("adj_ownership")
    f_own_ex = filters.get("adj_ownership_exclude")

    i_region = idx.get("区域")
    i_assess = idx.get("考核属性")
    i_status = idx.get("项目状态")
    i_enter = idx.get("进场时间")
    i_exit = idx.get("撤场时间")
    i_own = idx.get("业权属性")

    def cell(row, i):
        return row[i] if (i is not None and i < len(row)) else None

    def match(row):
        # 跳过空行
        if cell(row, 0) is None and cell(row, 1) is None:
            return False

        # 区域筛选
        if f_region and i_region is not None:
            if str(cell(row, i_region) or "").strip() != f_region:
                return False

        # 考核属性筛选
        if f_assess and i_assess is not None:
            if str(cell(row, i_assess) or "").strip() != f_assess:
                return False

        # 项目状态筛选
        if f_status and i_status is not None:
            if str(cell(row, i_status) or "").strip() != f_status:
                return False

        # 进场时间筛选（日期比较，支持单条件或区间多条件）
        if f_enter and i_enter is not None:
            if not apply_date_filters(cell(row, i_enter), f_enter):
                return False

        # 撤场时间筛选（已撤场分组按撤场时间切分存量/增量）
        if f_exit and i_exit is not None:
            if not apply_date_filters(cell(row, i_exit), f_exit):
                return False

        # 业权属性筛选（用于欠费明细的"调整后的业权属性"）
        if f_own and i_own is not None:
            if str(cell(row, i_own) or "").strip() != f_own:
                return False

        # 业权属性排除筛选（前年欠费明细：整表已是单一业权口径，仅剔除明确标记的行）
        if f_own_ex and i_own is not None:
            if str(cell(row, i_own) or "").strip() in f_own_ex:
                return False

        return True

    return match


def iter_matched_rows(data_cache, file_key, filters):
    """生成器：逐个产出命中筛选条件的原始数据行（tuple）。

    下钻明细 sheet 直接消费它 —— 只写真正参与求和的行，不再整表复制。
    """
    wb, ws, header_row, col_map, rows, header_map = data_cache[file_key]
    idx = _make_row_index(data_cache, file_key)
    match = _make_row_matcher(filters, idx)
    for row in rows:
        if match(row):
            yield row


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
    v_idx = column_index_from_string(value_col_letter) - 1

    total = 0.0
    for row in iter_matched_rows(data_cache, file_key, filters):
        val = row[v_idx] if v_idx < len(row) else None
        if val is not None:
            try:
                total += float(val)
            except (ValueError, TypeError):
                pass
    return total


# ============================================================
#  下钻明细
# ============================================================

def _fmt_time_cond(v):
    """把时间条件格式化成可读串：('>=', '2025-01-01') -> '>=2025-01-01'。"""
    if isinstance(v, (list, tuple)):
        # 单条件是 ('>=', '2025-1-1')，一组条件是 [('>=','a'), ('<=','b')]
        if len(v) == 2 and isinstance(v[0], str):
            return f"{v[0]}{v[1]}"
        return " 且 ".join(_fmt_time_cond(x) for x in v)
    return str(v)


def build_filter_tip(filters):
    """筛选条件 dict → 一行人类可读文本（写进明细表表头 + 超链接 tooltip）。"""
    labels = [
        ("region", "区域"),
        ("assess_attr", "考核属性"),
        ("project_status", "项目状态"),
        ("adj_ownership", "业权属性"),
        ("adj_ownership_exclude", "排除业权属性"),
        ("进场时间", "进场时间"),
        ("撤场时间", "撤场时间"),
    ]
    parts = []
    for key, label in labels:
        v = filters.get(key)
        if not v:
            continue
        if isinstance(v, (set, frozenset)):
            v = "、".join(sorted(str(x) for x in v))
        elif key in ("进场时间", "撤场时间"):
            v = _fmt_time_cond(v)
        parts.append(f"{label}={v}")
    return " ｜ ".join(parts) if parts else "（无筛选，取全表）"


def make_combo_key(file_key, filters):
    """明细表复用键：(数据源, 全部筛选条件) —— 同组合只出一张表。

    刻意【不含】取值列：同一行的多个黄底列共用同一批命中行，只是求和列
    不同。若把取值列放进键里，这批行就会被原样重复写 N 遍。
    实测 3080 个黄底格按此去重后是 1120 组（含取值列则是 3080 组，等于没去重）。
    多列的需求由明细表内的「主表单元格 → 取值列 → 小计」对照表承载。
    """
    parts = [file_key]
    for fk in ["region", "assess_attr", "project_status",
               "adj_ownership", "adj_ownership_exclude"]:
        fv = filters.get(fk)
        if isinstance(fv, (set, frozenset)):
            fv = "|".join(sorted(str(x) for x in fv))
        parts.append(str(fv) if fv else "")
    parts.append(_fmt_time_cond(filters["进场时间"]) if filters.get("进场时间") else "")
    parts.append(_fmt_time_cond(filters["撤场时间"]) if filters.get("撤场时间") else "")
    return tuple(parts)


def _unique_sheet_name(file_key, filters, seq, existing):
    """生成合法且不重复的 sheet 名（Excel 上限 31 字符）。

    sheet 名不承担"取值列"信息（一张表可能服务多个取值列），完整口径
    写在表内的元信息区和对照表里。
    """
    tags = "".join(str(filters[k]) for k in ["region", "project_status"] if filters.get(k))
    raw = f"{DRILL_SHEET_PREFIX}{seq}_{file_key}{tags}"
    safe = re.sub(r'[\\/*?:\[\]]', '', raw)[:31]
    base, n = safe, 1
    while safe in existing:
        suffix = f"~{n}"
        safe = base[:31 - len(suffix)] + suffix
        n += 1
    return safe


def build_detail_sheet(tpl_wb, data_cache, file_key, filters, value_cols,
                       sheet_name, cell_vc_pairs, hit_rows):
    """在输出工作簿里新建一张「命中明细」sheet —— 只写真正参与求和的行。

    一张表服务同一取数口径下的多个主表单元格：它们的命中行完全相同，
    只是求和列不同，各自的归属由「单元格 → 取值列 → 小计」对照表标出。

    表结构：
        元信息    数据源 / 取值列（可能多个）/ 筛选条件
        对照表    主表单元格 → 取值列 → 该列小计（元 / 万元）
        统计行    命中行数
        原始表头  底表全部列
        数据行    命中的原始数据行（各取值列整列黄底）
        合计行    每个取值列一个 SUM 公式
    """
    wb, ws, header_row, col_map, rows, header_map = data_cache[file_key]
    bs = tpl_wb.create_sheet(title=sheet_name)

    n_cols = ws.max_column or 1
    v_items = [(vc, column_index_from_string(vc)) for vc in value_cols]

    # 一次遍历同时累计各取值列小计（元，原始单位）
    subtotals = {vc: 0.0 for vc in value_cols}
    for row in hit_rows:
        for vc, vi in v_items:
            val = row[vi - 1] if (vi - 1) < len(row) else None
            try:
                subtotals[vc] += float(val)
            except (TypeError, ValueError):
                pass

    rr = 1

    # ── 元信息 ──
    vc_desc = "、".join(f"{vc}（{header_map.get(vi, vc)}）" for vc, vi in v_items)
    for line in [f"数据源：{file_key}",
                 f"取值列：{vc_desc}",
                 f"筛选条件：{build_filter_tip(filters)}"]:
        bs.cell(row=rr, column=1, value=line).font = Font(bold=True)
        rr += 1

    rr += 1

    # ── 单元格 → 取值列 → 小计 对照表 ──
    bs.cell(row=rr, column=1, value=(
        "主表单元格 → 取值列 → 小计（万元数即该格子里写入的值）")).font = Font(bold=True)
    rr += 1
    for ref, vc in cell_vc_pairs:
        sub = subtotals.get(vc, 0.0)
        bs.cell(row=rr, column=1, value=(
            f"  {ref}  →  {vc}  →  {round(sub, 2)} 元 = {round(sub / 10000, 2)} 万元"))
        rr += 1

    rr += 1

    # ── 统计行 ──
    bs.cell(row=rr, column=1,
            value=f"命中行数：{len(hit_rows)}").font = Font(bold=True, color="C00000")
    rr += 1

    # ── 原始表头 ──
    head_row = rr
    for c in range(1, n_cols + 1):
        cell = bs.cell(row=head_row, column=c, value=header_map.get(c, f"第{c}列"))
        cell.fill = DRILL_HEAD_FILL
        cell.font = Font(bold=True)

    # 继承源表列数字格式（采样一行即可，避免逐格访问拖慢）
    col_fmt = {}
    for c in range(1, n_cols + 1):
        nf = ws.cell(row=header_row + 1, column=c).number_format
        if nf and nf != 'General':
            col_fmt[c] = nf

    # ── 命中数据行 ──
    for offset, row in enumerate(hit_rows):
        r2 = head_row + 1 + offset
        for c in range(1, n_cols + 1):
            val = row[c - 1] if (c - 1) < len(row) else None
            tgt = bs.cell(row=r2, column=c, value=val)
            if c in col_fmt:
                tgt.number_format = col_fmt[c]

    last_row = head_row + len(hit_rows)

    # ── 取值列高亮（该表服务的所有取值列） ──
    for r2 in range(head_row, last_row + 1):
        for vc, vi in v_items:
            bs.cell(row=r2, column=vi).fill = DRILL_VALUE_FILL

    if hit_rows:
        # 合计行：每个取值列一个 SUM 公式（Excel 打开即算，便于核对）
        sum_row = last_row + 1
        bs.cell(row=sum_row, column=1, value="合计").font = Font(bold=True)
        for vc, vi in v_items:
            sum_cell = bs.cell(
                row=sum_row, column=vi,
                value=f"=SUM({vc}{head_row + 1}:{vc}{last_row})")
            sum_cell.font = Font(bold=True)
            sum_cell.fill = DRILL_VALUE_FILL
        last_row = sum_row
    else:
        # 0 命中也要留痕 —— 排查"某列为什么算出来偏小/为 0"时最关键的信息
        tip_row = head_row + 1
        bs.cell(row=tip_row, column=1, value=(
            "（0 行命中）以上筛选条件在数据源中没有匹配到任何行。"
            "可能原因：区域/考核属性/项目状态取值不一致、时间条件无落点、"
            "业权属性口径被过滤、或该取值列本身没有数据。"))
        last_row = tip_row

    # ── 冻结 / 自动筛选 / 列宽 ──
    bs.freeze_panes = f"A{head_row + 1}"
    bs.auto_filter.ref = f"A{head_row}:{get_column_letter(n_cols)}{head_row + len(hit_rows)}"
    for c in range(1, min(n_cols, 40) + 1):
        letter = get_column_letter(c)
        dim = ws.column_dimensions.get(letter)
        if dim and dim.width:
            bs.column_dimensions[letter].width = min(dim.width, 40)

    return sheet_name


# ============================================================
#  主计算逻辑（算数 1~4 步 + 第 5 步下钻）
# ============================================================

def detect_fold_columns(ws):
    """
    按表头文字定位折让相关列（AJ-AL 段，不写死列号，模板增删列也不会错位）。

    返回 (amount_cols, ratio_cols)：
      amount_cols —— 「去年折让金额 / 今年折让金额」等黄底规则列，需要计算；
      ratio_cols  —— 「折让同比」公式列，只保留 Excel 公式，不做 Python 求值。
    """
    amount_cols, ratio_cols = set(), set()
    for r in range(1, min(ws.max_row, 6) + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if not isinstance(v, str):
                continue
            t = v.replace("\n", "").replace("\r", "").strip()
            if t in FOLD_AMOUNT_HEADERS:
                amount_cols.add(c)
            elif t in FOLD_RATIO_HEADERS:
                ratio_cols.add(c)
    return amount_cols, ratio_cols


def main():
    print("=" * 60)
    print("利润项目状态分析计算（算数 + 下钻，无标红）")
    print("=" * 60)
    print(f"前年欠费明细业权属性口径: {QIANNIAN_OWNERSHIP_MODE}")

    # ── 1. 读取模板 ──
    print(f"\n[1/5] 读取模板: {os.path.basename(TEMPLATE_PATH)}")
    tpl_wb = openpyxl.load_workbook(TEMPLATE_PATH)
    # 新模板多出一个空白 Sheet1，显式取「项目状态分析表」
    if "项目状态分析表" in tpl_wb.sheetnames:
        tpl_ws = tpl_wb["项目状态分析表"]
    else:
        tpl_ws = tpl_wb.active
    print(f"  工作表: {tpl_ws.title} ({tpl_ws.max_row} 行 x {tpl_ws.max_column} 列)")

    # 折让列定位：AJ/AK 计算，AL 公式保留
    fold_amount_cols, fold_ratio_cols = detect_fold_columns(tpl_ws)
    print(f"  折让金额列（计算）: {[get_column_letter(c) for c in sorted(fold_amount_cols)] or '未找到'}")
    print(f"  折让同比列（公式保留）: {[get_column_letter(c) for c in sorted(fold_ratio_cols)] or '未找到'}")

    # ── 2. 预加载所有数据源 ──
    print(f"\n[2/5] 预加载数据源...")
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
    print(f"\n[3/5] 执行黄色单元格计算...")
    section_filters = {}  # 当前节的筛选条件
    calc_count = 0
    fold_calc_count = 0  # 折让金额列（AJ/AK）实际计算个数
    # 下钻溯源登记表：(row, col) → {数据源, 合并后的筛选条件, 取值列}
    # 这里刻意不存明细行，明细在下钻阶段按组合重新筛选，避免几千个
    # 单元格各自缓存明细把内存打满。
    calc_cell_meta = {}

    for r in range(1, tpl_ws.max_row + 1):
        # 新模板列位：A=业态, B=项目状态, C=时间, D=区域公司
        a_val = str(tpl_ws.cell(row=r, column=1).value or "").strip()
        b_val = str(tpl_ws.cell(row=r, column=2).value or "").strip()
        c_val = str(tpl_ws.cell(row=r, column=3).value or "").strip()
        d_val = str(tpl_ws.cell(row=r, column=4).value or "").strip()

        # 合计行（A4「合计：」或小计行 D=合计）：不设筛选条件
        if "合计" in d_val or "合计" in a_val:
            section_filters = {}
            continue

        # 每行重新构建 section 条件（新模板每行 D 列都写明区域公司，
        # 不再跨行继承，避免上一分组的时间条件串到下一分组）
        if not b_val and not c_val:
            continue

        section_filters = {}

        # 从 B 列解析项目状态
        if "已撤场" in b_val:
            section_filters["project_status"] = "已撤场"
        elif "待撤场" in b_val:
            section_filters["project_status"] = "待撤场"
        elif "已进场" in b_val:
            section_filters["project_status"] = "已进场"
        elif "未进场" in b_val:
            section_filters["project_status"] = "未进场"

        # 从 C 列解析时间筛选（权威口径）
        # 支持：进场时间<=2024-12-31 / 撤场时间>=2026-1-1 /
        #       进场时间>=2025-1-1且进场时间<=2025-12-31
        for field, conds in parse_time_conditions(c_val).items():
            section_filters[field] = conds

        # 遍历当前行的所有列
        for c in range(1, tpl_ws.max_column + 1):
            cell = tpl_ws.cell(row=r, column=c)
            val = cell.value

            if not is_yellow(cell):
                continue
            if val is None:
                continue

            # 折让同比（AL）为公式列：即使被误标黄，也保留模板公式、不参与计算
            if c in fold_ratio_cols:
                continue

            rule = parse_yellow_rule(str(val))
            if rule is None:
                print(f"  [WARN] 无法解析规则: {cell.coordinate}")
                continue

            # 合并 section 筛选条件与规则筛选条件
            merged_filters = dict(section_filters)
            for k in ["assess_attr", "region", "project_status", "adj_ownership"]:
                if k in rule:
                    merged_filters[k] = rule[k]

            # 时间条件：以 C 列（section）为准；
            # 模板中 AF 列部分单元格是复制残留（时间条件与 C 列不一致），
            # 因此规则文本里的条件仅在 C 列没有给出时间条件时兜底使用。
            if not any(k in merged_filters for k in ("进场时间", "撤场时间")):
                for k, v in rule.get("time_conds", {}).items():
                    merged_filters[k] = v

            source_file = rule.get("source", "")
            value_col = rule.get("value_col", "")

            matched_key = resolve_source_key(source_file, data_cache)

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
                if c in fold_amount_cols:
                    fold_calc_count += 1
                # 登记下钻溯源信息（仅元数据，明细行留到第 5 步按需再筛）
                calc_cell_meta[(r, c)] = {
                    "matched_key": matched_key,
                    "merged_filters": merged_filters,
                    "value_col": value_col,
                    "source_file": source_file,
                }
            except Exception as e:
                print(f"  [ERR] {cell.coordinate} ({source_file}): {e}")
                continue

    # ── 4. 计算公式列（仅保留普通白底公式列，AD 及以后不动） ──
    print(f"\n[4/5] 计算公式列...")
    formula_count = 0
    keep_formula_count = 0
    for r in range(1, tpl_ws.max_row + 1):
        for c in range(1, tpl_ws.max_column + 1):
            cell = tpl_ws.cell(row=r, column=c)
            if is_yellow(cell):
                continue
            # 折让同比（AL）：按表头识别，固定保留 Excel 公式，不用 Python 求值
            if c in fold_ratio_cols:
                if isinstance(cell.value, str) and cell.value.startswith('='):
                    keep_formula_count += 1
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

    print(f"  黄色计算 {calc_count} 个（其中折让金额 {fold_calc_count} 个）| "
          f"普通公式求值 {formula_count} 个 | AD 起保留公式 {keep_formula_count} 个")

    # ── 5. 下钻：为每个黄底计算单元格生成「命中明细」sheet + 超链接 ──
    print(f"\n[5/5] 生成下钻明细...")
    link_count = 0
    sheet_count = 0
    zero_hit_count = 0

    if not ENABLE_DRILLDOWN:
        print("  [跳过] ENABLE_DRILLDOWN = False")
    elif not calc_cell_meta:
        print("  [跳过] 本次没有任何黄底单元格完成计算")
    else:
        # 按 (数据源, 筛选条件) 聚合：同一组合共用一张明细表。
        # 组内各单元格的取值列可能不同，靠表内对照表区分。
        combo_groups = {}
        for (r, c), meta in calc_cell_meta.items():
            key = make_combo_key(meta["matched_key"], meta["merged_filters"])
            g = combo_groups.setdefault(key, {
                "file_key": meta["matched_key"],
                "filters": meta["merged_filters"],
                "cells": [],
            })
            g["cells"].append((r, c, meta["value_col"]))

        print(f"  待下钻单元格 {len(calc_cell_meta)} 个，去重后 {len(combo_groups)} 张明细表")

        existing_names = set(s.title for s in tpl_wb.worksheets)
        for seq, key in enumerate(sorted(combo_groups, key=lambda k: str(k)), start=1):
            if sheet_count >= MAX_DETAIL_SHEETS:
                print(f"  [中止] 已达 MAX_DETAIL_SHEETS={MAX_DETAIL_SHEETS}，"
                      f"剩余 {len(combo_groups) - seq + 1} 张不再生成"
                      f"（确需放开请调大该常量）")
                break

            g = combo_groups[key]
            hit_rows = list(iter_matched_rows(data_cache, g["file_key"], g["filters"]))
            if not hit_rows and SKIP_EMPTY_DETAIL:
                continue

            cells = sorted(g["cells"])
            value_cols = sorted({vc for _, _, vc in cells},
                                key=column_index_from_string)
            cell_vc_pairs = [(tpl_ws.cell(row=r, column=c).coordinate, vc)
                             for r, c, vc in cells]
            sheet_name = _unique_sheet_name(g["file_key"], g["filters"],
                                            seq, existing_names)
            build_detail_sheet(tpl_wb, data_cache, g["file_key"], g["filters"],
                               value_cols, sheet_name, cell_vc_pairs, hit_rows)
            existing_names.add(sheet_name)
            sheet_count += 1
            if not hit_rows:
                zero_hit_count += 1

            # 主表单元格挂超链接 → 明细 sheet
            tip = build_filter_tip(g["filters"])
            for (r, c, vc) in cells:
                tgt = tpl_ws.cell(row=r, column=c)
                tgt.hyperlink = Hyperlink(
                    ref=tgt.coordinate,
                    location=f"'{sheet_name}'!A1",
                    tooltip=(f"→ {sheet_name}\n本格取值列：{vc}\n"
                             f"命中 {len(hit_rows)} 行\n筛选：{tip}"))
                tgt.font = DRILL_LINK_FONT
                link_count += 1

        print(f"  已生成 {sheet_count} 张明细表，{link_count} 个单元格已挂下钻超链接"
              f"（其中 0 行命中的表 {zero_hit_count} 张）")

    # ── 6. 设置万元数字格式并保存 ──
    print(f"\n[保存] 设置万元数字格式...")
    number_format_applied = 0
    for r in range(1, tpl_ws.max_row + 1):
        for c in range(1, tpl_ws.max_column + 1):
            cell = tpl_ws.cell(row=r, column=c)
            val = cell.value
            if val is None:
                continue
            # 折让同比（AL）：按百分比展示（公式列一并设置，Excel 打开即正确显示）
            if c in fold_ratio_cols:
                if isinstance(val, (int, float)) or (isinstance(val, str) and val.startswith('=')):
                    cell.number_format = '0.00%'
                    number_format_applied += 1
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

    # 关闭所有数据源（元组已扩展出 header_map，解包需同步）
    for wb, ws, hr, cm, rows, hm in data_cache.values():
        wb.close()

    print(f"\n{'=' * 60}")
    print(f"完成！黄色计算: {calc_count} 个, 普通公式计算: {formula_count} 个")
    print(f"      下钻明细表: {sheet_count} 张, 超链接: {link_count} 个")
    print(f"输出文件: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
