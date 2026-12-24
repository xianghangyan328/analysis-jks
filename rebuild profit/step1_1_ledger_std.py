# -*- coding: utf-8 -*-
r"""
重塑 第1步：立项台账标准化（dim_project）
==========================================
依据标准: D:\rebuild profit\rules\monthly sample\立项台账标准.md (v1.0)
输入: D:\sandbox\analysis\profit\translation\datasource\{month}\立项台账.xlsx（缺月回退根目录）
输出: D:\sandbox\analysis\profit\std\{month}\立项台账_标准.xlsx（按数据月份分文件夹） + logs\立项台账标准化.txt
"""
import os
import re
import sys
import io
import datetime

import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

SRC_FILE = r"D:\sandbox\analysis\profit\translation\datasource\立项台账.xlsx"
STD_DIR = r"D:\sandbox\analysis\profit\std"
STD_NAME = "立项台账_标准.xlsx"   # 输出到 std\{数据月份}\ 下（2026-11-30 用户确定分年月）
LOG_DIR = os.path.join(STD_DIR, "logs")
LOG_FILE = os.path.join(LOG_DIR, "立项台账标准化.txt")

# 与标准 md 第 2 节保持一致：标准字段 -> 源列别名（按优先级，精确匹配优先于包含匹配）
FIELD_ALIASES = {
    "立项编码":       ["立项编码"],
    "项目名称":       ["立项名称", "项目名称"],  # 2026-12-24 用户确定：标准台账统一取源表「立项名称」，缺失时回退「项目名称」
    "项目状态":       ["更新后项目状态", "与区域确认的项目状态", "项目状态"],
    "进场时间":       ["实际进场时间", "进场时间"],
    "撤场时间":       ["撤场时间", "撤场时间（原表）"],
    "接管后服务团队": ["接管后服务团队", "考核属性"],
    "法人公司":       ["法人公司"],
    "法人公司名称":   ["法人公司名称"],
    "业权属性":       ["业权属性"],   # 2026-11-26 用户确定纳入：目标月欠费表按编码回填单一业权筛选用
    # 2026-12-17 用户确定：组织架构建模字段——项目归属片区 + 片区所属区域公司
    "项目接管所属区域公司名称": ["项目接管所属区域公司名称", "项目接管所属区域公司"],
    "管理归属片区/所属部门": ["管理归属片区/所属部门"],  # 8位片区编码，组织架构树唯一键
    "管理归属片区/所属部门名称": ["管理归属片区/所属部门名称", "管理归属片区/所属部门"],
}
STD_FIELDS = list(FIELD_ALIASES.keys())
DATE_FIELDS = {"进场时间", "撤场时间"}
MAX_SCAN_ROWS = 10


def resolve_month():
    """月份参数: 命令行第1个参数 YYYYMM；缺省取上一个自然月（前序处理目标月数据）"""
    import calendar
    if len(sys.argv) > 1 and sys.argv[1].strip():
        m = sys.argv[1].strip()
        if not re.match(r"^\d{6}$", m):
            print(f"[ERROR] 月份参数格式应为 YYYYMM，收到: {m}")
            sys.exit(1)
        return m
    today = datetime.date.today()
    y, m = (today.year - 1, 12) if today.month == 1 else (today.year, today.month - 1)
    return f"{y}{m:02d}"


def pick_src(month):
    """数据源定位（2026-11-26 用户确定：datasource 下文件夹按 YYYYMM 组织）：
    优先 datasource\\{month}\\立项台账.xlsx，不存在回退 datasource\\立项台账.xlsx（兼容旧放法）。"""
    p = os.path.join(os.path.dirname(SRC_FILE), month, os.path.basename(SRC_FILE))
    return p if os.path.exists(p) else SRC_FILE


def resolve_sheet(wb):
    """固定取第一个 sheet（2026-11-25 用户确定，所有底表通用规则）"""
    return (wb.sheetnames[0], "固定取第一个sheet") if wb.sheetnames else (None, "无sheet")


def row_texts(ws, r):
    return [str(ws.cell(row=r, column=c).value).strip()
            if ws.cell(row=r, column=c).value is not None else ""
            for c in range(1, ws.max_column + 1)]


def find_header_row(ws):
    """含立项编码 + 任一状态别名的行"""
    status_al = FIELD_ALIASES["项目状态"]
    for r in range(1, MAX_SCAN_ROWS + 1):
        texts = row_texts(ws, r)
        if "立项编码" in texts and any(a in texts for a in status_al):
            return r
    return None


def resolve_field_cols(ws, header_row):
    """每个标准字段 -> 源列号。精确匹配优先，包含匹配兜底。"""
    mapping, warns = {}, []
    for field, aliases in FIELD_ALIASES.items():
        col = None
        for alias in aliases:
            for c in range(1, ws.max_column + 1):
                v = ws.cell(row=header_row, column=c).value
                if v is not None and str(v).strip() == alias:
                    col = c
                    break
            if col:
                break
        if col is None:  # 包含匹配兜底
            for alias in aliases:
                for c in range(1, ws.max_column + 1):
                    v = ws.cell(row=header_row, column=c).value
                    if v is not None and alias in str(v).strip():
                        col = c
                        break
                if col:
                    break
        if col is None:
            warns.append(f"[WARN] 标准字段「{field}」所有别名 {aliases} 均未命中，置空")
        mapping[field] = col
    return mapping, warns


class ValueReader:
    """公式兼容取值：优先取缓存值(data_only)，否则手工解析 =XX{n} 引用"""

    def __init__(self, src_file, sheet_name, anomalies=None):
        self.wb_f = openpyxl.load_workbook(src_file, data_only=False)
        self.wb_v = openpyxl.load_workbook(src_file, data_only=True)
        self.ws_f = self.wb_f[sheet_name]
        self.ws_v = self.wb_v[sheet_name]
        self.anomalies = anomalies if anomalies is not None else []
        self.formula_cnt = 0
        self.no_cache_cnt = 0

    def get(self, r, c, ctx=None):
        """通用规则第6条 值化：缓存值优先 → 简单引用解析 → 复杂公式计异常，绝不返回公式字符串"""
        v = self.ws_v.cell(row=r, column=c).value
        if v is not None:
            return v
        raw = self.ws_f.cell(row=r, column=c).value
        if isinstance(raw, str) and raw.startswith("="):
            self.formula_cnt += 1
            m = re.match(r"^=([A-Z]{1,3})(\d+)$", raw.strip())
            if m:  # 简单引用 =XX{n}
                ref = self.ws_v.cell(row=int(m.group(2)),
                                     column=column_index_from_string(m.group(1))).value
                if ref is not None:
                    return ref
            self.no_cache_cnt += 1
            from openpyxl.utils import get_column_letter as _gcl
            tag = f" 编码={ctx.get('code', '—')} 项目={ctx.get('name', '—')}" if ctx else ""
            self.anomalies.append(
                f"[公式无缓存] 第{r}行{_gcl(c)}列{tag} 公式{raw!r} 无缓存值且无法解析，已按空值处理")
            return None  # 严禁公式字符串当数据
        return raw

    def close(self):
        self.wb_f.close()
        self.wb_v.close()


def style_output(ws, header_row=1):
    """标准表输出样式：表头橙底黑字加粗、列宽加大（通用规则，所有底表标准输出共用）"""
    from openpyxl.styles import PatternFill, Font, Alignment
    header_fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
    header_font = Font(bold=True, color="000000")
    center = Alignment(horizontal="center", vertical="center")
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(row=header_row, column=c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center
        # 列宽：按表头与采样内容宽度取较大值，上限 28
        max_len = len(str(cell.value or ""))
        for r in range(header_row + 1, min(ws.max_row, header_row + 100) + 1):
            v = ws.cell(row=r, column=c).value
            if v is not None:
                max_len = max(max_len, len(str(v)))
        ws.column_dimensions[get_column_letter(c)].width = min(max(max_len + 4, 12), 28)
    ws.row_dimensions[header_row].height = 22
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def norm_text(v):
    if v is None:
        return None
    s = str(v).strip()
    return s if s else None


def norm_date(v):
    if v is None:
        return None, None
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime("%Y-%m-%d"), None
    s = str(v).strip()
    if not s:
        return None, None
    # 标准格式或宽松格式（2023-9-1 / 2022.7.25 / 2022/1/1）
    m = re.match(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", s)
    if m:
        try:
            d = datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            return d.strftime("%Y-%m-%d"), None
        except ValueError:
            return s, "日期数值非法"
    return s, "无法解析为日期"


def main():
    lines = []
    def log(msg):
        print(msg)
        lines.append(msg)

    global SRC_FILE
    month = resolve_month()
    SRC_FILE = pick_src(month)
    out_dir = os.path.join(STD_DIR, month)          # 标准表按数据月份分文件夹
    out_file = os.path.join(out_dir, STD_NAME)
    log(f"[数据月份] {month}  [源定位] {SRC_FILE}")

    log("=" * 70)
    log("第1步 立项台账标准化（依据 立项台账标准.md v1.0）")
    log(f"时间: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}")
    log(f"源: {SRC_FILE}")

    if not os.path.exists(SRC_FILE):
        log("[ERROR] 源文件不存在，终止")
        return 1

    wb = openpyxl.load_workbook(SRC_FILE, read_only=False, data_only=False)
    sheet, how = resolve_sheet(wb)
    ws = wb[sheet]
    log(f"sheet: {sheet}（{how}）  总行: {ws.max_row}  总列: {ws.max_column}")

    month = resolve_month()
    log(f"数据月份: {month}")

    header_row = find_header_row(ws)
    if header_row is None:
        log("[ERROR] 未找到含「立项编码」+状态别名的表头行，终止")
        return 1
    log(f"表头行: 第{header_row}行")

    col_map, warns = resolve_field_cols(ws, header_row)
    for w in warns:
        log(w)
    for f, c in col_map.items():
        log(f"  字段「{f}」 <- {get_column_letter(c) + str(header_row) if c else '(未命中)'}"
            + (f" 源列名[{ws.cell(row=header_row, column=c).value}]" if c else ""))

    reader = ValueReader(SRC_FILE, sheet, anomalies=[])
    formula_anoms = reader.anomalies
    records, empty_code_rows, date_warns = [], [], []
    row_ctx = {}  # 当前行的编码/项目名，供异常信息定位（用户 2026-11-27 要求：异常须含行/项目/编码/错误）
    for r in range(header_row + 1, ws.max_row + 1):
        rec = {}
        row_ctx.clear()
        for f in STD_FIELDS:
            c = col_map[f]
            rec[f] = reader.get(r, c, row_ctx) if c else None
            if f == "立项编码":
                row_ctx["code"] = norm_text(rec[f]) or "—"
            elif f == "项目名称":
                row_ctx["name"] = norm_text(rec[f]) or "—"
        code = norm_text(rec["立项编码"])
        if code is None:
            if any(norm_text(rec[f]) for f in STD_FIELDS):
                empty_code_rows.append((r, norm_text(rec["项目名称"]) or "—"))
            continue
        rec["立项编码"] = code
        for f in STD_FIELDS:
            if f in DATE_FIELDS:
                d, w = norm_date(rec[f])
                rec[f] = d
                if w:
                    date_warns.append((r, f, w, d, code, norm_text(rec["项目名称"]) or "—"))
            else:
                rec[f] = norm_text(rec[f])
        records.append(rec)
    reader.close()
    wb.close()
    log(f"[值化] 公式单元格 {reader.formula_cnt} 个（简单引用已解析）, 无缓存异常 {reader.no_cache_cnt} 个")
    for a in formula_anoms[:10]:
        log(a)

    # ---- 校验报告 ----
    log("-" * 70)
    log(f"[校验] 源数据行(含表头后): {ws.max_row - header_row}  有效记录: {len(records)}  空编码剔除: {len(empty_code_rows)}")
    for r, name in empty_code_rows[:10]:
        log(f"[ERROR] 第{r}行 编码=(空) 项目={name} 该行其他字段有值，请业务补录立项编码或删除该行")
    dup = {}
    name_by_code = {}
    for rec in records:
        dup[rec["立项编码"]] = dup.get(rec["立项编码"], 0) + 1
        name_by_code.setdefault(rec["立项编码"], rec["项目名称"] or "—")
    dups = {k: v for k, v in dup.items() if v > 1}
    log(f"[校验] 立项编码唯一性: {'通过' if not dups else '失败'} 重复{len(dups)}个")
    for k, v in list(dups.items())[:5]:
        log(f"[ERROR] 编码={k} 重复{v}次 项目={name_by_code.get(k, '—')}")
    for f in STD_FIELDS:
        n = sum(1 for rec in records if rec[f] not in (None, ""))
        log(f"[校验] 「{f}」非空率: {n}/{len(records)} ({n / max(len(records), 1) * 100:.1f}%)")
    for r, f, w, raw, code, name in date_warns[:20]:
        log(f"[ERROR] 第{r}行 编码={code} 项目={name}「{f}」{w}: {raw!r}")
    if len(date_warns) > 20:
        log(f"[ERROR] ……其余 {len(date_warns) - 20} 处见异常明细")
    log(f"[校验] 日期格式异常: {len(date_warns)} 处")
    if date_warns:
        log("[BLOCK] 日期格式不符合标准（应为目标日期格式），已阻断：请业务调整源数据日期格式后重新执行本步骤")
    ok = not dups and not empty_code_rows and not formula_anoms and not date_warns
    log(f"[结论] {'校验通过，可入库' if ok else '存在问题，需人工确认后再入库'}")

    # ---- 输出标准表（日期格式异常时阻断，不生成，避免脏数据流入后续步骤） ----
    if date_warns:
        log(f"[阻断] 未生成标准表 {out_file}；共 {len(date_warns)} 处日期格式异常，请业务修正源数据后重跑")
    else:
        os.makedirs(out_dir, exist_ok=True)
        out_wb = openpyxl.Workbook()
        out_ws = out_wb.active
        out_ws.title = "dim_project"
        out_ws.append(["月份"] + STD_FIELDS)
        for rec in records:
            out_ws.append([month] + [rec[f] for f in STD_FIELDS])
        style_output(out_ws)
        out_wb.save(out_file)
        out_wb.close()
        log(f"[输出] {out_file}  共{len(records)}行")

    os.makedirs(LOG_DIR, exist_ok=True)
    with open(LOG_FILE, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    log(f"[日志] {LOG_FILE}")
    return 0 if ok else 2


if __name__ == "__main__":
    sys.exit(main())
