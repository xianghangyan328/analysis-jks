# -*- coding: utf-8 -*-
r"""
重塑 第3步-2：欠费明细系标准化转换
==========================================================
依据标准: D:\rebuild profit\rules\monthly sample\欠费明细标准.md (v1.3 字段精简版)
输入: std\debt_split\{今年|去年|前年}欠费明细.xlsx / 去年欠费明细-目标月.xlsx（step3_1 值化产物）
输出: std\{今年|去年|前年|去年欠费明细-目标月}_标准.xlsx（sheet: debt_cur/prev/before_prev/target）
      + logs\欠费标准化_异常清单.txt

规则要点:
- 取第一个 sheet，前 20 行扫「序号+立项编码」定位表头
- 别名精确匹配（清洗后），同名列取最左
- 立项编码为空 → 汇总行跳过（R1，提示）
- 考核属性白名单 {住宅服务, 政企服务}（用户 2026-11-25 确定，与纯净表口径统一）:
  范围外行跳过（职能部门/事业部及子公司/空/#N/A；`.` 合并编码行全部属范围外自动出局）
- 编码重复允许（记提示）；数值解析失败/字段未命中计异常，未清零禁入库
"""
import os
import re
import sys
import datetime

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from ledger_match import load_ledger_map, enrich_rows, override_attr, LEDGER_FIELDS, OWNERSHIP_FIELD

SPLIT_DIR = r"D:\sandbox\analysis\profit\std\debt_split"
STD_DIR = r"D:\sandbox\analysis\profit\std"
LOG_DIR = r"D:\sandbox\analysis\profit\std\logs"
MAX_SCAN_ROWS = 20

# 标准范围白名单（用户 2026-11-25 确定，与纯净表口径统一）:
# 考核属性 ∈ {住宅服务, 政企服务} 才纳入；职能部门/事业部及子公司/空/#N/A 跳过（记提示不计异常）
SCOPE_ATTRS = {"住宅服务", "政企服务"}

anomalies = []
notices = []

# ---- 通用列组 ----
COL_AREA = ("区域",)
COL_CODE = ("立项编码",)
COL_NAME = ("项目名称",)
COL_LEGAL = ("法人名称",)
COL_ATTR = ("考核属性",)
COL_MODE_GZ = ("获取方式",)   # 今年
COL_MODE_FW = ("服务权属",)   # 前年/目标月
COL_OWN = ("业权属性",)
COL_OWN_ADJ = ("调整后的业权属性", "业权属性")  # 去年: 优先调整后
COL_YEAR = ("年度",)
COL_BIG_TYPE = ("大业主分类",)
COL_REL_TYPE = ("关联方分类",)
COL_UNREACHED = ("其中：大业主未到账期金额",)

SMALL_COLS = ("物业已接未入住", "物业已接已入住", "物业已售未接", "小业主欠费小计")
BIG_COLS = ("开发商", "示范区", "开办费", "外接管理费", "分户返修", "绿化园林",
            "工程补位整改", "安置房、公（廉）租、人才公寓、经营适用房物业费",
            "场地特约服务费", "酬金制管理费", "抵房款", "搭房款", "零星")
BIG_SUBTOTAL = ("大业主欠费小计",)
ASSESS_TOTAL = ("考核欠费合计",)

NUMERIC_NAMES = set(SMALL_COLS) | set(BIG_COLS) | set(BIG_SUBTOTAL) | set(ASSESS_TOTAL) | set(COL_UNREACHED)

# ---- 字段精简（2026-11-26 用户定稿，v1.3）----
# 依据旧流水线消费盘点（B07 利润状态 / 撤场催缴 / 账期分析 三条消费链），
# 仅保留 年月 + 实际消费字段 + 台账快照 3 列；零消费字段不再标准化入库。
# 消费金额字段: 小业主欠费小计 / 示范区 / 大业主欠费小计 / 其中：大业主未到账期金额
KEEP_MONEY = ("小业主欠费小计", "示范区", "大业主欠费小计")

# ---- 4 张表字段定义 (标准字段名 -> 别名元组; 同名列取最左) ----
DEBT_TABLES = {
    "今年欠费明细.xlsx": {
        "sheet_out": "debt_cur",
        "month_key": "cur",
        "fields": COL_AREA + COL_CODE + COL_NAME + COL_LEGAL + COL_ATTR
                  + COL_OWN + COL_YEAR + COL_REL_TYPE + KEEP_MONEY + COL_UNREACHED,
    },
    "去年欠费明细.xlsx": {
        "sheet_out": "debt_prev",
        "month_key": "prev",
        "fields": COL_AREA + COL_CODE + COL_ATTR + COL_OWN_ADJ + COL_UNREACHED,
    },
    "前年欠费明细.xlsx": {
        "sheet_out": "debt_before_prev",
        "month_key": "prev2",
        "fields": COL_AREA + COL_CODE + COL_ATTR + COL_OWN + COL_UNREACHED,
    },
    "去年欠费明细-目标月.xlsx": {
        "sheet_out": "target",
        "month_key": "target",
        "fields": COL_AREA + COL_CODE + COL_LEGAL + COL_ATTR + COL_UNREACHED,
    },
}


def clean_name(h):
    return str(h or "").replace("\n", "").replace("\r", "").strip()


def resolve_month():
    """处理月（账期）: 命令行可传一个 YYYYMM 覆盖；缺省=上一自然月。
    账期口径（用户 2026-11-26 确定）: 账期 = 本次处理月，4 张表统一打同一标签；
    数据年份归属由表本身（今年/去年/前年/目标月）区分，不用 period_month 区分。"""
    args = [a.strip() for a in sys.argv[1:] if a.strip()]
    if args:
        if len(args) > 1:
            sys.exit("[ERROR] 只接受一个处理月参数 YYYYMM（4 张表统一账期）")
        if not re.match(r"^\d{6}$", args[0]):
            sys.exit(f"[ERROR] 处理月格式应为 YYYYMM: {args[0]}")
    today = datetime.date.today()
    y, m = (today.year - 1, 12) if today.month == 1 else (today.year, today.month - 1)
    month = args[0] if args else f"{y}{m:02d}"
    return {"cur": month, "prev": month, "prev2": month, "target": month}


def find_header_row(ws):
    for r in range(1, MAX_SCAN_ROWS + 1):
        vals = [clean_name(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1)]
        if "序号" in vals and "立项编码" in vals:
            return r
    return None


def resolve_cols(headers, fields, label):
    """别名精确匹配（清洗后），同名列取最左。未命中计异常。"""
    cleaned = [clean_name(h) for h in headers]
    mapping = {}
    for f in fields:
        col = None
        for alias in f if isinstance(f, tuple) else (f,):
            for i, c in enumerate(cleaned):
                if c == alias:
                    col = i + 1
                    break
            if col:
                break
        if col is None:
            anomalies.append(f"[字段未命中] {label} 标准字段「{f[0] if isinstance(f, tuple) else f}」未命中，该列将全为空")
            col = None
        mapping[f[0] if isinstance(f, tuple) else f] = col
    return mapping


PLACEHOLDER_VALUES = {"-", "—", "–", "/", "无", "N/A", "#N/A"}


def row_tag(ctx):
    """异常信息统一附上行内编码/项目名（用户 2026-11-27 要求：异常须含行/项目/编码/错误）"""
    if not ctx:
        return ""
    return f" 编码={ctx.get('code') or '—'} 项目={ctx.get('name') or '—'}"


def parse_num(v, label, f, r, ctx=None):
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").replace("，", "").strip()
    if s in PLACEHOLDER_VALUES:  # 横杠/斜杠等占位符 = 无欠费
        return None
    try:
        return float(s)
    except ValueError:
        anomalies.append(f"[数值解析失败] {label} 第{r}行{row_tag(ctx)}「{f}」原始值={v!r}，已按空值处理")
        return None


def extract_one(src_file, cfg, months, ):
    label = src_file
    path = os.path.join(SPLIT_DIR, src_file)
    if not os.path.exists(path):
        anomalies.append(f"[拆解产物缺失] {path}（请先运行 step3_1_debt_split.py）")
        return None
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    header_row = find_header_row(ws)
    if header_row is None:
        anomalies.append(f"[表头未定位] {label} 前{MAX_SCAN_ROWS}行未找到「序号+立项编码」表头行")
        return None
    headers = [ws.cell(row=header_row, column=c).value for c in range(1, ws.max_column + 1)]
    fields = cfg["fields"]
    std_fields = [f[0] if isinstance(f, tuple) else f for f in fields]
    col_map = resolve_cols(headers, fields, label)
    month = months[cfg["month_key"]]

    rows = []
    skipped_summary = 0
    for r in range(header_row + 1, ws.max_row + 1):
        c1 = ws.cell(row=r, column=1).value
        code_v = ws.cell(row=r, column=col_map["立项编码"]).value if col_map["立项编码"] else None
        if c1 is None and code_v is None:
            continue  # 空行
        code = str(code_v).strip() if code_v is not None else ""
        if not code or code.upper() in ("N/A", "#N/A"):
            skipped_summary += 1  # R1 汇总行
            continue
        # 2026-11-26 用户确定：白名单过滤移至台账考核属性覆盖之后（main 内 filter_scope）
        ctx = {"code": code, "name": ""}
        rec = {"月份": month}
        for f in std_fields:
            col = col_map[f]
            v = ws.cell(row=r, column=col).value if col else None
            rec[f] = parse_num(v, label, f, r, ctx) if f in NUMERIC_NAMES else (
                str(v).strip() if v is not None and str(v).strip() else None)
            if f == "项目名称":
                ctx["name"] = rec[f] or ""
        rows.append(rec)
    wb.close()
    print(f"[读取] {label}: 表头第{header_row}行, 有效行 {len(rows)}, "
          f"汇总行跳过 {skipped_summary}（考核属性过滤已移至台账覆盖后）")
    return rows, std_fields, month


def filter_scope(rows, label):
    """考核属性白名单（2026-11-26 移至台账覆盖后）：属性 ∈ {住宅服务, 政企服务}。
    `.` 合并编码行台账匹配不上、源属性不在白名单，自动出局。"""
    kept, skipped = [], {}
    for rec in rows:
        a = (rec.get("考核属性") or "").strip()
        if a in SCOPE_ATTRS:
            kept.append(rec)
        else:
            skipped[a or "(空)"] = skipped.get(a or "(空)", 0) + 1
    msg = "，".join(f"{k}×{v}" for k, v in skipped.items()) if skipped else "无"
    print(f"  [范围过滤] {label}: 保留 {len(kept)}, 范围外跳过 {len(rows) - len(kept)}"
          f"（考核属性非住宅/政企: {msg}）")
    return kept


def validate(rows, std_fields, label):
    codes = [r["立项编码"] for r in rows]
    dup = {}
    for c in codes:
        if c:
            dup[c] = dup.get(c, 0) + 1
    dups = {k: v for k, v in dup.items() if v > 1}
    name_by_code = {}
    for r in rows:
        name_by_code.setdefault(r.get("立项编码"), r.get("项目名称") or "—")
    for k, v in list(dups.items())[:10]:
        notices.append(f"[编码重复-允许] {label} 编码 {k[:50]} 出现 {v} 次 项目={name_by_code.get(k, '—')}")
    if len(dups) > 10:
        notices.append(f"[编码重复-允许] {label} 其余 {len(dups) - 10} 个重复编码略")
    for f in std_fields:
        n = sum(1 for r in rows if r[f] not in (None, ""))
        pct = n / max(len(rows), 1) * 100
        flag = " ⚠" if (f in NUMERIC_NAMES and pct < 80) else ""
        print(f"  「{f}」非空率: {n}/{len(rows)} ({pct:.1f}%){flag}")
        if flag:
            # 欠费表金额列空 = 该项目无此类欠费（正常业务含义），降级为提示不阻断
            notices.append(f"[非空率提示] {label}「{f}」仅 {pct:.1f}% 非空（空=无该类欠费，属正常）")


def style_output(ws):
    header_fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = header_fill
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        max_len = len(str(cell.value or ""))
        for r in range(2, min(ws.max_row, 101) + 1):
            v = ws.cell(row=r, column=c).value
            if v is not None:
                max_len = max(max_len, len(str(v)))
        ws.column_dimensions[get_column_letter(c)].width = min(max(max_len + 4, 12), 28)
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"


def main():
    print("=" * 70)
    print("第3步-2 欠费明细系标准化转换（依据 欠费明细标准.md v1.0）")
    print(f"时间: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}")
    months = resolve_month()
    print(f"月份批次（4表统一处理月）: {months['cur']}")

    out_dir = os.path.join(STD_DIR, months["cur"])   # 标准表按处理月分文件夹（2026-11-30 用户确定）
    os.makedirs(out_dir, exist_ok=True)
    # 台账属性回填（用户 2026-11-25 确定）：处理月快照 join profit_project_baseinfo
    ledger_batch, ledger = load_ledger_map()
    print(f"[台账回填] 快照批次 {ledger_batch}，台账项目 {len(ledger)} 个")
    for src_file, cfg in DEBT_TABLES.items():
        res = extract_one(src_file, cfg, months)
        if res is None:
            continue
        rows, std_fields, month = res
        print(f"  月份批次: {month}")
        # 2026-11-26 用户确定：仅目标月表额外回填业权属性（其余欠费表自带该列，不回填）
        extra = [OWNERSHIP_FIELD] if cfg["month_key"] == "target" else []
        out_fields = std_fields + list(LEDGER_FIELDS) + extra
        stats = enrich_rows(rows, ledger, src_file, notices,
                            fields=LEDGER_FIELDS + tuple(extra))
        print(f"  [台账匹配] {stats['匹配']}/{stats['总行']} 行，未匹配 {stats['未匹配']}（状态/进场/撤场留空）")
        # 考核属性权威口径覆盖（2026-11-26 用户确定）：台账接管后服务团队 > 欠费明细自带值
        ov = override_attr(rows, ledger)
        print(f"  [考核属性覆盖] 覆盖 {ov['覆盖']} 行，保留源值 {ov['保留源值']} 行，台账未匹配 {ov['未匹配']} 行")
        rows = filter_scope(rows, src_file)
        validate(rows, std_fields, src_file)
        out_wb = openpyxl.Workbook()
        ws = out_wb.active
        ws.title = cfg["sheet_out"]
        ws.append(["月份"] + out_fields)
        for rec in rows:
            ws.append([rec["月份"]] + [rec[f] for f in out_fields])
        style_output(ws)
        out_name = src_file.replace(".xlsx", "_标准.xlsx")
        out_path = os.path.join(out_dir, out_name)
        out_wb.save(out_path)
        out_wb.close()
        print(f"[输出] {out_path} 共{len(rows)}行")

    print("-" * 70)
    os.makedirs(LOG_DIR, exist_ok=True)
    log_path = os.path.join(LOG_DIR, "欠费标准化_异常清单.txt")
    with open(log_path, "w", encoding="utf-8") as fh:
        fh.write(f"欠费标准化异常清单  {datetime.datetime.now():%Y-%m-%d %H:%M:%S}\n")
        fh.write(f"月份批次: {months}\n")
        fh.write(f"异常总数: {len(anomalies)}（提示 {len(notices)} 条，提示不阻断）\n" + "=" * 70 + "\n")
        fh.write("\n".join(anomalies) if anomalies else "（无异常）")
        fh.write("\n\n---- 提示（不阻断） ----\n")
        fh.write("\n".join(notices) if notices else "（无提示）")
    for a in anomalies[:30]:
        print(a)
    for n in notices[:10]:
        print(n)
    print(f"[异常清单] 异常{len(anomalies)}条 / 提示{len(notices)}条 -> {log_path}")
    print(f"[结论] {'✅ 异常清零，可进入入库(step3_3)' if not anomalies else '⛔ 异常未清零，禁止入库，请人工处理后重跑'}")
    return 0 if not anomalies else 2


if __name__ == "__main__":
    sys.exit(main())
