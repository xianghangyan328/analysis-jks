# -*- coding: utf-8 -*-
r"""
重塑 第2步-2：纯净表标准化转换（字段映射 + 月份批次 + 校验）
==============================================================
依据标准: D:\rebuild profit\rules\monthly sample\纯净表标准.md (v1.1)
输入: std\pure_split\{今年|去年}{权责收支明细|半收付收支明细}.xlsx （step2_1 拆解产物）
输出: std\权责收支明细_标准.xlsx / 半收付收支明细_标准.xlsx + 异常清单日志

用法: python step2_2_pure_std.py [处理月YYYYMM]
      缺省: 上一个自然月；今年/去年表统一打处理月账期（2026-11-26 口径定稿）

原则: 任何异常（字段未命中/编码空/重复/数值解析失败/非空率偏低）全部计入异常清单，
      异常未清零 exit 2，不得进入 step2_3 入库。
"""
import os
import re
import sys
import io
import datetime

import openpyxl
from openpyxl.utils import get_column_letter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from ledger_match import load_ledger_map, enrich_rows, override_attr, LEDGER_FIELDS

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

SPLIT_DIR = r"D:\sandbox\analysis\profit\std\pure_split"
STD_DIR = r"D:\sandbox\analysis\profit\std"
LOG_DIR = os.path.join(STD_DIR, "logs")

SHEETS_TASKS = [
    # (拆解文件, sheet名, 输出标准表文件名, 输出sheet名)——今年/去年分文件（用户 2026-11-25 确定 4 表方案）
    ("今年权责收支明细.xlsx", "权责收支明细表", "今年权责收支明细_标准.xlsx", "quanze_cur"),
    ("去年权责收支明细.xlsx", "权责收支明细表", "去年权责收支明细_标准.xlsx", "quanze_prev"),
    ("今年半收付收支明细.xlsx", "半收付收支明细表", "今年半收付收支明细_标准.xlsx", "banshoufu_cur"),
    ("去年半收付收支明细.xlsx", "半收付收支明细表", "去年半收付收支明细_标准.xlsx", "banshoufu_prev"),
]

# 字段定义: 标准名 -> (别名列表, 排除关键词列表)
FIELD_DEFS = {
    "权责收支明细表": {
        "区域":               (["区域"], []),
        "立项编码":           (["立项编码"], ["属地化"]),
        "考核项目":           (["考核项目"], []),
        "法人公司":           (["法人公司"], []),
        "折让金额":           (["折让金额"], []),
        "考核属性":           (["考核属性"], []),
        "业权属性":           (["业权属性"], ["服务权属"]),
        "营业收入":           (["营业收入"], ["其中"]),
        "营业成本":           (["营业成本", "营业成本合计"], []),
        "月租停车收入":       (["月租停车收入"], []),
        "临停收入":           (["临停收入"], []),
        "能源服务收入":       (["能源服务收入"], []),
        "业务外包成本":       (["业务外包成本"], []),
        "项目自有人力":       (["项目自有人力"], []),
        "工程费用":           (["工程费用"], []),
        "能耗成本":           (["能耗成本"], []),
        "管理费用":           (["管理费用"], ["总部管理费", "其中人力", "销售费用"]),
        "考核净利润未含管理费": (["考核净利润未含管理费"], []),
    },
    "半收付收支明细表": {
        "区域":               (["区域"], []),
        "立项编码":           (["立项编码"], ["属地化"]),
        "考核项目":           (["考核项目"], []),
        "法人公司":           (["法人公司"], []),
        "考核属性":           (["考核属性"], []),
        "累计回收现金收入不含税": (["累计回收现金收入（不含税）"], []),
        "累计回收现金收入含税":   (["累计回收现金收入（含税）"], []),
        "非经常性收入":           (["非经常性损益-收入"], []),
        "支出小计":               (["支出小计"], []),
        "销售费用":               (["销售费用"], []),
        "管理费用":               (["管理费用"], []),
        "财务费用":               (["财务费用"], []),
        "所得税":                 (["所得税不含管理费", "所得税"], []),  # 项目/区域瀑布链条用不含管理费口径，才能闭合到考核净利润未含管理费
        "考核净利润未含管理费":   (["考核净利润未含管理费"], []),
    },
}
NUMERIC_FIELDS = {"折让金额", "营业收入", "营业成本", "月租停车收入", "临停收入", "能源服务收入",
                  "业务外包成本", "项目自有人力", "工程费用", "能耗成本", "管理费用",
                  "考核净利润未含管理费", "累计回收现金收入不含税", "累计回收现金收入含税",
                  "非经常性收入", "支出小计", "销售费用", "管理费用", "财务费用", "所得税"}
MAX_SCAN_ROWS = 20

# 不入库的特殊行（用户 2026-11-25 确定 R1，跳过并记提示，不算异常）:
#   R1 汇总行: 立项编码为空（表尾合计/集团总部/空间调整/所得税调整等）
# 2026-11-27 用户更新：JKS999 区域净利润调整行（所得税调整，仅净利润有值）改为纳入标准表，
#   使区域公司数据表的净利润与纯净表区域合计（含调整行）一致；其考核属性为空，
#   不会进入据项目状态分析（业态白名单）与住宅/政企利润分析；首页看板取数时显式排除。
SKIP_CODES = {None, ""}

# 标准范围排除项（2026-11-27 用户确定，取代原白名单）：只剔除「事业部及子公司」，
# 其余属性（住宅服务/政企服务/职能部门/空/其他/0 等）全部入库，由 H5 各视图自行过滤口径；
# 合计行已在 extract 阶段剔除，不在本步处理。
EXCLUDE_ATTRS = {"事业部及子公司"}

# 可缺省字段（用户 2026-11-25 确定）：源表没有该列时记提示不阻断，整列存 NULL
# （去年权责无「业权属性」列）
OPTIONAL_FIELDS = {"业权属性", "非经常性收入", "支出小计", "销售费用", "管理费用", "财务费用", "所得税"}


def clean_name(name):
    if name is None:
        return ""
    s = str(name).replace("\n", "").replace("\r", "").strip()
    s = re.sub(r"[（(][^)）]*[)）]", "", s).strip()
    return s


def resolve_month():
    """python step2_2_pure_std.py [处理月YYYYMM]；缺省=上一自然月。
    账期口径（用户 2026-11-26 确定）: 账期 = 本次处理月，今年/去年表统一打同一标签；
    数据年份归属由表文件本身（当年/去年）区分，不用 period_month 区分。"""
    args = [a.strip() for a in sys.argv[1:2] if a.strip()]
    if args and not re.match(r"^\d{6}$", args[0]):
        sys.exit(f"[ERROR] 处理月格式应为 YYYYMM: {args[0]}")
    today = datetime.date.today()
    y, m = (today.year - 1, 12) if today.month == 1 else (today.year, today.month - 1)
    proc_m = args[0] if args else f"{y}{m:02d}"
    return proc_m, proc_m  # 今年/去年统一处理月（保持调用处双返回值兼容）


def find_header_row(ws):
    for r in range(1, min(ws.max_row + 1, MAX_SCAN_ROWS)):
        vals = [str(ws.cell(row=r, column=c).value or "") for c in range(1, 6)]
        if "序号" in vals and "区域" in vals:
            return r
    return None


def resolve_cols(headers, field_defs, src_label, anomalies, notices):
    """三级匹配: 原始精确 → clean精确 → 包含(带排除)。返回 {标准名: 列号1-based}"""
    raw = [str(h or "").replace("\n", "").replace("\r", "").strip() for h in headers]
    cleaned = [clean_name(h) for h in headers]
    mapping = {}
    for field, (aliases, excludes) in field_defs.items():
        col = None
        for alias in aliases:  # 第1级 原始精确
            a = alias.replace("\n", "").replace("\r", "").strip()
            for i, r in enumerate(raw):
                if r == alias:
                    col = i + 1
                    break
            if col:
                break
        if col is None:  # 第2级 clean精确
            for alias in aliases:
                ac = clean_name(alias)
                for i, c in enumerate(cleaned):
                    if c == ac:
                        col = i + 1
                        break
                if col:
                    break
        if col is None:  # 第3级 包含+排除
            for alias in aliases:
                ac = clean_name(alias)
                if not ac:
                    continue
                for i, c in enumerate(cleaned):
                    if ac in c and not any(x in c for x in excludes):
                        col = i + 1
                        break
                if col:
                    break
        if col is None:
            if field in OPTIONAL_FIELDS:
                notices.append(f"[字段缺省] {src_label} 源表无「{field}」列（可缺省字段），该列存 NULL")
            else:
                anomalies.append(f"[字段未命中] {src_label} 标准字段「{field}」别名{aliases}未命中（排除了{excludes}），该列将全为空")
        mapping[field] = col
    return mapping


def row_tag(ctx):
    """异常信息统一附上行内编码/项目名（用户 2026-11-27 要求：异常须含行/项目/编码/错误）"""
    if not ctx:
        return ""
    return f" 编码={ctx.get('code') or '—'} 项目={ctx.get('name') or '—'}"


def parse_num(v, src_label, field, row, anomalies, ctx=None):
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").replace("，", "").strip()
    try:
        return float(s)
    except ValueError:
        anomalies.append(f"[数值异常] {src_label} 第{row}行{row_tag(ctx)}「{field}」无法解析: {v!r}")
        return None


def extract_one(src_file, sheet_name, std_fields, month, anomalies, notices):
    """返回 None=致命失败（文件/sheet/表头缺失），否则 rows 列表（可为空）"""
    path = os.path.join(SPLIT_DIR, src_file)
    label = f"{src_file}/{sheet_name}"
    if not os.path.exists(path):
        anomalies.append(f"[拆解产物缺失] {path}（请先运行 step2_1_pure_split.py）")
        return None
    wb = openpyxl.load_workbook(path, data_only=True)
    print(f"    [读取中] {path}（加载需数秒）", flush=True)
    if sheet_name not in wb.sheetnames:
        anomalies.append(f"[sheet缺失] {label}")
        return None
    ws = wb[sheet_name]
    header_row = find_header_row(ws)
    if header_row is None:
        anomalies.append(f"[表头未定位] {label} 前{MAX_SCAN_ROWS}行未找到「序号+区域」表头行")
        return None
    headers = [ws.cell(row=header_row, column=c).value for c in range(1, ws.max_column + 1)]
    col_map = resolve_cols(headers, FIELD_DEFS[sheet_name], label, anomalies, notices)
    if col_map.get("立项编码") is None:
        anomalies.append(f"[致命] {label} 立项编码列未命中，无法继续")
        return []

    rows = []
    skipped_empty = 0
    skipped_special = 0
    total = ws.max_row
    for r in range(header_row + 1, total + 1):
        if r % 50 == 0 or r == total:
            print(f"    [解析中] {r}/{total} 行", flush=True)
        c1 = ws.cell(row=r, column=1).value
        c2 = ws.cell(row=r, column=2).value
        if c1 is None and c2 is None:
            skipped_empty += 1
            continue
        # R1: 汇总行不入库（提示不计异常）；JKS999 调整行 2026-11-27 起纳入（见 SKIP_CODES 注释）。
        # 2026-11-27 二次更新：空编码行中「区域级所得税调整行」（考核项目非空、区域为真实区域名，
        # 去年表形态）同样纳入；仅继续剔除 区域为空/含合计总计/考核项目为空 的表尾汇总行。
        code_raw = ws.cell(row=r, column=col_map["立项编码"]).value
        code_str = str(code_raw).strip().upper() if code_raw is not None else ""
        if code_str in ("", "N/A", "#N/A") or code_str in SKIP_CODES:
            rg_raw = ws.cell(row=r, column=col_map["区域"]).value if col_map.get("区域") else None
            rg = str(rg_raw).strip() if rg_raw is not None else ""
            proj_raw = ws.cell(row=r, column=col_map["考核项目"]).value if col_map.get("考核项目") else None
            proj = str(proj_raw).strip() if proj_raw is not None else ""
            if proj and rg and "合计" not in rg and "总计" not in rg:
                pass  # 区域净利润调整行（去年表空编码形态），纳入
            else:
                skipped_special += 1
                continue
        # 2026-11-26 用户确定：白名单过滤移至台账考核属性覆盖之后（main 内 filter_scope）
        ctx = {"code": code_str, "name": ""}
        rec = {"月份": month}
        for f in std_fields:
            col = col_map[f]
            v = ws.cell(row=r, column=col).value if col else None
            if f in NUMERIC_FIELDS:
                rec[f] = parse_num(v, label, f, r, anomalies, ctx)
            else:
                rec[f] = str(v).strip() if v is not None and str(v).strip() else None
            if f == "考核项目":
                ctx["name"] = rec[f] or ""
        rows.append(rec)
    wb.close()
    print(flush=True)  # 结束同行刷新，换行
    print(f"[读取] {label}: 表头第{header_row}行, 有效行 {len(rows)}, "
          f"空行跳过 {skipped_empty}, 汇总行跳过 {skipped_special}（R1）"
          f"（考核属性过滤已移至台账覆盖后；JKS999 调整行已纳入）")
    return rows


def validate(rows, std_fields, label, anomalies, notices):
    codes = [r["立项编码"] for r in rows]
    empty_code = [i for i, c in enumerate(codes) if not c]
    for i in empty_code[:10]:
        name = rows[i].get("考核项目") or "—"
        if "调整" in name:
            notices.append(f"[空编码-允许] {label} 第{i + 2}数据行 编码=(空) 项目={name}"
                           f"（区域净利润调整行，2026-11-27 起纳入不计异常）")
            continue
        anomalies.append(f"[编码为空] {label} 第{i + 2}数据行 编码=(空) 项目={name}，请业务补录编码或确认该行")
    # 编码重复允许存在（用户 2026-11-25 确定：重复不影响），记提示不阻断
    dup = {}
    for c in codes:
        if c:
            dup[c] = dup.get(c, 0) + 1
    dups = {k: v for k, v in dup.items() if v > 1}
    name_by_code = {}
    for r in rows:
        name_by_code.setdefault(r["立项编码"], r.get("考核项目") or "—")
    for k, v in list(dups.items())[:10]:
        notices.append(f"[编码重复-允许] {label} 编码 {k[:50]} 出现 {v} 次 项目={name_by_code.get(k, '—')}")
    if len(dups) > 10:
        notices.append(f"[编码重复-允许] {label} 其余 {len(dups) - 10} 个重复编码略")
    for f in std_fields:
        n = sum(1 for r in rows if r[f] not in (None, ""))
        pct = n / max(len(rows), 1) * 100
        optional = f in OPTIONAL_FIELDS
        flag = " ⚠" if (f in NUMERIC_FIELDS and pct < 80 and not optional) else ""
        print(f"  「{f}」非空率: {n}/{len(rows)} ({pct:.1f}%){'（可缺省）' if optional else ''}{flag}")
        if flag:
            anomalies.append(f"[非空率偏低] {label}「{f}」仅 {pct:.1f}% 非空，请人工确认")


def write_std(path, sheet_title, std_fields, all_rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_title
    ws.append(["月份"] + std_fields)
    for rec in all_rows:
        ws.append([rec["月份"]] + [rec[f] for f in std_fields])
    from openpyxl.styles import PatternFill, Font, Alignment
    fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
    font = Font(bold=True, color="000000")
    for c in range(1, len(std_fields) + 2):
        cell = ws.cell(row=1, column=c)
        cell.fill, cell.font = fill, font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        max_len = len(str(cell.value or ""))
        for r in range(2, min(ws.max_row, 101) + 1):
            v = ws.cell(row=r, column=c).value
            if v is not None:
                max_len = max(max_len, len(str(v)))
        ws.column_dimensions[get_column_letter(c)].width = min(max(max_len + 4, 12), 28)
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb.save(path)
    print(f"[输出] {path} 共{len(all_rows)}行")


def is_adjust_row(rec):
    """区域净利润调整行：编码为空但考核项目含「调整」（去年表形态）；JKS999 是今年表形态。"""
    code = (rec.get("立项编码") or "").strip().upper()
    if code == "JKS999":
        return True
    return (not code) and ("调整" in (rec.get("考核项目") or ""))


def filter_scope(rows, label):
    """标准范围（2026-11-27 用户确定）：只剔除考核属性为「事业部及子公司」的行；
    合计行已在 extract 阶段剔除；住宅服务/政企服务/职能部门/空/其他 等属性全部入库。
    区域净利润调整行（JKS999 或空编码+考核项目含「调整」）始终保留。
    台账覆盖后源属性以覆盖值为准，体现台账权威口径。"""
    kept, skipped = [], {}
    for rec in rows:
        a = (rec.get("考核属性") or "").strip()
        if a in EXCLUDE_ATTRS and not is_adjust_row(rec):
            skipped[a] = skipped.get(a, 0) + 1
        else:
            kept.append(rec)
    msg = "，".join(f"{k}×{v}" for k, v in skipped.items()) if skipped else "无"
    print(f"  [范围过滤] {label}: 保留 {len(kept)}, 剔除事业部及子公司 {len(rows) - len(kept)}"
          f"（{msg}；合计行已在上一步剔除，净利润调整行保留）")
    return kept


def main():
    print("=" * 70)
    print("第2步-2 纯净表标准化转换（依据 纯净表标准.md v1.1）")
    print(f"时间: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}")
    this_m, last_m = resolve_month()
    print(f"月份批次（今年/去年统一处理月）: {this_m}")

    anomalies = []
    notices = []
    results = {}
    # 台账属性回填（用户 2026-11-25 确定）：处理月快照 join profit_project_baseinfo
    ledger_batch, ledger = load_ledger_map()
    print(f"[台账回填] 快照批次 {ledger_batch}，台账项目 {len(ledger)} 个")
    for src_file, sheet_name, out_name, sheet_title in SHEETS_TASKS:
        month = this_m if src_file.startswith("今年") else last_m
        std_fields = list(FIELD_DEFS[sheet_name].keys())
        rows = extract_one(src_file, sheet_name, std_fields, month, anomalies, notices)
        if rows is None:
            continue  # 致命异常已记录，跳过校验避免噪音
        print(f"  月份批次: {month}")
        stats = enrich_rows(rows, ledger, f"{src_file}/{sheet_name}", notices)
        print(f"  [台账匹配] {stats['匹配']}/{stats['总行']} 行，未匹配 {stats['未匹配']}（状态/进场/撤场留空）")
        # 考核属性权威口径覆盖（2026-11-26 用户确定）：台账接管后服务团队 > 纯净表自带值
        ov = override_attr(rows, ledger)
        print(f"  [考核属性覆盖] 覆盖 {ov['覆盖']} 行，保留源值 {ov['保留源值']} 行，台账未匹配 {ov['未匹配']} 行")
        rows = filter_scope(rows, f"{src_file}/{sheet_name}")
        validate(rows, std_fields, f"{src_file}/{sheet_name}", anomalies, notices)
        if out_name not in results:
            results[out_name] = (sheet_title, std_fields + list(LEDGER_FIELDS), [])
        results[out_name][2].extend(rows)

    out_dir = os.path.join(STD_DIR, this_m)   # 标准表按处理月（目标月）分文件夹（2026-11-30 用户确定）
    os.makedirs(out_dir, exist_ok=True)
    for out_name, (sheet_title, std_fields, all_rows) in results.items():
        write_std(os.path.join(out_dir, out_name), sheet_title, std_fields, all_rows)

    print("-" * 70)
    os.makedirs(LOG_DIR, exist_ok=True)
    log_path = os.path.join(LOG_DIR, "纯净表标准化_异常清单.txt")
    with open(log_path, "w", encoding="utf-8") as f:
        f.write(f"纯净表标准化异常清单  {datetime.datetime.now():%Y-%m-%d %H:%M:%S}\n")
        f.write(f"月份批次: 今年={this_m} 去年={last_m}\n")
        f.write(f"异常总数: {len(anomalies)}（提示 {len(notices)} 条，提示不阻断）\n" + "=" * 70 + "\n")
        f.write("\n".join(anomalies) if anomalies else "（无异常）")
        f.write("\n\n---- 提示（不阻断） ----\n")
        f.write("\n".join(notices) if notices else "（无提示）")
    for a in anomalies[:30]:
        print(a)
    if len(anomalies) > 30:
        print(f"... 其余 {len(anomalies) - 30} 条见 {log_path}")
    for n in notices[:10]:
        print(n)
    if len(notices) > 10:
        print(f"... 其余 {len(notices) - 10} 条提示见 {log_path}")
    print(f"[异常清单] 异常{len(anomalies)}条 / 提示{len(notices)}条 -> {log_path}")
    print(f"[结论] {'✅ 异常清零，可进入入库(step2_3)' if not anomalies else '⛔ 异常未清零，禁止入库，请人工处理后重跑'}")
    return 0 if not anomalies else 2


if __name__ == "__main__":
    sys.exit(main())
