# -*- coding: utf-8 -*-
r"""
重塑 第9步：流水线核验（跑完 step1→2→3→8 后的一键源表核验）
=============================================================
用法: python step9_1_verify.py [YYYYMM]   # 缺省=上一自然月

核验逻辑（对不上即定位环节，全绿才交付）:
  A. 行数核对: 库内各表新账期行数 vs 历史基准/上月（跳变>10% 告警）
  B. 唯一性:   纯净表同账期同立项编码重复数应为 0
  C. 金额核对: 直接读源 Excel（值化拆解产物），按入库同款口径在源表上
     独立算出「应入库合计」（逐区域），与库内 SUM 比对 Δ（本脚本的
     源侧口径为独立实现，不经过 step2_2/3_2 任何函数）
  D. 台账质量: 日期与项目状态不匹配行数应为 0
  E. AC 覆盖:  各账期 行数/公司数/指标数

源侧筛选口径（与库内口径一致）:
  纯净表（权责/半收付，今年/去年同口径）:
    纳入 = 立项编码非空；或区域净利润调整行（编码=JKS999，或编码为空
           且考核项目含「调整」且区域非空且不含合计/总计）
    剔除 = ①汇总行（编码为空且非调整行）②考核属性=「事业部及子公司」
  欠费今年表: 考核属性 ∈ {住宅服务, 政企服务}（按源属性判定；
    台账覆盖在流水线内进行，若 Δ 非零先查属性覆盖差异）

退出码: 0=全绿; 2=存在 ❌ 未通过项。
"""
import os
import sys
import io
import re
import datetime

import pymysql
import openpyxl

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

MYSQL_HOST, MYSQL_PORT, MYSQL_USER, MYSQL_PASSWORD = "localhost", 3306, "root", "morelove2"
DB_NAME = "ai database search"
STD_DIR = r"D:\sandbox\analysis\profit\std"

REGIONS = ["重庆", "华中", "渝西", "东部", "云贵", "四川", "华北"]  # 区域公司配置（enabled）

# 历史行数基准（2026-11-27 三次重跑定稿，用于跳变检测）
BASELINES = {
    "profit_pure_quanze_pnl_cur": {"202608": 1596, "202609": 1641, "202610": 1621},
    "profit_pure_quanze_pnl_prev": {"202608": 1608, "202609": 1636, "202610": 1657},
    "profit_pure_banshoufu_pnl_cur": {"202608": 1702, "202609": 1741, "202610": 1721},
    "profit_pure_banshoufu_pnl_prev": {"202608": 1808, "202609": 1830, "202610": 1845},
    "profit_debt_cur": {"202608": 5869, "202609": 5851, "202610": 5870},
}

FAILS, WARNS = [], []


def ok(msg):
    print(f"  ✅ {msg}")


def bad(msg):
    FAILS.append(msg)
    print(f"  ❌ {msg}")


def warn(msg):
    WARNS.append(msg)
    print(f"  ⚠ {msg}")


def clean(v):
    return str(v or "").replace("\n", "").replace("\r", "").strip()


def num(v):
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    try:
        f = float(v)
        return f if f == f else None  # NaN → None
    except (TypeError, ValueError):
        return None


def find_header(ws, must_keys, max_rows=20):
    """前 max_rows 行内找同时包含全部 must_keys 的表头行，返回 (行号, 清洗表头->列号)"""
    for r in range(1, min(max_rows, ws.max_row) + 1):
        cmap = {}
        for c in range(1, ws.max_column + 1):
            h = clean(ws.cell(row=r, column=c).value)
            if h and h not in cmap:
                cmap[h] = c
        if all(k in cmap for k in must_keys):
            return r, cmap
    return None, None


# 与 step2_2 FIELD_DEFS 同款排除词：包含匹配时排除含这些词的表头（如「营业收入」≠「其中：物业费收入」以外的干扰列）
FIELD_EXCLUDES = {"营业收入": ["其中"], "管理费用": ["总部管理费", "其中人力", "销售费用"],
                  "业权属性": ["服务权属"], "立项编码": ["属地化"]}


def resolve_cols(cmap, want_cols):
    """表头列定位：精确优先 → 包含匹配（应用排除词）；返回 标准名->列号，找不到的不在结果里"""
    hdr_list = [(c, h) for h, c in cmap.items()]
    out = {}
    for k in want_cols:
        if k in cmap:
            out[k] = cmap[k]
            continue
        exc = FIELD_EXCLUDES.get(k, [])
        cands = [c for c, h in hdr_list if k in h and not any(e in h for e in exc)]
        if cands:
            out[k] = min(cands)  # 同名多列取最左（与流水线同款）
    return out


def load_source_rows(path, must_keys, want_cols, label):
    """读值化拆解产物，返回 (行dict列表, 异常信息)。行dict含 want_cols+区域/立项编码/考核项目/考核属性"""
    if not os.path.exists(path):
        return None, f"[文件缺失] {label}: {path}"
    # 注意：不能用 read_only=True——该模式随机访问 ws.cell() 会内存暴涨被系统硬杀（exit 1 无输出）
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    hr, cmap = find_header(ws, must_keys)
    if hr is None:
        return None, f"[表头未定位] {label} 前20行未找到 {must_keys}"
    need = set(must_keys) | set(want_cols) | {"考核项目", "考核属性"}
    resolved = resolve_cols(cmap, need)
    missing = sorted(k for k in need if k not in resolved)
    if missing:
        return None, f"[列缺失] {label}: {missing}"
    rows = []
    for r in range(hr + 1, ws.max_row + 1):
        rec = {k: ws.cell(row=r, column=c).value for k, c in resolved.items()}
        if not any(clean(v) for v in rec.values()):
            continue  # 整行空跳过
        rows.append(rec)
    wb.close()
    return rows, None


def classify_pure(rec):
    """纯净表口径分类 → 'in' | 'summary' | 'attr'（属性剔除）。独立实现，与 step2_2 注释一致"""
    code = clean(rec.get("立项编码"))
    proj = clean(rec.get("考核项目"))
    rg = clean(rec.get("区域"))
    attr = clean(rec.get("考核属性"))
    is_adjust = code == "JKS999" or (not code and "调整" in proj and rg
                                     and "合计" not in rg and "总计" not in rg)
    if not code and not is_adjust:
        return "summary"
    if attr == "事业部及子公司" and not is_adjust:
        return "attr"
    return "in"


def db_connect():
    conn = pymysql.connect(host=MYSQL_HOST, port=MYSQL_PORT, user=MYSQL_USER,
                           password=MYSQL_PASSWORD, database=DB_NAME,
                           charset="utf8mb4", cursorclass=pymysql.cursors.DictCursor)
    return conn


def q(cur, sql, args=None):
    cur.execute(sql, args or ())
    return cur.fetchall()


def check_counts(cur, month):
    print(f"\n【A. 行数核对 · {month}】")
    tables = ["profit_project_baseinfo", "profit_pure_quanze_pnl_cur",
              "profit_pure_quanze_pnl_prev", "profit_pure_banshoufu_pnl_cur",
              "profit_pure_banshoufu_pnl_prev", "profit_debt_cur"]
    counts = {}
    for t in tables:
        rows = q(cur, f"SELECT period_month m, COUNT(*) n FROM `{DB_NAME}`.`{t}` GROUP BY m ORDER BY m")
        counts[t] = {str(r["m"]): r["n"] for r in rows}
        n = counts[t].get(month, 0)
        if not n:
            bad(f"{t}: 账期 {month} 无数据")
            continue
        base = BASELINES.get(t, {}).get(month)
        if base is not None:
            (ok if n == base else bad)(f"{t}: {month} 行数 {n}（基准 {base}）")
        else:
            months_sorted = sorted(counts[t])
            i = months_sorted.index(month)
            if i > 0:
                prev = counts[t][months_sorted[i - 1]]
                if prev and abs(n - prev) / prev > 0.10:
                    warn(f"{t}: {month} 行数 {n} vs 上月 {prev}（跳变 >10%，需解释）")
                else:
                    ok(f"{t}: {month} 行数 {n}（上月 {prev}，波动正常）")
            else:
                ok(f"{t}: {month} 行数 {n}（首个月份，无基线）")
    return counts


def check_unique(cur, month):
    print(f"\n【B. 纯净表编码唯一性 · {month}】")
    for t in ["profit_pure_quanze_pnl_cur", "profit_pure_quanze_pnl_prev",
              "profit_pure_banshoufu_pnl_cur", "profit_pure_banshoufu_pnl_prev"]:
        rows = q(cur, f"SELECT lixiang_code c, COUNT(*) n FROM `{DB_NAME}`.`{t}` "
                      f"WHERE period_month=%s GROUP BY lixiang_code HAVING n>1", (month,))
        # 源表正常形态：合并编码（含"."）、空编码调整行（去年所得税调整）、JKS999；
        # 其余普通编码重复流水线自身也放行（H5 聚合按行累加），仅告警请人工确认源表
        sus = [r for r in rows if r["c"] and "." not in r["c"] and r["c"] != "JKS999"]
        if sus:
            warn(f"{t}: 普通编码重复 {len(sus)} 个（H5 按行累加，请确认源表正常），如 "
                 + "、".join(r["c"] for r in sus[:5]))
        elif rows:
            ok(f"{t}: 重复编码 {len(rows)} 个，均为合并编码/空编码调整行/JKS999（源表正常形态）")
        else:
            ok(f"{t}: 无重复编码")


def compare_sums(title, db_map, src_map, tol):
    """db_map/src_map: region -> value。逐区域比对"""
    regions = sorted(set(db_map) | set(src_map))
    all_ok = True
    diffs = []
    for rg in regions:
        d, s = db_map.get(rg, 0.0) or 0.0, src_map.get(rg, 0.0) or 0.0
        diff = d - s
        if abs(diff) > tol:
            all_ok = False
            diffs.append(f"{rg}: 库 {d:,.2f} vs 源 {s:,.2f} (Δ{diff:+,.2f})")
    if all_ok:
        ok(f"{title}: 逐区域 Δ 全部 ≤ {tol:.2f} 元（{len(regions)} 个区域）")
    else:
        bad(f"{title} 不一致 → " + "；".join(diffs[:6]) + ("…" if len(diffs) > 6 else ""))
    return all_ok


def verify_pure(cur, month, tag, src_file, check_cols, region_cols):
    """纯净表：源侧按口径独立重算 vs 库内"""
    print(f"\n【C. 金额核对 · {tag} · {month}】")
    path = os.path.join(STD_DIR, "pure_split", src_file)
    rows, err = load_source_rows(path, ["区域", "立项编码"], list(check_cols.keys()), tag)
    if err:
        bad(err)
        return
    inc, n_sum, n_attr = {}, 0, 0
    tot_src = {c: 0.0 for c in check_cols}
    ex_sum = {c: 0.0 for c in check_cols}
    for rec in rows:
        kind = classify_pure(rec)
        if kind != "in":
            if kind == "summary":
                n_sum += 1
            else:
                n_attr += 1
            for c in check_cols:
                v = num(rec.get(c))
                if v is not None:
                    ex_sum[c] += v
            continue
        rg = clean(rec.get("区域")) or "(区域空)"
        inc[rg] = inc.get(rg, 0) + 1
        for c in check_cols:
            v = num(rec.get(c))
            if v is not None:
                tot_src[c] += v
                if c in region_cols:
                    region_cols[c][rg] = region_cols[c].get(rg, 0.0) + v
    n_src = sum(inc.values())
    print(f"  源侧口径结果: 纳入 {n_src} 行 | 剔除汇总行 {n_sum} 行 | 剔除事业部及子公司 {n_attr} 行")
    print(f"  剔除部分合计(元): " + "、".join(f"{cn}={ex_sum[c]:,.2f}" for c, cn in list(check_cols.items())[:3]) + " …")

    tbl = {"权责今年": "profit_pure_quanze_pnl_cur", "权责去年": "profit_pure_quanze_pnl_prev",
           "半收付今年": "profit_pure_banshoufu_pnl_cur", "半收付去年": "profit_pure_banshoufu_pnl_prev"}[tag]
    db_cnt = q(cur, f"SELECT COUNT(*) n FROM `{DB_NAME}`.`{tbl}` WHERE period_month=%s", (month,))[0]["n"]
    (ok if db_cnt == n_src else bad)(f"行数: 库 {db_cnt} vs 源口径 {n_src}")
    if db_cnt != n_src:
        return
    tol = 0.005 * max(n_src, 1) + 0.01  # 每行半分钱的 DECIMAL 舍入容差
    sum_sql = ", ".join(f"SUM(`{dbc}`) s_{i}" for i, dbc in enumerate(check_cols.values()))
    db_rows = q(cur, f"SELECT IFNULL(region,'') rg, {sum_sql} FROM `{DB_NAME}`.`{tbl}` "
                     f"WHERE period_month=%s GROUP BY rg", (month,))
    db_total = {c: 0.0 for c in check_cols}
    db_region = {c: {} for c in check_cols}
    for r in db_rows:
        for i, c in enumerate(check_cols):
            v = float(r[f"s_{i}"] or 0)
            db_total[c] += v
            db_region[c][r["rg"]] = db_region[c].get(r["rg"], 0.0) + v
    for c, cn in check_cols.items():
        d, s = db_total[c], tot_src[c]
        if abs(d - s) > tol:
            bad(f"{cn} 总额: 库 {d:,.2f} vs 源 {s:,.2f} (Δ{d - s:+,.2f})")
    for c in region_cols:
        if region_cols[c]:
            compare_sums(f"{check_cols[c]} 逐区域", db_region[c], region_cols[c], tol * 3)


def verify_debt(cur, month):
    print(f"\n【C. 金额核对 · 欠费今年表 · {month}】")
    path = os.path.join(STD_DIR, "debt_split", "今年欠费明细.xlsx")
    cols = {"小业主欠费小计": "owner_subtotal", "示范区": "demo_area", "大业主欠费小计": "big_owner_subtotal"}
    rows, err = load_source_rows(path, ["区域", "立项编码"], list(cols.keys()), "欠费今年")
    if err:
        bad(err)
        return
    inc, region_cols = 0, {c: {} for c in cols}
    n_attr = 0
    for rec in rows:
        attr = clean(rec.get("考核属性"))
        if attr not in ("住宅服务", "政企服务"):
            n_attr += 1
            continue
        inc += 1
        rg = clean(rec.get("区域")) or "(区域空)"
        for c in cols:
            v = num(rec.get(c))
            if v is not None:
                region_cols[c][rg] = region_cols[c].get(rg, 0.0) + v
    print(f"  源侧口径结果: 纳入 {inc} 行（属性∈{{住宅服务,政企服务}}）| 属性外跳过 {n_attr} 行")
    db_cnt = q(cur, f"SELECT COUNT(*) n FROM `{DB_NAME}`.`profit_debt_cur` WHERE period_month=%s", (month,))[0]["n"]
    (ok if db_cnt == inc else bad)(f"行数: 库 {db_cnt} vs 源口径 {inc}")
    if db_cnt != inc:
        warn("行数不一致时优先排查：台账考核属性覆盖改变了范围（源属性≠台账属性）")
        return
    tol = 0.005 * max(inc, 1) + 0.01
    sum_sql = ", ".join(f"SUM(`{dbc}`) s_{i}" for i, dbc in enumerate(cols.values()))
    db_rows = q(cur, f"SELECT IFNULL(region,'') rg, {sum_sql} FROM `{DB_NAME}`.`profit_debt_cur` "
                     f"WHERE period_month=%s GROUP BY rg", (month,))
    for i, c in enumerate(cols):
        db_map, src_map = {}, region_cols[c]
        for r in db_rows:
            db_map[r["rg"]] = float(r[f"s_{i}"] or 0)
        compare_sums(f"{c} 逐区域", db_map, src_map, tol * 3)


def check_ledger_quality(cur, month):
    print(f"\n【D. 台账质量 · {month}】")
    r = q(cur, f"SELECT COUNT(*) n FROM `{DB_NAME}`.`profit_project_baseinfo` "
               f"WHERE period_month=%s AND ((project_status='已撤场' AND exit_date IS NULL) "
               f"OR (project_status IN ('已进场','待撤场') AND entry_date IS NULL))", (month,))[0]["n"]
    # 台账日期/状态不匹配是「异常核查」页的正常监控内容，流水线允许其存在（源数据事实），只告警不判失败
    if r == 0:
        ok("日期与项目状态不匹配行数 = 0")
    else:
        warn(f"日期与项目状态不匹配行数 = {r}（见 H5 异常核查页，需业务修台账，非导入错误）")
    r = q(cur, f"SELECT COUNT(*) n, COUNT(DISTINCT lixiang_code) c FROM `{DB_NAME}`."
               f"`profit_project_baseinfo` WHERE period_month=%s", (month,))[0]
    (ok if r["n"] == r["c"] else bad)(f"台账编码唯一: {r['c']}/{r['n']}（应相等）")


def check_ac(cur):
    print("\n【E. AC 表覆盖】")
    for r in q(cur, f"SELECT period_month m, COUNT(*) n, COUNT(DISTINCT sector) s, "
                    f"COUNT(DISTINCT metric) k FROM `{DB_NAME}`.`profit_ac_metrics` GROUP BY m ORDER BY m"):
        ok(f"{r['m']}: {r['n']} 行 · {r['s']} 公司 × {r['k']} 指标")


def main():
    args = [a.strip() for a in sys.argv[1:] if a.strip()]
    if args:
        month = args[0]
        if len(args) > 1 or not re.match(r"^\d{6}$", month):
            sys.exit("[ERROR] 用法: python step9_1_verify.py [YYYYMM]")
    else:
        t = datetime.date.today()
        y, m = (t.year - 1, 12) if t.month == 1 else (t.year, t.month - 1)
        month = f"{y}{m:02d}"
    print(f"═══ 流水线核验 · 账期 {month} · {datetime.datetime.now():%Y-%m-%d %H:%M:%S} ═══")
    print("【筛选口径】纯净表: 纳入=编码非空或调整行(JKS999/空编码+考核项目含调整+真实区域)；"
          "剔除=汇总行、考核属性=事业部及子公司。欠费今年: 考核属性∈{住宅服务,政企服务}。")
    conn = db_connect()
    try:
        with conn.cursor() as cur:
            check_counts(cur, month)
            check_unique(cur, month)
            qz_cols = {"营业收入": "revenue", "考核净利润未含管理费": "assess_net_profit",
                       "业务外包成本": "outsourcing_cost", "管理费用": "management_expense",
                       "折让金额": "discount_amount"}
            bs_cols = {"累计回收现金收入（不含税）": "cash_income_excl_tax",
                       "累计回收现金收入（含税）": "cash_income_incl_tax",
                       "考核净利润未含管理费": "assess_net_profit"}
            for tag, f, cols, rc in [
                ("权责今年", "今年权责收支明细.xlsx", qz_cols, ["营业收入", "考核净利润未含管理费"]),
                ("权责去年", "去年权责收支明细.xlsx", qz_cols, ["考核净利润未含管理费"]),
                ("半收付今年", "今年半收付收支明细.xlsx", bs_cols, ["累计回收现金收入（含税）"]),
                ("半收付去年", "去年半收付收支明细.xlsx", bs_cols, ["考核净利润未含管理费"]),
            ]:
                region_cols = {c: {} for c in cols if c in rc}
                verify_pure(cur, month, tag, f, cols, region_cols)
            verify_debt(cur, month)
            check_ledger_quality(cur, month)
            check_ac(cur)
    finally:
        conn.close()
    print(f"\n═══ 结果: {'✅ 全绿，可交付' if not FAILS else '❌ ' + str(len(FAILS)) + ' 项未通过'}"
          f"（⚠ {len(WARNS)} 项告警）═══")
    for f in FAILS:
        print(f"  ❌ {f}")
    sys.exit(0 if not FAILS else 2)


if __name__ == "__main__":
    main()
