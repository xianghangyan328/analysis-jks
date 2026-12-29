# -*- coding: utf-8 -*-
"""生成数据全量内嵌的离线 H5（2026-11-30 用户明确要求）。

内嵌范围：
① 所有账期的 rep_dims / rep_data(两种法人口径) / drill 明细索引；
② 基础数据全部表、全部月份、全部行 × 全部列（本地实现 /api/query）；
③ 页面当前调用的全部 GET 接口：tables / quality / dash / region_company(两种法人口径) /
   project_analysis(两种法人口径) / ac_data / ac_rule_get / files_list；
④ 右上角数据源表、标准数据文件的原始字节（Base64），离线仍可下载；
⑤ 系统设置保存接口在离线版改为内存态更新，不写库。

全部 /api/* 由内嵌数据应答，双击即开，无需服务器与 MySQL。"""
import sys, io, json, os, re, base64, urllib.request
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
import pymysql
import step7_1_h5_server as S  # 复用 BIZ/window_hits/METRICS/EXTRA/TABLES/DB_NAME/get_columns/_jsonify

BASE = "http://localhost:8899"
SRC = r"C:\Users\admin\CodeBuddy\AI Analysis\rebuild profit\h5\profit_query.html"


def get(path):
    return json.loads(urllib.request.urlopen(BASE + path).read().decode())


print("① 拉取全部接口与账期清单…")
tables_all = get("/api/tables")
MONTHS = sorted({str(m) for t in tables_all for m in t.get("months", []) if re.match(r"^\d{6}$", str(m))})
if not MONTHS:
    raise RuntimeError("未从 /api/tables 获取到账期清单")
MONTH = MONTHS[-1]
OUT = rf"C:\Users\admin\Desktop\据项目状态分析_全量内嵌_{MONTH}.html"
print(f"   账期：{', '.join(MONTHS)}（当前 {MONTH}）")

api = {
    "tables": tables_all,
    "tablesByMonth": {m: get(f"/api/tables?month={m}") for m in MONTHS},
    "dims": {m: get(f"/api/rep_dims?month={m}") for m in MONTHS},
    "rep": {m: {mode: get(f"/api/rep_data?month={m}&legal_mode={mode}")
                for mode in ("exclude", "all")} for m in MONTHS},
    "repUnmatched": {m: {mode: get(f"/api/rep_unmatched?month={m}&legal_mode={mode}")
                         for mode in ("exclude", "all")} for m in MONTHS},  # 异常数据下钻（2026-12-03 新增路由同步内嵌）
    "quality": {m: get(f"/api/quality?month={m}") for m in MONTHS},
    "dash": {m: get(f"/api/dash?month={m}") for m in MONTHS},
    # 区域公司表在线默认 legal_mode=exclude，离线必须同样内嵌两种口径；
    # 2026-12-11 修复：此前只取缺省 all，导致离线默认视图与在线过滤法人结果不一致（四川去年三项实测不同）。
    "regionCompany": {m: {mode: get(f"/api/region_company?month={m}&legal_mode={mode}")
                          for mode in ("exclude", "all")} for m in MONTHS},
    "projectAnalysis": {m: {mode: get(f"/api/project_analysis?month={m}&legal_mode={mode}")
                            for mode in ("exclude", "all")} for m in MONTHS},
    "acData": {m: get(f"/api/ac_data?month={m}") for m in MONTHS},
    "orgTree": {m: get(f"/api/org_tree?month={m}") for m in MONTHS},
    "waterfall": {m: get(f"/api/waterfall?month={m}") for m in MONTHS},
    "filesList": {m: get(f"/api/files_list?month={m}") for m in MONTHS},
}
rules = {t: get(f"/api/ac_rule_get?table={t}") for t in ("sector", "metric", "region", "legal")}
# 拆分规则（2026-12-24 新增）：规则配置 + 每个启用规则的 rep_data（含 tag_data，供离线筛选/二级行/钻取）
split_rules = get("/api/split_rules")
rep_rule = {}
for _r in (split_rules.get("rules") or []):
    if not _r.get("enabled") or not any(t.get("enabled") for t in (_r.get("tags") or [])):
        continue
    _code = _r["code"]
    rep_rule[_code] = {m: {mode: get(f"/api/rep_data?month={m}&legal_mode={mode}&rule={_code}")
                           for mode in ("exclude", "all")} for m in MONTHS}
api["repRule"] = rep_rule
print(f"   拆分规则：{[(r['code'], r['name']) for r in (split_rules.get('rules') or [])]}（内嵌 rep_data：{list(rep_rule)}）")
print("   接口清单已拉取完成")

print("② 生成各账期 drill 明细（复用服务端聚合逻辑，全量口径）…")
conn = pymysql.connect(host=S.MYSQL_HOST, port=S.MYSQL_PORT, user=S.MYSQL_USER,
                       password=S.MYSQL_PASSWORD, database=S.DB_NAME, charset="utf8mb4",
                       cursorclass=pymysql.cursors.DictCursor)
cur = conn.cursor()

locs = {}
for m, (pk, ck, col) in S.METRICS.items():
    locs[f"{m}_prev"] = (pk, col, "")
    locs[f"{m}_cur"] = (ck, col, "")
for ek, (tk, col, extra) in S.EXTRA.items():
    locs[ek] = (tk, col, extra)
combos = {}
for out, (tk, col, extra) in locs.items():
    combos.setdefault((S.TABLES[tk]["table"], extra), set()).add(col)

tbls = {}
for mon in MONTHS:
    Y = int(mon[:4])
    per_month = {}
    for (tb, extra), cols in combos.items():
        cur.execute(f"SHOW COLUMNS FROM `{S.DB_NAME}`.`{tb}`")
        cs = {r["Field"] for r in cur.fetchall()}
        proj = "assess_project" if "assess_project" in cs else ("project_name" if "project_name" in cs else None)
        legal = "legal_company" if "legal_company" in cs else ("legal_entity" if "legal_entity" in cs else None)
        collist = ", ".join(f"`{c}`" for c in sorted(cols))
        proj_sel = f"`{proj}` AS proj" if proj else "'' AS proj"
        legal_sel = f"`{legal}` AS legal" if legal else "'' AS legal"
        cur.execute(
            f"SELECT lixiang_code, {proj_sel}, {legal_sel}, region, assess_attr, "
            f"project_status, entry_date, exit_date, {collist} "
            f"FROM `{S.DB_NAME}`.`{tb}` WHERE period_month = %s {extra}", (mon,))
        rows, keys = [], {}
        for r in cur.fetchall():
            biz = S.BIZ.get((r["assess_attr"] or "").strip())
            rg = (r["region"] or "").strip()
            if not biz or not rg:
                continue
            st = (r["project_status"] or "").strip()
            hits = S.window_hits(st, r["entry_date"], r["exit_date"], Y)
            if not hits:
                continue
            seen, parts = set(), []
            for p in (r["legal"] or "").split(","):
                p = p.strip()
                if p and p not in seen:
                    seen.add(p)
                    parts.append(p)
            idx = len(rows)
            rows.append({"c": r["lixiang_code"], "n": r["proj"] or "", "l": ",".join(parts),
                         "s": st, "e": str(r["entry_date"] or ""), "x": str(r["exit_date"] or ""),
                         "v": {c: round(float(r[c] or 0.0), 2) for c in cols}})
            for w in hits:
                keys.setdefault(f"{mon}|{biz}|{st}|{w}|{rg}", []).append(idx)
        per_month[tb] = {"rows": rows, "keys": keys}
    tbls[mon] = per_month
    print(f"   {mon}: " + " / ".join(f"{tb.split('.')[-1]} {v['rows'].__len__()}行" for tb, v in per_month.items()))

drill_idx = {}
for out, (tk, col, extra) in locs.items():
    drill_idx[out] = {"tb": S.TABLES[tk]["table"], "col": col}

print("③ 内嵌基础数据（全部表 × 全部月份 × 全列）…")
base = {}
for tid, cfg in S.TABLES.items():
    cols = S.get_columns(cur, cfg["table"])
    names = [n for n, _ in cols]
    cur.execute(f"SELECT {', '.join('`' + c + '`' for c in names)} "
                f"FROM `{S.DB_NAME}`.`{cfg['table']}` "
                f"ORDER BY {', '.join(f'`{c}`' for c in ('period_month', 'region', 'lixiang_code') if c in names)}")
    rows = [[S._jsonify(v) for v in r.values()] for r in cur.fetchall()]
    options = {}
    for f in cfg["filters"]:
        if f not in names:
            continue
        i = names.index(f)
        options[f] = sorted({str(r[i]) for r in rows if r[i] not in (None, "")})
    base[tid] = {"label": cfg["label"], "columns": names,
                 "col_labels": {n: l for n, l in cols},
                 "money_keys": sorted(n for n in names if n in S.MONEY_KEYS),
                 "search": cfg["search"], "filters": cfg["filters"],
                 "legal_col": cfg["legal_col"], "rows": rows, "options": options}
    print(f"   {tid}（{cfg['label']}）: {len(rows)} 行 × {len(names)} 列")

kws = S.load_legal_kws(cur, "exclude")
# 项目标签映射（拆分规则离线钻取/未匹配过滤用）：{月份: {立项编码: {字段: 0/1}}}
tag_fields = [f for f, _ in S.split_tag_fields(cur)]
tag_rows = {}
if tag_fields:
    for mon in MONTHS:
        cur.execute("SELECT lixiang_code, " + ", ".join("`" + f + "`" for f in tag_fields)
                    + f" FROM `{S.DB_NAME}`.`profit_project_tag` WHERE period_month = %s", (mon,))
        tag_rows[mon] = {r["lixiang_code"]: {f: (1 if r[f] else 0) for f in tag_fields}
                         for r in cur.fetchall()}
    print("   标签映射：" + "；".join(f"{m} {len(tag_rows[m])} 个编码" for m in MONTHS))

# ── 离线瀑布图（2026-12-24 修复）：预计算 全部区域 / 区域公司 / 片区 / 项目 四级范围 ──
print("   预计算离线瀑布图（全部区域/区域/片区/项目）…")
WF_T = {
    "qc": ("profit_pure_quanze_pnl_cur",
           ["revenue", "outsourcing_cost", "own_labor_cost", "engineering_cost", "energy_cost", "energy_service_income"], ""),
    "qp": ("profit_pure_quanze_pnl_prev",
           ["revenue", "outsourcing_cost", "own_labor_cost", "engineering_cost", "energy_cost", "energy_service_income"], ""),
    "bc": ("profit_pure_banshoufu_pnl_cur",
           ["cash_income_incl_tax", "cash_income_excl_tax", "nonrecurring_income", "expense_subtotal",
            "sales_expense", "management_expense", "finance_expense", "income_tax", "assess_net_profit"], ""),
    "bp": ("profit_pure_banshoufu_pnl_prev",
           ["cash_income_incl_tax", "cash_income_excl_tax", "nonrecurring_income", "expense_subtotal",
            "sales_expense", "management_expense", "finance_expense", "income_tax", "assess_net_profit"], ""),
    "dc": ("profit_debt_cur", ["unreached_amount"], "AND TRIM(ownership_attr)='单一业权' AND TRIM(assess_attr)='政企服务'"),
    "dp": ("profit_debt_prev", ["unreached_amount"], "AND TRIM(ownership_attr)='单一业权'"),
    "dt": ("profit_debt_target", ["unreached_amount"], "AND TRIM(ownership_attr)='单一业权' AND TRIM(assess_attr)='政企服务'"),
    "db": ("profit_debt_before_prev", ["unreached_amount"], "AND TRIM(ownership_attr)='单一业权'"),
}


def wf_agg(mon, group_expr):
    """按分组列聚合 8 张瀑布图源表 → {分组值: {alias: {列: 值}}}"""
    out = {}
    for alias, (tb, cols, extra) in WF_T.items():
        sel = ", ".join(f"SUM(COALESCE(`{c}`,0)) AS `{c}`" for c in cols)
        cur.execute(f"SELECT {group_expr} AS gk, {sel} FROM `{S.DB_NAME}`.`{tb}` "
                    f"WHERE period_month=%s {extra} GROUP BY {group_expr}", (mon,))
        for r in cur.fetchall():
            k = r["gk"]
            if k is None:
                continue
            out.setdefault(k, {})[alias] = {c: float(r[c] or 0) for c in cols}
    return out


def wf_pack_row(agg):
    """与服务端 api_waterfall 的 pack/yoy 口径完全一致"""
    def g(alias, col):
        return float((agg.get(alias) or {}).get(col) or 0.0)

    def q_of(a):
        return {"revenue": g(a, "revenue"), "outsrc": g(a, "outsourcing_cost"), "labor": g(a, "own_labor_cost"),
                "eng": g(a, "engineering_cost"), "energy": g(a, "energy_cost"), "energy_in": g(a, "energy_service_income")}

    def b_of(a):
        return {"cash_incl": g(a, "cash_income_incl_tax"), "cash_excl": g(a, "cash_income_excl_tax"),
                "nonrec": g(a, "nonrecurring_income"), "subtotal": g(a, "expense_subtotal"),
                "sales": g(a, "sales_expense"), "mgmt": g(a, "management_expense"),
                "finance": g(a, "finance_expense"), "tax": g(a, "income_tax"),
                "profit": g(a, "assess_net_profit")}

    def pack(q, b, adj):
        cost_outsrc, cost_labor = q["outsrc"], q["labor"]
        cost_eng, cost_energy = q["eng"], q["energy"] - q["energy_in"]
        vat = b["cash_incl"] - b["cash_excl"]
        other_expense = b["subtotal"] - cost_labor - cost_outsrc - q["energy"] - cost_eng
        return {"revenue": q["revenue"], "cost_outsrc": cost_outsrc, "cost_labor": cost_labor,
                "cost_eng": cost_eng, "cost_energy": cost_energy,
                "energy_cost": q["energy"], "energy_service_income": q["energy_in"],
                "cost_total": cost_outsrc + cost_labor + cost_eng + cost_energy,
                "cash_incl": b["cash_incl"], "cash_excl": b["cash_excl"], "vat": vat,
                "nonrecurring_income": b["nonrec"], "expense_subtotal": b["subtotal"],
                "other_expense": other_expense, "sales_expense": b["sales"],
                "management_expense": b["mgmt"], "finance_expense": b["finance"],
                "income_tax": b["tax"], "bsf_profit": b["profit"],
                "adj_amount": adj, "bsf_adj": b["profit"] + adj}

    ucc, ucy = g("dc", "unreached_amount"), g("dp", "unreached_amount")
    ut, ub = g("dt", "unreached_amount"), g("db", "unreached_amount")
    cur_v = pack(q_of("qc"), b_of("bc"), ucc - ucy)
    prev_v = pack(q_of("qp"), b_of("bp"), ut - ub)
    cur_v["adj_cur_now"], cur_v["adj_cur_last1231"] = ucc, ucy
    prev_v["adj_prev_target"], prev_v["adj_prev_before1231"] = ut, ub
    keys = ("revenue", "cost_total", "cash_incl", "bsf_profit", "adj_amount", "bsf_adj")
    yoy = {k: round(cur_v[k] - prev_v[k], 2) for k in keys}
    yoy_rate = {k: (None if not prev_v[k] else round((cur_v[k] - prev_v[k]) / abs(prev_v[k]) * 100, 2))
                for k in keys}
    return {"cur": {k: round(v, 2) for k, v in cur_v.items()},
            "prev": {k: round(v, 2) for k, v in prev_v.items()},
            "yoy": yoy, "yoyRate": yoy_rate}


def wf_add(dst, src):
    for alias, vals in (src or {}).items():
        d = dst.setdefault(alias, {})
        for c, v in vals.items():
            d[c] = d.get(c, 0.0) + v


wf_zero = wf_pack_row({})
waterfall_data = {}
for mon in MONTHS:
    proj_agg = wf_agg(mon, "lixiang_code")
    reg_agg = wf_agg(mon, "region")
    wf_opt = (api["waterfall"].get(mon) or {}).get("options") or {}
    reg_opts = wf_opt.get("regions") or []
    all_agg = {}
    for rg in reg_opts:
        wf_add(all_agg, reg_agg.get(rg["name"]) or {})
    entry = {"all_regions": wf_pack_row(all_agg), "region": {}, "area": {}, "projects": {}}
    for rg in reg_opts:
        entry["region"][str(rg["id"])] = dict(label=rg["name"], **wf_pack_row(reg_agg.get(rg["name"]) or {}))
    ot = api["orgTree"].get(mon) or {}
    for reg in (ot.get("regions") or []):
        if not reg.get("id"):
            continue
        for a in (reg.get("areas") or []):
            ac = a.get("code") or ""
            area_agg = {}
            for p in (a.get("projects") or []):
                wf_add(area_agg, proj_agg.get(p.get("code")) or {})
            entry["area"][f"{reg['id']}:{ac}"] = dict(label=f"{reg['name']}·{a.get('name') or ac}",
                                                     **wf_pack_row(area_agg))
    pnames = {p["code"]: p["name"] for p in (wf_opt.get("projects") or [])}
    for code, nm in pnames.items():
        pa = proj_agg.get(code)
        if not pa or not any(v for vals in pa.values() for v in vals.values()):
            continue
        entry["projects"][code] = dict(label=nm or code, **wf_pack_row(pa))
    waterfall_data[mon] = entry
    print(f"   {mon}: 区域 {len(entry['region'])} / 片区 {len(entry['area'])} / 项目 {len(entry['projects'])}")
conn.close()

print("④ 内嵌数据源表 / 标准数据原始文件 / 月会报告 PPT（Base64）…")
files_b64, raw_bytes = {}, 0
for mon in MONTHS:
    fl = api["filesList"][mon]
    for kind, directory, arr in (("source", fl.get("source_dir", ""), fl.get("source", [])),
                                 ("std", fl.get("std_dir", ""), fl.get("std", [])),
                                 ("annotate", fl.get("annotate_dir", ""), fl.get("annotate", []))):
        for f in arr:
            p = os.path.join(directory, f["name"])
            if not os.path.isfile(p):
                print(f"   [跳过] 文件不存在：{p}")
                continue
            with open(p, "rb") as fp:
                data = fp.read()
            raw_bytes += len(data)
            files_b64[f"{kind}|{mon}|{f['name']}"] = base64.b64encode(data).decode("ascii")
    # 离线版 PPT 仅内嵌当前最新账期的已填数成稿（避免每个月份都塞一份 49MB 文件）；
    # 其余月份的 PPT 清单项移除，离线面板不显示无法下载的 PPT。
    if mon != MONTH:
        fl["ppt"] = []
# 渲染最新账期 PPT 并内嵌（2026-12-28 用户确定：离线版提前渲染好带在身上）
import ppt_render as P
try:
    ppt_blob, ac_m = P.render_ppt(MONTH)
    ppt_name = f"月会报告_已填数_{MONTH}.pptx"
    api["filesList"][MONTH]["ppt"] = [
        {"name": ppt_name, "kind": "ppt_rendered", "size": len(ppt_blob),
         "mtime": "离线内嵌成稿", "tip": f"生成离线文件时预渲染（专业公司 AC：{ac_m}）"},
        {"name": os.path.basename(P.PPT_TEMPLATE), "kind": "ppt_template",
         "size": os.path.getsize(P.PPT_TEMPLATE), "mtime": "原版模板",
         "tip": "黄色高亮待填坐标的原版模板"},
    ]
    files_b64[f"ppt_rendered|{MONTH}|{ppt_name}"] = base64.b64encode(ppt_blob).decode("ascii")
    with open(P.PPT_TEMPLATE, "rb") as fp:
        files_b64[f"ppt_template|{MONTH}|{os.path.basename(P.PPT_TEMPLATE)}"] = base64.b64encode(fp.read()).decode("ascii")
    raw_bytes += len(ppt_blob) + os.path.getsize(P.PPT_TEMPLATE)
    print(f"   已内嵌月会报告 PPT：{ppt_name} + 原版模板（AC：{ac_m}）")
except Exception as e:
    print(f"   [警告] 月会报告 PPT 渲染失败，离线版不内嵌 PPT：{e}")
    for mon in MONTHS:
        api["filesList"][mon]["ppt"] = []
print(f"   已内嵌 {len(files_b64)} 个文件，原始大小 {raw_bytes / 1024 / 1024:.2f} MB")

EMBED = {"month": MONTH, "months": MONTHS, "api": api, "rules": rules, "kws": kws,
         "splitRules": split_rules, "tagRows": tag_rows, "tagFields": tag_fields,
         "waterfallData": waterfall_data, "waterfallZero": wf_zero,
         "tbls": tbls, "drillIdx": drill_idx, "base": base, "filesB64": files_b64}
embed_js = json.dumps(EMBED, ensure_ascii=False, separators=(",", ":"))

# 校验：各拆分规则 tag_data 各类别合计 == 全量 data（抽样核心指标）
print("⑤ 校验：拆分规则各类别合计 == 全量…")
rule_bad = 0
for _code, _byMonth in (api.get("repRule") or {}).items():
    for mon in MONTHS:
        for mode in ("exclude", "all"):
            resp = _byMonth[mon][mode]
            td = resp.get("tag_data") or {}
            for k, cell in (resp.get("data") or {}).items():
                for f in ("revenue_cur", "assess_net_profit_cur", "cash_income_incl_tax_cur", "bsf_net_profit_yoy_amt_v"):
                    a = float(cell.get(f) or 0.0)
                    b = sum(float((td[g].get(k) or {}).get(f) or 0.0) for g in td)
                    if abs(a - b) > 0.05:
                        rule_bad += 1
                        if rule_bad <= 5:
                            print(f"   FAIL 规则{_code} {mon} {mode} {k} {f}: tag合计={b} 全量={a}")
print(f"   拆分规则校验完成，不一致 {rule_bad} 处 {'✅' if rule_bad == 0 else '❌'}")

print("⑤ 校验：内嵌 drill 合计 == rep_data 键值（all 口径抽样）…")
bad = 0
for mon in MONTHS:
    d = api["rep"][mon]["all"]["data"]
    for out, loc in drill_idx.items():
        m, _, s = out.rpartition("_")
        for k, c in list(d.items()):
            if k.startswith("__"):
                continue  # __unmatched__ 为异常行聚合（drill 明细只含匹配行，不参与此校验；异常明细由 repUnmatched 内嵌）
            v = c.get(out)
            if v is None:
                continue
            tb = tbls[mon][loc["tb"]]
            tot = round(sum(tb["rows"][i]["v"].get(loc["col"], 0.0)
                            for i in tb["keys"].get(f"{mon}|{k}", [])), 2)
            if abs(tot - v) > 0.02:
                bad += 1
                print(f"   FAIL {mon} {out} {k}: drill={tot} rep={v}")
            break
print(f"   校验完成，不一致 {bad} 处 {'✅' if bad == 0 else '❌'}")

print("⑥ 注入 fetch shim 并写出桌面 H5 …")
html = open(SRC, encoding="utf-8").read()
# 内联中国地图数据 + 区域配置脚本（离线单文件必须自包含）
for _name in ("echarts.min.js", "echarts-gl.min.js", "china_geo_data.js",
              "china_map_data.js", "dash_map_config.js"):
    _p = os.path.join(os.path.dirname(SRC), _name)
    if os.path.isfile(_p):
        _data = open(_p, encoding="utf-8").read()
        html = html.replace(f'<script src="{_name}"></script>',
                            "<script>\n" + _data + "\n</script>")
    else:
        print(f"   [警告] 未找到 {_name}，离线地图将不可用")
shim = """<script>
/* ══ 数据全量内嵌离线版（make_embed_h5.py 生成）══ 全部 /api/* 由内嵌数据应答 */
const EMBED = %s;
const qp = u => Object.fromEntries(new URLSearchParams(String(u).split("?")[1] || ""));
const rsp = o => Promise.resolve({ ok: true, status: 200, json: () => Promise.resolve(o) });
const monOf = q => (q.month && EMBED.months.includes(q.month)) ? q.month : EMBED.month;
const DRILL_CN = { revenue: "营业收入", operating_cost: "营业成本合计", outsourcing_cost: "业务外包成本", own_labor_cost: "项目自有人力",
  engineering_cost: "工程成本", energy_service_income: "能源服务收入", energy_cost: "能耗成本",
  assess_net_profit: "考核净利润（未含管理费）", cash_income_incl_tax: "累计回收现金收入（含税）",
  bsf_net_profit: "半收付净利润（调整账期前）", discount: "折让金额" };
/* 拆分规则离线支持（2026-12-24）：规则定义 + 项目标签映射 → 互斥类别 */
function embedRuleDef(mon, code) {
  const rr = EMBED.api && EMBED.api.repRule && EMBED.api.repRule[code];
  if (!rr) return null;
  const mm = rr[mon] || rr[EMBED.month];
  if (!mm) return null;
  const any = mm["all"] || mm["exclude"];
  return any && any.rule ? any.rule : null;
}
function embedRuleGroup(rule, mon, code) {
  if (!rule) return "none";
  const tmap = (EMBED.tagRows && EMBED.tagRows[mon]) || {};
  const tv = tmap[code] || {};
  const fields = (rule.fields || []).map(f => Array.isArray(f) ? f[0] : f);
  const bits = fields.map(f => tv[f] ? "1" : "0").join("");
  const mm = rule.member_map || {};
  return mm[bits] || bits;
}
function embedDrillGroups(q) {
  const s = q.groups ? String(q.groups) : (q.group ? String(q.group) : "");
  return s ? s.split(",").map(x => x.trim()).filter(Boolean) : [];
}
/* 本地 /api/query：搜索/筛选/法人过滤(exclude|only|all)/排序/分页/金额汇总，与在线版字段结构一致 */
function queryLocal(u) {
  const q = qp(u);
  const T = EMBED.base[q.t];
  if (!T) return { error: "未知表: " + (q.t || "") };
  const idx = {}; T.columns.forEach((c, i) => idx[c] = i);
  let rows = T.rows, excluded = 0;
  const mode = q.legal_mode || "exclude";
  if (mode !== "all" && T.legal_col && EMBED.kws.length) {
    const li = idx[T.legal_col];
    const hit = r => EMBED.kws.some(kw => String(r[li] || "").includes(kw));
    excluded = rows.filter(hit).length;
    rows = mode === "only" ? rows.filter(hit) : rows.filter(r => !hit(r));
  }
  const s = (q.q || "").trim();
  if (s) {
    const sis = T.search.map(c => idx[c]).filter(i => i != null);
    rows = rows.filter(r => sis.some(i => String(r[i] == null ? "" : r[i]).includes(s)));
  }
  (T.filters || []).forEach(f => {
    const v = q["f_" + f];
    if (v) { const i = idx[f]; if (i != null) rows = rows.filter(r => String(r[i] == null ? "" : r[i]) === v); }
  });
  const oi = ["period_month", "region", "lixiang_code"].map(c => idx[c]).filter(i => i != null);
  rows = rows.slice().sort((a, b) =>
    oi.map(i => String(a[i] == null ? "" : a[i])).join("\\u0001")
      .localeCompare(oi.map(i => String(b[i] == null ? "" : b[i])).join("\\u0001"), "zh-CN"));
  const sums = {};
  T.money_keys.forEach(c => { const i = idx[c];
    sums[c] = rows.length ? Math.round(rows.reduce((t, r) => t + (Number(r[i]) || 0), 0) * 100) / 100 : null; });
  const page = Math.max(parseInt(q.page) || 1, 1), size = Math.min(Math.max(parseInt(q.size) || 15, 1), 500);
  const paged = rows.slice((page - 1) * size, page * size).map(r => {
    const o = {}; T.columns.forEach((c, i) => o[c] = r[i]); return o; });
  return { total: rows.length, page, size, excluded, legal: !!T.legal_col,
    columns: T.columns, col_labels: T.col_labels, money_keys: T.money_keys,
    sums, rows: paged, options: T.options };
}
function b64Blob(b64, kind) {
  const bin = atob(b64), arr = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
  return new Blob([arr], { type: (kind === "ppt_rendered" || kind === "ppt_template")
    ? "application/vnd.openxmlformats-officedocument.presentationml.presentation"
    : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}
/* 离线 ZIP 打包（store 不压缩）：CRC32 + 本地文件头 + 中央目录，与在线 /api/files_zip 结构一致 */
const CRC_T = (() => { const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) { let c = n;
    for (let k = 0; k < 8; k++) c = (c & 1) ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0; } return t; })();
function crc32(u8) { let c = 0xFFFFFFFF;
  for (let i = 0; i < u8.length; i++) c = CRC_T[(c ^ u8[i]) & 0xFF] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0; }
function zipStore(entries) {  // entries: [{name, u8}]
  const enc = new TextEncoder(), chunks = [], cd = [];
  let off = 0;
  const w = (arr) => { chunks.push(arr); off += arr.length; };
  entries.forEach(en => {
    const nb = enc.encode(en.name), crc = crc32(en.u8);
    const lh = new Uint8Array(30 + nb.length), dv = new DataView(lh.buffer);
    dv.setUint32(0, 0x04034b50, true); dv.setUint16(4, 20, true); dv.setUint16(6, 0x0800, true);
    dv.setUint16(8, 0, true); dv.setUint16(10, 0, true); dv.setUint16(12, 0, true);
    dv.setUint32(14, crc, true); dv.setUint32(18, en.u8.length, true);
    dv.setUint32(22, en.u8.length, true); dv.setUint16(26, nb.length, true); dv.setUint16(28, 0, true);
    lh.set(nb, 30); w(lh); w(en.u8);
    const cdh = new Uint8Array(46 + nb.length), cv = new DataView(cdh.buffer);
    cv.setUint32(0, 0x02014b50, true); cv.setUint16(4, 20, true); cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true); cv.setUint16(10, 0, true); cv.setUint16(12, 0, true);
    cv.setUint16(14, 0, true); cv.setUint32(16, crc, true); cv.setUint32(20, en.u8.length, true);
    cv.setUint32(24, en.u8.length, true); cv.setUint16(28, nb.length, true);
    cv.setUint32(42, off - en.u8.length - 30 - nb.length, true); cdh.set(nb, 46);
    cd.push(cdh);
  });
  const cdStart = off;
  cd.forEach(w);
  const eocd = new Uint8Array(22), ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true); ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true); ev.setUint32(12, off - cdStart, true);
  ev.setUint32(16, cdStart, true); w(eocd);
  return new Blob(chunks, { type: "application/zip" });
}
window.fetch = (url, init) => {
  const u = String(url), q = qp(u), mon = monOf(q);
  if (u.startsWith("/api/tables")) {
    const m = q.month;
    return rsp(m && EMBED.api.tablesByMonth[m] ? EMBED.api.tablesByMonth[m] : EMBED.api.tables);
  }
  if (u.startsWith("/api/rep_dims")) return rsp(EMBED.api.dims[mon] || EMBED.api.dims[EMBED.month]);
  if (u.startsWith("/api/org_tree")) return rsp(EMBED.api.orgTree[mon] || EMBED.api.orgTree[EMBED.month]);
  // 离线版仅内嵌「全部」范围；在线版支持区域/片区/项目切换
  if (u.startsWith("/api/waterfall")) {
    const base = EMBED.api.waterfall[mon] || EMBED.api.waterfall[EMBED.month] || {};
    const wf = EMBED.waterfallData && (EMBED.waterfallData[mon] || EMBED.waterfallData[EMBED.month]);
    if (!wf) return rsp(base);
    const mk = (scope, label, payload) => Object.assign(
      { month: mon, months: base.months || EMBED.months, scope: scope, label: label, options: base.options || {} },
      payload || EMBED.waterfallZero);
    const scope = q.scope || "all_regions";
    if (scope === "region") {
      const got = wf.region && wf.region[String(q.region_id)];
      return rsp(got ? mk("region", got.label, got) : mk("region", "", EMBED.waterfallZero));
    }
    if (scope === "area") {
      const got = wf.area && wf.area[String(q.region_id) + ":" + String(q.area_code)];
      return rsp(got ? mk("area", got.label, got) : mk("area", "", EMBED.waterfallZero));
    }
    if (scope === "project") {
      const code = String(q.project_code || "");
      const got = wf.projects && wf.projects[code];
      return rsp(got ? mk("project", got.label, got) : mk("project", code, EMBED.waterfallZero));
    }
    return rsp(mk("all_regions", "全部区域", wf.all_regions));
  }
  if (u.startsWith("/api/rep_data")) {
    const mode = q.legal_mode === "all" ? "all" : "exclude";
    if (q.rule) {
      const rr = EMBED.api && EMBED.api.repRule && EMBED.api.repRule[q.rule];
      const mm = rr && (rr[mon] || rr[EMBED.month]);
      if (mm && mm[mode]) return rsp(mm[mode]);  // 含 rule + tag_data
    }
    return rsp((EMBED.api.rep[mon] || EMBED.api.rep[EMBED.month])[mode]);
  }
  if (u.startsWith("/api/split_rules")) return rsp(EMBED.splitRules || { rules: [], fields: [] });
  if (u.startsWith("/api/split_rule_save")) {
    let payload = {};
    try { payload = JSON.parse((init && init.body) || "{}"); } catch (e) {}
    if (!EMBED.splitRules) EMBED.splitRules = { rules: [], fields: [] };
    EMBED.splitRules.rules = payload.rules || [];
    const ntags = EMBED.splitRules.rules.reduce((n, r) => n + ((r.tags || []).length), 0);
    return rsp({ saved: EMBED.splitRules.rules.length, tags: ntags });
  }
  if (u.startsWith("/api/rep_drill")) {
    const loc = EMBED.drillIdx[q.metric + "_" + q.sub];
    if (!loc) return rsp({ error: "该指标不支持明细穿透" });
    const tb = (EMBED.tbls[mon] || EMBED.tbls[EMBED.month])[loc.tb];
    let rows = (tb.keys[mon + "|" + q.key] || []).map(i => tb.rows[i]);
    if ((q.legal_mode || "exclude") !== "all")
      rows = rows.filter(r => !EMBED.kws.some(kw => (r.l || "").includes(kw)));
    const gp = embedDrillGroups(q);
    if (q.rule && gp.length) {
      const rdef = embedRuleDef(mon, q.rule);
      if (rdef) {
        const gset = {};
        gp.forEach(x => gset[x] = 1);
        rows = rows.filter(r => !!gset[embedRuleGroup(rdef, mon, r.c)]);
      }
    }
    const out = rows.map(r => ({ code: r.c, name: r.n, legal: r.l, status: r.s,
      entry: r.e, exit: r.x, value: (r.v[loc.col] != null ? r.v[loc.col] : 0) }))
      .sort((a, b) => Math.abs(b.value) - Math.abs(a.value));
    return rsp({ month: mon, key: q.key, metric: q.metric, sub: q.sub, table: loc.tb,
      rule: q.rule || "", group: q.group || "", groups: gp,
      value_label: DRILL_CN[q.metric] || "大业主未到账期金额",
      count: out.length, total: Math.round(out.reduce((s, r) => s + r.value, 0) * 100) / 100, rows: out });
  }
  if (u.startsWith("/api/rep_unmatched")) {
    const mode = q.legal_mode === "all" ? "all" : "exclude";
    const base = (EMBED.api.repUnmatched[mon] || EMBED.api.repUnmatched[EMBED.month])[mode];
    const gp = embedDrillGroups(q);
    if (q.rule && gp.length && base && base.groups) {
      const rdef = embedRuleDef(mon, q.rule);
      if (rdef) {
        const gset = {};
        gp.forEach(x => gset[x] = 1);
        const groups = base.groups.map(g => Object.assign({}, g, {
          rows: (g.rows || []).filter(r => !!gset[embedRuleGroup(rdef, mon, r.code)])
        })).filter(g => g.rows.length);
        return rsp(Object.assign({}, base, { groups }));
      }
    }
    return rsp(base);
  }
  if (u.startsWith("/api/quality")) return rsp(EMBED.api.quality[mon] || EMBED.api.quality[EMBED.month]);
  if (u.startsWith("/api/dash")) return rsp(EMBED.api.dash[mon] || EMBED.api.dash[EMBED.month]);
  if (u.startsWith("/api/region_company")) {
    const mode = q.legal_mode === "all" ? "all" : "exclude";
    return rsp((EMBED.api.regionCompany[mon] || EMBED.api.regionCompany[EMBED.month])[mode]);
  }
  if (u.startsWith("/api/project_analysis")) {
    const mode = q.legal_mode === "all" ? "all" : "exclude";
    return rsp((EMBED.api.projectAnalysis[mon] || EMBED.api.projectAnalysis[EMBED.month])[mode]);
  }
  if (u.startsWith("/api/ac_data")) return rsp(EMBED.api.acData[mon] || EMBED.api.acData[EMBED.month]);
  if (u.startsWith("/api/ac_rule_get")) return rsp(EMBED.rules[q.table] || { table: q.table, rows: [] });
  if (u.startsWith("/api/ac_rule_save")) {
    let payload = {};
    try { payload = JSON.parse((init && init.body) || "{}"); } catch (e) {}
    if (EMBED.rules[payload.table]) EMBED.rules[payload.table].rows = payload.rows || [];
    return rsp({ table: payload.table, saved: (payload.rows || []).length });
  }
  if (u.startsWith("/api/files_zip")) {
    const parts = (q.files || "").split("|").filter(Boolean), entries = [];
    parts.forEach(p => { const i = p.indexOf(":"); if (i < 0) return;
      const kind = p.slice(0, i), name = p.slice(i + 1);
      const b64 = EMBED.filesB64[kind + "|" + mon + "|" + name];
      if (!b64) return;
      const bin = atob(b64), u8 = new Uint8Array(bin.length);
      for (let j = 0; j < bin.length; j++) u8[j] = bin.charCodeAt(j);
      const dir = kind === "source" ? "数据源表/" : (kind === "std" ? "标准数据/" :
        (kind === "annotate" ? "核对标注版/" : "月会报告/"));
      entries.push({ name: dir + name, u8 }); });
    if (!entries.length) return rsp({ error: "所选文件均不在离线数据内" });
    const blob = zipStore(entries);
    return Promise.resolve({ ok: true, status: 200,
      headers: new Headers({ "X-Zip-Packed": String(entries.length), "X-Zip-Skipped": "" }),
      blob: () => Promise.resolve(blob) });
  }
  if (u.startsWith("/api/files_list")) return rsp(EMBED.api.filesList[mon] || EMBED.api.filesList[EMBED.month]);
  // 离线版 PPT 转换按钮：成稿已预渲染内嵌，直接回报完成（进度一闪而过，随后走 file_download 取内嵌文件）
  if (u.startsWith("/api/ppt_build") || u.startsWith("/api/ppt_status")) {
    const f = (EMBED.api.filesList[mon] || EMBED.api.filesList[EMBED.month] || {}).ppt || [];
    const item = f.find(x => x.kind === "ppt_rendered");
    if (!item) return rsp({ month: mon, status: "error", pct: 0, stage: "离线版未内嵌该月 PPT", error: "离线版未内嵌该月 PPT" });
    return rsp({ month: mon, status: "done", pct: 100, stage: "离线版预渲染成稿已就绪",
                 cached: true, name: item.name, size: item.size || 0 });
  }
  if (u.startsWith("/api/file_download")) {
    const b64 = EMBED.filesB64[q.kind + "|" + mon + "|" + q.name];
    if (!b64) return Promise.resolve({ ok: false });
    const blob = b64Blob(b64, q.kind);
    return Promise.resolve({ ok: true, status: 200, blob: () => Promise.resolve(blob) });
  }
  if (u.startsWith("/api/query")) return rsp(queryLocal(u));
  return rsp({ error: "离线版仅内嵌本批次数据" });
};
setTimeout(() => { try { showReport(); } catch (e) {} }, 400);  // 打开即进报表视图
</script>
""" % embed_js
html = html.replace("<script>", shim + "<script>", 1)
open(OUT, "w", encoding="utf-8").write(html)
print(f"✅ 已生成：{OUT}（{os.path.getsize(OUT) / 1024 / 1024:.2f} MB）")
