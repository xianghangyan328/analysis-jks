# -*- coding: utf-8 -*-
r"""月会报告 PPT 自动填充（按《表格取数公式梳理》§十一口径）。

只读模板 D:\月会报告全年V1.0 - 利润部分.pptx，仅替换黄色高亮 run 的文本，
保留原字体/字号/颜色/对齐/单元格样式。供 H5 下载面板实时渲染与离线脚本共用。
"""
import io, os
from pptx import Presentation

PPT_TEMPLATE = r"D:\月会报告全年V1.0 - 利润部分.pptx"
LEGAL_MODE = "exclude"   # 默认过滤法人，与区域公司数据口径一致
REP_UN = True            # 勾选「加入异常数据」，与 H5 默认一致
RULE_CODE = "A"          # 拆分规则 A
REGS = ["重庆", "华中", "渝西", "东部", "云贵", "四川", "华北"]
ALLW = ["past", "prev", "cur", "none"]
ALLST = ["已进场", "已撤场", "待撤场", "未进场"]
F = "bsf_net_profit_yoy_amt_v"
C = "bsf_net_profit_cur_adj_v"
CASH_C, CASH_P = "cash_income_incl_tax_cur", "cash_income_incl_tax_prev"


def wan0(v):
    if v is None:
        return ""
    n = float(v) / 10000.0
    return ("-" if n < 0 else "") + format(abs(int(round(abs(n)))), ",")


def latest_ac_month(S, cur, month):
    """专业公司 AC 表：优先取 <= 数据月份的最新批次，否则取库内最新批次。"""
    cur.execute("SELECT DISTINCT period_month FROM `%s`.`profit_ac_metrics` "
                "WHERE period_month <= %%s ORDER BY period_month DESC LIMIT 1" % S.DB_NAME, (month,))
    r = cur.fetchone()
    if r:
        return r["period_month"]
    cur.execute("SELECT DISTINCT period_month FROM `%s`.`profit_ac_metrics` "
                "ORDER BY period_month DESC LIMIT 1" % S.DB_NAME)
    r = cur.fetchone()
    return r["period_month"] if r else month


def build_values(S, cur, month, ac_month=None):
    """按已确认口径计算 190 个黄色坐标 -> 文本值。"""
    rep = S.api_rep_data(cur, {"month": [month], "legal_mode": [LEGAL_MODE], "rule": [RULE_CODE]})
    data, td, u = rep["data"], rep["tag_data"], rep["data"].get("__unmatched__", {})
    if not rep.get("rule") or rep["rule"]["code"] != RULE_CODE:
        raise RuntimeError("拆分规则 A 未配置，无法生成月会报告 PPT")
    ac_month = ac_month or latest_ac_month(S, cur, month)
    ac = {}
    cur.execute("SELECT metric, sector, value FROM `%s`.`profit_ac_metrics` "
                "WHERE period_month=%%s" % S.DB_NAME, (ac_month,))
    for r in cur.fetchall():
        ac[(r["sector"], r["metric"])] = float(r["value"] or 0)

    vals = {}

    def h5_tot(dct, biz, fld, statuses, wins, regions, include_un=False):
        base = sum(float(dct.get(f"{biz}|{st}|{w}|{rg}", {}).get(fld) or 0)
                   for st in statuses for w in wins for rg in regions)
        return base + (float(u.get(fld) or 0) if (include_un and REP_UN) else 0)

    def biz_sum(biz, fld):
        return sum(float(c.get(fld) or 0) for k, c in data.items() if k.startswith(biz + "|"))

    # 第3页 P3-1
    vals[(3, 1, "a1")], vals[(3, 1, "b1")] = wan0(biz_sum("住宅", "revenue_cur")), wan0(biz_sum("住宅", "assess_net_profit_cur"))
    vals[(3, 1, "a2")], vals[(3, 1, "b2")] = wan0(biz_sum("政企", "revenue_cur")), wan0(biz_sum("政企", "assess_net_profit_cur"))
    for i, sector in enumerate(["E", "涪陵大酒店", "金令", "安保", "金易房"], 3):
        vals[(3, 1, f"a{i}")] = wan0(ac.get((sector, "营业收入"), 0))
        vals[(3, 1, f"b{i}")] = wan0(ac.get((sector, "净利润"), 0))

    # 第6页 P6-3
    un_global_f = float(u.get(F) or 0) if REP_UN else 0
    p6_un = {col: (float(td[grp].get("__unmatched__", {}).get(F) or 0) if REP_UN else 0)
             for col, grp in (("c", "is_highbeidi"), ("d", "is_price_adjust"), ("e", "none"))}
    p6_un.update({col: un_global_f for col in ("f", "g", "h", "i")})
    p6_cols = {
        "c": lambda rg: h5_tot(td["is_highbeidi"], "住宅", F, ["已进场"], ["past"], [rg]),
        "d": lambda rg: h5_tot(td["is_price_adjust"], "住宅", F, ["已进场"], ["past"], [rg]),
        "e": lambda rg: h5_tot(td["none"], "住宅", F, ["已进场"], ["past"], [rg]),
        "f": lambda rg: h5_tot(data, "住宅", F, ["已进场"], ["prev", "cur"], [rg]),
        "g": lambda rg: h5_tot(data, "住宅", F, ["已撤场"], ["cur"], [rg]),
        "h": lambda rg: h5_tot(data, "住宅", F, ["已撤场"], ["past", "prev"], [rg]),
        "i": lambda rg: h5_tot(data, "住宅", F, ["待撤场"], ALLW, [rg]),
    }
    for i, rg in enumerate(REGS, 1):
        vals[(6, 3, f"a{i}")] = wan0(h5_tot(data, "住宅", C, ALLST, ALLW, [rg], include_un=True))
        vals[(6, 3, f"b{i}")] = wan0(h5_tot(data, "住宅", F, ALLST, ALLW, [rg], include_un=True))
        for col, fn in p6_cols.items():
            vals[(6, 3, f"{col}{i}")] = wan0(fn(rg) + p6_un.get(col, 0))
    vals[(6, 3, "a8")] = wan0(h5_tot(data, "住宅", C, ALLST, ALLW, REGS, include_un=True))
    vals[(6, 3, "b8")] = wan0(h5_tot(data, "住宅", F, ALLST, ALLW, REGS, include_un=True))
    for col, fn in p6_cols.items():
        vals[(6, 3, f"{col}8")] = wan0(sum(fn(rg) for rg in REGS) + p6_un.get(col, 0))

    # 第7页 P7-1
    p7_groups = [("a", "b", "is_price_adjust"), ("c", "d", "is_highbeidi"), ("e", "f", "none")]
    p7_un = {}
    for ca, cb, grp in p7_groups:
        un = td[grp].get("__unmatched__", {}) if REP_UN else {}
        cash_yoy_un = float(un.get(CASH_C) or 0) - float(un.get(CASH_P) or 0)
        p7_un[ca] = cash_yoy_un
        p7_un[cb] = float(un.get(F) or 0) - cash_yoy_un

    def p7_cell(dct, rg):
        a = b = 0.0
        for st in ALLST:
            c = dct.get(f"住宅|{st}|past|{rg}", {})
            cash_yoy = float(c.get(CASH_C) or 0) - float(c.get(CASH_P) or 0)
            a += cash_yoy
            b += float(c.get(F) or 0) - cash_yoy
        return a, b

    for i, rg in enumerate(REGS, 1):
        for ca, cb, grp in p7_groups:
            a, b = p7_cell(td[grp], rg)
            vals[(7, 1, f"{ca}{i}")] = wan0(a + p7_un[ca])
            vals[(7, 1, f"{cb}{i}")] = wan0(b + p7_un[cb])
    for ca, cb, grp in p7_groups:
        a_sum = sum(p7_cell(td[grp], rg)[0] for rg in REGS)
        b_sum = sum(p7_cell(td[grp], rg)[1] for rg in REGS)
        vals[(7, 1, f"{ca}8")] = wan0(a_sum + p7_un[ca])
        vals[(7, 1, f"{cb}8")] = wan0(b_sum + p7_un[cb])

    # 第8页 P8-3
    p8_cols = {
        "c": lambda rg: h5_tot(data, "政企", F, ["已进场"], ["past"], [rg]),
        "d": lambda rg: h5_tot(data, "政企", F, ["已进场"], ["prev", "cur"], [rg]),
        "e": lambda rg: h5_tot(data, "政企", F, ["已撤场"], ["cur"], [rg]),
        "f": lambda rg: h5_tot(data, "政企", F, ["已撤场"], ["past", "prev"], [rg]),
        "g": lambda rg: h5_tot(data, "政企", F, ["待撤场"], ALLW, [rg]),
    }
    for i, rg in enumerate(REGS, 1):
        vals[(8, 3, f"a{i}")] = wan0(h5_tot(data, "政企", C, ALLST, ALLW, [rg], include_un=True))
        vals[(8, 3, f"b{i}")] = wan0(h5_tot(data, "政企", F, ALLST, ALLW, [rg], include_un=True))
        for col, fn in p8_cols.items():
            vals[(8, 3, f"{col}{i}")] = wan0(fn(rg) + un_global_f)
    vals[(8, 3, "a8")] = wan0(h5_tot(data, "政企", C, ALLST, ALLW, REGS, include_un=True))
    vals[(8, 3, "b8")] = wan0(h5_tot(data, "政企", F, ALLST, ALLW, REGS, include_un=True))
    for col, fn in p8_cols.items():
        vals[(8, 3, f"{col}8")] = wan0(sum(fn(rg) for rg in REGS) + un_global_f)
    return vals, ac_month


def render_ppt(month, ac_month=None, out_path=None, progress=None):
    """按数据月份实时填充模板；返回 (PPT bytes, ac_month)，out_path 给定则同时写盘。
    progress(pct, stage) 可选，供 H5「生成月会报告 PPT」显示进度。"""
    import step7_1_h5_server as S
    if progress:
        progress(5, "连接数据库、读取当月数据…")
    conn = S.get_conn()
    try:
        cur = conn.cursor()
        vals, ac_month = build_values(S, cur, month, ac_month)
    finally:
        conn.close()
    if progress:
        progress(45, "读取模板、填充 190 个黄色坐标…")
    prs = Presentation(PPT_TEMPLATE)
    filled, missing = 0, []
    for si, ti in ((3, 1), (6, 3), (7, 1), (8, 3)):
        tbl = prs.slides[si - 1].shapes[ti - 1].table
        for row in tbl.rows:
            for cell in row.cells:
                for para in cell.text_frame.paragraphs:
                    for r in para.runs:
                        if "a:highlight" in r._r.xml and "FFFF00" in r._r.xml.upper():
                            k = r.text.strip()
                            if (si, ti, k) not in vals:
                                missing.append((si, ti, k))
                            else:
                                r.text = vals[(si, ti, k)]
                                filled += 1
        if progress:
            progress(45 + (si - 2) * 10, f"已填充第 {si} 页…")
    if missing or filled != 190:
        raise RuntimeError(f"PPT 黄色坐标填充异常：写入 {filled} 个，未匹配 {missing[:10]}")
    if progress:
        progress(90, "保存并打包 PPT…")
    buf = io.BytesIO()
    prs.save(buf)
    data = buf.getvalue()
    if out_path:
        with open(out_path, "wb") as f:
            f.write(data)
    if progress:
        progress(100, "生成完成")
    return data, ac_month
