# -*- coding: utf-8 -*-
r"""
台账属性回填共享模块（2026-11-25 用户确定）
==========================================================
所有业务表（纯净 4 张 + 欠费 4 张）按 lixiang_code 匹配 profit_project_baseinfo，
把处理月的 项目状态/进场时间/撤场时间 回填到标准 Excel 和 MySQL（快照语义，
与旧流程 A04 翻译追加列等效；台账库表为权威源）。

用法:
    from ledger_match import load_ledger_map, enrich_rows
    ledger = load_ledger_map()
    stats = enrich_rows(rows, ledger, label, notices)   # rows 内的 dict 原地补 3 键
"""
import datetime

import pymysql

MYSQL_HOST, MYSQL_PORT, MYSQL_USER, MYSQL_PASSWORD = "localhost", 3306, "root", "morelove2"
DB_NAME = "ai database search"

# 回填的标准字段（中文名，写入标准 Excel 列名 / import 映射键）
LEDGER_FIELDS = ("项目状态", "进场时间", "撤场时间")
# 2026-11-26 用户确定：仅目标月欠费表额外回填业权属性（其余欠费表自带该列，不回填）
OWNERSHIP_FIELD = "业权属性"
# 2026-11-26 用户确定：台账「接管后服务团队」列即考核属性，为权威口径——
# 匹配各基础数据时覆盖其自带考核属性（源值仅作台账未命中时的回退）
LEDGER_ATTR_FIELD = "考核属性"


def load_ledger_map():
    """读台账最新批次快照: {lixiang_code: {项目状态, 进场时间, 撤场时间, 业权属性}}"""
    conn = pymysql.connect(host=MYSQL_HOST, port=MYSQL_PORT, user=MYSQL_USER,
                           password=MYSQL_PASSWORD, charset="utf8mb4",
                           cursorclass=pymysql.cursors.DictCursor)
    try:
        cur = conn.cursor()
        cur.execute(f"SELECT MAX(period_month) m FROM `{DB_NAME}`.`profit_project_baseinfo`")
        batch = cur.fetchone()["m"]
        if batch is None:
            raise RuntimeError("profit_project_baseinfo 为空，请先运行 step1_1/step1_2")
        cur.execute(
            f"SELECT lixiang_code, project_status, entry_date, exit_date, ownership_attr, service_team "
            f"FROM `{DB_NAME}`.`profit_project_baseinfo` WHERE period_month=%s", (batch,))
        ledger = {}
        for r in cur.fetchall():
            code = (r["lixiang_code"] or "").strip()
            if not code or code in ledger:  # 重复编码取首条（台账本身唯一）
                continue
            ledger[code] = {
                "项目状态": (r["project_status"] or "").strip() or None,
                "进场时间": str(r["entry_date"]) if r["entry_date"] else None,
                "撤场时间": str(r["exit_date"]) if r["exit_date"] else None,
                OWNERSHIP_FIELD: (r.get("ownership_attr") or "").strip() or None,
                LEDGER_ATTR_FIELD: (r.get("service_team") or "").strip() or None,
            }
        return batch, ledger
    finally:
        conn.close()


def override_attr(rows, ledger):
    """考核属性覆盖（2026-11-26 用户确定）：台账「接管后服务团队」为权威口径。
    匹配到台账且台账值非空 → 覆盖 rec[考核属性]；否则保留源值（回退）。
    返回统计 dict：覆盖数 / 保留源值数 / 未匹配数。"""
    overridden = kept = unmatched = 0
    for rec in rows:
        hit = ledger.get((rec.get("立项编码") or "").strip())
        ledger_attr = (hit or {}).get(LEDGER_ATTR_FIELD)
        if ledger_attr:
            if rec.get(LEDGER_ATTR_FIELD) != ledger_attr:
                overridden += 1
            rec[LEDGER_ATTR_FIELD] = ledger_attr
        else:
            unmatched += 1
            if rec.get(LEDGER_ATTR_FIELD):
                kept += 1
    return {"覆盖": overridden, "保留源值": kept, "未匹配": unmatched}


def enrich_rows(rows, ledger, label, notices, fields=LEDGER_FIELDS):
    """rows 内 dict 原地补 fields 键（默认项目状态/进场/撤场 3 键，可扩展，如目标月表加业权属性）；
    未匹配编码留空。返回统计 dict。"""
    matched = 0
    unmatched = []
    for rec in rows:
        code = (rec.get("立项编码") or "").strip()
        hit = ledger.get(code)
        if hit:
            matched += 1
            for f in fields:
                rec[f] = hit[f]
        else:
            for f in fields:
                rec[f] = None
            if code:
                unmatched.append(code)
    stats = {"总行": len(rows), "匹配": matched, "未匹配": len(rows) - matched,
             "台账批次": None}
    if unmatched:
        uniq = sorted(set(unmatched))
        sample = "、".join(uniq[:8])
        more = f" 等{len(uniq)}个" if len(uniq) > 8 else ""
        notices.append(f"[台账未匹配-允许] {label} {len(rows) - matched}/{len(rows)} 行立项编码不在台账"
                       f"（如 {sample}{more}），项目状态/进场/撤场留空")
    return stats


if __name__ == "__main__":
    # 自测: 打印台账批次与项目数
    sys_out = None
    batch, ledger = load_ledger_map()
    print(f"台账最新批次: {batch}, 项目数: {len(ledger)}")
    sample = next(iter(ledger.items()))
    print(f"样例: {sample}")
    print(f"运行时间: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}")
