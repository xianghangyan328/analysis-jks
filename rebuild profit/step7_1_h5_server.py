# -*- coding: utf-8 -*-
r"""
重塑 第7步-1：H5 数据查询服务
==========================================================
零额外依赖（stdlib + pymysql）：启动本地 HTTP 服务，
  GET /            -> h5/profit_query.html（暗色单页查询界面）
  GET /api/tables  -> 10 张业务表元信息（行数、月份批次）
  GET /api/query   -> 分页查询（关键字 + 筛选 + 法人过滤三态 + 金额汇总 + 全字段展示）
  GET /api/dash    -> 首页看板：区域公司营收/成本汇总 + 收入/成本/折让趋势（2026-11-27 新增）
启动: python step7_1_h5_server.py  （默认 http://localhost:8899）
"""
import decimal
import json
import os
import re
import sys
import socket
import datetime
import io
import zipfile
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs, quote

import pymysql

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

MYSQL_HOST, MYSQL_PORT, MYSQL_USER, MYSQL_PASSWORD = "localhost", 3306, "root", "morelove2"
DB_NAME = "ai database search"
PORT = 8899
# 监听地址：默认 0.0.0.0（内网同事可访问）；如需只允许本机，设环境变量 H5_HOST=127.0.0.1
HOST = os.environ.get("H5_HOST", "0.0.0.0")
HERE = os.path.dirname(os.path.abspath(__file__))
HTML_PATH = os.path.join(HERE, "h5", "profit_query.html")
# 文件下载（2026-11-30 新增：右上角下载本月源数据/标准化文件，与流水线同源目录）
DATASOURCE_DIR = r"D:\sandbox\analysis\profit\translation\datasource"
STD_DIR = r"D:\sandbox\analysis\profit\std"

# 表配置（展示列动态取 SHOW COLUMNS，剔除内部列；search=搜索列；filters=筛选列）
TABLES = {
    "ledger": {
        "label": "立项台账", "table": "profit_project_baseinfo",
        "legal_col": None,
        "search": ["lixiang_code", "project_name", "legal_company_name", "service_team"],
        "filters": ["service_team", "project_status", "period_month"],
    },
    "project_tag": {
        "label": "项目标签", "table": "profit_project_tag",
        "legal_col": None,
        "search": ["lixiang_code"],
        "filters": ["period_month", "is_highbeidi", "is_price_adjust"],
    },
    "quanze_cur": {
        "label": "权责收支·当年", "table": "profit_pure_quanze_pnl_cur",
        "legal_col": "legal_company",
        "search": ["lixiang_code", "assess_project", "legal_company", "region"],
        "filters": ["period_month", "region", "assess_attr", "ownership_attr", "project_status"],
    },
    "quanze_prev": {
        "label": "权责收支·去年", "table": "profit_pure_quanze_pnl_prev",
        "legal_col": "legal_company",
        "search": ["lixiang_code", "assess_project", "legal_company", "region"],
        "filters": ["period_month", "region", "assess_attr", "ownership_attr", "project_status"],
    },
    "banshoufu_cur": {
        "label": "半收付·当年", "table": "profit_pure_banshoufu_pnl_cur",
        "legal_col": "legal_company",
        "search": ["lixiang_code", "assess_project", "legal_company", "region"],
        "filters": ["period_month", "region", "assess_attr", "project_status"],
    },
    "banshoufu_prev": {
        "label": "半收付·去年", "table": "profit_pure_banshoufu_pnl_prev",
        "legal_col": "legal_company",
        "search": ["lixiang_code", "assess_project", "legal_company", "region"],
        "filters": ["period_month", "region", "assess_attr", "project_status"],
    },
    "debt_cur": {
        "label": "欠费·今年", "table": "profit_debt_cur",
        "legal_col": "legal_entity",
        "search": ["lixiang_code", "project_name", "legal_entity", "region"],
        "filters": ["period_month", "region", "assess_attr", "year_label",
                    "related_party_type"],
    },
    "debt_prev": {
        "label": "欠费·去年", "table": "profit_debt_prev",
        "legal_col": None,
        "search": ["lixiang_code", "region"],
        "filters": ["period_month", "region", "assess_attr"],
    },
    "debt_before_prev": {
        "label": "欠费·前年", "table": "profit_debt_before_prev",
        "legal_col": None,
        "search": ["lixiang_code", "region"],
        "filters": ["period_month", "region", "assess_attr"],
    },
    "debt_target": {
        "label": "欠费·目标月", "table": "profit_debt_target",
        "legal_col": "legal_entity",
        "search": ["lixiang_code", "legal_entity", "region"],
        "filters": ["period_month", "region", "assess_attr"],
    },
}

MONEY_KEYS = {"discount_amount", "revenue", "operating_cost", "monthly_parking_income", "temp_parking_income",
              "energy_service_income", "outsourcing_cost", "own_labor_cost", "engineering_cost",
              "energy_cost", "management_expense", "assess_net_profit", "energy_minus_service",
              "cash_income_excl_tax", "cash_income_incl_tax", "owner_subtotal", "demo_area",
              "big_owner_subtotal", "assess_debt_total", "unreached_amount"}
INTERNAL_COLS = {"id", "load_time", "created_at", "updated_at"}


def get_conn():
    return pymysql.connect(host=MYSQL_HOST, port=MYSQL_PORT, user=MYSQL_USER,
                           password=MYSQL_PASSWORD, charset="utf8mb4",
                           cursorclass=pymysql.cursors.DictCursor)


def _jsonify(v):
    if isinstance(v, decimal.Decimal):
        return float(v)
    if hasattr(v, "isoformat"):
        return v.isoformat()
    return v


def get_columns(cur, table):
    """全字段展示（用户 2026-11-25 确定展示数据要全），剔除内部列。
    返回 [(列名, 中文表头)]，中文取自建表 COLUMN_COMMENT（与库结构永远同步）。"""
    cur.execute(f"SHOW FULL COLUMNS FROM `{DB_NAME}`.`{table}`")
    out = []
    for r in cur.fetchall():
        name = r["Field"]
        if name in INTERNAL_COLS:
            continue
        comment = (r.get("Comment") or "").strip()
        comment = {"数据月份YYYYMM": "月份"}.get(comment, comment)
        if comment.endswith("(台账快照)"):
            comment = comment[:-len("(台账快照)")]
        # 0/1 标签列前端展示「否/是」，表头不重复显示 0否 1是
        comment = re.sub(r"：0否\s*1是$", "", comment)
        out.append((name, comment or name))
    return out


def build_conds(cfg, params, cur):
    """组装条件列表 [(归属字段|None, sql, args_list)]；返回 (conds, excluded)"""
    conds = []
    q = (params.get("q", [""])[0] or "").strip()
    if q:
        likes = " OR ".join(f"`{c}` LIKE %s" for c in cfg["search"])
        conds.append((None, f"({likes})", [f"%{q}%"] * len(cfg["search"])))
    for f in cfg["filters"]:
        v = (params.get(f"f_{f}", [""])[0] or "").strip()
        if v:
            conds.append((f, f"`{f}` = %s", [v]))
    excluded = 0
    legal_mode = params.get("legal_mode", ["exclude"])[0]  # exclude | only | all
    if legal_mode != "all" and cfg["legal_col"]:
        cur.execute(f"SELECT keyword FROM `{DB_NAME}`.`profit_filter_config` "
                    f"WHERE filter_type='legal_entity' AND enabled=1")
        kws = [r["keyword"] for r in cur.fetchall()]
        if kws:
            match_sql = " OR ".join(f"`{cfg['legal_col']}` LIKE %s" for _ in kws)
            match_args = [f"%{k}%" for k in kws]
            cur.execute(f"SELECT COUNT(*) n FROM `{DB_NAME}`.`{cfg['table']}` WHERE {match_sql}",
                        tuple(match_args))
            excluded = cur.fetchone()["n"]
            if legal_mode == "exclude":
                # 2026-12-04 修复：NULL 法人值不命中关键字，应保留（同 legal_sql_of）
                conds.append((None, f"(`{cfg['legal_col']}` IS NULL OR NOT ({match_sql}))", match_args))
            elif legal_mode == "only":
                conds.append((None, f"({match_sql})", match_args))
    return conds, excluded


def where_of(conds):
    return " AND ".join(sql for _, sql, _ in conds) if conds else "1=1"


def api_rep_dims(cur, qs):
    """据项目状态分析 · 维度动态选项：按所选账期汇总各业务表中实际存在的区域/业态。
    该账期尚无数据（如 27 年新账期未入库）时回退全部账期并集；新账期入库后自然收敛。
    业态只认考核属性白名单 {住宅服务, 政企服务}，与报表口径一致。"""
    month = (qs.get("month", [""])[0] or "").strip()
    tables = [c["table"] for t, c in TABLES.items() if t not in ("ledger", "project_tag")]

    def _dims(where, args):
        regions, bizs = set(), set()
        for tb in tables:
            try:
                cur.execute(f"SELECT DISTINCT region, assess_attr FROM `{DB_NAME}`.`{tb}` {where}", args)
            except pymysql.err.MySQLError:
                continue  # 个别表缺列时跳过，不影响整体维度
            for r in cur.fetchall():
                if r["region"]:
                    regions.add(str(r["region"]).strip())
                if r["assess_attr"] in ("住宅服务", "政企服务"):
                    bizs.add(r["assess_attr"])
        return sorted(regions), sorted(bizs)

    regions, bizs = _dims("WHERE period_month = %s", (month,) if month else ())
    if not regions and month:
        regions, bizs = _dims("", ())
    return {"month": month, "regions": regions, "bizs": bizs}


# ── 报表聚合与明细穿透（drill）共用定义（2026-11-26 提升为模块级，避免两处逻辑漂移）──
BIZ = {"住宅服务": "住宅", "政企服务": "政企"}
# 指标注册表：API键名 -> (去年表key, 今年表key, 源列名)，逐项扩展
METRICS = {
    "revenue": ("quanze_prev", "quanze_cur", "revenue"),                    # 营业收入
    "operating_cost": ("quanze_prev", "quanze_cur", "operating_cost"),      # 营业成本合计（2026-11-30 新增）
    "outsourcing_cost": ("quanze_prev", "quanze_cur", "outsourcing_cost"),  # 其中：业务外包成本
    "own_labor_cost": ("quanze_prev", "quanze_cur", "own_labor_cost"),      # 其中：项目自有人力
    "engineering_cost": ("quanze_prev", "quanze_cur", "engineering_cost"),  # 工程成本（即工程费用）
    "energy_service_income": ("quanze_prev", "quanze_cur", "energy_service_income"),  # 其中：能源服务收入
    "energy_cost": ("quanze_prev", "quanze_cur", "energy_cost"),            # 其中：能耗成本
    "assess_net_profit": ("quanze_prev", "quanze_cur", "assess_net_profit"),      # 管报净利润（考核净利润，未含管理费）
    "cash_income_incl_tax": ("banshoufu_prev", "banshoufu_cur", "cash_income_incl_tax"),  # 累计回收现金收入（含税）←半收付表
    "bsf_net_profit": ("banshoufu_prev", "banshoufu_cur", "assess_net_profit"),  # 半收付净利润（调整账期前）=半收付表考核净利润未含管理费
    "discount": ("quanze_prev", "quanze_cur", "discount_amount"),  # 折让金额（2026-11-26 用户确定）←权责表折让金额
    # 利润分析路由新增（2026-11-26 用户确定：月租/临停取权责表同名列）；纯增量字段，不影响据项目状态分析
    "monthly_parking_income": ("quanze_prev", "quanze_cur", "monthly_parking_income"),  # 月租停车收入←权责表
    "temp_parking_income": ("quanze_prev", "quanze_cur", "temp_parking_income"),        # 临停收入←权责表
}
# 指标中文名（drill 明细表头展示具体取数指标，2026-11-26 用户确定）
METRIC_CN = {
    "revenue": "营业收入",
    "operating_cost": "营业成本合计",
    "outsourcing_cost": "业务外包成本",
    "own_labor_cost": "项目自有人力",
    "engineering_cost": "工程成本",
    "energy_service_income": "能源服务收入",
    "energy_cost": "能耗成本",
    "assess_net_profit": "考核净利润（未含管理费）",
    "cash_income_incl_tax": "累计回收现金收入（含税）",
    "bsf_net_profit": "半收付净利润（调整账期前）",
    "discount": "折让金额",
    "monthly_parking_income": "月租停车收入",
    "temp_parking_income": "临停收入",
}
# 特殊子列指标（非去年/今年双列，带额外筛选）：输出键 -> (表key, 源列名, 额外WHERE)，逐项扩展
# 输出键规则 = 指标前缀_子列键（前端按 `前缀_子列` 取值），如 unreached_cur_y1231
EXTRA = {
    # 当年的未达账期调整金额·截至去年1231 = 去年欠费表 大业主未到账期金额，业权属性筛选单一业权
    "unreached_cur_y1231": ("debt_prev", "unreached_amount", "AND TRIM(ownership_attr)='单一业权'"),
    # 2026-12-10 用户确定：截至当年未达账期、截至去年1月至目标月在原有「单一业权」基础上，再筛考核属性=政企服务（住宅行这两列归零）
    "unreached_cur_cur": ("debt_cur", "unreached_amount", "AND TRIM(ownership_attr)='单一业权' AND TRIM(assess_attr)='政企服务'"),  # 截至当年未达账期
    # 前年的未达账期调整金额·截至前年1231（单列）= 前年欠费表 大业主未到账期金额，仅筛单一业权
    # 2026-12-10 用户更正：取消政企服务筛选（住宅行也计入，恢复 2026-12-10 前的口径）
    "unreached_before_y1231": ("debt_before_prev", "unreached_amount", "AND TRIM(ownership_attr)='单一业权'"),
    # 截至去年1月至目标月的未达账期（单列）= 目标月表（欠费·目标月）大业主未到账期金额，业权属性筛选单一业权 + 政企服务
    # 业权属性来自台账回填（2026-11-26 用户确定，源表无此列）；键名按 前缀_子列 规则带 y1231 后缀
    "unreached_target_y1231": ("debt_target", "unreached_amount", "AND TRIM(ownership_attr)='单一业权' AND TRIM(assess_attr)='政企服务'"),
}
_LEGAL_SQL_CACHE = {}


def in_win(d, w, Y):
    """时间窗判定：past=Y-2及以前 / prev=Y-1全年 / cur=Y起（动态年份）"""
    if d is None:
        return False
    if w == "past":
        return d <= datetime.date(Y - 2, 12, 31)
    if w == "prev":
        return datetime.date(Y - 1, 1, 1) <= d <= datetime.date(Y - 1, 12, 31)
    if w == "cur":
        return d >= datetime.date(Y, 1, 1)
    return False


def window_hits(st, ed, xd, Y):
    """项目状态 → 参与的时间窗列表（聚合与 drill 共用）"""
    if st == "已进场":
        return [w for w in ("past", "prev", "cur") if in_win(ed, w, Y)]
    if st == "已撤场":
        return [w for w in ("past", "prev", "cur") if in_win(xd, w, Y)]
    if st == "待撤场":
        return [w for w in ("past", "prev", "cur") if in_win(ed, w, Y)]  # 模板原文用进场时间
    if st == "未进场":
        return ["none"]
    return []


def legal_sql_of(cur, tb, legal_kws):
    """法人过滤 SQL（方案A）：按表探测法人列（模块级缓存列名），SQL 按当前关键字动态拼；
    legal_kws 为空返回 None"""
    if tb not in _LEGAL_SQL_CACHE:
        cur.execute(f"SHOW COLUMNS FROM `{DB_NAME}`.`{tb}`")
        cols = {r["Field"] for r in cur.fetchall()}
        _LEGAL_SQL_CACHE[tb] = ("legal_company" if "legal_company" in cols else
                                ("legal_entity" if "legal_entity" in cols else None))
    col = _LEGAL_SQL_CACHE[tb]
    if col is None or not legal_kws:
        return None
    match = " OR ".join(f"`{col}` LIKE %s" for _ in legal_kws)
    # 2026-12-04 修复：legal 值为 NULL 的行三值逻辑下 NOT(NULL LIKE..)=NULL 会被 WHERE 误剔，
    # 明确 NULL=无法人、不命中关键字、保留（如 profit_debt_cur 202610 北京房山高独安置房 79,247.58 元）
    return f"AND (`{col}` IS NULL OR NOT ({match}))", [f"%{k}%" for k in legal_kws]


def load_legal_kws(cur, legal_mode):
    """读取生效过滤关键字；legal_mode=all 时空列表（不过滤）"""
    cur.execute(f"SELECT keyword FROM `{DB_NAME}`.`profit_filter_config` "
                f"WHERE filter_type='legal_entity' AND enabled=1")
    return [r["keyword"] for r in cur.fetchall()] if legal_mode != "all" else []


# ── 拆分规则（2026-12-24 用户确定）：用户在系统设置自行维护，代码不写死任何标签名 ──
SPLIT_RULE_DDL = """CREATE TABLE IF NOT EXISTS `{db}`.`profit_split_rule` (
  id INT AUTO_INCREMENT PRIMARY KEY COMMENT '技术主键',
  rule_code VARCHAR(32) NOT NULL COMMENT '规则编码，如 A',
  rule_name VARCHAR(128) NOT NULL COMMENT '规则名称，如 规则A：高备低收+调价',
  sort INT NOT NULL DEFAULT 0 COMMENT '排序',
  enabled TINYINT(1) NOT NULL DEFAULT 1 COMMENT '1=启用 0=停用',
  load_time DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '维护时间',
  UNIQUE KEY uk_code (rule_code)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci
  COMMENT='据项目状态分析·标签拆分规则（主表）'
"""
SPLIT_RULE_TAG_DDL = """CREATE TABLE IF NOT EXISTS `{db}`.`profit_split_rule_tag` (
  id INT AUTO_INCREMENT PRIMARY KEY COMMENT '技术主键',
  rule_code VARCHAR(32) NOT NULL COMMENT '规则编码',
  tag_field VARCHAR(64) NOT NULL COMMENT '项目 0/1 标签字段名，如 is_highbeidi',
  tag_label VARCHAR(64) NOT NULL COMMENT '标签展示名，如 高备低收',
  sort INT NOT NULL DEFAULT 0 COMMENT '字段顺序（决定组合展示名顺序）',
  enabled TINYINT(1) NOT NULL DEFAULT 1 COMMENT '1=启用 0=停用',
  include_groups VARCHAR(255) NULL COMMENT '本类别包含的互斥组合键（逗号分隔，如 01,11）；空=未配置（沿用旧版全组合各自成类）',
  UNIQUE KEY uk_rule_field (rule_code, tag_field)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci
  COMMENT='拆分规则·参与互斥拆分的标签字段（明细）'
"""


def ensure_split_rule_tables(cur):
    """首次访问自动建两张配置表（幂等），不预置任何规则，由用户自行配置。
    老表缺 include_groups 列时自动补列（2026-12-24 归并「包含组合」功能）。"""
    cur.execute(SPLIT_RULE_DDL.format(db=DB_NAME))
    cur.execute(SPLIT_RULE_TAG_DDL.format(db=DB_NAME))
    cur.execute("SELECT COUNT(*) AS n FROM information_schema.COLUMNS "
                "WHERE TABLE_SCHEMA=%s AND TABLE_NAME='profit_split_rule_tag' "
                "AND COLUMN_NAME='include_groups'", (DB_NAME,))
    if not cur.fetchone()["n"]:
        cur.execute(f"ALTER TABLE `{DB_NAME}`.`profit_split_rule_tag` ADD COLUMN include_groups "
                    f"VARCHAR(255) NULL COMMENT '本类别包含的互斥组合键（逗号分隔，如 01,11）；空=未配置'")


def split_tag_fields(cur):
    """探测标签表/台账中可用的 0/1 标签字段（is_*），返回 [(字段名, 默认展示名)]。
    新增标签字段后无需改代码，这里自动识别并出现在配置页下拉中。"""
    ensure_split_rule_tables(cur)
    cur.execute(f"SHOW FULL COLUMNS FROM `{DB_NAME}`.`profit_project_tag`")
    out = []
    for r in cur.fetchall():
        f = r["Field"]
        if f.startswith("is_") and str(r["Type"]).lower().startswith("tinyint"):
            cm = (r.get("Comment") or "").strip()
            label = cm.split("：")[0].strip() or f
            out.append((f, label))
    return out


def split_group_label(labels, bits):
    """组合位 → 中文展示名；全 0 = 都不是（其他/未打标）；单 1 = 仅XX；多 1 = XX+YY"""
    picked = [l for l, b in zip(labels, bits) if b]
    if not picked:
        return "都不是（其他/未打标）"
    if len(picked) == 1:
        return "仅" + picked[0]
    return "+".join(picked)


def split_all_combos(labels):
    """按启用标签顺序生成全部非全 0 互斥组合：[(位串, 展示名)]（单 1=仅X，多 1=X+Y）"""
    n = len(labels)
    out = []
    for mask in range(1, 1 << n):
        bits = "".join("1" if mask & (1 << i) else "0" for i in range(n))
        out.append((bits, split_group_label(labels, [c == "1" for c in bits])))
    return out


def split_parse_groups(val):
    """include_groups（字符串或列表）→ 组合键集合；空 → None（未配置）"""
    if val is None:
        return None
    if isinstance(val, (list, tuple, set)):
        s = {str(x).strip() for x in val if str(x).strip()}
        return s or None
    items = {x.strip() for x in str(val).split(",") if x.strip()}
    return items or None


def split_member_map(inc_list, combos, code):
    """校验「每个互斥组合必须且只能归属一个标签类别」，返回 {组合位串: 类别key}。
    inc_list: [(field, label, set|None)]；combos: [(bits, label)]。"""
    valid = {bits for bits, _ in combos}
    for f, lbl, inc in inc_list:
        bad = (inc or set()) - valid
        if bad:
            raise ValueError(f"拆分规则 {code} 的标签「{lbl}」包含无效组合: {', '.join(sorted(bad))}")
    mmap = {}
    for bits, lbl in combos:
        owners = [f for f, _, inc in inc_list if inc and bits in inc]
        if not owners:
            raise ValueError(f"拆分规则 {code} 的组合「{lbl}」({bits}) 未分配到任何标签类别，请到「系统设置→拆分规则配置」勾选归属")
        if len(owners) > 1:
            raise ValueError(f"拆分规则 {code} 的组合「{lbl}」({bits}) 被多个标签类别同时包含，请只保留一个归属")
        mmap[bits] = owners[0]
    mmap["0" * len(inc_list)] = "none"
    return mmap


def load_split_rule(cur, code):
    """读取启用的拆分规则及其标签字段；无规则返回 None。
    返回 {code, name, fields, groups, combos, member_map, legacy}：
    - 配了「包含组合」（include_groups）→ 按配置把互斥组合归并进各标签类别（如调价盖住 仅调价+双标签），
      类别 key = 标签字段名，另加 key=none「都不是（其他/未打标）」；
    - 未配置（旧版规则）→ legacy 模式，沿用旧版「每个组合各自成类」的行为，向前兼容。"""
    ensure_split_rule_tables(cur)
    code = (code or "").strip()
    if not code:
        return None
    cur.execute(f"SELECT rule_code, rule_name FROM `{DB_NAME}`.`profit_split_rule` "
                f"WHERE rule_code=%s AND enabled=1", (code,))
    r = cur.fetchone()
    if not r:
        return None
    cur.execute(f"SELECT tag_field, tag_label, include_groups FROM `{DB_NAME}`.`profit_split_rule_tag` "
                f"WHERE rule_code=%s AND enabled=1 ORDER BY sort, id", (code,))
    rows = cur.fetchall()
    fields = [(x["tag_field"], x["tag_label"]) for x in rows]
    if not fields:
        return None
    avail = {f for f, _ in split_tag_fields(cur)}
    missing = [f for f, _ in fields if f not in avail]
    if missing:
        raise ValueError(f"拆分规则 {code} 引用了不存在的标签字段: {', '.join(missing)}"
                         "（请先给 profit_project_tag 与台账增加该字段）")
    labels = [l for _, l in fields]
    n = len(fields)
    combos = split_all_combos(labels)
    none_group = {"key": "none", "label": "都不是（其他/未打标）", "is_none": True}
    inc_list = [(x["tag_field"], x["tag_label"], split_parse_groups(x["include_groups"])) for x in rows]

    if all(inc is None for _, _, inc in inc_list):
        # 旧版规则（未配包含组合）：组合各自成类，保持原行为
        groups = [{"key": bits, "label": lbl, "is_none": False} for bits, lbl in combos] + [none_group]
        member_map = {bits: bits for bits, _ in combos}
        member_map["0" * n] = "none"
        legacy = True
    else:
        member_map = split_member_map(inc_list, combos, code)
        groups = [{"key": f, "label": lbl, "is_none": False} for f, lbl, _ in inc_list] + [none_group]
        legacy = False
    return {"code": r["rule_code"], "name": r["rule_name"], "fields": fields,
            "groups": groups, "combos": [{"key": b, "label": l} for b, l in combos],
            "member_map": member_map, "legacy": legacy}


def load_tag_map(cur, month, fields):
    """按月份读取项目标签 0/1 值 → {lixiang_code: [0/1, ...]}"""
    if not fields:
        return {}
    cur.execute(f"SELECT lixiang_code, {', '.join('`' + f + '`' for f in fields)} "
                f"FROM `{DB_NAME}`.`profit_project_tag` WHERE period_month=%s", (month,))
    return {r["lixiang_code"]: [1 if r[f] else 0 for f in fields] for r in cur.fetchall()}


def split_group_of(tag_vals, n):
    """按规则标签字段的 0/1 值生成互斥组合键，如 '10'；未命中标签表的编码视为全 0"""
    tag_vals = tag_vals or []
    return "".join("1" if i < len(tag_vals) and tag_vals[i] else "0" for i in range(n))


def split_group_of_rule(rule, tag_vals, n):
    """按规则配置把组合键映射到最终类别（配置了「包含组合」时如 01/11 均归入调价类别）"""
    bits = split_group_of(tag_vals, n)
    return (rule.get("member_map") or {}).get(bits, bits)


def api_split_rules(cur, qs):
    """系统设置·拆分规则配置：读取全部规则（含标签明细）及当前可用标签字段。"""
    ensure_split_rule_tables(cur)
    cur.execute(f"SELECT rule_code, rule_name, sort, enabled FROM `{DB_NAME}`.`profit_split_rule` "
                f"ORDER BY sort, id")
    rules = []
    for r in cur.fetchall():
        cur.execute(f"SELECT tag_field, tag_label, sort, enabled, include_groups "
                    f"FROM `{DB_NAME}`.`profit_split_rule_tag` "
                    f"WHERE rule_code=%s ORDER BY sort, id", (r["rule_code"],))
        rules.append({"code": r["rule_code"], "name": r["rule_name"], "enabled": bool(r["enabled"]),
                      "tags": [{"field": x["tag_field"], "label": x["tag_label"],
                                "enabled": bool(x["enabled"]),
                                "include_groups": x["include_groups"] or ""} for x in cur.fetchall()]})
    return {"rules": rules,
            "fields": [{"field": f, "label": l} for f, l in split_tag_fields(cur)]}


def save_split_rules(cur, payload):
    """保存拆分规则配置：两张配置表整组替换（单事务，先删后插，幂等）。
    2026-12-24 用户确认 A+1：每个标签可配 include_groups（包含哪些互斥组合），保存时校验
    规则启用标签形成的所有非全 0 组合必须且只能被一个标签类别包含，否则报错不保存。"""
    ensure_split_rule_tables(cur)
    rules = payload.get("rules") or []
    avail = {f for f, _ in split_tag_fields(cur)}
    codes = []
    clean = []
    for r in rules:
        code = str(r.get("code") or "").strip()
        name = str(r.get("name") or "").strip()
        if not code or not name:
            raise ValueError("规则编码与规则名称不能为空")
        if code in codes:
            raise ValueError(f"规则编码重复: {code}")
        codes.append(code)
        tags = []
        seen = set()
        for t in (r.get("tags") or []):
            f = str(t.get("field") or "").strip()
            lbl = str(t.get("label") or "").strip()
            if not f or not lbl:
                raise ValueError(f"规则 {code} 的标签字段与展示名不能为空")
            if f not in avail:
                raise ValueError(f"规则 {code} 引用了不存在的标签字段: {f}")
            if f in seen:
                raise ValueError(f"规则 {code} 的标签字段重复: {f}")
            seen.add(f)
            tags.append((f, lbl, 1 if t.get("enabled") else 0,
                         split_parse_groups(t.get("include_groups"))))
        enabled_tags = [(f, lbl, inc) for f, lbl, en, inc in tags if en]
        if enabled_tags:
            combos = split_all_combos([lbl for _, lbl, _ in enabled_tags])
            split_member_map(enabled_tags, combos, code)  # 校验全覆盖且不重复
        clean.append((code, name, 1 if r.get("enabled") else 0, tags))
    cur.execute(f"DELETE FROM `{DB_NAME}`.`profit_split_rule`")
    cur.execute(f"DELETE FROM `{DB_NAME}`.`profit_split_rule_tag`")
    for i, (code, name, en, tags) in enumerate(clean):
        cur.execute(f"INSERT INTO `{DB_NAME}`.`profit_split_rule` (rule_code, rule_name, sort, enabled) "
                    f"VALUES (%s, %s, %s, %s)", (code, name, i + 1, en))
        for j, (f, lbl, ten, inc) in enumerate(tags):
            cur.execute(f"INSERT INTO `{DB_NAME}`.`profit_split_rule_tag` "
                        f"(rule_code, tag_field, tag_label, sort, enabled, include_groups) "
                        f"VALUES (%s,%s,%s,%s,%s,%s)",
                        (code, f, lbl, j + 1, ten,
                         ",".join(sorted(inc)) if inc else None))
    return {"saved": len(clean), "tags": sum(len(x[3]) for x in clean)}


def api_rep_data(cur, qs):
    """据项目状态分析 · 指标取数（账期 = 处理月快照标签）。
    行维度 key: `业态|项目状态|窗口代号|区域公司`（窗口代号 past/prev/cur/none，与前端 repGroups 一致）；
    组小计/总合计由前端按当前筛选范围（可见行）动态累加，跟随筛选变化（用户 2026-11-26 确定）。
    营业收入 = 权责收支表 revenue 求和：去年列←profit_pure_quanze_pnl_prev，今年列←profit_pure_quanze_pnl_cur。
    后续指标在此函数内扩展（半收付系/欠费系表）。"""
    month = (qs.get("month", [""])[0] or "").strip()
    Y = int(month[:4]) if (month.isdigit() and len(month) == 6) else datetime.date.today().year

    # 法人过滤（方案A·查询时排除，2026-11-26 接入报表聚合，用户确定）：
    # 有法人列（legal_company/legal_entity）的表排除 profit_filter_config 中 enabled=1 关键字命中行；
    # 无法人列的表（欠费·去年/前年）不做过滤，保持原口径。
    # legal_mode=exclude（默认，过滤）/ all（不过滤，2026-11-26 用户确定前端可切换）
    legal_mode = (qs.get("legal_mode", ["exclude"])[0] or "exclude").strip()
    legal_kws = load_legal_kws(cur, legal_mode)

    # 拆分规则（2026-12-24 用户确定）：可选 rule=<规则编码>，按规则标签字段做互斥拆分；
    # 无 rule 时行为与以前完全一致，不读标签表、不增加任何字段
    rule_code = (qs.get("rule", [""])[0] or "").strip()
    rule = load_split_rule(cur, rule_code) if rule_code else None
    tag_map = load_tag_map(cur, month, [f for f, _ in rule["fields"]]) if rule else None
    n_tag = len(rule["fields"]) if rule else 0

    # 区域公司配置名单（2026-12-03 异常行判定用）：enabled=1 的配置区域；未建配置表时回退不过滤
    cfg_regions = []
    try:
        cur.execute(f"SELECT region_name FROM `{DB_NAME}`.`profit_region_config` "
                    f"WHERE enabled=1 ORDER BY sort, id")
        cfg_regions = [r["region_name"] for r in cur.fetchall()]
    except pymysql.err.MySQLError:
        pass
    cfg_set = set(cfg_regions)

    def bucket(tb, colmap, extra=""):
        """按行维度聚合一张表的多列指标（colmap: API键名->源列名）；时间窗按项目状态取对应日期字段。
        extra=额外 WHERE 片段（如业权属性筛选）；法人过滤按表自动接入（有法人列才过滤）。
        一张表一次扫描取全部涉及列；启用拆分规则时同一次扫描并行产出各互斥组合的聚合。
        异常行（2026-12-03 用户确定）：住宅/政企项目 + 区域在配置名单内 + 项目状态为空或
        状态/时间匹配不上任何时间窗（window_hits 为空）→ 金额计入 un，不进任何组合行；
        业态白名单外、区域为空/不在配置内的行维持设计排除，不计异常。"""
        srcs = sorted({c for c, _ in colmap.values()})
        collist = ", ".join(f"`{c}`" for c in srcs)
        lsql = legal_sql_of(cur, tb, legal_kws)
        cur.execute(
            f"SELECT {'lixiang_code, ' if rule else ''}region, assess_attr, project_status, "
            f"entry_date, exit_date, {collist} "
            f"FROM `{DB_NAME}`.`{tb}` WHERE period_month = %s {extra} {lsql[0] if lsql else ''}",
            (month, *(lsql[1] if lsql else [])))
        agg, un, n_un = {}, {}, 0
        t_agg, t_un = ({}, {}) if rule else (None, None)
        # 异常行按「业态|__unmatched__|区域」拆分，供月会报告等按区域汇总时纳入异常项目数据（不改变前端 __unmatched__ 键）
        un_dim = {}
        t_un_dim = {} if rule else None

        def add_cell(store, key):
            cell = store.setdefault(key, {})
            for m, (c, suf) in colmap.items():
                if r[c] is not None:
                    cell[c] = cell.get(c, 0.0) + float(r[c])

        def add_un(store, dim_store=None):
            for m, (c, suf) in colmap.items():
                if r[c] is not None:
                    k = m + suf
                    store[k] = store.get(k, 0.0) + float(r[c])
                    if dim_store is not None:
                        dcell = dim_store.setdefault(f"{biz}|__unmatched__|{rg}", {})
                        dcell[k] = dcell.get(k, 0.0) + float(r[c])

        for r in cur.fetchall():
            biz = BIZ.get((r["assess_attr"] or "").strip())
            rg = (r["region"] or "").strip()
            if not biz or not rg:
                continue
            if cfg_set and rg not in cfg_set:
                continue
            st = (r["project_status"] or "").strip()
            grp = split_group_of_rule(rule, tag_map.get(r["lixiang_code"]), n_tag) if rule else None
            hits = window_hits(st, r["entry_date"], r["exit_date"], Y)
            if not hits:
                # 异常行金额按 输出键+去年/今年后缀 累计（与前端单元格取数键一致）
                n_un += 1
                add_un(un, un_dim)
                if rule:
                    add_un(t_un.setdefault(grp, {}), t_un_dim.setdefault(grp, {}))
                continue
            for w in hits:
                k = f"{biz}|{st}|{w}|{rg}"
                add_cell(agg, k)
                if rule:
                    add_cell(t_agg.setdefault(grp, {}), k)
        return {"agg": agg, "un": un, "n": n_un, "tag_agg": t_agg, "tag_un": t_un,
                "un_dim": un_dim, "tag_un_dim": t_un_dim}

    need = {}
    for m, (pk, ck, col) in METRICS.items():
        # METRICS 第一元素 pk=去年表（quanze_prev 等）、第二元素 ck=今年表；
        # 后缀只影响异常行归属（__unmatched__），2026-12-03 修复：此前写反导致去年表异常金额进「今年」子列
        need.setdefault(TABLES[pk]["table"], {})[m] = (col, "_prev")  # pk=去年表
        need.setdefault(TABLES[ck]["table"], {})[m] = (col, "_cur")   # ck=今年表
    buckets = {tb: bucket(tb, cols) for tb, cols in need.items()}
    extra_buckets = {}
    for out_key, (tk, col, extra) in EXTRA.items():
        extra_buckets[out_key] = bucket(TABLES[tk]["table"], {out_key: (col, "")}, extra)

    def build_data(bmap, ebm):
        d = {}
        un_rows = 0
        # 异常数据行（2026-12-03 用户确定）：各源表未匹配任何时间窗的行金额并入 "__unmatched__" 键
        for b in list(bmap.values()) + list(ebm.values()):
            if b["n"]:
                cell = d.setdefault("__unmatched__", {})
                for c, v in b["un"].items():
                    cell[c] = round(cell.get(c, 0.0) + v, 2)
                un_rows += b["n"]
        for m, (pk, ck, col) in METRICS.items():
            pa, ca = bmap[TABLES[pk]["table"]]["agg"], bmap[TABLES[ck]["table"]]["agg"]
            for k in set(pa) | set(ca):
                cell = d.setdefault(k, {})
                cell[f"{m}_prev"] = round(pa.get(k, {}).get(col, 0.0), 2)
                cell[f"{m}_cur"] = round(ca.get(k, {}).get(col, 0.0), 2)
        for out_key, (tk, col, extra) in EXTRA.items():
            b = ebm[out_key]
            for k, cell in b["agg"].items():
                d.setdefault(k, {})[out_key] = round(cell.get(col, 0.0), 2)
            if b["n"]:
                ucell = d.setdefault("__unmatched__", {})
                if b["un"].get(out_key) is not None:
                    ucell[out_key] = round(ucell.get(out_key, 0.0) + b["un"][out_key], 2)
        # 按业态×区域拆分的异常行（输出键模式，与组合行同字段；前端按固定行键渲染，不感知本键）
        for b in list(bmap.values()) + list(ebm.values()):
            for dimkey, vals in (b.get("un_dim") or {}).items():
                cell = d.setdefault(dimkey, {})
                for f, v in vals.items():
                    cell[f] = round(cell.get(f, 0.0) + v, 2)
        return d, un_rows

    # 派生指标（行/小计/合计三层自动覆盖；全量与各拆分组合共用同一套公式）：
    # 人力成本 = 业务外包成本 + 项目自有人力（2026-11-26 确定）
    # 能耗成本净额 = 能耗成本 - 能源服务收入（2026-12-02 用户更正）
    # 去年半收付净利润（调整账期后）= 半收付净利润(调整账期前)·去年
    #   + 截至去年1月至目标月的未达账期 − 前年的未达账期调整金额·截至前年1231（2026-11-26 用户确定）
    def apply_derived(data):
        for cell in data.values():
            for suf in ("prev", "cur"):
                cell[f"labor_cost_{suf}"] = round(
                    cell.get(f"outsourcing_cost_{suf}", 0.0) + cell.get(f"own_labor_cost_{suf}", 0.0), 2)
                cell[f"energy_minus_service_{suf}"] = round(
                    cell.get(f"energy_cost_{suf}", 0.0) - cell.get(f"energy_service_income_{suf}", 0.0), 2)
            cell["bsf_net_profit_adj_v"] = round(
                cell.get("bsf_net_profit_prev", 0.0)
                + cell.get("unreached_target_y1231", 0.0)
                - cell.get("unreached_before_y1231", 0.0), 2)
            # 当年半收付净利润（调整账期后）= 半收付净利润·今年 + 截至当年未达账期 − 截至去年1231
            cell["bsf_net_profit_cur_adj_v"] = round(
                cell.get("bsf_net_profit_cur", 0.0)
                + cell.get("unreached_cur_cur", 0.0)
                - cell.get("unreached_cur_y1231", 0.0), 2)
            # 半收付净利润同比额 = 当年半收付净利润（调整账期后） − 去年半收付净利润（调整账期后）
            cell["bsf_net_profit_yoy_amt_v"] = round(
                cell.get("bsf_net_profit_cur_adj_v", 0.0) - cell.get("bsf_net_profit_adj_v", 0.0), 2)
            # 成本汇总 = 人力成本 + 工程成本 + 能耗成本净额（同比由前端动态计算）
            for suf in ("prev", "cur"):
                cell[f"cost_total_{suf}"] = round(
                    cell.get(f"labor_cost_{suf}", 0.0) + cell.get(f"engineering_cost_{suf}", 0.0)
                    + cell.get(f"energy_minus_service_{suf}", 0.0), 2)

    data, un_rows = build_data(buckets, extra_buckets)
    apply_derived(data)

    # 按用户选定的拆分规则并行产出各互斥组合的聚合（与全量同指标、同派生公式，合计＝全量）
    tag_data = None
    if rule:
        tag_data = {}
        for grp in [g["key"] for g in rule["groups"]]:
            gb = {tb: {"agg": b["tag_agg"].get(grp, {}), "un": b["tag_un"].get(grp, {}),
                       "n": 1 if b["tag_un"].get(grp) else 0,
                       "un_dim": (b["tag_un_dim"] or {}).get(grp, {})}
                  for tb, b in buckets.items()}
            ge = {ek: {"agg": b["tag_agg"].get(grp, {}), "un": b["tag_un"].get(grp, {}),
                       "n": 1 if b["tag_un"].get(grp) else 0,
                       "un_dim": (b["tag_un_dim"] or {}).get(grp, {})}
                  for ek, b in extra_buckets.items()}
            gd, _ = build_data(gb, ge)
            apply_derived(gd)
            tag_data[grp] = gd

    # 组小计与总合计由前端按当前筛选范围（可见行）动态累加，本接口只返回行级数据
    # unmatched_rows = 未匹配时间窗的源表数据行数（前端异常行标注用，2026-12-03 用户确定）
    return {"month": month, "year": Y, "data": data, "unmatched_rows": un_rows,
            "rule": rule, "tag_data": tag_data}


def api_rep_drill(cur, qs):
    """据项目状态分析 · 单元格穿透（2026-11-26 用户确定）：
    返回某行维度键 × 某指标子列 落入的明细行清单，与聚合共用 METRICS/EXTRA/window_hits/legal 过滤，
    保证 drill 合计与页面格子值分毫不差。派生指标由前端展示公式与输入值，不走本接口。"""
    month = (qs.get("month", [""])[0] or "").strip()
    Y = int(month[:4]) if (month.isdigit() and len(month) == 6) else datetime.date.today().year
    legal_mode = (qs.get("legal_mode", ["exclude"])[0] or "exclude").strip()
    key = (qs.get("key", [""])[0] or "").strip()
    m = (qs.get("metric", [""])[0] or "").strip()
    sub = (qs.get("sub", [""])[0] or "").strip()
    rule_code = (qs.get("rule", [""])[0] or "").strip()
    group = (qs.get("group", [""])[0] or "").strip()
    groups_raw = (qs.get("groups", [""])[0] or "").strip()
    group_set = {x.strip() for x in groups_raw.split(",") if x.strip()} if groups_raw else (
        {group} if group else set())
    rule = load_split_rule(cur, rule_code) if (rule_code and group_set) else None
    tag_map = load_tag_map(cur, month, [f for f, _ in rule["fields"]]) if rule else None
    n_tag = len(rule["fields"]) if rule else 0
    try:
        biz, status, code, region = key.split("|")
    except ValueError:
        raise ValueError(f"维度键格式错误: {key}")
    # 指标定位：双列指标按子列选去年/今年表；单列指标查 EXTRA
    if m in METRICS and sub in ("prev", "cur"):
        pk, ck, col = METRICS[m]
        tk, extra = (pk if sub == "prev" else ck), ""
    else:
        ek = f"{m}_{sub}"
        if ek not in EXTRA:
            raise ValueError(f"指标不支持明细穿透: {ek}")
        tk, col, extra = EXTRA[ek]
    tb = TABLES[tk]["table"]
    legal_kws = load_legal_kws(cur, legal_mode)
    lsql = legal_sql_of(cur, tb, legal_kws)
    legal_col = _LEGAL_SQL_CACHE.get(tb)
    # 展示列动态探测：欠费·去年/前年表无考核项目与法人列，用占位（编码仍可关联台账）
    cur.execute(f"SHOW COLUMNS FROM `{DB_NAME}`.`{tb}`")
    cols = {r["Field"] for r in cur.fetchall()}
    if "assess_project" in cols:
        proj_col = "assess_project"
    elif "project_name" in cols:
        proj_col = "project_name"
    else:
        proj_col = None
    proj_sel = f"`{proj_col}` AS proj" if proj_col else "'' AS proj"
    legal_sel = f"`{legal_col}` AS legal" if legal_col else "'' AS legal"
    cur.execute(
        f"SELECT lixiang_code, {proj_sel}, {legal_sel}, "
        f"region, assess_attr, project_status, entry_date, exit_date, `{col}` AS val "
        f"FROM `{DB_NAME}`.`{tb}` WHERE period_month = %s {extra} {lsql[0] if lsql else ''}",
        (month, *(lsql[1] if lsql else [])))
    rows, total = [], 0.0
    for r in cur.fetchall():
        if BIZ.get((r["assess_attr"] or "").strip()) != biz:
            continue
        if (r["region"] or "").strip() != region:
            continue
        if (r["project_status"] or "").strip() != status:
            continue
        if code not in window_hits(status, r["entry_date"], r["exit_date"], Y):
            continue
        if rule and split_group_of_rule(rule, tag_map.get(r["lixiang_code"]), n_tag) not in group_set:
            continue
        v = float(r["val"] or 0.0)
        total += v
        # 法人列 = 逗号拼接多法人串：行内去重（保序）避免集团+分公司重复观感（2026-11-26 用户反馈）
        seen, parts = set(), []
        for p in (r["legal"] or "").split(","):
            p = p.strip()
            if p and p not in seen:
                seen.add(p)
                parts.append(p)
        rows.append({"code": r["lixiang_code"], "name": r["proj"],
                     "legal": ",".join(parts), "status": status,
                     "entry": _jsonify(r["entry_date"]), "exit": _jsonify(r["exit_date"]),
                     "value": round(v, 2)})
    rows.sort(key=lambda x: -abs(x["value"]))
    # 指标列名 = 展示具体取数指标（2026-11-26 用户确定：不写泛泛的「金额」）
    value_label = METRIC_CN.get(m, "大业主未到账期金额") if m in METRICS else "大业主未到账期金额"
    return {"month": month, "key": key, "metric": m, "sub": sub, "table": tb,
            "value_label": value_label, "rule": rule_code, "group": group,
            "count": len(rows), "total": round(total, 2), "rows": rows}


def un_reason(st, ed, xd, Y):
    """异常数据行的「异常情况」文案（2026-12-03 用户确定下钻精简展示）：与 window_hits 判定同源"""
    if not st:
        return "项目状态为空"
    use = xd if st == "已撤场" else ed
    tag = "撤场" if st == "已撤场" else "进场"
    if use is None:
        return f"{st}但{tag}时间为空"
    return f"{st}，{tag}时间 {use.strftime('%Y-%m-%d')} 不在时间窗（Y-2及以前 / Y-1全年 / Y年起）"


def api_rep_unmatched(cur, qs):
    """据项目状态分析 · 异常数据行下钻（2026-12-03 用户确定）：
    返回各源表「未匹配任何时间窗」的明细行，判定口径与 api_rep_data 的异常聚合完全一致：
    住宅/政企项目 + 区域在区域公司配置名单内 + 项目状态为空或状态/时间未匹配任何时间窗；
    业态白名单外、区域为空/不在配置内的行维持设计排除，不返回。
    groups = [{table: 源表标签, cols: {列名: 中文表头}, rows: [...]}]，法人过滤跟随筛选栏开关。"""
    month = (qs.get("month", [""])[0] or "").strip()
    Y = int(month[:4]) if (month.isdigit() and len(month) == 6) else datetime.date.today().year
    legal_mode = (qs.get("legal_mode", ["exclude"])[0] or "exclude").strip()
    legal_kws = load_legal_kws(cur, legal_mode)
    rule_code = (qs.get("rule", [""])[0] or "").strip()
    group = (qs.get("group", [""])[0] or "").strip()
    groups_raw = (qs.get("groups", [""])[0] or "").strip()
    group_set = {x.strip() for x in groups_raw.split(",") if x.strip()} if groups_raw else (
        {group} if group else set())
    rule = load_split_rule(cur, rule_code) if (rule_code and group_set) else None
    tag_map = load_tag_map(cur, month, [f for f, _ in rule["fields"]]) if rule else None
    n_tag = len(rule["fields"]) if rule else 0
    cfg_regions = []
    try:
        cur.execute(f"SELECT region_name FROM `{DB_NAME}`.`profit_region_config` "
                    f"WHERE enabled=1 ORDER BY sort, id")
        cfg_regions = [r["region_name"] for r in cur.fetchall()]
    except pymysql.err.MySQLError:
        pass
    cfg_set = set(cfg_regions)
    # 各源表涉及的金额列（与 api_rep_data 的 METRICS/EXTRA 取数一致）
    table_cols = {}
    for m, (pk, ck, col) in METRICS.items():
        table_cols.setdefault(TABLES[pk]["table"], set()).add(col)
        table_cols.setdefault(TABLES[ck]["table"], set()).add(col)
    for tk, col, _extra in EXTRA.values():
        table_cols.setdefault(TABLES[tk]["table"], set()).add(col)
    UN_COL_CN = {
        "revenue": "营业收入", "operating_cost": "营业成本合计", "assess_net_profit": "考核净利润未含管理费",
        "discount_amount": "折让金额", "monthly_parking_income": "月租停车收入", "temp_parking_income": "临停收入",
        "energy_service_income": "能源服务收入", "outsourcing_cost": "业务外包成本",
        "own_labor_cost": "项目自有人力", "engineering_cost": "工程费用", "energy_cost": "能耗成本",
        "cash_income_incl_tax": "累计回收现金收入（含税）", "unreached_amount": "大业主未到账期金额",
    }
    groups = []
    for tk, cfg in TABLES.items():
        tb = cfg["table"]
        cols = table_cols.get(tb)
        if not cols:
            continue
        # 欠费·去年/前年表无考核项目与法人列，动态探测用占位（与 api_rep_drill 同款）
        cur.execute(f"SHOW COLUMNS FROM `{DB_NAME}`.`{tb}`")
        tcols = {r["Field"] for r in cur.fetchall()}
        proj_sel = "`assess_project` AS proj" if "assess_project" in tcols else "'' AS proj"
        legal_sel = "`legal_company` AS legal" if "legal_company" in tcols else "'' AS legal"
        collist = ", ".join(f"`{c}`" for c in sorted(cols))
        lsql = legal_sql_of(cur, tb, legal_kws)
        cur.execute(
            f"SELECT lixiang_code, {proj_sel}, {legal_sel}, region, assess_attr, project_status, "
            f"entry_date, exit_date, {collist} FROM `{DB_NAME}`.`{tb}` "
            f"WHERE period_month=%s {lsql[0] if lsql else ''}",
            (month, *(lsql[1] if lsql else [])))
        rows = []
        for r in cur.fetchall():
            biz = BIZ.get((r["assess_attr"] or "").strip())
            rg = (r["region"] or "").strip()
            if not biz or not rg:
                continue
            if cfg_set and rg not in cfg_set:
                continue
            st = (r["project_status"] or "").strip()
            if window_hits(st, r["entry_date"], r["exit_date"], Y):
                continue
            if rule and split_group_of_rule(rule, tag_map.get(r["lixiang_code"]), n_tag) not in group_set:
                continue
            rows.append({
                "code": r["lixiang_code"], "name": r["proj"], "legal": r["legal"],
                "region": rg, "attr": (r["assess_attr"] or "").strip(),
                "status": st or "（空）", "entry": _jsonify(r["entry_date"]),
                "exit": _jsonify(r["exit_date"]),
                "reason": un_reason(st, r["entry_date"], r["exit_date"], Y),
                "vals": {c: round(float(r[c]), 2) for c in cols if r[c] is not None}})
        if rows:
            groups.append({"table": cfg["label"], "table_en": tb,
                           "cols": {c: UN_COL_CN.get(c, c) for c in sorted(cols)}, "rows": rows})
    return {"month": month, "groups": groups}


def api_ac_data(cur, qs):
    """专业公司利润分析（2026-11-26 用户确定新增路由）：读 AC 表标准化入库数据。
    行=指标（metric，含 ·子项），列=专业公司（sector，含合计），值=交叉值。
    行/列顺序按入库 id（= 配置穷举顺序）；month 缺省取最新账期。
    2026-12-11 用户确定：titles 返回 X/Y 轴「展示名」映射（键=入库键 std_name 回退规则，值=配置 display_name），
    展示名只改标题不改键；离线内嵌旧快照无 titles 时前端回退原键名。"""
    ensure_ac_display_cols(cur)
    cur.execute(f"SELECT DISTINCT period_month m FROM `{DB_NAME}`.`profit_ac_metrics` "
                f"ORDER BY m DESC")
    months = [r["m"] for r in cur.fetchall()]
    if not months:
        return {"months": [], "month": None, "rows": [], "titles": {"metric": {}, "sector": {}}}
    month = (qs.get("month", [""])[0] or "").strip()
    if month not in months:
        month = months[0]
    cur.execute(f"SELECT metric, sector, value FROM `{DB_NAME}`.`profit_ac_metrics` "
                f"WHERE period_month=%s ORDER BY id", (month,))
    rows = [{"metric": r["metric"], "sector": r["sector"],
             "value": float(r["value"]) if r["value"] is not None else None}
            for r in cur.fetchall()]
    def title_map(tbl, lk, is_metric=False):
        # 与 step8_1.load_rules() 的入库键回退规则严格一致，保证展示名能对上 profit_ac_metrics 的键
        fallback = f"REPLACE({lk},'>','·')" if is_metric else lk
        cur.execute(f"SELECT IFNULL(NULLIF(std_name,''), {fallback}) AS k, display_name "
                    f"FROM `{DB_NAME}`.`{tbl}` WHERE enabled=1 "
                    f"AND display_name IS NOT NULL AND display_name<>''")
        return {r["k"]: r["display_name"] for r in cur.fetchall()}

    titles = {"metric": title_map("ac_rule_metric", "lookup_spec", True),
              "sector": title_map("ac_rule_sector", "lookup_name")}
    return {"months": months, "month": month, "rows": rows, "titles": titles}


# 系统设置（2026-11-26 用户确定）：AC 表定位配置在线维护——公司定位（X轴）/指标定位（Y轴）
# 2026-11-27 用户确定新增 region：区域公司配置（区域公司利润分析三张表的行名单与行序来源）
# 2026-11-27 用户确定新增 legal：法人过滤配置（profit_filter_config 的 legal_entity 关键字在线维护）
# 与 step8_1 的 DDL 对齐：sector 表查找列=lookup_name，metric 表查找列=lookup_spec
AC_RULE_TABLES = {"sector": ("ac_rule_sector", "lookup_name"),
                  "metric": ("ac_rule_metric", "lookup_spec"),
                  "region": ("profit_region_config", "region_name"),
                  "legal": ("profit_filter_config", "keyword"),
                  # 2026-12-17 用户确定：组织架构（片区→区域公司），复用 display 列机制
                  "org": ("ac_rule_org", "lookup_name")}
AC_DISPLAY_TABLES = ("sector", "metric", "org")   # sector/metric=报表轴标题；org=片区对应区域公司
ORG_RULE_DDL = """CREATE TABLE IF NOT EXISTS `{db}`.`ac_rule_org` (
  id INT AUTO_INCREMENT PRIMARY KEY COMMENT '技术主键',
  lookup_name VARCHAR(255) NOT NULL COMMENT '管理归属片区/所属部门名称',
  std_name VARCHAR(255) NULL COMMENT '标准名（空=同查找名）',
  display_name VARCHAR(255) NULL COMMENT '项目接管所属区域公司名称',
  sort INT NOT NULL DEFAULT 0 COMMENT '排序',
  enabled TINYINT NOT NULL DEFAULT 1 COMMENT '1=启用 0=停用',
  UNIQUE KEY uk_lookup (lookup_name),
  load_time DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '维护时间'
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci
  COMMENT='组织架构配置（立项台账片区→区域公司）'
"""


def ensure_ac_display_cols(cur):
    """幂等补齐 display_name（老库无该列时自动加，不影响已有配置数据）。
    展示名只用于报表 X/Y 轴标题，不参与 step8_1 定位、不改变 profit_ac_metrics 的入库键。"""
    for t in AC_DISPLAY_TABLES:
        tbl = AC_RULE_TABLES[t][0]
        if t == "org":
            cur.execute(ORG_RULE_DDL.format(db=DB_NAME))   # 首次访问自动建表，避免未跑 step1_2 时报错
        cur.execute("SELECT COUNT(*) AS n FROM information_schema.COLUMNS "
                    "WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s AND COLUMN_NAME='display_name'",
                    (DB_NAME, tbl))
        if not cur.fetchone()["n"]:
            cur.execute(f"ALTER TABLE `{DB_NAME}`.`{tbl}` ADD COLUMN display_name VARCHAR(255) NULL "
                        f"COMMENT '展示名（报表轴标题；空=回退标准名/查找名）' AFTER std_name")


def api_ac_rule_get(cur, qs):
    """读取系统设置配置（table=sector|metric|region|legal），按 sort,id 排序返回全部行。"""
    table = (qs.get("table", [""])[0] or "").strip()
    if table not in AC_RULE_TABLES:
        raise ValueError(f"未知配置表: {table}")
    if table == "legal":
        # 法人过滤配置：profit_filter_config 结构不同（filter_type/keyword/remark，无 sort 列），按 id 序
        cur.execute(f"SELECT id, keyword, enabled, remark FROM `{DB_NAME}`.`profit_filter_config` "
                    f"WHERE filter_type='legal_entity' ORDER BY id")
        return {"table": table, "rows": [
            {"id": r["id"], "lookup": r["keyword"], "std": "", "display": "", "sort": i + 1,
             "enabled": bool(r["enabled"]), "remark": r["remark"] or ""}
            for i, r in enumerate(cur.fetchall())]}
    has_display = table in AC_DISPLAY_TABLES
    if has_display:
        ensure_ac_display_cols(cur)
    tbl, lk = AC_RULE_TABLES[table]
    cur.execute(f"SELECT id, {lk} AS lookup_name, std_name, "
                f"{'display_name' if has_display else 'NULL'} AS display_name, sort, enabled "
                f"FROM `{DB_NAME}`.`{tbl}` ORDER BY sort, id")
    return {"table": table, "rows": [
        {"id": r["id"], "lookup": r["lookup_name"],
         "std": r["std_name"] or "", "display": r["display_name"] or "",
         "sort": r["sort"], "enabled": bool(r["enabled"])}
        for r in cur.fetchall()]}


def org_region_key(name):
    """台账「XX区域公司」→ 系统配置「XX」；配置里已有全名则直接用。"""
    s = str(name or "").strip()
    return s[:-4] if s.endswith("区域公司") else s


def api_org_tree(cur, qs):
    """组织架构树：区域公司(配置ID+名称) → 片区(8位编码唯一) → 项目(立项编码唯一)。"""
    try:
        cur.execute(f"SELECT DISTINCT period_month m FROM `{DB_NAME}`.`profit_project_baseinfo` ORDER BY m")
        months = [str(r["m"]) for r in cur.fetchall() if r["m"]]
    except pymysql.err.MySQLError:
        months = []
    month = (qs.get("month", [""])[0] or "").strip()
    if month not in months:
        month = months[-1] if months else ""
    cur.execute(f"SELECT id, region_name FROM `{DB_NAME}`.`profit_region_config` "
                f"WHERE enabled=1 ORDER BY sort, id")
    cfg_rows = cur.fetchall()
    roots = []
    idx = {}
    for r in cfg_rows:
        node = {"id": r["id"], "name": r["region_name"], "areas": [], "_areaMap": {},
                "areaCount": 0, "projectCount": 0}
        roots.append(node)
        idx[org_region_key(r["region_name"])] = node
    unmatched = {"id": 0, "name": "未配置区域公司", "areas": [], "_areaMap": {},
                 "areaCount": 0, "projectCount": 0}
    if month:
        cur.execute(f"SELECT lixiang_code, project_name, org_area_code, org_area, "
                    f"org_region_company, project_status FROM `{DB_NAME}`.`profit_project_baseinfo` "
                    f"WHERE period_month=%s ORDER BY org_region_company, org_area_code, lixiang_code", (month,))
        rows = cur.fetchall()
    else:
        rows = []
    for r in rows:
        root = idx.get(org_region_key(r["org_region_company"]), unmatched)
        code = str(r["org_area_code"] or "").strip()
        area_name = str(r["org_area"] or "").strip() or "未命名片区"
        area_key = code or ("NAME:" + area_name)
        area = root["_areaMap"].get(area_key)
        if area is None:
            area = {"code": code, "name": area_name, "projects": [], "projectCount": 0,
                    "sourceRegion": r["org_region_company"] or ""}
            root["_areaMap"][area_key] = area
            root["areas"].append(area)
        pcode = str(r["lixiang_code"] or "").strip()
        if not pcode or any(p["code"] == pcode for p in area["projects"]):
            continue
        area["projects"].append({"code": pcode, "name": r["project_name"] or "",
                                 "status": r["project_status"] or ""})
    out_regions = []
    for root in roots + ([unmatched] if unmatched["areas"] else []):
        for area in root["areas"]:
            area["projectCount"] = len(area["projects"])
            area.pop("_areaMap", None)
        root["areaCount"] = len(root["areas"])
        root["projectCount"] = sum(a["projectCount"] for a in root["areas"])
        root.pop("_areaMap", None)
        out_regions.append(root)
    return {"month": month, "months": months, "regions": out_regions}


def api_waterfall(cur, qs):
    """半收付瀑布图：按区域公司/片区/项目给出本期与去年同口径指标及同比。"""
    TB = {"qc": "profit_pure_quanze_pnl_cur", "qp": "profit_pure_quanze_pnl_prev",
          "bc": "profit_pure_banshoufu_pnl_cur", "bp": "profit_pure_banshoufu_pnl_prev",
          "dc": "profit_debt_cur", "dp": "profit_debt_prev",
          "dt": "profit_debt_target", "db": "profit_debt_before_prev"}
    tb = {k: f"`{DB_NAME}`.`{v}`" for k, v in TB.items()}
    try:
        cur.execute(f"SELECT DISTINCT period_month m FROM {tb['qc']} ORDER BY m")
        months = [str(r["m"]) for r in cur.fetchall() if r["m"]]
    except pymysql.err.MySQLError:
        return {"error": "权责收支表不存在，请先运行 step2_3 入库"}
    month = (qs.get("month", [""])[0] or "").strip()
    if month not in months:
        month = months[-1] if months else ""

    cur.execute(f"SELECT id, region_name FROM `{DB_NAME}`.`profit_region_config` "
                f"WHERE enabled=1 ORDER BY sort, id")
    region_opts = [{"id": r["id"], "name": r["region_name"]} for r in cur.fetchall()]
    cur.execute(f"SELECT DISTINCT org_area_code, org_area FROM `{DB_NAME}`.`profit_project_baseinfo` "
                f"WHERE period_month=%s AND org_area_code IS NOT NULL AND org_area_code<>'' "
                f"ORDER BY org_area", (month,))
    area_opts = [{"code": r["org_area_code"], "name": r["org_area"] or ""} for r in cur.fetchall()]
    cur.execute(f"SELECT DISTINCT lixiang_code, project_name FROM `{DB_NAME}`.`profit_project_baseinfo` "
                f"WHERE period_month=%s AND lixiang_code IS NOT NULL AND lixiang_code<>'' "
                f"ORDER BY project_name", (month,))
    project_opts = [{"code": r["lixiang_code"], "name": r["project_name"] or ""} for r in cur.fetchall()]

    scope = (qs.get("scope", ["all"])[0] or "all").strip()
    cond, args, label = "", [], "全部"
    if scope == "region" and region_opts:
        try:
            rid = int((qs.get("region_id", ["0"])[0] or "0").strip())
        except (TypeError, ValueError):
            rid = 0
        hit = next((r for r in region_opts if r["id"] == rid), None)
        if hit:
            cond, args, label = "AND region=%s", [hit["name"]], hit["name"]
    elif scope == "all_regions":
        names = [r["name"] for r in region_opts]
        cond = "AND region IN (" + ",".join(["%s"] * len(names)) + ")" if names else "AND 1=0"
        args = names
        label = "全部区域"
    elif scope in ("area", "project"):
        if scope == "area":
            acode = (qs.get("area_code", [""])[0] or "").strip()
            try:
                rid = int((qs.get("region_id", ["0"])[0] or "0").strip())
            except (TypeError, ValueError):
                rid = 0
            hit_region = next((r for r in region_opts if r["id"] == rid), None)
            reg_sql, reg_args = "", []
            if hit_region:
                reg_sql, reg_args = "AND org_region_company LIKE %s", [hit_region["name"] + "%"]
            cur.execute(f"SELECT DISTINCT lixiang_code, org_area FROM `{DB_NAME}`.`profit_project_baseinfo` "
                        f"WHERE period_month=%s AND org_area_code=%s {reg_sql}",
                        (month, acode, *reg_args))
            rows_for_codes = cur.fetchall()
            area_name = next((r["org_area"] for r in rows_for_codes if r["org_area"]), acode)
            label = f"{hit_region['name']}·{area_name}" if hit_region else area_name
        else:
            pcode = (qs.get("project_code", [""])[0] or "").strip()
            cur.execute(f"SELECT DISTINCT lixiang_code FROM `{DB_NAME}`.`profit_project_baseinfo` "
                        f"WHERE period_month=%s AND lixiang_code=%s", (month, pcode))
            rows_for_codes = cur.fetchall()
            label = next((p["name"] for p in project_opts if p["code"] == pcode), pcode)
        codes = [str(r["lixiang_code"]) for r in rows_for_codes if r["lixiang_code"]]
        if codes:
            cond = "AND lixiang_code IN (" + ",".join(["%s"] * len(codes)) + ")"
            args = codes
        else:
            cond, args = "AND 1=0", []

    def agg_q(key):
        cur.execute(f"SELECT SUM(COALESCE(revenue,0)) revenue, "
                    f"SUM(COALESCE(outsourcing_cost,0)) outsrc, "
                    f"SUM(COALESCE(own_labor_cost,0)) labor, "
                    f"SUM(COALESCE(engineering_cost,0)) eng, "
                    f"SUM(COALESCE(energy_cost,0)) energy, "
                    f"SUM(COALESCE(energy_service_income,0)) energy_in "
                    f"FROM {tb[key]} WHERE period_month=%s {cond}", (month, *args))
        r = cur.fetchone()
        return {k: float(r[k] or 0) for k in ("revenue", "outsrc", "labor", "eng", "energy", "energy_in")}

    def agg_b(key):
        cur.execute(f"SELECT SUM(COALESCE(cash_income_incl_tax,0)) cash_incl, "
                    f"SUM(COALESCE(cash_income_excl_tax,0)) cash_excl, "
                    f"SUM(COALESCE(nonrecurring_income,0)) nonrec, "
                    f"SUM(COALESCE(expense_subtotal,0)) subtotal, "
                    f"SUM(COALESCE(sales_expense,0)) sales, "
                    f"SUM(COALESCE(management_expense,0)) mgmt, "
                    f"SUM(COALESCE(finance_expense,0)) finance, "
                    f"SUM(COALESCE(income_tax,0)) tax, "
                    f"SUM(COALESCE(assess_net_profit,0)) profit "
                    f"FROM {tb[key]} WHERE period_month=%s {cond}", (month, *args))
        r = cur.fetchone()
        return {k: float(r[k] or 0) for k in ("cash_incl", "cash_excl", "nonrec", "subtotal", "sales", "mgmt", "finance", "tax", "profit")}

    def agg_debt(key, extra):
        cur.execute(f"SELECT SUM(COALESCE(unreached_amount,0)) v FROM {tb[key]} "
                    f"WHERE period_month=%s AND TRIM(ownership_attr)='单一业权' {extra} {cond}",
                    (month, *args))
        return float(cur.fetchone()["v"] or 0)

    qc, qp = agg_q("qc"), agg_q("qp")
    bc, bp = agg_b("bc"), agg_b("bp")
    ucc = agg_debt("dc", "AND TRIM(assess_attr)='政企服务'")
    ucy = agg_debt("dp", "")
    ut = agg_debt("dt", "AND TRIM(assess_attr)='政企服务'")
    ub = agg_debt("db", "")

    def pack(q, b, adj):
        cost_outsrc, cost_labor = q["outsrc"], q["labor"]
        cost_eng, cost_energy = q["eng"], q["energy"] - q["energy_in"]
        vat = b["cash_incl"] - b["cash_excl"]       # 增值税 = 含税 - 不含税
        # 严格按用户公式：其他支出 = 支出小计 - 自有人力 - 外包人力 - 能耗成本 - 工程费用
        other_expense = b["subtotal"] - cost_labor - cost_outsrc - q["energy"] - cost_eng
        return {"revenue": q["revenue"],
                "cost_outsrc": cost_outsrc, "cost_labor": cost_labor,
                "cost_eng": cost_eng, "cost_energy": cost_energy,
                "energy_cost": q["energy"], "energy_service_income": q["energy_in"],
                "cost_total": cost_outsrc + cost_labor + cost_eng + cost_energy,
                "cash_incl": b["cash_incl"], "cash_excl": b["cash_excl"],
                "vat": vat, "nonrecurring_income": b["nonrec"],
                "expense_subtotal": b["subtotal"], "other_expense": other_expense,
                "sales_expense": b["sales"], "management_expense": b["mgmt"],
                "finance_expense": b["finance"],
                "income_tax": b["tax"],
                "bsf_profit": b["profit"],
                "adj_amount": adj, "bsf_adj": b["profit"] + adj}

    cur_v = pack(qc, bc, ucc - ucy)
    prev_v = pack(qp, bp, ut - ub)
    cur_v["adj_cur_now"] = ucc
    cur_v["adj_cur_last1231"] = ucy
    prev_v["adj_prev_target"] = ut
    prev_v["adj_prev_before1231"] = ub
    keys = ("revenue", "cost_total", "cash_incl", "bsf_profit", "adj_amount", "bsf_adj")
    yoy = {k: round(cur_v[k] - prev_v[k], 2) for k in keys}
    yoy_rate = {k: (None if not prev_v[k] else round((cur_v[k] - prev_v[k]) / abs(prev_v[k]) * 100, 2))
                for k in keys}
    return {"month": month, "months": months, "scope": scope, "label": label,
            "options": {"regions": region_opts, "areas": area_opts, "projects": project_opts},
            "cur": {k: round(v, 2) for k, v in cur_v.items()},
            "prev": {k: round(v, 2) for k, v in prev_v.items()},
            "yoy": yoy, "yoyRate": yoy_rate}


def save_ac_rule(cur, payload):
    """保存 AC 表定位配置：整表替换（配置表小，先删后插单事务，幂等且不会留脏行）。
    payload: {table: sector|metric|region|legal, rows: [{lookup, std, display, sort, enabled}]}
    2026-12-11 用户确定：sector/metric 增加 display（展示名=报表 X/Y 轴标题）。"""
    table = (payload.get("table") or "").strip()
    if table not in AC_RULE_TABLES:
        raise ValueError(f"未知配置表: {table}")
    rows = payload.get("rows") or []
    has_display = table in AC_DISPLAY_TABLES
    if has_display:
        ensure_ac_display_cols(cur)
    data = []
    for r in rows:
        lookup = str(r.get("lookup") or "").strip()
        if not lookup:
            raise ValueError("查找名不能为空")
        if table == "metric" and ">" in lookup and ">" not in lookup.replace(" ", ""):
            pass  # 顶级>子项写法由 step8_1 解析，这里不做强校验
        try:
            sort = int(r.get("sort") or 0)
        except (TypeError, ValueError):
            raise ValueError(f"排序值非法: {r.get('sort')!r}")
        data.append((lookup, str(r.get("std") or "").strip(), sort,
                     1 if r.get("enabled") else 0, str(r.get("display") or "").strip()))
    if len(data) != len({d[0] for d in data}):
        raise ValueError("查找名重复（同一配置表内必须唯一）")
    if table == "legal":
        # 法人过滤配置：只整组替换 legal_entity 类型行（其它 filter_type 不动），
        # 关键字相同的历史备注保留（如来源说明），新关键字备注为空
        cur.execute(f"SELECT keyword, remark FROM `{DB_NAME}`.`profit_filter_config` "
                    f"WHERE filter_type='legal_entity'")
        remarks = {r["keyword"]: r["remark"] for r in cur.fetchall()}
        cur.execute(f"DELETE FROM `{DB_NAME}`.`profit_filter_config` WHERE filter_type='legal_entity'")
        cur.executemany(
            f"INSERT INTO `{DB_NAME}`.`profit_filter_config` (filter_type, keyword, enabled, remark) "
            f"VALUES ('legal_entity', %s, %s, %s)",
            [(lk_, en, remarks.get(lk_)) for lk_, _, _, en, _ in data])
        return {"table": table, "saved": len(data)}
    tbl, lk = AC_RULE_TABLES[table]
    cur.execute(f"DELETE FROM `{DB_NAME}`.`{tbl}`")
    if has_display:
        cur.executemany(
            f"INSERT INTO `{DB_NAME}`.`{tbl}` ({lk}, std_name, sort, enabled, display_name) "
            f"VALUES (%s, %s, %s, %s, %s)", data)
    else:
        cur.executemany(
            f"INSERT INTO `{DB_NAME}`.`{tbl}` ({lk}, std_name, sort, enabled) "
            f"VALUES (%s, %s, %s, %s)", [d[:4] for d in data])
    return {"table": table, "saved": len(data)}


def api_dash(cur, qs):
    """首页看板（2026-11-27 用户确定新增，独立接口不改既有逻辑）：
    ① 区域公司维度营收/成本汇总（按右上角数据月份，GROUP BY region）；
    ② 收入/成本/折让变化趋势（全部可用数据月份 GROUP BY period_month）。
    口径与「据项目状态分析」一致：营收=营业收入(revenue)；
    成本=人力成本(业务外包+项目自有人力)+工程成本+能耗成本净额(能耗成本-能源服务收入)；
    折让=折让金额(discount_amount，库内负数)；另附考核净利润未含管理费。取数：权责收支·当年表。"""
    tb = f"`{DB_NAME}`.`profit_pure_quanze_pnl_cur`"
    rev = "COALESCE(revenue,0)"
    cost = ("(COALESCE(outsourcing_cost,0)+COALESCE(own_labor_cost,0)+COALESCE(engineering_cost,0)"
            "+COALESCE(energy_cost,0)-COALESCE(energy_service_income,0))")
    disc = "COALESCE(discount_amount,0)"
    net = "COALESCE(assess_net_profit,0)"
    try:
        cur.execute(f"SELECT DISTINCT period_month m FROM {tb} ORDER BY m")
        months = [str(r["m"]) for r in cur.fetchall()]
    except Exception:
        return {"months": [], "month": "", "regions": [], "total": {}, "trend": [],
                "error": "权责收支·当年表不存在或无数据，请先运行 step2_3 入库"}
    month = (qs.get("month", [""])[0] or "").strip()
    if month not in months:
        month = months[-1] if months else ""
    total = {"revenue": 0.0, "cost": 0.0, "discount": 0.0, "net": 0.0}
    regions = []
    if month:
        cur.execute(
            f"SELECT region, SUM({rev}) revenue, SUM({cost}) cost, SUM({disc}) discount, "
            f"SUM({net}) net FROM {tb} WHERE period_month = %s GROUP BY region ORDER BY revenue DESC",
            (month,))
        for r in cur.fetchall():
            row = {"region": r["region"] or "（未填区域）",
                   "revenue": float(r["revenue"] or 0), "cost": float(r["cost"] or 0),
                   "discount": float(r["discount"] or 0), "net": float(r["net"] or 0)}
            regions.append(row)
            for k in total:
                total[k] += row[k]
    trend = []
    cur.execute(f"SELECT period_month m, SUM({rev}) revenue, SUM({cost}) cost, SUM({disc}) discount, "
                f"SUM({net}) net FROM {tb} GROUP BY period_month ORDER BY m")
    for r in cur.fetchall():
        trend.append({"month": str(r["m"]), "revenue": float(r["revenue"] or 0),
                      "cost": float(r["cost"] or 0), "discount": float(r["discount"] or 0),
                      "net": float(r["net"] or 0)})
    return {"months": months, "month": str(month), "regions": regions,
            "total": {k: round(v, 2) for k, v in total.items()}, "trend": trend}


def api_region_company(cur, qs):
    """区域公司数据表（2026-11-27 用户确定，列结构参考桌面 sample.xlsx，仅用于区域公司利润分析路由）：
    今年/去年两组各 5 列（营业收入、净利润不含计提总部管理费、回款额、累计回收现金收入（含税）、
    半收付净利润不含计提总部管理费）+ 5 个同比（成本费用/半收付净利润额/半收付净利润率/回款额/回款率）。
    取数（今年/去年表统一打处理月批次，同月份查询）：权责表 revenue/assess_net_profit/discount_amount；
    半收付表 cash_income_excl_tax(=回款额)/cash_income_incl_tax/assess_net_profit。
    2026-12-11 用户确定：cur/prev 各增 discount（权责表折让金额汇总，元，库内为负数）；
    绝对值展示与「同比额 = |今年| − |去年|」由前端按展示口径计算，服务端不改写原值。
    2026-12-11 修复：四张纯净表统一按 legal_mode（本接口缺省 all 不过滤 / exclude 过滤）+ profit_filter_config
    enabled=1 关键字做法人过滤（legal_company/legal_entity，NULL 视为无法人保留），与 api_rep_data 同款。
    口径：成本费用=营业收入-净利润不含计提总部管理费；回款额=累计回收现金收入（不含税）；
    半收付净利润率=半收付净利润/累计回收现金收入（不含税）；回款率=回款额/营业收入；
    额同比=(今年-去年)/|去年|；率同比=今年率-去年率（百分点）。行=区域公司（营收降序）+区域小计。"""
    month = (qs.get("month", [""])[0] or "").strip()
    TB = {"qc": "profit_pure_quanze_pnl_cur", "qp": "profit_pure_quanze_pnl_prev",
          "bc": "profit_pure_banshoufu_pnl_cur", "bp": "profit_pure_banshoufu_pnl_prev"}
    tb = {k: f"`{DB_NAME}`.`{v}`" for k, v in TB.items()}
    # 法人过滤跟随筛选栏（2026-12-11 修复）：与 api_rep_data 共用 legal_sql_of / load_legal_kws，
    # 四张纯净表按各自法人列（legal_company/legal_entity）排除命中关键字行；legal_mode=all 不过滤。
    # 缺省 all 而非 exclude：首页看板 loadDash() 与 make_embed_h5 快照也调本接口且不带参数，
    # 保持它们原有「不过滤」口径不变；只有区域公司利润分析视图的 loadRegionCo() 显式传筛选栏开关状态。
    legal_mode = (qs.get("legal_mode", ["all"])[0] or "all").strip()
    legal_kws = load_legal_kws(cur, legal_mode)
    try:
        cur.execute(f"SELECT DISTINCT period_month m FROM {tb['qc']} ORDER BY m")
        months = [str(r["m"]) for r in cur.fetchall()]
    except Exception:
        return {"error": "权责收支表不存在，请先运行 step2_3 入库"}
    if month not in months:
        month = months[-1] if months else ""
    # 区域公司名单与行序来源 = 系统设置·区域公司配置（2026-11-27 用户确定）：
    # 行=启用的配置区域（按 sort 序）；库内存在但不在配置中的区域不进表不进小计；
    # 配置区域在库内无数据时以 0 展示（提示配置名与数据表区域值不一致）。
    cfg_regions = []
    try:
        cur.execute(f"SELECT region_name FROM `{DB_NAME}`.`profit_region_config` "
                    f"WHERE enabled=1 ORDER BY sort, id")
        cfg_regions = [r["region_name"] for r in cur.fetchall()]
    except pymysql.err.MySQLError:
        pass  # 配置表未建时回退：取库内实际区域并按营收降序

    def agg_quanze(t, bare, mm=None):
        mm = mm or month
        lsql = legal_sql_of(cur, bare, legal_kws)
        cur.execute(f"SELECT region, SUM(COALESCE(revenue,0)) revenue, "
                    f"SUM(COALESCE(assess_net_profit,0)) profit, "
                    f"SUM(COALESCE(discount_amount,0)) discount, "
                    f"SUM(COALESCE(outsourcing_cost,0)) outsrc, "
                    f"SUM(COALESCE(own_labor_cost,0)) labor, "
                    f"SUM(COALESCE(engineering_cost,0)) eng, "
                    f"SUM(COALESCE(energy_cost,0)) energy, "
                    f"SUM(COALESCE(energy_service_income,0)) energy_in, "
                    f"SUM(COALESCE(management_expense,0)) mgmt FROM {t} "
                    f"WHERE period_month=%s {lsql[0] if lsql else ''} GROUP BY region",
                    (mm, *(lsql[1] if lsql else [])))
        return {r["region"] or "（未填区域）": {
                "revenue": float(r["revenue"] or 0), "profit": float(r["profit"] or 0),
                "discount": float(r["discount"] or 0), "outsrc": float(r["outsrc"] or 0),
                "labor": float(r["labor"] or 0), "eng": float(r["eng"] or 0),
                "energy": float(r["energy"] or 0), "energy_in": float(r["energy_in"] or 0),
                "mgmt": float(r["mgmt"] or 0)}
                for r in cur.fetchall()}

    def agg_bsf(t, bare, mm=None):
        mm = mm or month
        lsql = legal_sql_of(cur, bare, legal_kws)
        cur.execute(f"SELECT region, SUM(COALESCE(cash_income_excl_tax,0)) cash_excl, "
                    f"SUM(COALESCE(cash_income_incl_tax,0)) cash_incl, "
                    f"SUM(COALESCE(assess_net_profit,0)) profit FROM {t} "
                    f"WHERE period_month=%s {lsql[0] if lsql else ''} GROUP BY region",
                    (mm, *(lsql[1] if lsql else [])))
        return {r["region"] or "（未填区域）": {"cash_excl": float(r["cash_excl"] or 0),
                "cash_incl": float(r["cash_incl"] or 0), "profit": float(r["profit"] or 0)}
                for r in cur.fetchall()}

    qcs, bcs = agg_quanze(tb["qc"], TB["qc"]), agg_bsf(tb["bc"], TB["bc"])
    qps, bps = agg_quanze(tb["qp"], TB["qp"]), agg_bsf(tb["bp"], TB["bp"])
    # 2026-12-14 用户确定新增「单月新增环比」：period_month 为累计快照，
    # 本月新增=本月累计−上月累计；上月新增=上月累计−上上月累计。同 legal_mode/区域口径。
    mi = months.index(month) if month in months else -1
    prev_month = months[mi - 1] if mi >= 1 else None
    prev2_month = months[mi - 2] if mi >= 2 else None
    qcs_m1 = agg_quanze(tb["qc"], TB["qc"], prev_month) if prev_month else None
    bcs_m1 = agg_bsf(tb["bc"], TB["bc"], prev_month) if prev_month else None
    qcs_m2 = agg_quanze(tb["qc"], TB["qc"], prev2_month) if prev2_month else None
    bcs_m2 = agg_bsf(tb["bc"], TB["bc"], prev2_month) if prev2_month else None
    zero_q = {"revenue": 0.0, "profit": 0.0, "discount": 0.0, "outsrc": 0.0,
              "labor": 0.0, "eng": 0.0, "energy": 0.0, "energy_in": 0.0, "mgmt": 0.0}
    zero_b = {"cash_excl": 0.0, "cash_incl": 0.0, "profit": 0.0}

    # 欠费分量（2026-12-11 用户确定新增「半收付净利润同比额（调整账期后）」）：按区域汇总未达账期，
    # 口径与 api_rep_data 的 EXTRA / 文档 §2.2–§2.3 完全一致：SUM(unreached_amount)、仅单一业权；
    # 截至当年/截至去年1月至目标月再筛政企服务（住宅行两项归零）；前年·截至前年1231 不筛政企；
    # 欠费表法人过滤按各表实际法人列自动接入（debt_cur/target 有 legal_entity 跟随开关，
    # debt_prev/before_prev 无法人列不过滤），与四张纯净表的 legal_mode 同源。
    debt_tb = {"dc": "profit_debt_cur", "dp": "profit_debt_prev",
               "dt": "profit_debt_target", "db": "profit_debt_before_prev"}

    def agg_debt(tk, extra):
        bare = debt_tb[tk]
        t = f"`{DB_NAME}`.`{bare}`"
        lsql = legal_sql_of(cur, bare, legal_kws)
        cur.execute(f"SELECT region, SUM(COALESCE(unreached_amount,0)) v FROM {t} "
                    f"WHERE period_month=%s AND TRIM(ownership_attr)='单一业权' {extra} "
                    f"{lsql[0] if lsql else ''} GROUP BY region",
                    (month, *(lsql[1] if lsql else [])))
        return {r["region"] or "（未填区域）": float(r["v"] or 0) for r in cur.fetchall()}

    ucc = agg_debt("dc", "AND TRIM(assess_attr)='政企服务'")   # 截至当年未达账期
    ucy = agg_debt("dp", "")                                    # 截至去年1231
    ut = agg_debt("dt", "AND TRIM(assess_attr)='政企服务'")   # 截至去年1月至目标月
    ub = agg_debt("db", "")                                   # 前年·截至前年1231
    zero_d = {"ucc": 0.0, "ucy": 0.0, "ut": 0.0, "ub": 0.0}

    def mk(q1, b1, q0, b0, d, mq1=None, mb1=None, mq2=None, mb2=None):
        def cost_of(q):
            if not q:
                return None
            return {"cost_fee": q["revenue"] - q["profit"],
                    "labor_cost": q["outsrc"] + q["labor"],
                    "eng_cost": q["eng"],
                    "energy_net": q["energy"] - q["energy_in"],
                    "mgmt_expense": q["mgmt"]}
        c1, c0 = cost_of(q1), cost_of(q0)
        m1c, m2c = cost_of(mq1), cost_of(mq2)
        cd = {"revenue": q1["revenue"], "profit": q1["profit"], "discount": q1["discount"],
              **c1,
              "cash_excl": b1["cash_excl"], "cash_incl": b1["cash_incl"], "bsf_profit": b1["profit"]}
        pd = {"revenue": q0["revenue"], "profit": q0["profit"], "discount": q0["discount"],
              **c0,
              "cash_excl": b0["cash_excl"], "cash_incl": b0["cash_incl"], "bsf_profit": b0["profit"]}

        def yoy(c, p):
            return None if (c is None or p is None or p == 0) else round((c - p) / abs(p) * 100, 2)

        def mom_of(cv, m1, k1, m2, k2):
            if not m1 or not m2:
                return {"inc": None, "prev_inc": None, "diff": None, "rate": None}
            v1, v2 = float(m1.get(k1) or 0), float(m2.get(k2) or 0)
            inc, pinc = round(cv - v1, 2), round(v1 - v2, 2)
            diff = round(inc - pinc, 2)
            rate = None if pinc == 0 else round(diff / abs(pinc) * 100, 2)
            return {"inc": inc, "prev_inc": pinc, "diff": diff, "rate": rate}

        mom = {
            "revenue": mom_of(cd["revenue"], mq1, "revenue", mq2, "revenue"),
            "cash_incl": mom_of(cd["cash_incl"], mb1, "cash_incl", mb2, "cash_incl"),
            "profit": mom_of(cd["profit"], mq1, "profit", mq2, "profit"),
            "cash_excl": mom_of(cd["cash_excl"], mb1, "cash_excl", mb2, "cash_excl"),
            "bsf_profit": mom_of(cd["bsf_profit"], mb1, "profit", mb2, "profit"),
            "cost_fee": mom_of(cd["cost_fee"], m1c, "cost_fee", m2c, "cost_fee"),
            "labor_cost": mom_of(cd["labor_cost"], m1c, "labor_cost", m2c, "labor_cost"),
            "eng_cost": mom_of(cd["eng_cost"], m1c, "eng_cost", m2c, "eng_cost"),
            "energy_net": mom_of(cd["energy_net"], m1c, "energy_net", m2c, "energy_net"),
            "mgmt_expense": mom_of(cd["mgmt_expense"], m1c, "mgmt_expense", m2c, "mgmt_expense"),
        }

        # 调整账期后 = 半收付净利润 + 未达账期调整（欠费单位元，与半收付表同单位）
        adj_prev = round(pd["bsf_profit"] + d["ut"] - d["ub"], 2)
        adj_cur = round(cd["bsf_profit"] + d["ucc"] - d["ucy"], 2)
        adj_yoy = round(adj_cur - adj_prev, 2)

        return {"cur": cd, "prev": pd, "mom": mom,
                # 2026-12-11 用户确定下发四个未达账期分量（元），供三表展示与数据核验：
                # 当年调整后 = bsf_cur + unreached_cur_cur − unreached_cur_y1231；
                # 去年调整后 = bsf_prev + unreached_target_y1231 − unreached_before_y1231
                "unreached_cur_y1231": round(d["ucy"], 2),
                "unreached_cur_cur": round(d["ucc"], 2),
                "unreached_before_y1231": round(d["ub"], 2),
                "unreached_target_y1231": round(d["ut"], 2),
                "bsf_adj_prev": adj_prev, "bsf_adj_cur": adj_cur, "yoy_bsf_adj": adj_yoy,
                # 成本费用同比、半收付净利润额同比（2026-11-30 用户确定）：不再按百分比，
                # 均改为今年 − 去年的差额（元），>0红 <0绿；成本费用=营业收入−净利润不含计提总部管理费
                "yoy_cost": round(cd["cost_fee"] - pd["cost_fee"], 2),
                "yoy_bsf_amt": round(cd["bsf_profit"] - pd["bsf_profit"], 2),
                # 半收付净利润率同比（2026-11-30 用户确定）：=（今年半收付净利润 − 去年）÷ |去年| × 100
                # （去年为负分母取绝对值；去年为 0 → None 显示 —），与 Excel 样表口径一致
                "yoy_bsf_rate": yoy(cd["bsf_profit"], pd["bsf_profit"]),
                # 回款额同比（2026-11-30 用户确定）：今年−去年差额（元），>0红 <0绿；
                # 取数列用累计回收现金收入（含税）cash_incl（不含税列仍用于回款额金额列与回款率）
                "yoy_cashback": round(cd["cash_incl"] - pd["cash_incl"], 2),
                # 回款率同比（2026-11-30 用户确定）：与半收付净利润率同比同款相对增长率，
                # 数据换成累计回收现金收入（含税）：（今年含税 − 去年含税）÷ |去年含税| × 100
                "yoy_cashback_rate": yoy(cd["cash_incl"], pd["cash_incl"]),
                # 累计回收现金收入（不含税）额/率同比（2026-12-04 用户确定）：算法同含税两列，基础数据用不含税 cash_excl
                "yoy_cash_excl": round(cd["cash_excl"] - pd["cash_excl"], 2),
                "yoy_cash_excl_rate": yoy(cd["cash_excl"], pd["cash_excl"])}

    if cfg_regions:
        regions = cfg_regions  # 名单与行序以配置为准
    else:
        regions = sorted(set(qcs) | set(qps) | set(bcs) | set(bps))
    def debt_of(rg):
        return {"ucc": ucc.get(rg, 0.0), "ucy": ucy.get(rg, 0.0),
                "ut": ut.get(rg, 0.0), "ub": ub.get(rg, 0.0)}

    def prev_of(m, rg, zero):
        return m.get(rg, zero) if m else None

    rows = [dict(mk(qcs.get(rg, zero_q), bcs.get(rg, zero_b),
                    qps.get(rg, zero_q), bps.get(rg, zero_b), debt_of(rg),
                    prev_of(qcs_m1, rg, zero_q), prev_of(bcs_m1, rg, zero_b),
                    prev_of(qcs_m2, rg, zero_q), prev_of(bcs_m2, rg, zero_b)), region=rg)
            for rg in regions]
    if not cfg_regions:
        rows.sort(key=lambda r: -r["cur"]["revenue"])

    def sum_q(d):
        return {k: sum(x[k] for x in d) for k in
                ("revenue", "profit", "discount", "outsrc", "labor", "eng", "energy", "energy_in", "mgmt")}

    def sum_b(d):
        return {"cash_excl": sum(x["cash_excl"] for x in d), "cash_incl": sum(x["cash_incl"] for x in d),
                "profit": sum(x["profit"] for x in d)}

    # 区域小计 = 展示行（配置启用的区域）之和（2026-11-27 用户确定：合计与可见行一致，
    # 不含未配置区域的数据）；未配置时 regions=全库区域，两者天然相等。
    total = mk(sum_q([qcs.get(rg, zero_q) for rg in regions]),
               sum_b([bcs.get(rg, zero_b) for rg in regions]),
               sum_q([qps.get(rg, zero_q) for rg in regions]),
               sum_b([bps.get(rg, zero_b) for rg in regions]),
               {k: sum(debt_of(rg)[k] for rg in regions)
                for k in ("ucc", "ucy", "ut", "ub")},
               sum_q([qcs_m1.get(rg, zero_q) for rg in regions]) if qcs_m1 else None,
               sum_b([bcs_m1.get(rg, zero_b) for rg in regions]) if bcs_m1 else None,
               sum_q([qcs_m2.get(rg, zero_q) for rg in regions]) if qcs_m2 else None,
               sum_b([bcs_m2.get(rg, zero_b) for rg in regions]) if bcs_m2 else None) if rows else None
    return {"month": str(month), "months": months, "prev_month": prev_month,
            "prev2_month": prev2_month, "rows": rows, "total": total}


# ── 项目分析（2026-11-28 新增，分析报表查看·项目分析路由专用）──
# 权责收支表指标列：(库列名, 展示名)
PA_QZ_COLS = [
    ("revenue", "营业收入"),
    ("discount_amount", "折让金额"),
    ("monthly_parking_income", "月租停车收入"),
    ("temp_parking_income", "临停收入"),
    ("energy_service_income", "能源服务收入"),
    ("outsourcing_cost", "业务外包成本"),
    ("own_labor_cost", "项目自有人力"),
    ("engineering_cost", "工程成本"),
    ("energy_cost", "能耗成本"),
    ("management_expense", "管理费用"),
    ("assess_net_profit", "考核净利润（未含管理费）"),
]
# 半收付表指标列：(输出键, 展示名)；bsf_net_profit 源列为 assess_net_profit（与报表口径一致）
PA_BS_COLS = [
    ("cash_income_excl_tax", "累计回收现金收入（不含税）"),
    ("cash_income_incl_tax", "累计回收现金收入（含税）"),
    ("bsf_net_profit", "半收付净利润（调整账期前）"),
]
# 指标 → 源表 sheet 与源表头（2026-12-03 用户确定：口径说明需写明取源表哪个表头）。
# 源头为纯净表（今年/去年纯净表.xlsx）的 权责收支明细表 / 半收付收支明细表 sheet，
# 表头名与 step2_2_pure_std.py FIELD_DEFS 的源别名一致。
PA_SRC_HEADERS = {
    "revenue": ("权责收支明细表", "营业收入"),
    "discount_amount": ("权责收支明细表", "折让金额"),
    "monthly_parking_income": ("权责收支明细表", "月租停车收入"),
    "temp_parking_income": ("权责收支明细表", "临停收入"),
    "energy_service_income": ("权责收支明细表", "能源服务收入"),
    "outsourcing_cost": ("权责收支明细表", "业务外包成本"),
    "own_labor_cost": ("权责收支明细表", "项目自有人力"),
    "engineering_cost": ("权责收支明细表", "工程费用"),
    "energy_cost": ("权责收支明细表", "能耗成本"),
    "management_expense": ("权责收支明细表", "管理费用"),
    "assess_net_profit": ("权责收支明细表", "考核净利润未含管理费"),
    "cash_income_excl_tax": ("半收付收支明细表", "累计回收现金收入（不含税）"),
    "cash_income_incl_tax": ("半收付收支明细表", "累计回收现金收入（含税）"),
    "bsf_net_profit": ("半收付收支明细表", "考核净利润未含管理费"),
}


BIZ_SQL = "AND TRIM(assess_attr) IN ('住宅服务','政企服务')"  # 与 api_rep_data.BIZ 白名单一致


def pa_cells_by_code(cur, month, legal_kws, cfg_regions):
    """按立项编码生成与 /api/rep_data 完全同构的项目指标对象（含 METRICS/EXTRA/派生全字段）。
    过滤条件与 api_rep_data.bucket 完全一致：BIZ 白名单 + 区域配置 + 法人过滤，不使用 REAL 排除，
    使全表合计（含异常行）与据项目状态分析逐指标一致。"""
    store = {}

    def add(code, key, v):
        if v is None:
            return
        c = store.setdefault(code, {})
        c[key] = round(c.get(key, 0.0) + float(v), 2)

    # 按表合并查询（原逐指标 30 次 SQL → 8 次；数据量与结果完全一致）
    by_table = {}
    for m, (pk, ck, col) in METRICS.items():
        by_table.setdefault(pk, []).append((m + "_prev", col))
        by_table.setdefault(ck, []).append((m + "_cur", col))
    for ek, (tk, col, _) in EXTRA.items():
        by_table.setdefault(tk, []).append((ek, col))

    for tk, pairs in by_table.items():
        tb = TABLES[tk]["table"]
        lg = legal_sql_of(cur, tb, legal_kws)
        cols = ", ".join(f"`{col}`" for _, col in pairs)
        extras = " ".join(extra for _, (etk, _, extra) in EXTRA.items() if etk == tk)
        sql = (f"SELECT lixiang_code, region, {cols} FROM `{DB_NAME}`.`{tb}` "
               f"WHERE period_month=%s {BIZ_SQL} {extras}")
        args = [month]
        if lg:
            sql += " " + lg[0]
            args += lg[1]
        cur.execute(sql, tuple(args))
        for r in cur.fetchall():
            if cfg_regions and (r["region"] or "").strip() not in cfg_regions:
                continue
            code = (r["lixiang_code"] or "").strip()
            for key, col in pairs:
                add(code, key, r[col])

    # 派生指标（与 api_rep_data.apply_derived 完全一致）
    for c in store.values():
        for suf in ("prev", "cur"):
            c[f"labor_cost_{suf}"] = round(
                (c.get(f"outsourcing_cost_{suf}", 0.0) or 0) + (c.get(f"own_labor_cost_{suf}", 0.0) or 0), 2)
            c[f"energy_minus_service_{suf}"] = round(
                (c.get(f"energy_cost_{suf}", 0.0) or 0) - (c.get(f"energy_service_income_{suf}", 0.0) or 0), 2)
        c["bsf_net_profit_adj_v"] = round(
            (c.get("bsf_net_profit_prev", 0.0) or 0) + (c.get("unreached_target_y1231", 0.0) or 0)
            - (c.get("unreached_before_y1231", 0.0) or 0), 2)
        c["bsf_net_profit_cur_adj_v"] = round(
            (c.get("bsf_net_profit_cur", 0.0) or 0) + (c.get("unreached_cur_cur", 0.0) or 0)
            - (c.get("unreached_cur_y1231", 0.0) or 0), 2)
        c["bsf_net_profit_yoy_amt_v"] = round(
            c["bsf_net_profit_cur_adj_v"] - c["bsf_net_profit_adj_v"], 2)
        for suf in ("prev", "cur"):
            c[f"cost_total_{suf}"] = round(
                c[f"labor_cost_{suf}"] + (c.get(f"engineering_cost_{suf}", 0.0) or 0)
                + c[f"energy_minus_service_{suf}"], 2)
    return store


def api_project_analysis(cur, qs):
    """项目分析：行=项目（按立项编码，仅真实项目：编码非空、不含'.'、非 JKS999 调整行），
    指标=今年/去年双列（元），今年← *_cur 表、去年← *_prev 表（同处理月批次）。
    元数据（项目名/区域/属性/法人/项目状态）优先权责·当年，缺失按 当年半收付→去年权责→去年半收付 回退。
    法人过滤与报表一致（profit_filter_config enabled=1 关键字，legal_mode=all 不过滤）。
    同一编码多行时金额累加、元数据取首行。前端做维度勾选/方向/区域/属性/搜索筛选与小计。"""
    month = (qs.get("month", [""])[0] or "").strip()
    legal_mode = (qs.get("legal_mode", ["exclude"])[0] or "exclude").strip()
    tbn = {"qc": "profit_pure_quanze_pnl_cur", "qp": "profit_pure_quanze_pnl_prev",
           "bc": "profit_pure_banshoufu_pnl_cur", "bp": "profit_pure_banshoufu_pnl_prev"}
    tb = {k: f"`{DB_NAME}`.`{v}`" for k, v in tbn.items()}
    try:
        cur.execute(f"SELECT DISTINCT period_month m FROM {tb['qc']} ORDER BY m")
        months = [str(r["m"]) for r in cur.fetchall()]
    except Exception:
        return {"error": "权责收支表不存在，请先运行 step2_3 入库"}
    if month not in months:
        month = months[-1] if months else ""
    legal_kws = load_legal_kws(cur, legal_mode)
    # 区域名单以「区域公司配置」为唯一来源（2026-11-30 用户确定）：仅展示启用的配置区域，
    # 库内存在但不在配置中的区域行（如金匠/集团总部/安保/空间调整）不进表也不进小计；
    # 配置表未建时回退为数据实际区域。
    cfg_regions = []
    try:
        cur.execute(f"SELECT region_name FROM `{DB_NAME}`.`profit_region_config` "
                    f"WHERE enabled=1 ORDER BY sort, id")
        cfg_regions = [r["region_name"] for r in cur.fetchall()]
    except pymysql.err.MySQLError:
        pass

    REAL = ("lixiang_code IS NOT NULL AND lixiang_code <> '' "
            "AND lixiang_code NOT LIKE '%%.%%' AND lixiang_code <> 'JKS999'")
    sel_q = ", ".join(f"`{c}`" for c, _ in PA_QZ_COLS)
    sel_b = ", ".join(("`assess_net_profit` AS `bsf_net_profit`" if k == "bsf_net_profit" else f"`{k}`")
                      for k, _ in PA_BS_COLS)

    def fetch(key, sel, keys):
        sql = (f"SELECT lixiang_code, assess_project, region, assess_attr, legal_company, project_status, {sel} "
               f"FROM {tb[key]} WHERE period_month=%s AND {REAL}")
        args = [month]
        lg = legal_sql_of(cur, tbn[key], legal_kws)
        if lg:
            sql += " " + lg[0]
            args += lg[1]
        cur.execute(sql, tuple(args))
        out = {}
        for r in cur.fetchall():
            code = (r["lixiang_code"] or "").strip()
            v = {k: (float(r[k]) if r[k] is not None else None) for k in keys}
            if code in out:  # 同一编码多行：金额累加（None 视为 0，双方皆 None 保持 None）
                for k in keys:
                    a, b = out[code]["_v"][k], v[k]
                    out[code]["_v"][k] = None if (a is None and b is None) else (a or 0) + (b or 0)
            else:
                out[code] = {"name": r["assess_project"], "region": r["region"],
                             "attr": r["assess_attr"], "legal": r["legal_company"],
                             "status": (r["project_status"] or "").strip(), "_v": v}
        return out

    qz_keys = [c for c, _ in PA_QZ_COLS]
    bs_keys = [k for k, _ in PA_BS_COLS]
    qc, qp = fetch("qc", sel_q, qz_keys), fetch("qp", sel_q, qz_keys)
    bc, bp = fetch("bc", sel_b, bs_keys), fetch("bp", sel_b, bs_keys)

    # 未达账期与调整账期后数值统一由 pa_cells_by_code 产出（与据项目状态分析同口径）
    cells_by_code = pa_cells_by_code(cur, month, legal_kws, cfg_regions)
    # 欠费表（尤其前年欠费表）存在少量编码未出现在四张纯净表，但仍属有效项目且带未达账期金额；
    # 以立项台账为基础确定项目行与元数据（2026-12-29 用户确定）：
    # 台账是全量项目清单，避免仅按四张纯净表并集丢掉「只在欠费表出现」的项目；
    # 指标金额仍按各源表求和（cells_by_code 已按源表口径/法人过滤），台账未命中的少量编码兜底保留。
    ledger_meta = {}
    try:
        cur.execute(f"SELECT lixiang_code, project_name, org_region_company, service_team, "
                    f"project_status, legal_company FROM `{DB_NAME}`.`profit_project_baseinfo` "
                    f"WHERE period_month=%s AND {REAL} {BIZ_SQL.replace('assess_attr', 'service_team')}", (month,))
        for r in cur.fetchall():
            code = (r["lixiang_code"] or "").strip()
            if not code:
                continue
            org = (r["org_region_company"] or "").strip()
            rg = org.replace("区域公司", "").strip()
            if cfg_regions and rg not in cfg_regions:
                continue
            ledger_meta[code] = {"name": r["project_name"], "region": rg,
                                 "attr": r["service_team"], "legal": r["legal_company"],
                                 "status": (r["project_status"] or "").strip()}
    except pymysql.err.MySQLError:
        pass
    debt_meta = {}
    for tk, tbname in (("debt_cur", "profit_debt_cur"), ("debt_prev", "profit_debt_prev"),
                       ("debt_before_prev", "profit_debt_before_prev"), ("debt_target", "profit_debt_target")):
        try:
            cur.execute(f"SELECT lixiang_code, assess_project, region, assess_attr, legal_company, project_status "
                        f"FROM `{DB_NAME}`.`{tbname}` WHERE period_month=%s {BIZ_SQL}", (month,))
            for r in cur.fetchall():
                code = (r["lixiang_code"] or "").strip()
                if code and code not in debt_meta:
                    debt_meta[code] = {"name": r["assess_project"], "region": r["region"],
                                       "attr": r["assess_attr"], "legal": r["legal_company"],
                                       "status": (r["project_status"] or "").strip()}
        except pymysql.err.MySQLError:
            pass
    # 项目标签筛选：按启用拆分规则的组合归属（member_map）判定，与据项目状态分析完全一致
    # （规则 A：高备低收←10、调价←01,11 双标签归调价；规则 B：爆发期←1）
    cur.execute(f"SELECT rule_code FROM `{DB_NAME}`.`profit_split_rule` WHERE enabled=1 ORDER BY sort, id")
    active_rules = [load_split_rule(cur, r["rule_code"]) for r in cur.fetchall()]
    active_rules = [r for r in active_rules if r]
    all_fields = list(dict.fromkeys(f for r in active_rules for f, _ in r["fields"]))
    tag_fields = list(dict.fromkeys(
        (g["key"], g["label"]) for r in active_rules for g in r["groups"] if not g["is_none"]))
    raw_tags = {}
    if all_fields:
        try:
            cur.execute(f"SELECT lixiang_code, " + ", ".join(f"`{f}`" for f in all_fields)
                        + f" FROM `{DB_NAME}`.`profit_project_tag` WHERE period_month=%s", (month,))
            for r in cur.fetchall():
                raw_tags[(r["lixiang_code"] or "").strip()] = {f: int(r[f] or 0) for f in all_fields}
        except pymysql.err.MySQLError:
            pass

    def classify_tags(code):
        vals = raw_tags.get(code, {})
        out = {key: 0 for key, _ in tag_fields}
        for r in active_rules:
            flds = [f for f, _ in r["fields"]]
            v = [vals.get(f, 0) for f in flds]
            gkey = split_group_of_rule(r, v, len(flds))
            if gkey in out:
                out[gkey] = 1
        return out
    rows = []
    # 项目范围与据项目状态分析一致：台账住宅/政企项目 ∪ cells_by_code 全部编码（含带点编码区域调整行）
    all_codes = set(ledger_meta) | set(cells_by_code)
    for code in sorted(all_codes):
        src = (ledger_meta.get(code) or qc.get(code) or bc.get(code) or qp.get(code)
               or bp.get(code) or debt_meta.get(code)
               or {"name": code, "region": "", "attr": "", "legal": "", "status": ""})
        if cfg_regions and src["region"] and src["region"] not in cfg_regions:
            continue  # 不在区域配置中的区域行不展示（无区域兜底编码一并保留）
        # 法人过滤只按各源表自身法人列执行（与据项目状态分析 legal_sql_of 一致）：
        # 欠费表无法人列，不因台账法人命中关键字而剔除项目行，否则合计会少于据项目状态分析
        v = {}
        for k in qz_keys:
            v[k] = [qc.get(code, {}).get("_v", {}).get(k), qp.get(code, {}).get("_v", {}).get(k)]
        for k in bs_keys:
            v[k] = [bc.get(code, {}).get("_v", {}).get(k), bp.get(code, {}).get("_v", {}).get(k)]
        # 调整账期后与同比额直接取 cells_by_code（与据项目状态分析派生公式一致）
        cc = cells_by_code.get(code, {})
        adj_cur = cc.get("bsf_net_profit_cur_adj_v", 0.0)
        adj_prev = cc.get("bsf_net_profit_adj_v", 0.0)
        rows.append({"code": code, "name": src["name"], "region": src["region"],
                     "attr": src["attr"], "legal": src["legal"], "status": src.get("status", ""),
                     "bsf_adj_prev": round(adj_prev, 2), "bsf_adj_cur": round(adj_cur, 2),
                     "yoy_bsf_adj": round(adj_cur - adj_prev, 2), "v": v,
                     "tags": classify_tags(code),
                     "cells": cells_by_code.get(code, {})})
    # 异常数据行：与据项目状态分析完全同源（data["__unmatched__"]，全指标同构），
    # 不受项目状态/标签/区域等筛选影响，前端单列一行并计入小计。
    # 重要：这 9 条异常明细对应的立项编码本身也在 pa.rows 中（pa_cells_by_code 未做时间窗判定），
    # 必须把 unmatched_codes 一并下发，前端从逐项目行中剔除，避免与小计重复累加（2026-12-31 修复 12.54 万重复）。
    rep_un = api_rep_data(cur, {"month": [month], "legal_mode": [legal_mode]})
    unmatched = rep_un["data"].get("__unmatched__", {})
    unmatched_rows = rep_un["unmatched_rows"]
    rep_un_detail = api_rep_unmatched(cur, {"month": [month], "legal_mode": [legal_mode]})
    unmatched_codes = sorted({str(r["code"] or "").strip()
                              for grp in rep_un_detail["groups"] for r in grp["rows"]
                              if str(r["code"] or "").strip()})
    return {"month": str(month), "months": months,
            "legal_mode": legal_mode, "legal_kws": legal_kws,  # 页面显式展示是否过滤法人及关键字
            "unmatched": unmatched, "unmatched_rows": unmatched_rows,
            "unmatched_codes": unmatched_codes,
            "metrics": {**{c: cn for c, cn in PA_QZ_COLS}, **{k: cn for k, cn in PA_BS_COLS}},
            # 指标 → 源表 sheet+源表头（前端口径行与下拉悬停展示，2026-12-03 用户确定）
            "metric_src": PA_SRC_HEADERS,
            # 指标按来源表分组（前端两个多选下拉分别展示权责表/半收付表指标）
            "metric_groups": {"权责收支表": {c: cn for c, cn in PA_QZ_COLS},
                              "半收付表": {k: cn for k, cn in PA_BS_COLS}},
            "regions": cfg_regions if cfg_regions
                       else sorted({r["region"] for r in rows if r["region"]}),
            "attrs": sorted({r["attr"] for r in rows if r["attr"]}),
            "statuses": sorted({r["status"] for r in rows if r["status"]}),
            "tag_fields": [{"field": f, "label": lbl} for f, lbl in tag_fields],
            "rows": rows}


def api_tables(cur, qs=None):
    """表清单+导航数量角标：month 参数指定时，行数只统计该账期（2026-11-26 用户确定：
    路由上的数据数量也要按右上角数据月份筛选），缺省口径不变（全表行数）。"""
    month = ((qs or {}).get("month", [""])[0] or "").strip()
    out = []
    for tid, cfg in TABLES.items():
        if month:
            cur.execute(f"SELECT COUNT(*) n FROM `{DB_NAME}`.`{cfg['table']}` "
                        f"WHERE period_month = %s", (month,))
        else:
            cur.execute(f"SELECT COUNT(*) n FROM `{DB_NAME}`.`{cfg['table']}`")
        n = cur.fetchone()["n"]
        cur.execute(f"SELECT DISTINCT period_month FROM `{DB_NAME}`.`{cfg['table']}` "
                    f"ORDER BY period_month DESC")
        months = [r["period_month"] for r in cur.fetchall()]
        out.append({"id": tid, "label": cfg["label"], "rows": n, "months": months,
                    "legal": bool(cfg["legal_col"])})
    return out


def api_quality(cur, qs):
    """异常项目数据核查：台账最新快照中「日期与项目状态不匹配」的项目（2026-11-26 用户确定规则）：
    已撤场→缺撤场时间（缺进场不算）；已进场/待撤场→缺进场时间。未进场无时间是正常状态，不算异常。"""
    cur.execute(f"SELECT MAX(period_month) m FROM `{DB_NAME}`.`profit_project_baseinfo`")
    mon = cur.fetchone()["m"]
    # 全局数据月份筛选（2026-11-26 用户确定：除系统设置外所有表按右上角数据时间筛选）
    month = (qs.get("month", [""])[0] or "").strip() or mon
    cur.execute(f"SELECT COUNT(*) n FROM `{DB_NAME}`.`profit_project_baseinfo` WHERE period_month = %s", (month,))
    has_data = cur.fetchone()["n"] > 0
    cond = ("WHERE period_month = %s AND ((project_status = '已撤场' AND exit_date IS NULL)"
            " OR (project_status IN ('已进场', '待撤场') AND entry_date IS NULL))")
    cur.execute(f"SELECT * FROM `{DB_NAME}`.`profit_project_baseinfo` {cond} "
                f"ORDER BY project_status, lixiang_code", (month,))
    raw = cur.fetchall()  # 先取数：get_columns 在同一 cursor 上执行 SHOW FULL COLUMNS 会覆盖结果集
    cols = get_columns(cur, "profit_project_baseinfo")
    names = [n for n, _ in cols]
    rows = []
    for r in raw:
        st, ed, xd = r.get("project_status") or "", r.get("entry_date"), r.get("exit_date")
        miss_e, miss_x = ed is None, xd is None
        if st == "已撤场":
            problem = "缺进场和撤场时间" if (miss_e and miss_x) else "缺撤场时间"
        else:
            problem = "缺进场时间"
        rows.append({**{k: _jsonify(v) for k, v in r.items() if k in names and k != "id"},
                     "problem": problem})
    stats = {}
    for r in rows:
        stats[r["project_status"]] = stats.get(r["project_status"], 0) + 1
    return {"month": str(month or ""), "latest": str(mon or ""), "available": has_data,
            "total": len(rows), "stats": stats, "columns": names, "rows": rows}


def api_query(cur, params):
    tid = params.get("t", [""])[0]
    cfg = TABLES.get(tid)
    if not cfg:
        raise ValueError(f"未知表: {tid}")
    cols = get_columns(cur, cfg["table"])
    col_names = [n for n, _ in cols]
    col_labels = {n: l for n, l in cols}
    conds, excluded = build_conds(cfg, params, cur)
    where = where_of(conds)
    args = [a for _, _, as_ in conds for a in as_]

    cur.execute(f"SELECT COUNT(*) n FROM `{DB_NAME}`.`{cfg['table']}` WHERE {where}", tuple(args))
    total = cur.fetchone()["n"]

    page = max(int(params.get("page", ["1"])[0]), 1)
    size = min(max(int(params.get("size", ["15"])[0]), 1), 500)
    order = ", ".join(f"`{c}`" for c in ("period_month", "region", "lixiang_code") if c in col_names)
    cur.execute(f"SELECT {', '.join('`' + c + '`' for c in col_names)} "
                f"FROM `{DB_NAME}`.`{cfg['table']}` WHERE {where} "
                f"ORDER BY {order} LIMIT %s OFFSET %s",
                tuple(args) + (size, (page - 1) * size))
    rows = [{k: _jsonify(v) for k, v in r.items()} for r in cur.fetchall()]

    # 金额汇总（当前全部筛选结果，非当前页）
    money_cols = [c for c in col_names if c in MONEY_KEYS]
    sums = {}
    if money_cols:
        select_sums = ", ".join(f"SUM(`{c}`) AS s{i}" for i, c in enumerate(money_cols))
        cur.execute(f"SELECT {select_sums} FROM `{DB_NAME}`.`{cfg['table']}` WHERE {where}",
                    tuple(args))
        row = cur.fetchone()
        sums = {c: (round(float(row[f"s{i}"]), 2) if row[f"s{i}"] is not None else None)
                for i, c in enumerate(money_cols)}

    # 筛选选项：各字段的 distinct 不受该字段自身筛选影响（否则选中后其它选项消失）
    options = {}
    for f in cfg["filters"]:
        sub_where = where_of([(fl, sql, as_) for fl, sql, as_ in conds if fl != f])
        sub_args = [a for fl, _, as_ in conds if fl != f for a in as_]
        cur.execute(f"SELECT DISTINCT `{f}` v FROM `{DB_NAME}`.`{cfg['table']}` "
                    f"WHERE `{f}` IS NOT NULL AND `{f}` <> '' AND {sub_where} "
                    f"ORDER BY v LIMIT 300", tuple(sub_args))
        options[f] = [r["v"] for r in cur.fetchall()]

    return {"total": total, "page": page, "size": size, "excluded": excluded,
            "legal": bool(cfg["legal_col"]),
            "columns": col_names, "col_labels": col_labels, "money_keys": sorted(money_cols),
            "sums": sums, "rows": rows, "options": options}


def _safe_file_path(base, name):
    """文件名安全校验（2026-11-30）：仅 .xlsx、禁止路径分隔符/..、解析后必须仍在 base 内。"""
    if not base or not name or "/" in name or "\\" in name or ".." in name:
        return None
    if not re.match(r"^[\w\u4e00-\u9fff（）()\-．.、 ]+\.xlsx$", name) or name.startswith("~$"):
        return None
    p = os.path.abspath(os.path.join(base, name))
    if os.path.commonpath([os.path.abspath(base), p]) != os.path.abspath(base):
        return None
    return p


# ── 月会报告 PPT 转换任务（2026-12-28 用户要求「手动点击转换按钮 + 显示进度」）──
_PPT_JOBS = {}          # month -> {status, pct, stage, data, ac_month, error}
_PPT_LOCK = threading.Lock()


def _ppt_worker(month):
    def progress(pct, stage):
        with _PPT_LOCK:
            job = _PPT_JOBS.get(month)
            if job:
                job["pct"], job["stage"] = pct, stage
    try:
        import ppt_render as P
        blob, ac_month = P.render_ppt(month, progress=progress)
        with _PPT_LOCK:
            _PPT_JOBS[month].update({"status": "done", "pct": 100, "stage": "生成完成",
                                     "data": blob, "ac_month": ac_month})
    except Exception as e:
        with _PPT_LOCK:
            job = _PPT_JOBS.get(month) or {}
            job.update({"status": "error", "stage": "生成失败", "error": str(e)})
            _PPT_JOBS[month] = job


def api_ppt_build(qs):
    """启动/复用当月 PPT 渲染任务；force=1 强制重渲染。"""
    month = (qs.get("month", [""])[0] or "").strip()
    if not re.match(r"^\d{6}$", month):
        return {"error": "缺少有效的数据月份 month 参数"}
    force = (qs.get("force", [""])[0] or "").strip() == "1"
    with _PPT_LOCK:
        job = _PPT_JOBS.get(month)
        if job and job["status"] == "running" and not force:
            return {"month": month, "status": "running", "pct": job["pct"], "stage": job["stage"]}
        if job and job["status"] == "done" and not force:
            return {"month": month, "status": "done", "pct": 100, "stage": job["stage"], "cached": True}
        _PPT_JOBS[month] = {"status": "running", "pct": 0, "stage": "准备中…",
                            "data": None, "ac_month": "", "error": ""}
    threading.Thread(target=_ppt_worker, args=(month,), daemon=True).start()
    return {"month": month, "status": "running", "pct": 0, "stage": "准备中…"}


def api_ppt_status(qs):
    """查询当月 PPT 转换进度（前端轮询）。"""
    month = (qs.get("month", [""])[0] or "").strip()
    with _PPT_LOCK:
        job = dict(_PPT_JOBS.get(month) or {})
    blob = job.pop("data", None)
    job.update({"month": month, "status": job.get("status", "idle"),
                "pct": job.get("pct", 0), "stage": job.get("stage", ""),
                "error": job.get("error", ""), "size": len(blob or b""),
                "name": f"月会报告_已填数_{month}.pptx"})
    return job


def ppt_cached_bytes(month):
    """取当月已渲染结果（未渲染返回 None），供 ZIP/单文件下载复用，避免二次渲染。"""
    if not re.match(r"^\d{6}$", month):
        return None
    with _PPT_LOCK:
        job = _PPT_JOBS.get(month)
        return job.get("data") if (job and job.get("status") == "done") else None


def api_files_list(qs):
    """右上角下载清单：源数据 = datasource\\{month}\\（月份文件夹缺文件回退根目录，
    与流水线定位规则一致）；标准化文件 = std\\*.xlsx（最新一次流水线产物，按月覆盖）。"""
    month = (qs.get("month", [""])[0] or "").strip()
    if not re.match(r"^\d{6}$", month):
        try:
            subs = [d for d in os.listdir(DATASOURCE_DIR)
                    if re.match(r"^\d{6}$", d) and os.path.isdir(os.path.join(DATASOURCE_DIR, d))]
            month = max(subs) if subs else ""
        except OSError:
            month = ""

    def lst(d):
        try:
            out = []
            for n in os.listdir(d):
                p = os.path.join(d, n)
                if os.path.isfile(p) and n.lower().endswith(".xlsx") and not n.startswith("~$"):
                    st = os.stat(p)
                    out.append({"name": n, "size": st.st_size, "mtime": datetime.datetime
                                .fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M")})
            return sorted(out, key=lambda x: x["name"])
        except OSError:
            return []

    src_dir = os.path.join(DATASOURCE_DIR, month) if month else DATASOURCE_DIR
    source = lst(src_dir)
    if not source and month:
        source = lst(DATASOURCE_DIR)
        src_dir = DATASOURCE_DIR
    # 标准化文件（2026-11-30 分年月改造）：std\{month}\ 优先，缺则回退 std 根目录（旧扁平产物）
    std_dir = os.path.join(STD_DIR, month) if month else STD_DIR
    std = lst(std_dir)
    if not std and month:
        std = lst(STD_DIR)
        std_dir = STD_DIR
    # 核对标注版（2026-12-29 用户确定）：step9_1_source_annotate.py 生成的原始表核对副本
    # 默认 std\{month}\核对标注；若存在「核对标注_中文时间条件」（中文时间条件新版）优先取
    annotate_dir = os.path.join(STD_DIR, month, "核对标注")
    annotate = lst(annotate_dir)
    alt_dir = os.path.join(STD_DIR, month, "核对标注_中文时间条件")
    if os.path.isdir(alt_dir):
        alt = lst(alt_dir)
        if alt:
            annotate, annotate_dir = alt, alt_dir
    # 月会报告 PPT（2026-12-28 用户确定）：模板 + 按当前数据月份实时渲染的成稿
    ppt = []
    try:
        import ppt_render as P
        if os.path.isfile(P.PPT_TEMPLATE):
            st = os.stat(P.PPT_TEMPLATE)
            ppt.append({"name": f"月会报告_已填数_{month}.pptx", "kind": "ppt_rendered",
                        "size": 0, "mtime": "按当前月份实时渲染",
                        "tip": "按当前数据月份实时填充模板生成"})
            ppt.append({"name": os.path.basename(P.PPT_TEMPLATE), "kind": "ppt_template",
                        "size": st.st_size,
                        "mtime": datetime.datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M"),
                        "tip": "黄色高亮待填坐标的原版模板"})
    except Exception:
        pass
    return {"month": month, "source": source, "source_dir": src_dir,
            "std": std, "std_dir": std_dir, "annotate": annotate, "annotate_dir": annotate_dir,
            "ppt": ppt}


def api_files_zip(qs):
    """勾选文件 ZIP 打包下载（2026-11-30；2026-12-28 增加 PPT）：
    files=kind:name|kind:name，kind ∈ {source, std, annotate, ppt_rendered, ppt_template}。
    source 按 month 取 datasource\\{month}\\（缺月回退根目录，与 api_files_list 一致），
    std 取 STD_DIR；ppt_rendered 按当前数据月份实时渲染模板，ppt_template 直接给原版模板。
    逐个经 _safe_file_path 校验，不存在/不合法的跳过不打断整包。
    ZIP 内结构：数据源表/<name>、标准数据/<name>、核对标注版/<name>、月会报告/<name>。
    成功返回 (bytes, packed, skipped)；无任何可打包文件返回 {"error": ...}。"""
    month = (qs.get("month", [""])[0] or "").strip()
    files = (qs.get("files", [""])[0] or "").strip()
    if not re.match(r"^\d{6}$", month):
        return {"error": "缺少有效的数据月份 month 参数"}
    if not files:
        return {"error": "缺少 files 参数"}

    src_base = os.path.join(DATASOURCE_DIR, month)
    if not os.path.isdir(src_base):
        src_base = DATASOURCE_DIR
    std_base = os.path.join(STD_DIR, month)   # 标准数据按数据月份文件夹取，缺则回退 std 根目录
    if not os.path.isdir(std_base):
        std_base = STD_DIR
    ann_base = os.path.join(STD_DIR, month, "核对标注")
    alt_ann = os.path.join(STD_DIR, month, "核对标注_中文时间条件")
    if os.path.isdir(alt_ann) and any(n.lower().endswith(".xlsx") for n in os.listdir(alt_ann)):
        ann_base = alt_ann
    pairs, skipped, mem = [], [], {}
    for item in files.split("|"):
        item = item.strip()
        if not item or ":" not in item:
            continue
        kind, _, name = item.partition(":")
        kind, name = kind.strip(), name.strip()
        if kind in ("ppt_rendered", "ppt_template"):
            try:
                import ppt_render as P
                if kind == "ppt_template":
                    if not os.path.isfile(P.PPT_TEMPLATE):
                        skipped.append(name or item); continue
                    with open(P.PPT_TEMPLATE, "rb") as f:
                        mem[f"月会报告/{name}"] = f.read()
                else:
                    blob = ppt_cached_bytes(month)
                    if blob is None:
                        blob, _ = P.render_ppt(month)
                    mem[f"月会报告/{name}"] = blob
            except Exception as e:
                skipped.append(f"{name}（{e}）")
            continue
        if kind == "source":
            base, arcdir = src_base, "数据源表"
        elif kind == "std":
            base, arcdir = std_base, "标准数据"
        elif kind == "annotate":
            base, arcdir = ann_base, "核对标注版"
        else:
            base = arcdir = None
        fp = _safe_file_path(base, name) if base else None
        if kind == "std" and (not fp or not os.path.isfile(fp)):
            fp = _safe_file_path(STD_DIR, name)   # 月份文件夹缺文件回退 std 根目录
        if not fp or not os.path.isfile(fp):
            skipped.append(name or item)
            continue
        pairs.append((fp, f"{arcdir}/{name}"))
    if not pairs and not mem:
        return {"error": "所选文件均不存在或名称不合法" +
                (f"（跳过：{'、'.join(skipped)}）" if skipped else "")}

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for fp, arc in pairs:
            with open(fp, "rb") as f:
                zf.writestr(arc, f.read())
        for arc, blob in mem.items():
            # PPTX 自身已是 ZIP，再 DEFLATED 几乎不压缩且耗时，直接 STORED
            zf.writestr(arc, blob, compress_type=zipfile.ZIP_STORED)
    return buf.getvalue(), len(pairs) + len(mem), skipped


class Handler(BaseHTTPRequestHandler):
    def _send(self, code, body, ctype="application/json; charset=utf-8"):
        data = body if isinstance(body, bytes) else json.dumps(body, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        path = urlparse(self.path).path
        try:
            if path == "/":
                with open(HTML_PATH, "rb") as f:
                    return self._send(200, f.read(), "text/html; charset=utf-8")
            if path in ("/china_map_data.js", "/dash_map_config.js", "/echarts.min.js",
                        "/echarts-gl.min.js", "/china_geo_data.js"):
                _p = os.path.join(HERE, "h5", path.lstrip("/"))
                if os.path.isfile(_p):
                    with open(_p, "rb") as f:
                        return self._send(200, f.read(), "text/javascript; charset=utf-8")
                return self._send(404, b"not found", "text/plain; charset=utf-8")
            if path == "/api/ppt_build":
                return self._send(200, api_ppt_build(parse_qs(urlparse(self.path).query)))
            if path == "/api/ppt_status":
                return self._send(200, api_ppt_status(parse_qs(urlparse(self.path).query)))
            if path == "/api/files_list":
                return self._send(200, api_files_list(parse_qs(urlparse(self.path).query)))
            if path == "/api/files_zip":
                r = api_files_zip(parse_qs(urlparse(self.path).query))
                if isinstance(r, dict):
                    return self._send(400, r)
                data, packed, skipped = r
                ts = datetime.datetime.now().strftime("%Y%m%d_%H%M")
                self.send_response(200)
                self.send_header("Content-Type", "application/zip")
                self.send_header("Content-Length", str(len(data)))
                self.send_header("X-Zip-Packed", str(packed))
                self.send_header("X-Zip-Skipped", "|".join(skipped))
                self.send_header("Access-Control-Expose-Headers", "X-Zip-Packed, X-Zip-Skipped")
                self.send_header("Content-Disposition",
                                 f"attachment; filename*=UTF-8''{quote('月会报告与数据文件_' + ts + '.zip')}")
                self.end_headers()
                self.wfile.write(data)
            if path == "/api/file_download":
                qs = parse_qs(urlparse(self.path).query)
                kind = (qs.get("kind", [""])[0] or "").strip()
                name = (qs.get("name", [""])[0] or "").strip()
                month = (qs.get("month", [""])[0] or "").strip()
                base = None
                if kind == "source":
                    base = (os.path.join(DATASOURCE_DIR, month)
                            if re.match(r"^\d{6}$", month) else None)
                elif kind == "std":
                    # 标准数据按数据月份文件夹取，缺则回退 std 根目录（旧扁平产物）
                    base = os.path.join(STD_DIR, month) if re.match(r"^\d{6}$", month) else STD_DIR
                    if not os.path.isdir(base):
                        base = STD_DIR
                elif kind == "annotate":
                    base = os.path.join(STD_DIR, month, "核对标注")
                    alt = os.path.join(STD_DIR, month, "核对标注_中文时间条件")
                    if os.path.isdir(alt) and any(n.lower().endswith(".xlsx") for n in os.listdir(alt)):
                        base = alt
                if kind in ("ppt_rendered", "ppt_template"):
                    try:
                        import ppt_render as P
                        if kind == "ppt_template":
                            if not os.path.isfile(P.PPT_TEMPLATE):
                                return self._send(404, {"error": "PPT 模板不存在"})
                            with open(P.PPT_TEMPLATE, "rb") as f:
                                data = f.read()
                        else:
                            data = ppt_cached_bytes(month)
                            if data is None:
                                data, _ = P.render_ppt(month)
                    except Exception as e:
                        return self._send(500, {"error": f"PPT 生成失败：{e}"})
                    ctype = ("application/vnd.openxmlformats-officedocument."
                             "presentationml.presentation")
                else:
                    fp = _safe_file_path(base, name)
                    if not fp or not os.path.isfile(fp):
                        return self._send(404, {"error": "文件不存在或名称不合法"})
                    with open(fp, "rb") as f:
                        data = f.read()
                    ctype = ("application/vnd.openxmlformats-officedocument."
                             "spreadsheetml.sheet")
                self.send_response(200)
                self.send_header("Content-Type", ctype)
                self.send_header("Content-Length", str(len(data)))
                self.send_header("Content-Disposition",
                                 f"attachment; filename*=UTF-8''{quote(name)}")
                self.end_headers()
                self.wfile.write(data)
                return
            conn = get_conn()
            try:
                cur = conn.cursor()
                if path == "/api/tables":
                    return self._send(200, api_tables(cur, parse_qs(urlparse(self.path).query)))
                if path == "/api/dash":
                    return self._send(200, api_dash(cur, parse_qs(urlparse(self.path).query)))
                if path == "/api/region_company":
                    return self._send(200, api_region_company(cur, parse_qs(urlparse(self.path).query)))
                if path == "/api/project_analysis":
                    return self._send(200, api_project_analysis(cur, parse_qs(urlparse(self.path).query)))
                if path == "/api/query":
                    return self._send(200, api_query(cur, parse_qs(urlparse(self.path).query)))
                if path == "/api/rep_dims":
                    return self._send(200, api_rep_dims(cur, parse_qs(urlparse(self.path).query)))
                if path == "/api/rep_data":
                    return self._send(200, api_rep_data(cur, parse_qs(urlparse(self.path).query)))
                if path == "/api/rep_drill":
                    return self._send(200, api_rep_drill(cur, parse_qs(urlparse(self.path).query)))
                if path == "/api/rep_unmatched":
                    return self._send(200, api_rep_unmatched(cur, parse_qs(urlparse(self.path).query)))
                if path == "/api/quality":
                    return self._send(200, api_quality(cur, parse_qs(urlparse(self.path).query)))
                if path == "/api/ac_data":
                    return self._send(200, api_ac_data(cur, parse_qs(urlparse(self.path).query)))
                if path == "/api/ac_rule_get":
                    return self._send(200, api_ac_rule_get(cur, parse_qs(urlparse(self.path).query)))
                if path == "/api/split_rules":
                    return self._send(200, api_split_rules(cur, parse_qs(urlparse(self.path).query)))
                if path == "/api/org_tree":
                    return self._send(200, api_org_tree(cur, parse_qs(urlparse(self.path).query)))
                if path == "/api/waterfall":
                    return self._send(200, api_waterfall(cur, parse_qs(urlparse(self.path).query)))
                return self._send(404, {"error": "not found"})
            finally:
                conn.close()
        except Exception as e:
            return self._send(500, {"error": str(e)})

    def do_POST(self):
        path = urlparse(self.path).path
        try:
            if path not in ("/api/ac_rule_save", "/api/split_rule_save"):
                return self._send(404, {"error": "not found"})
            try:
                n = int(self.headers.get("Content-Length") or 0)
                payload = json.loads(self.rfile.read(n).decode("utf-8"))
            except Exception as e:
                return self._send(400, {"error": f"请求体解析失败: {e}"})
            conn = get_conn()
            try:
                cur = conn.cursor()
                result = (save_split_rules(cur, payload) if path == "/api/split_rule_save"
                          else save_ac_rule(cur, payload))
                conn.commit()
                return self._send(200, result)
            finally:
                conn.close()
        except Exception as e:
            return self._send(500, {"error": str(e)})

    def log_message(self, fmt, *args):
        print(f"[{datetime.datetime.now():%H:%M:%S}] {self.address_string()} {fmt % args}")


def lan_ip():
    """取本机内网出口 IP（仅用于启动提示，不产生对外连接）"""
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("10.255.255.255", 1))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        try:
            return socket.gethostbyname(socket.gethostname())
        except Exception:
            return "<本机内网IP>"


def main():
    print("=" * 70)
    print(f"H5 数据查询服务  监听 {HOST}:{PORT}")
    print(f"本机访问: http://localhost:{PORT}")
    print(f"内网访问: http://{lan_ip()}:{PORT}   ← 同事用这个地址")
    print(f"页面: {HTML_PATH}")
    print(f"数据源: MySQL {DB_NAME}（10 张表，全字段展示 + 金额汇总）  Ctrl+C 停止")
    print("=" * 70)
    ThreadingHTTPServer((HOST, PORT), Handler).serve_forever()


if __name__ == "__main__":
    main()
