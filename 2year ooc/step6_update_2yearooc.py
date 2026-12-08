r"""
step6_update_2yearooc.py — 第六步：用 techthisyear 汇总回填 2yearooc 的「截止本月」三项欠费列

目标库: `ai search database`
目标表(待更新): 2yearooc     —— 通过 `匹配` 列关联
基础数据表(取数): techthisyear —— 通过 `PreinctNameAndHouseName` 列关联

规则（用户指定）:
  ① 定位年份 = 当前北京时间年份 − 2   (例: 当前 2026 → 定位 2024；当前 2025 → 定位 2023)
  ② 以 2yearooc.`匹配`  匹配  techthisyear.`PreinctNameAndHouseName`
  ③ 基础数据自 2020 年起统计，故年份序列 = 定位年份 逐年递减至 2020
     (例: 定位 2024 → 2024,2023,2022,2021,2020)。
     字段前缀 qf / djqf / kfsqf 固定，年份部分随定位年份变化，均不写死。
  ④ `截止XX年X月全量欠费金额` = Σ( qf{定位年} … qf2020 )      —— 跨所有匹配行求和
  ⑤ `截止XX年X月冻结金额`     = Σ( djqf{定位年} … djqf2020 )
  ⑥ `截止XX年X月开发商欠费`   = Σ( kfsqf{定位年} … kfsqf2020 )

  ⑦ 负数冻结修正（新增，可开关）:
     以关联键 PreinctNameAndHouseName 匹配 `negfrozen`.`匹配`，
     命中则该项再减去 `negfrozen`.`Arrears` 的合计；未命中不减。
     注: Arrears 为负数，执行「减去」即等价于把负数部分加回冻结金额。
     默认只作用于冻结金额（NEG_APPLY_TO = "frozen"）。
     独立性: 若某房产今年已无欠费记录（techthisyear 中查不到），
     只要 negfrozen 命中，仍以 0 为基数执行扣减（结果 = −Arrears > 0），
     不再被「未命中补零」吞掉。

  ⑧ 置零规则（回填完成后执行）—— 唯一生效的一条，两个条件必须同时成立:
        1) 目标行 `立项编码` 命中 `筛选.txt`（"|" 分隔的编码清单）；
        2) 目标行 `匹配` 列包含「停用」二字。
     同时满足 → 三列（全量欠费 / 冻结 / 开发商）强制置 0，覆盖已回填的值。
     其余任何情况（仅命中筛选但不含停用 / 仅含停用但不在筛选内 / 两者都不满足）
     一律不置 0，保留正常计算值。
     开关: FILTER_ENABLED（是否加载筛选范围）、DISABLED_ENABLED（是否做停用置零）、
           FILTER_ALONE_ZERO（True = 恢复已废止的「仅立项编码命中即置零」）。

  其中 “截止XX年X月” = 当前北京时间对应的报告期列（如 2026-07 → “截止26年7月底”）。

实现要点:
  - 目标期列名根据当前北京时间动态解析（不写死），自动在表中匹配对应列。
  - 求和采用 `SUM(\`col\`+0)`：对每个年份列单独求和后相加，
    NULL 自动被 SUM 忽略、空串/文本按 0 处理，兼容 DOUBLE 与 MEDIUMTEXT 两种存储。
  - 使用一条 UPDATE ... JOIN(聚合子查询) 完成回填，效率高。
"""

import argparse
import calendar
import os
import re
import sys
import threading
import time
from datetime import datetime

try:
    import pymysql
except ImportError:
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "pymysql", "-q"])
    import pymysql

import config as cfg

# 备份策略：更新前，把两张 MySQL 表(2yearooc / techthisyear)整表复制一份，
# 表名 = 原表名 + "_bak_" + 时间戳(YYYYMMDD_HHMMSS)，回退时整表还原。
BAK_SUFFIX_RE = re.compile(r"_bak_(\d{8}_\d{6})$")


def bak_name(table, ts):
    return f"{table}_bak_{ts}"


# ============================ 日志 & MySQL 进度监控 ============================
LOG_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "step6_run.log")


class _Tee:
    """把 stdout 同时输出到控制台和日志文件（实时刷新）。"""

    def __init__(self, path, stream):
        # 首次创建时写入 UTF-8 BOM（Excel/记事本打开不乱码），之后追加不再写 BOM
        if not os.path.exists(path) or os.path.getsize(path) == 0:
            with open(path, "w", encoding="utf-8-sig"):
                pass
        self._f = open(path, "a", encoding="utf-8")
        self._s = stream

    def write(self, data):
        self._s.write(data)
        self._f.write(data)
        self._f.flush()

    def flush(self):
        self._s.flush()
        self._f.flush()


def install_tee():
    """将所有 print 同时落盘到 step6_run.log。"""
    if not isinstance(sys.stdout, _Tee):
        sys.stdout = _Tee(LOG_FILE, sys.stdout)


def start_mysql_watcher(interval=3):
    """后台线程：每 interval 秒 SHOW PROCESSLIST，把本库正在执行的查询进度打到日志。

    返回 (线程, 停止事件)，任务结束后调用 stop_mysql_watcher 停止。
    """
    stop = threading.Event()

    def loop():
        try:
            c = pymysql.connect(host=DB["host"], port=DB["port"], user=DB["user"],
                                password=DB["password"], charset=DB["charset"],
                                connect_timeout=10, read_timeout=7200, write_timeout=7200)
            cur = c.cursor()
            cur.execute(f"USE `{DATABASE}`")
            while not stop.is_set():
                cur.execute("SHOW FULL PROCESSLIST")
                for r in cur.fetchall():
                    # 列: Id, User, Host, db, Command, Time, State, Info
                    row = list(r) + [None] * 8
                    rid, _db, _cmd, db, cmd, t, state, info = (
                        row[0], row[3], row[4], row[3], row[4], row[5], row[6], row[7]
                    )
                    if db == DATABASE and cmd == "Query" and (t or 0) > 0:
                        # 不截断 INFO，完整显示 SQL（SHOW FULL PROCESSLIST 输出完整 SQL）
                        info_str = str(info) if info else ""
                        print(f"[MySQL进度] Id={rid} 已运行={t}s State={state}")
                        if info_str:
                            for line in info_str.split("\n"):
                                print(f"    SQL> {line}")
                stop.wait(interval)
            cur.close()
            c.close()
        except Exception as e:
            print(f"[MySQL进度] watcher 异常: {e}")

    th = threading.Thread(target=loop, daemon=True)
    th.start()
    return th, stop


def stop_mysql_watcher(th, stop):
    stop.set()
    th.join(timeout=3)


# ============================ 连接配置 ============================
DB = dict(
    host="localhost",
    port=3306,
    user="root",
    password="morelove2",
    charset="utf8mb4",
)
DATABASE = "ai search database"     # 目标库名（原样含空格）
TARGET_TABLE = "2yearooc"           # 目标表（待更新）
BASE_TABLE = "techthisyear"         # 基础数据表（取数）
# =================================================================

# 关联列
MATCH_COL_TARGET = "匹配"                    # 目标表关联列
MATCH_COL_BASE = "PreinctNameAndHouseName"   # 基础表关联列

# 字段前缀（固定，年份可变）
PREFIX_FULL = "qf"        # 全量欠费
PREFIX_FROZEN = "djqf"    # 冻结（冻结欠费）
PREFIX_DEV = "kfsqf"      # 开发商欠费

# 目标期三项列的中文后缀
SUFFIX_FULL = "全量欠费金额"
SUFFIX_FROZEN = "冻结金额"
SUFFIX_DEV = "开发商欠费"

MIN_YEAR = 2020           # 基础数据统计起始年

# ---- 负数冻结金额扣减（规则⑦，新增）----
# 来源表: Step 0.5 导入的 negfrozen（负数冻结金额明细）
# 关联键: 与原有回填同一个键 —— 基础表 PreinctNameAndHouseName
#         等价于目标表 `匹配`，故扣减时用 t.`匹配` = n.k 关联
# 扣减值: SUM(`Arrears`)，Arrears 为负数，「减去」即把负数部分加回
NEG_ENABLED = True          # False = 关闭扣减，完全回到修改前的原逻辑
NEG_TABLE = "negfrozen"     # 负数冻结金额表
NEG_MATCH_COL = "匹配"      # negfrozen 中的关联列
NEG_AMOUNT_COL = "Arrears"  # 扣减金额列
NEG_APPLY_TO = "frozen"     # 作用于哪一项: frozen / full / dev / all

# ---- 筛选范围（筛选.txt，仅作判定条件，不单独置零）----
# 读取筛选文件（"|" 分隔的立项编码），仅用于「停用」置零的双条件判定之一。
# 注意: 2026-10-09 用户明确规则 —— 只有「立项编码在筛选范围内」且「匹配含停用」
#       才置 0；仅立项编码命中、但匹配不含「停用」的行，不置 0。
FILTER_ENABLED = True                                    # False = 不加载筛选范围
FILTER_ALONE_ZERO = False                                # True = 恢复旧的「仅立项编码命中即置零」（已废止）
FILTER_FILE = os.path.join(cfg.DATA_DIR, "筛选.txt")     # 筛选文件
FILTER_COL = "立项编码"                                   # 目标表中的立项编码列名

# ---- 「停用」置零（在立项编码筛选之外追加的规则）----
# 目标表 `匹配` 列中包含「停用」二字的行 → 三列同样强制置 0
DISABLED_ENABLED = True      # False = 关闭「停用」置零
DISABLED_COL = "匹配"        # 判定列（目标表）
DISABLED_KEYWORD = "停用"    # 命中关键字
# True  = 停用置零必须「立项编码命中筛选范围」且「匹配含停用」两个条件同时成立；
# False = 旧行为：只要 `匹配` 含「停用」就置零（会误伤非筛选项目内自带停用的房产）
DISABLED_REQUIRE_FILTER = True

# ---- 可选覆盖（None 表示按当前北京时间自动推断）----
OVERRIDE_LOCATE_YEAR = None   # 例如手动指定 2024
OVERRIDE_YY = None            # 目标期列的两位年份，例如 26
OVERRIDE_MONTH = None         # 目标期月份，例如 7


def get_columns(cur, database, table):
    """返回表的列名列表（按序）。"""
    cur.execute(
        "SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS "
        "WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s ORDER BY ORDINAL_POSITION",
        (database, table),
    )
    return [r[0] for r in cur.fetchall()]


def month_tokens(year, month):
    """当前月份可能出现在列名中的 token 候选（按优先级）。

    观察到的两种命名:
      - 6~12 月: "6月底" / "7月底" ...
      - 3~5  月: 月末日期 "331" / "430" / "531"
    """
    last_day = calendar.monthrange(year, month)[1]
    return [
        f"{month}月底",
        f"{month}{last_day}",
        f"{month}{last_day:02d}",
        f"{month:02d}{last_day:02d}",
        f"{month}月",
    ]


def resolve_target_columns(target_cols, yy, year, month):
    """根据当前年月，在目标表列中解析出三项目标期列名。

    返回 {"full": col, "frozen": col, "dev": col}；解析失败抛 RuntimeError。
    """
    colset = set(target_cols)
    tokens = month_tokens(year, month)
    result = {}
    for key, suffix in (("full", SUFFIX_FULL),
                        ("frozen", SUFFIX_FROZEN),
                        ("dev", SUFFIX_DEV)):
        found = None
        for tk in tokens:
            cand = f"截止{yy}年{tk}{suffix}"
            if cand in colset:
                found = cand
                break
        if not found:
            tried = "、".join(f"截止{yy}年{tk}{suffix}" for tk in tokens)
            raise RuntimeError(
                f"未在 `{TARGET_TABLE}` 中找到「{suffix}」对应的目标期列。"
                f"已尝试: {tried}\n现有列: {target_cols}"
            )
        result[key] = found
    return result


def build_sum_expr(prefix, years, base_colset):
    """构造某前缀在 years 各列上的求和表达式；仅纳入实际存在的列。"""
    parts = []
    missing = []
    for y in years:
        col = f"{prefix}{y}"
        if col in base_colset:
            parts.append(f"SUM(`{col}`+0)")
        else:
            missing.append(col)
    if missing:
        print(f"    [警告] 基础表缺失列(按 0 处理): {', '.join(missing)}")
    if not parts:
        return "0"
    return "(" + " + ".join(parts) + ")"


def get_conn():
    """建立连接并切换到目标库（含长超时，防大查询被断）。"""
    conn = pymysql.connect(
        host=DB["host"], port=DB["port"], user=DB["user"],
        password=DB["password"], charset=DB["charset"],
        connect_timeout=30, read_timeout=7200, write_timeout=7200,
    )
    cur = conn.cursor()
    cur.execute(f"USE `{DATABASE}`")
    # 确保当前会话的超时足够长
    cur.execute("SET SESSION wait_timeout = 7200")
    cur.execute("SET SESSION interactive_timeout = 7200")
    cur.execute("SET SESSION net_read_timeout = 7200")
    cur.execute("SET SESSION net_write_timeout = 7200")
    return conn, cur


def resolve_target_columns_from_conn(cur, target_cols):
    """按「当前月的上一个月」(报告期) 解析目标期三列；供 update/backup/restore 复用。

    例: 当前 2026-07 → 报告期 2026-06 → 解析 "截止26年6月底..." 三列。
    跨年: 当前 2026-01 → 报告期 2025-12。
    """
    now = cfg.beijing_now()
    if now.month == 1:
        rep_year, rep_month = now.year - 1, 12
    else:
        rep_year, rep_month = now.year, now.month - 1
    yy = OVERRIDE_YY if OVERRIDE_YY is not None else rep_year % 100
    tgt_month = OVERRIDE_MONTH if OVERRIDE_MONTH is not None else rep_month
    return resolve_target_columns(target_cols, yy, rep_year, tgt_month), yy, tgt_month


def list_backups(cur):
    """列出所有 step6 备份的时间戳（按降序），每个时间戳对应两张整表备份。"""
    cur.execute(
        "SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES "
        "WHERE TABLE_SCHEMA=%s AND TABLE_NAME LIKE %s ORDER BY TABLE_NAME DESC",
        (DATABASE, "%_bak_%"),
    )
    ts_set = set()
    for (name,) in cur.fetchall():
        m = BAK_SUFFIX_RE.search(name)
        if m:
            ts_set.add(m.group(1))
    return sorted(ts_set, reverse=True)


def copy_table(cur, src, dst):
    """在 MySQL 内整表复制：保留结构(含索引)后拷贝全量数据。"""
    cur.execute(f"DROP TABLE IF EXISTS `{dst}`")
    cur.execute(f"CREATE TABLE `{dst}` LIKE `{src}`")
    cur.execute(f"INSERT INTO `{dst}` SELECT * FROM `{src}`")


def create_backup(cur):
    """整表复制 2yearooc 与 techthisyear 到带时间戳的备份表；返回时间戳。"""
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    print(f"  [备份] 正在整表复制 `{TARGET_TABLE}` → `{bak_name(TARGET_TABLE, ts)}` ...")
    tgt_bak = bak_name(TARGET_TABLE, ts)
    copy_table(cur, TARGET_TABLE, tgt_bak)
    print(f"  [备份] 正在整表复制 `{BASE_TABLE}` → `{bak_name(BASE_TABLE, ts)}` ...")
    base_bak = bak_name(BASE_TABLE, ts)
    copy_table(cur, BASE_TABLE, base_bak)
    return ts, tgt_bak, base_bak


def restore_backup(cur, ts):
    """从指定时间戳的两张整表备份还原。返回 (影响目标表行数, 影响基础表行数)。"""
    tgt_bak = bak_name(TARGET_TABLE, ts)
    base_bak = bak_name(BASE_TABLE, ts)
    for tbl, bak in ((TARGET_TABLE, tgt_bak), (BASE_TABLE, base_bak)):
        cur.execute(f"DELETE FROM `{tbl}`")
        cur.execute(f"INSERT INTO `{tbl}` SELECT * FROM `{bak}`")
    n_tgt = cur.execute(f"SELECT COUNT(*) FROM `{TARGET_TABLE}`")
    return n_tgt


def safe_drop_index(cur, table, idx_name):
    """尝试删除索引，不存在则静默跳过（兼容中断后重跑）。"""
    try:
        cur.execute(f"ALTER TABLE `{table}` DROP INDEX `{idx_name}`")
        print(f"  [清理残留] 已删除 `{table}`.`{idx_name}`")
    except Exception as e:
        if hasattr(e, 'args') and e.args[0] in (1091, 1099):
            pass  # 索引不存在，正常
        else:
            raise


def load_filter_codes(path):
    """读取筛选文件，按 "|" 分隔出立项编码，去重去空。返回编码列表。

    兼容 utf-8-sig / gbk 两种编码，并把换行也视为分隔符（支持多行书写）。
    """
    if not os.path.exists(path):
        raise FileNotFoundError(f"筛选文件不存在: {path}")
    raw = None
    for enc in ("utf-8-sig", "gbk"):
        try:
            with open(path, encoding=enc) as f:
                raw = f.read()
            break
        except UnicodeDecodeError:
            continue
    if raw is None:
        with open(path, encoding="utf-8", errors="replace") as f:
            raw = f.read()

    text = raw.replace("\r\n", "|").replace("\n", "|").replace("\r", "|")
    codes, seen = [], set()
    for part in text.split("|"):
        c = part.strip()
        if c and c not in seen:
            seen.add(c)
            codes.append(c)
    return codes


def resolve_filter_column(target_cols):
    """在目标表中定位立项编码列：优先用 FILTER_COL，其次自动找含「立项」且含「编码」的列。

    找不到返回 None（由调用方报错，不静默跳过）。
    """
    colset = set(target_cols)
    if FILTER_COL in colset:
        return FILTER_COL
    for c in target_cols:
        if "立项" in c and "编码" in c:
            return c
    return None


def do_update():
    """正常模式：备份 → 聚合临时表 → 建前缀索引 → UPDATE → 补零 → 筛选置零 → 清理索引 → 校验。"""
    now = cfg.beijing_now()
    print("=" * 68)
    print("Step6: 用 techthisyear 汇总回填 2yearooc「截止本月」三项欠费列")
    print("=" * 68)
    print(f"  当前北京时间: {now:%Y-%m-%d %H:%M:%S}")

    year = now.year
    month = now.month
    locate_year = OVERRIDE_LOCATE_YEAR if OVERRIDE_LOCATE_YEAR else year - 2

    if locate_year < MIN_YEAR:
        print(f"  [ERROR] 定位年份 {locate_year} 早于统计起始年 {MIN_YEAR}，无法汇总。")
        return

    years = list(range(locate_year, MIN_YEAR - 1, -1))
    print(f"  ① 定位年份: {locate_year}  (当前年 {year} - 2)")
    print(f"  ③ 汇总年份序列: {years}")

    conn, cur = get_conn()
    th, stop = start_mysql_watcher()   # 后台实时监控 MySQL 进度

    target_cols = get_columns(cur, DATABASE, TARGET_TABLE)
    base_cols = get_columns(cur, DATABASE, BASE_TABLE)
    base_colset = set(base_cols)

    if MATCH_COL_TARGET not in set(target_cols):
        print(f"  [ERROR] 目标表缺少关联列 `{MATCH_COL_TARGET}`")
        return
    if MATCH_COL_BASE not in base_colset:
        print(f"  [ERROR] 基础表缺少关联列 `{MATCH_COL_BASE}`")
        return

    tgt, yy, tgt_month = resolve_target_columns_from_conn(cur, target_cols)
    print(f"  ②/④⑤⑥ 目标期列(截止{yy}年{tgt_month}月):")
    print(f"     全量欠费 -> `{tgt['full']}`")
    print(f"     冻结     -> `{tgt['frozen']}`")
    print(f"     开发商   -> `{tgt['dev']}`")

    # 构造 SUM 表达式（用于临时聚合表）
    full_expr = build_sum_expr(PREFIX_FULL, years, base_colset)
    frozen_expr = build_sum_expr(PREFIX_FROZEN, years, base_colset)
    dev_expr = build_sum_expr(PREFIX_DEV, years, base_colset)

    # ---- 更新前先整表备份 ----
    ts, tgt_bak, base_bak = create_backup(cur)
    conn.commit()
    print(f"\n[备份] 已整表复制并提交: `{tgt_bak}`、 `{base_bak}`")

    # ================================================================
    # 阶段 1/3: 聚合 techthisyear → 临时表 (解决 MEDIUMTEXT 无索引的性能问题)
    # ================================================================
    print("\n" + "-" * 50)
    print("[阶段 1/3] 聚合 techthisyear → 临时表 tmp_step6_agg")
    print("-" * 50)
    t0 = datetime.now()

    # 先在 techthisyear 上加前缀索引（加速 GROUP BY）
    idx_base = f"idx_step6_phname"
    safe_drop_index(cur, BASE_TABLE, idx_base)  # 先清理可能残留的索引
    print(f"  [建前缀索引] ALTER TABLE `{BASE_TABLE}` ADD INDEX `{idx_base}` (`{MATCH_COL_BASE}`(200))")
    cur.execute(f"ALTER TABLE `{BASE_TABLE}` ADD INDEX `{idx_base}` (`{MATCH_COL_BASE}`(200))")

    # 创建空临时表（先删除可能残留的，再创建）"
    print(f"  [建临时表] 创建 tmp_step6_agg 结构 ...")
    cur.execute("DROP TEMPORARY TABLE IF EXISTS tmp_step6_agg")
    cur.execute(f"""
        CREATE TEMPORARY TABLE tmp_step6_agg (
            k VARCHAR(1024) NOT NULL,
            full_a DOUBLE DEFAULT 0,
            frozen_a DOUBLE DEFAULT 0,
            dev_a DOUBLE DEFAULT 0,
            neg_a DOUBLE DEFAULT 0,
            INDEX idx_agg_k (k(200))
        )
    """)

    # 聚合填充
    agg_sql = f"""
INSERT INTO tmp_step6_agg (k, full_a, frozen_a, dev_a)
SELECT `{MATCH_COL_BASE}` AS k,
       {full_expr}   AS full_a,
       {frozen_expr} AS frozen_a,
       {dev_expr}    AS dev_a
FROM `{BASE_TABLE}`
WHERE `{MATCH_COL_BASE}` IS NOT NULL AND `{MATCH_COL_BASE}` <> ''
GROUP BY `{MATCH_COL_BASE}`
""".strip()
    print(f"  [聚合SQL] 长度 {len(agg_sql)} 字符")
    print(f"  [聚合SQL] 完整内容:")
    print(f"  ╔" + "═" * 70 + "╗")
    for line in agg_sql.split("\n"):
        print(f"  ║  {line}")
    print(f"  ╚" + "═" * 70 + "╝")
    print(f"  执行中 ...")
    cur.execute(agg_sql)
    conn.commit()

    # 检查聚合结果
    cur.execute("SELECT COUNT(*), SUM(full_a), SUM(frozen_a), SUM(dev_a) FROM tmp_step6_agg")
    agg_count, sum_full, sum_frozen, sum_dev = cur.fetchone()
    print(f"  聚合完成: {agg_count} 个唯一匹配项 (耗时 {(datetime.now()-t0).total_seconds():.1f}s)")
    print(f"    全量欠费合计: {sum_full or 0:,.2f}")
    print(f"    冻结合计:     {sum_frozen or 0:,.2f}")
    print(f"    开发商合计:   {sum_dev or 0:,.2f}")

    # 不再需要基础表的索引，安全删除
    safe_drop_index(cur, BASE_TABLE, idx_base)

    # ================================================================
    # 阶段 1.5/3: 聚合 negfrozen（负数冻结金额）→ 临时表 tmp_step6_negfrozen
    # ================================================================
    neg_count = 0
    neg_hit = 0
    if NEG_ENABLED:
        print("\n" + "-" * 50)
        print(f"[阶段 1.5/3] 聚合 `{NEG_TABLE}`（负数冻结金额）→ 临时表 tmp_step6_negfrozen")
        print("-" * 50)
        t_neg = datetime.now()

        # 源表存在性检查（不做静默跳过，避免"以为扣了其实没扣"）
        cur.execute(
            "SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES "
            "WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s",
            (DATABASE, NEG_TABLE),
        )
        if cur.fetchone()[0] == 0:
            print(f"  [ERROR] 扣减源表 `{NEG_TABLE}` 不存在，无法执行负数冻结扣减。")
            print(f"         请先执行 Step 0.5 导入，或将 NEG_ENABLED 设为 False 回到原逻辑。")
            stop_mysql_watcher(th, stop)
            cur.close()
            conn.close()
            return

        idx_neg = "idx_step6_negmatch"
        safe_drop_index(cur, NEG_TABLE, idx_neg)
        print(f"  [建前缀索引] ALTER TABLE `{NEG_TABLE}` ADD INDEX `{idx_neg}` (`{NEG_MATCH_COL}`(200))")
        cur.execute(f"ALTER TABLE `{NEG_TABLE}` ADD INDEX `{idx_neg}` (`{NEG_MATCH_COL}`(200))")

        cur.execute("DROP TEMPORARY TABLE IF EXISTS tmp_step6_negfrozen")
        cur.execute("""
            CREATE TEMPORARY TABLE tmp_step6_negfrozen (
                k VARCHAR(1024) NOT NULL,
                neg_a DOUBLE DEFAULT 0,
                in_agg TINYINT DEFAULT 0,
                INDEX idx_neg_k (k(200))
            )
        """)

        neg_sql = f"""
INSERT INTO tmp_step6_negfrozen (k, neg_a)
SELECT `{NEG_MATCH_COL}` AS k,
       SUM(`{NEG_AMOUNT_COL}`+0) AS neg_a
FROM `{NEG_TABLE}`
WHERE `{NEG_MATCH_COL}` IS NOT NULL AND `{NEG_MATCH_COL}` <> ''
GROUP BY `{NEG_MATCH_COL}`
""".strip()
        print(f"  [聚合SQL] {neg_sql}")
        cur.execute(neg_sql)
        conn.commit()

        cur.execute("SELECT COUNT(*), SUM(neg_a) FROM tmp_step6_negfrozen")
        neg_count, sum_neg = cur.fetchone()
        print(f"  聚合完成: {neg_count:,} 个唯一匹配项 "
              f"(耗时 {(datetime.now() - t_neg).total_seconds():.1f}s)")
        print(f"    Arrears 合计: {sum_neg or 0:,.2f}  (负数；扣减时执行「减去」= 把负数部分加回)")

        # 折叠进 tmp_step6_agg，使最终 UPDATE 仍只 JOIN 一张临时表（避免三表 JOIN 执行计划劣化）
        print(f"  [合并] tmp_step6_negfrozen → tmp_step6_agg.neg_a ...")
        t_merge = datetime.now()

        # (1) 标记：哪些负数冻结键已存在于 techthisyear 聚合结果中
        cur.execute("""
            UPDATE tmp_step6_negfrozen n
            JOIN tmp_step6_agg a ON n.k = a.k
            SET n.in_agg = 1
        """)
        # (2) 已有聚合行：写入扣减值
        cur.execute("""
            UPDATE tmp_step6_agg a
            JOIN tmp_step6_negfrozen n ON a.k = n.k
            SET a.neg_a = n.neg_a
        """)
        merged_exist = cur.rowcount
        # (3) 仅存在于负数冻结表的键：补插一行（今年已无欠费记录也要体现负数冻结，基数为 0）
        cur.execute("""
            INSERT INTO tmp_step6_agg (k, full_a, frozen_a, dev_a, neg_a)
            SELECT n.k, 0, 0, 0, n.neg_a
            FROM tmp_step6_negfrozen n
            WHERE n.in_agg = 0
        """)
        neg_only = cur.rowcount
        conn.commit()

        cur.execute("SELECT COUNT(*) FROM tmp_step6_agg WHERE neg_a <> 0")
        neg_merged = cur.fetchone()[0]
        print(f"  合并完成: 命中已有聚合 {merged_exist:,} 行；"
              f"仅负数冻结表独有的键新增 {neg_only:,} 行；"
              f"共 {neg_merged:,} 行带修正 "
              f"(耗时 {(datetime.now() - t_merge).total_seconds():.1f}s)")

        safe_drop_index(cur, NEG_TABLE, idx_neg)

    # ================================================================
    # 阶段 2/3: 在目标表建前缀索引
    # ================================================================
    print("\n" + "-" * 50)
    print("[阶段 2/3] 在 2yearooc 建前缀索引")
    print("-" * 50)
    t1 = datetime.now()

    idx_target = f"idx_step6_match"
    safe_drop_index(cur, TARGET_TABLE, idx_target)  # 先清理可能残留的索引
    print(f"  ALTER TABLE `{TARGET_TABLE}` ADD INDEX `{idx_target}` (`{MATCH_COL_TARGET}`(200))")
    cur.execute(f"ALTER TABLE `{TARGET_TABLE}` ADD INDEX `{idx_target}` (`{MATCH_COL_TARGET}`(200))")
    print(f"  索引创建完成 (耗时 {(datetime.now()-t1).total_seconds():.1f}s)")

    # ================================================================
    # 阶段 3/3: 用临时表 UPDATE 目标表 —— 完整 SQL 预览 + 执行
    # ================================================================
    print("\n" + "-" * 50)
    print("[阶段 3/3] 用临时聚合表回填 2yearooc")
    print("-" * 50)

    # 是否对某一项执行负数扣减
    apply_full = NEG_ENABLED and NEG_APPLY_TO in ("full", "all")
    apply_frozen = NEG_ENABLED and NEG_APPLY_TO in ("frozen", "all")
    apply_dev = NEG_ENABLED and NEG_APPLY_TO in ("dev", "all")

    def set_expr(col, agg_col, apply_neg):
        """生成 SET 子句；需要扣减时减去 neg_a（已折叠在 tmp_step6_agg 中）。"""
        if apply_neg:
            return f"t.`{col}` = a.{agg_col} - IFNULL(a.neg_a, 0)"
        return f"t.`{col}` = a.{agg_col}"

    # 始终保持「单表 JOIN」形状（2026-10 三表 JOIN 曾导致执行计划劣化，2 小时未完成）
    update_sql = f"""
UPDATE `{TARGET_TABLE}` t
JOIN tmp_step6_agg a ON t.`{MATCH_COL_TARGET}` = a.k
SET {set_expr(tgt['full'], 'full_a', apply_full)},
    {set_expr(tgt['frozen'], 'frozen_a', apply_frozen)},
    {set_expr(tgt['dev'], 'dev_a', apply_dev)}
""".strip()

    # ---- 打印完整 SQL ----
    print(f"\n  ╔══════════════════════════════════════════════════════════════╗")
    print(f"  ║  完整 UPDATE SQL (共 {len(update_sql)} 字符)                           ║")
    print(f"  ╠══════════════════════════════════════════════════════════════╣")
    for line in update_sql.split("\n"):
        print(f"  ║  {line}")
    print(f"  ╚══════════════════════════════════════════════════════════════╝")

    # 先预览有多少行会被匹配
    cur.execute(f"""
        SELECT COUNT(*) FROM `{TARGET_TABLE}` t
        INNER JOIN tmp_step6_agg a ON t.`{MATCH_COL_TARGET}` = a.k
    """)
    match_count = cur.fetchone()[0]
    print(f"\n  匹配预览: 2yearooc 中将有 {match_count} 行被更新 (聚合表共 {agg_count} 项)")

    if NEG_ENABLED:
        cur.execute(f"""
            SELECT COUNT(*), COUNT(n.k) FROM `{TARGET_TABLE}` t
            INNER JOIN tmp_step6_agg a ON t.`{MATCH_COL_TARGET}` = a.k
            LEFT JOIN tmp_step6_negfrozen n ON t.`{MATCH_COL_TARGET}` = n.k
        """)
        _, neg_hit = cur.fetchone()
        print(f"  负数扣减预览: 其中 {neg_hit:,} 行命中 `{NEG_TABLE}`，"
              f"作用项 = {NEG_APPLY_TO}（未命中行不减）")

    # 实际执行（带死锁重试，最多 3 次）
    affected = 0
    max_retries = 3
    for attempt in range(1, max_retries + 1):
        try:
            t2 = datetime.now()
            print(f"  执行中 ... 第{attempt}次尝试 (开始时间: {t2:%H:%M:%S})")
            affected = cur.execute(update_sql)
            conn.commit()
            elapsed = (datetime.now() - t2).total_seconds()
            print(f"  完成: 已更新 {affected} 行 (耗时 {elapsed:.1f}s)")
            break
        except Exception as e:
            code = e.args[0] if e.args else 0
            if code == 1213 and attempt < max_retries:
                wait = 2 ** attempt
                print(f"  [死锁] 第{attempt}次被 MySQL deadlock 打断，rollback 后 {wait}s 重试...")
                try:
                    conn.rollback()
                except Exception:
                    pass
                time.sleep(wait)
            else:
                print(f"  [错误] UPDATE 失败: {e}")
                raise

    # ---- 未命中行补零：匹配不到的三列全部置 0 ----
    print(f"\n  [补零] 未命中行 `{tgt['full']}` / `{tgt['frozen']}` / `{tgt['dev']}` → 0 ...")
    zero_sql = f"""
UPDATE `{TARGET_TABLE}`
SET `{tgt['full']}`   = 0,
    `{tgt['frozen']}` = 0,
    `{tgt['dev']}`    = 0
WHERE `{tgt['full']}` IS NULL
   OR `{tgt['frozen']}` IS NULL
   OR `{tgt['dev']}` IS NULL
""".strip()
    t_z = datetime.now()
    zero_affected = cur.execute(zero_sql)
    conn.commit()
    print(f"  [补零] 已置 0: {zero_affected} 行 (耗时 {(datetime.now()-t_z).total_seconds():.1f}s)")

    # ================================================================
    # 阶段 4/4: 立项编码筛选 + 「停用」判定 —— 命中的行，三列强制置 0
    # ================================================================
    filter_hit = 0
    disabled_hit = 0
    filter_ready = False      # 筛选临时表是否已就绪（供「停用」置零复用）
    filter_col = None
    idx_filter = None
    if FILTER_ENABLED:
        print("\n" + "-" * 50)
        print("[阶段 4/4] 立项编码筛选置零")
        print("-" * 50)
        t_f = datetime.now()

        try:
            codes = load_filter_codes(FILTER_FILE)
        except FileNotFoundError as e:
            print(f"  [ERROR] {e}")
            print(f"         请确认筛选文件已放置，或将 FILTER_ENABLED 设为 False 关闭本步骤。")
            stop_mysql_watcher(th, stop)
            cur.close()
            conn.close()
            return

        print(f"  筛选文件: {FILTER_FILE}")
        print(f"  读入立项编码: {len(codes):,} 个")
        if codes:
            preview = "、".join(codes[:5]) + ("…" if len(codes) > 5 else "")
            print(f"  示例: {preview}")

        filter_col = resolve_filter_column(target_cols)
        if filter_col is None:
            print(f"  [ERROR] 目标表 `{TARGET_TABLE}` 中找不到立项编码列"
                  f"（期望列名含「立项」与「编码」，或用 FILTER_COL 指定）")
            print(f"  现有列: {target_cols}")
            stop_mysql_watcher(th, stop)
            cur.close()
            conn.close()
            return
        print(f"  目标表立项编码列: `{filter_col}`")

        if codes:
            idx_filter = "idx_step6_filtercol"
            safe_drop_index(cur, TARGET_TABLE, idx_filter)
            cur.execute(f"ALTER TABLE `{TARGET_TABLE}` ADD INDEX `{idx_filter}` (`{filter_col}`(200))")

            cur.execute("DROP TEMPORARY TABLE IF EXISTS tmp_step6_filter")
            cur.execute("""
                CREATE TEMPORARY TABLE tmp_step6_filter (
                    code VARCHAR(255) NOT NULL,
                    INDEX idx_filter_code (code)
                )
            """)
            cur.executemany(
                "INSERT INTO tmp_step6_filter (code) VALUES (%s)",
                [(c,) for c in codes],
            )
            conn.commit()

            if FILTER_ALONE_ZERO:
                # 旧规则 a：仅立项编码命中即置零（已废止，默认关闭）
                zero_filter_sql = f"""
UPDATE `{TARGET_TABLE}` t
JOIN tmp_step6_filter f ON t.`{filter_col}` = f.code
SET t.`{tgt['full']}`   = 0,
    t.`{tgt['frozen']}` = 0,
    t.`{tgt['dev']}`    = 0
""".strip()
                print(f"  [执行SQL] {zero_filter_sql}")
                filter_hit = cur.execute(zero_filter_sql)
                conn.commit()
                print(f"  筛选置零: 已置 0 {filter_hit:,} 行 "
                      f"(耗时 {(datetime.now() - t_f).total_seconds():.1f}s)")
            else:
                print("  [跳过] FILTER_ALONE_ZERO=False：仅立项编码命中不置零，"
                      "筛选范围只用于「停用」双条件判定")

            # 临时表/索引保留到「停用」置零阶段复用，随后统一清理
            filter_ready = True
        else:
            print("  [跳过] 筛选文件为空，未做置零")

    # ----------------------------------------------------------------
    # 阶段 4/4 追加: `匹配` 列含「停用」的行，三列同样强制置 0
    # ----------------------------------------------------------------
    if DISABLED_ENABLED:
        print("\n" + "-" * 50)
        print(f"[阶段 4/4-追加] `{DISABLED_COL}` 列含「{DISABLED_KEYWORD}」置零"
              f"（须同时命中筛选范围）")
        print("-" * 50)
        t_d = datetime.now()

        if DISABLED_REQUIRE_FILTER and not filter_ready:
            print("  [跳过] 修正后规则要求「立项编码命中筛选范围」且「匹配含停用」"
                  "同时成立；当前筛选项不可用，未执行置零。")
        else:
            if filter_ready:
                # 双条件：立项编码在筛选范围内 AND 匹配含「停用」
                zero_disabled_sql = f"""
UPDATE `{TARGET_TABLE}` t
JOIN tmp_step6_filter f ON t.`{filter_col}` = f.code
SET t.`{tgt['full']}`   = 0,
    t.`{tgt['frozen']}` = 0,
    t.`{tgt['dev']}`    = 0
WHERE t.`{DISABLED_COL}` LIKE '%{DISABLED_KEYWORD}%'
""".strip()
            else:
                # DISABLED_REQUIRE_FILTER=False 时的旧行为（仅按「停用」判定）
                zero_disabled_sql = f"""
UPDATE `{TARGET_TABLE}` t
SET t.`{tgt['full']}`   = 0,
    t.`{tgt['frozen']}` = 0,
    t.`{tgt['dev']}`    = 0
WHERE t.`{DISABLED_COL}` LIKE '%{DISABLED_KEYWORD}%'
""".strip()
            print(f"  判定列: `{DISABLED_COL}`  关键字: 「{DISABLED_KEYWORD}」"
                  f"  且 `{filter_col}` 命中筛选")
            print(f"  [执行SQL] {zero_disabled_sql}")
            disabled_hit = cur.execute(zero_disabled_sql)
            conn.commit()
            print(f"  「{DISABLED_KEYWORD}」置零: 已置 0 {disabled_hit:,} 行 "
                  f"(耗时 {(datetime.now() - t_d).total_seconds():.1f}s)")

        # 清理筛选阶段遗留的临时表与索引（停用阶段已复用完毕）
        if filter_ready:
            cur.execute("DROP TEMPORARY TABLE IF EXISTS tmp_step6_filter")
            safe_drop_index(cur, TARGET_TABLE, idx_filter)
            print(f"  [清理] 已删除临时筛选表 tmp_step6_filter 与索引 `{idx_filter}`")

    # ---- 清理临时索引 ----
    print(f"\n  [清理] 删除目标表前缀索引 `{idx_target}`")
    safe_drop_index(cur, TARGET_TABLE, idx_target)
    # 删除临时聚合表
    cur.execute("DROP TEMPORARY TABLE IF EXISTS tmp_step6_agg")
    print(f"  [清理] 已删除临时聚合表 tmp_step6_agg")
    if NEG_ENABLED:
        cur.execute("DROP TEMPORARY TABLE IF EXISTS tmp_step6_negfrozen")
        print(f"  [清理] 已删除临时聚合表 tmp_step6_negfrozen")

    # 停止进度监控
    stop_mysql_watcher(th, stop)

    total_elapsed = (datetime.now() - t0).total_seconds()
    print(f"\n  总耗时: {total_elapsed:.1f}s")

    # ---- 抽样校验 ----
    cur.execute(
        f"SELECT `{MATCH_COL_TARGET}`, `{tgt['full']}`, `{tgt['frozen']}`, `{tgt['dev']}` "
        f"FROM `{TARGET_TABLE}` "
        f"WHERE `{tgt['full']}` <> 0 LIMIT 5"
    )
    rows = cur.fetchall()
    if rows:
        print("\n[抽样] 匹配 | 全量欠费 | 冻结 | 开发商:")
        for r in rows:
            print("   ", r)

    cur.execute(
        f"SELECT `{MATCH_COL_TARGET}`, `{tgt['full']}`, `{tgt['frozen']}`, `{tgt['dev']}` "
        f"FROM `{TARGET_TABLE}` "
        f"WHERE `{tgt['full']}` = 0 LIMIT 3"
    )
    zero_rows = cur.fetchall()
    if zero_rows:
        print("\n[抽样-补零] 匹配 | 全量欠费 | 冻结 | 开发商:")
        for r in zero_rows:
            print("   ", r)

    # 统计更新覆盖率
    cur.execute(
        f"SELECT COUNT(*) FROM `{TARGET_TABLE}` "
        f"WHERE `{tgt['full']}` <> 0"
    )
    filled = cur.fetchone()[0]
    cur.execute(f"SELECT COUNT(*) FROM `{TARGET_TABLE}` WHERE `{tgt['full']}` = 0")
    zeroed = cur.fetchone()[0]
    cur.execute(f"SELECT COUNT(*) FROM `{TARGET_TABLE}`")
    total = cur.fetchone()[0]
    null_left = total - filled - zeroed
    print(f"\n  数据回填: {filled} 行 | 补零: {zeroed} 行 | 仍为空: {null_left} 行 | 合计: {total} 行")
    print(f"  命中率: {filled/max(total,1)*100:.1f}%  |  完整度: {(filled+zeroed)/max(total,1)*100:.1f}%")
    if NEG_ENABLED:
        print(f"  负数冻结扣减: 命中 {neg_hit:,} 行 "
              f"(源表 {neg_count:,} 个唯一匹配键, 作用项 = {NEG_APPLY_TO})")
    if FILTER_ENABLED:
        print(f"  立项编码筛选置零: {filter_hit:,} 行 (列 `{filter_col}`)")
    if DISABLED_ENABLED:
        print(f"  「{DISABLED_KEYWORD}」置零: {disabled_hit:,} 行 (判定列 `{DISABLED_COL}`)")

    print(f"\n  → 如需回退，执行:  python step6_update_2yearooc.py --restore {ts}")

    cur.close()
    conn.close()


def do_restore(specified):
    """回退模式：从指定时间戳/最近一次的两张整表备份还原。"""
    print("=" * 68)
    print("Step6: 回退（从整表备份还原 MySQL 数据）")
    print("=" * 68)
    conn, cur = get_conn()

    backups = list_backups(cur)
    if not backups:
        print("  [ERROR] 未找到任何 step6 备份，无法回退。")
        cur.close(); conn.close()
        return

    if specified:
        if specified not in backups:
            print(f"  [ERROR] 指定备份时间戳 `{specified}` 不存在。")
            print(f"  可用备份: {backups}")
            cur.close(); conn.close()
            return
        ts = specified
    else:
        ts = backups[0]
        print(f"  未指定时间戳，默认使用最近一次: `{ts}`")

    tgt_bak = bak_name(TARGET_TABLE, ts)
    base_bak = bak_name(BASE_TABLE, ts)
    restore_backup(cur, ts)
    conn.commit()
    print(f"  完成：已从 `{tgt_bak}` / `{base_bak}` 还原 {TARGET_TABLE} 与 {BASE_TABLE}。")

    target_cols = get_columns(cur, DATABASE, TARGET_TABLE)
    tgt, _, _ = resolve_target_columns_from_conn(cur, target_cols)
    cur.execute(
        f"SELECT `{MATCH_COL_TARGET}`, `{tgt['full']}`, `{tgt['frozen']}`, `{tgt['dev']}` "
        f"FROM `{TARGET_TABLE}` LIMIT 5"
    )
    rows = cur.fetchall()
    print("\n[抽样] 匹配 | 全量欠费 | 冻结 | 开发商:")
    for r in rows:
        print("   ", r)

    cur.close()
    conn.close()


def do_list():
    """列出所有备份时间戳。"""
    conn, cur = get_conn()
    backups = list_backups(cur)
    print("Step6 现有整表备份（时间戳）:")
    if not backups:
        print("  (无)")
    else:
        for ts in backups:
            print(f"  {ts}  ->  {bak_name(TARGET_TABLE, ts)} / {bak_name(BASE_TABLE, ts)}")
    cur.close()
    conn.close()


def main():
    install_tee()   # 所有输出同时写入 step6_run.log
    parser = argparse.ArgumentParser(description="Step6: techthisyear 汇总回填 2yearooc（含整表备份/回退）")
    parser.add_argument("--restore", nargs="?", const="", default=None,
                        metavar="TIMESTAMP",
                        help="回退模式：从指定时间戳的两张整表备份还原（省略则用最近一次）。")
    parser.add_argument("--list", action="store_true", help="列出所有备份时间戳后退出。")
    args = parser.parse_args()

    if args.list:
        do_list()
    elif args.restore is not None:
        do_restore(args.restore or None)
    else:
        do_update()


if __name__ == "__main__":
    main()
