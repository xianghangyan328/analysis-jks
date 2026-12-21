# -*- coding: utf-8 -*-
r"""
重塑 入库：项目台账 profit_project_baseinfo 导入 MySQL
======================================================
依据标准: D:\rebuild profit\rules\database\项目台账实体标准.md (v1.0)
输入: D:\sandbox\analysis\profit\std\{月份}\立项台账_标准.xlsx（分年月文件夹，回退根目录；sheet dim_project, 9列）
库表: `ai database search`.`profit_project_baseinfo`
规则: 按 period_month 批次幂等导入（先删该月再插），整月一个事务
"""
import os
import sys
import io
import time
import datetime
import re

import pymysql
import openpyxl

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

# 连接配置（复用 status mysql connection\db_config.py 的实例参数）
MYSQL_HOST, MYSQL_PORT, MYSQL_USER, MYSQL_PASSWORD = "localhost", 3306, "root", "morelove2"
DB_NAME = "ai database search"        # 用户指定库（含空格）
TABLE_NAME = "profit_project_baseinfo"

STD_DIR = r"D:\sandbox\analysis\profit\std"
STD_NAME = "立项台账_标准.xlsx"


def find_std_file(name):
    """标准表定位（2026-11-30 分年月改造）：std\\{YYYYMM}\\{name} 优先（月号大的优先），
    无月份文件夹命中则回退 std 根目录扁平文件（兼容旧产物）。"""
    try:
        subs = sorted((d for d in os.listdir(STD_DIR)
                       if re.match(r"^\d{6}$", d) and os.path.isdir(os.path.join(STD_DIR, d))),
                      reverse=True)
    except OSError:
        subs = []
    for d in subs:
        p = os.path.join(STD_DIR, d, name)
        if os.path.isfile(p):
            return p
    return os.path.join(STD_DIR, name)

# 标准 Excel 列 -> 表字段（与实体标准 md 第 2 节一致）
COL_MAP = {
    "月份": "period_month",
    "立项编码": "lixiang_code",
    "项目名称": "project_name",
    "项目状态": "project_status",
    "进场时间": "entry_date",
    "撤场时间": "exit_date",
    "接管后服务团队": "service_team",
    "法人公司": "legal_company",
    "法人公司名称": "legal_company_name",
    "业权属性": "ownership_attr",   # 2026-11-26 纳入（目标月欠费表回填用）
    # 2026-12-17 用户确定：组织架构字段（片区→区域公司），随立项台账入库
    "项目接管所属区域公司名称": "org_region_company",
    "管理归属片区/所属部门": "org_area_code",
    "管理归属片区/所属部门名称": "org_area",
}

DDL = """
CREATE TABLE IF NOT EXISTS `{db}`.`{tbl}` (
  id BIGINT AUTO_INCREMENT COMMENT '技术主键',
  period_month CHAR(6) NOT NULL COMMENT '数据月份YYYYMM',
  lixiang_code VARCHAR(64) NOT NULL COMMENT '立项编码',
  project_name VARCHAR(255) NULL COMMENT '项目名称',
  project_status VARCHAR(64) NULL COMMENT '项目状态',
  entry_date DATE NULL COMMENT '进场时间',
  exit_date DATE NULL COMMENT '撤场时间',
  service_team VARCHAR(128) NULL COMMENT '考核属性（源列：接管后服务团队，2026-11-26 确定为权威口径）',
  legal_company VARCHAR(1000) NULL COMMENT '法人公司（2026-11-26 扩容：202609 起源数据含多法人 JSON 文本）',
  legal_company_name VARCHAR(1000) NULL COMMENT '法人公司名称',
  ownership_attr VARCHAR(64) NULL COMMENT '业权属性',
  org_region_company VARCHAR(255) NULL COMMENT '项目接管所属区域公司名称（组织架构）',
  org_area_code VARCHAR(16) NULL COMMENT '管理归属片区/所属部门8位编码（组织架构唯一键）',
  org_area VARCHAR(255) NULL COMMENT '管理归属片区/所属部门名称（组织架构）',
  load_time DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '入库时间',
  PRIMARY KEY (id),
  UNIQUE KEY uk_month_code (period_month, lixiang_code),
  KEY idx_status (project_status),
  KEY idx_month (period_month),
  KEY idx_org_area (org_area),
  KEY idx_org_area_code (org_area_code)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci
  COMMENT='项目台账标准表（数据来源：立项台账标准化输出）'
"""

# 2026-12-17 用户确定：组织架构配置表（片区→区域公司），由立项台账两列自动同步，
# 系统设置「组织架构」页直接复用 ac_rule_get/ac_rule_save 的 display 列机制。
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

DATE_RE = re.compile(r"^(\d{4})-(\d{2})-(\d{2})$")


def parse_date(v):
    """YYYY-MM-DD -> datetime.date；其余 -> (None, True)"""
    if v is None:
        return None, False
    s = str(v).strip()
    if not s:
        return None, False
    m = DATE_RE.match(s)
    if m:
        try:
            return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3))), False
        except ValueError:
            return None, True
    return None, True


def load_std_rows():
    print(f"[读取中] {STD_FILE}（加载需数秒）", flush=True)
    t0 = time.time()
    wb = openpyxl.load_workbook(STD_FILE, data_only=True)
    ws = wb["dim_project"] if "dim_project" in wb.sheetnames else wb[wb.sheetnames[0]]
    headers = [str(ws.cell(row=1, column=c).value or "").strip()
               for c in range(1, ws.max_column + 1)]
    missing = [h for h in COL_MAP if h not in headers]
    if missing:
        raise SystemExit(f"[ERROR] 标准表缺列: {missing}，表头实际为 {headers}")
    rows = []
    total = ws.max_row
    for r in range(2, total + 1):
        if r % 500 == 0 or r == total:
            print(f"    [解析中] {r}/{total} 行", flush=True)
        rec = {}
        for c, h in enumerate(headers, start=1):
            if h in COL_MAP:
                v = ws.cell(row=r, column=c).value
                rec[h] = str(v).strip() if v is not None else None
        if rec.get("月份") and rec.get("立项编码"):
            rows.append(rec)
    wb.close()
    print(f"[读取] 完成，耗时 {time.time() - t0:.1f} 秒")
    return rows


def main():
    print("=" * 70)
    print("项目台账导入 MySQL:", DB_NAME, ".", TABLE_NAME)
    print(f"时间: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}")

    global STD_FILE
    STD_FILE = find_std_file(STD_NAME)
    if not os.path.exists(STD_FILE):
        print(f"[ERROR] 标准表不存在: {STD_FILE}，请先运行 step1_1_ledger_std.py")
        return 1

    rows = load_std_rows()
    months = sorted({r["月份"] for r in rows})
    print(f"[读取] 标准表 {len(rows)} 行，月份批次: {months}")
    if len(months) != 1:
        print("[ERROR] 标准表应只含一个月份批次，请重新生成标准表")
        return 1
    month = months[0]

    conn = pymysql.connect(host=MYSQL_HOST, port=MYSQL_PORT, user=MYSQL_USER,
                           password=MYSQL_PASSWORD, charset="utf8mb4",
                           cursorclass=pymysql.cursors.DictCursor)
    try:
        with conn.cursor() as cur:
            cur.execute(DDL.format(db=DB_NAME, tbl=TABLE_NAME))
            print(f"[建表] OK（已存在则跳过）")
            cur.execute(ORG_RULE_DDL.format(db=DB_NAME))
            print("[建表] OK（组织架构配置表 ac_rule_org，已存在则跳过）")
            # 旧版本表缺列：幂等补齐（2026-11-26 业权属性；2026-12-17 组织架构两列）
            upgrade_cols = [
                ("ownership_attr", "ADD COLUMN ownership_attr VARCHAR(64) NULL COMMENT '业权属性' AFTER legal_company_name"),
                ("org_region_company", "ADD COLUMN org_region_company VARCHAR(255) NULL COMMENT '项目接管所属区域公司名称（组织架构）' AFTER ownership_attr"),
                ("org_area_code", "ADD COLUMN org_area_code VARCHAR(16) NULL COMMENT '管理归属片区/所属部门8位编码（组织架构唯一键）' AFTER org_region_company"),
                ("org_area", "ADD COLUMN org_area VARCHAR(255) NULL COMMENT '管理归属片区/所属部门名称（组织架构）' AFTER org_area_code"),
            ]
            for col_name, alter_sql in upgrade_cols:
                try:
                    cur.execute(f"ALTER TABLE `{DB_NAME}`.`{TABLE_NAME}` {alter_sql}")
                    print(f"[升级] 已补列 {col_name}")
                except pymysql.err.OperationalError as e:
                    if e.args and e.args[0] == 1060:  # Duplicate column
                        pass
                    else:
                        raise
            # 旧版本表法人列宽 255：202609 起多法人 JSON 文本超长，幂等扩容到 1000
            # （2026-11-26 用户确定：法人公司/法人公司名称扩到 1000）
            cur.execute(f"SHOW FULL COLUMNS FROM `{DB_NAME}`.`{TABLE_NAME}` "
                        f"WHERE Field IN ('legal_company', 'legal_company_name')")
            short = [r["Field"] for r in cur.fetchall()
                     if r.get("Type") and "(1000)" not in r["Type"].replace(" ", "")]
            if short:
                alter = ",".join(f"MODIFY {c} VARCHAR(1000) NULL" for c in short)
                cur.execute(f"ALTER TABLE `{DB_NAME}`.`{TABLE_NAME}` {alter}")
                print(f"[升级] 已扩列 {short} -> VARCHAR(1000)")

        # 日期解析与告警
        t0 = time.time()
        date_warns, clean_rows = [], []
        for rec in rows:
            out = {eng: rec.get(chn) for chn, eng in COL_MAP.items()}
            for dcol in ("entry_date", "exit_date"):
                d, warn = parse_date(out[dcol])
                if warn:
                    date_warns.append((rec["立项编码"], dcol, out[dcol]))
                out[dcol] = d
            clean_rows.append(out)
        for code, col, raw in date_warns[:5]:
            print(f"[WARN] 编码{code} {col} 无法解析: {raw!r} -> NULL")
        print(f"[清洗] 日期告警 {len(date_warns)} 处，耗时 {time.time() - t0:.1f} 秒")

        # 幂等导入：先删该月，再插整月（单事务）
        t0 = time.time()
        print(f"[写入中] 清除旧批次 {month} + 插入 {len(clean_rows)} 行…", flush=True)
        with conn.cursor() as cur:
            cur.execute(f"DELETE FROM `{DB_NAME}`.`{TABLE_NAME}` WHERE period_month=%s", (month,))
            sql = (f"INSERT INTO `{DB_NAME}`.`{TABLE_NAME}` "
                   f"({','.join(COL_MAP.values())}) VALUES "
                   f"({','.join(['%s'] * len(COL_MAP))})")
            cur.executemany(sql, [tuple(r[k] for k in COL_MAP.values()) for r in clean_rows])
        conn.commit()
        print(f"[导入] {month} 批次 {len(clean_rows)} 行已提交（旧批次已清除），耗时 {time.time() - t0:.1f} 秒")

        # 2026-12-17 用户确定：从台账两列同步「片区→区域公司」到组织架构配置表
        with conn.cursor() as cur:
            cur.execute(f"SELECT DISTINCT org_area, org_region_company FROM `{DB_NAME}`.`{TABLE_NAME}` "
                        f"WHERE period_month=%s AND org_area IS NOT NULL AND org_area<>'' "
                        f"ORDER BY org_area", (month,))
            org_pairs = cur.fetchall()
            if org_pairs:
                cur.executemany(
                    f"INSERT INTO `{DB_NAME}`.`ac_rule_org` "
                    f"(lookup_name, std_name, display_name, sort, enabled) VALUES (%s, %s, %s, %s, 1) "
                    f"ON DUPLICATE KEY UPDATE display_name=VALUES(display_name), sort=VALUES(sort)",
                    [(r["org_area"], r["org_area"], r["org_region_company"] or "", i + 1)
                     for i, r in enumerate(org_pairs)])
        conn.commit()
        print(f"[组织架构] 已同步 {len(org_pairs)} 个片区→区域公司关系到 ac_rule_org（保留页面启停状态）")

        # 导入校验
        with conn.cursor() as cur:
            cur.execute(f"SELECT COUNT(*) AS n FROM `{DB_NAME}`.`{TABLE_NAME}` WHERE period_month=%s", (month,))
            n = cur.fetchone()["n"]
            cur.execute(f"SELECT COUNT(DISTINCT lixiang_code) AS n FROM `{DB_NAME}`.`{TABLE_NAME}` WHERE period_month=%s", (month,))
            n_code = cur.fetchone()["n"]
            cur.execute(f"SELECT period_month, COUNT(*) AS n FROM `{DB_NAME}`.`{TABLE_NAME}` GROUP BY period_month ORDER BY period_month")
            batches = cur.fetchall()
        print(f"[校验] {month} 批次: 表内 {n} 行 vs 源 {len(clean_rows)} 行 -> {'一致' if n == len(clean_rows) else '不一致!'}")
        print(f"[校验] 立项编码去重后 {n_code} -> {'无重复' if n_code == n else '存在重复!'}")
        print(f"[校验] 库内批次分布: {[(b['period_month'], b['n']) for b in batches]}")
        ok = n == len(clean_rows) and n_code == n
        print(f"[结论] {'导入成功，可持续化沉淀' if ok else '导入异常，请检查'}")
        return 0 if ok else 2
    except Exception as e:
        conn.rollback()
        print(f"[ERROR] 导入失败已回滚: {e}")
        return 1
    finally:
        conn.close()


if __name__ == "__main__":
    sys.exit(main())
