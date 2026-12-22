# -*- coding: utf-8 -*-
r"""
重塑 第2步-3：纯净表标准数据入库 MySQL
========================================
依据标准: D:\rebuild profit\rules\database\纯净表实体标准.md (v1.0)
输入: std\{处理月}\今年权责收支明细_标准.xlsx 等 4 表（step2_2 产物，分年月文件夹；
      兼容回退 std 根目录扁平文件）
库表: `ai database search`.`profit_pure_quanze_pnl` / `profit_pure_banshoufu_pnl`
规则: 按 period_month 批次幂等导入（先删该月再插），整月单事务；
      能耗成本-能源服务收入 = 能耗成本 - 能源服务收入（入库时计算）
"""
import os
import re
import sys
import io
import datetime

import pymysql
import openpyxl

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

MYSQL_HOST, MYSQL_PORT, MYSQL_USER, MYSQL_PASSWORD = "localhost", 3306, "root", "morelove2"
DB_NAME = "ai database search"

STD_DIR = r"D:\sandbox\analysis\profit\std"


def find_std_file(name, month=None):
    """标准表定位：指定处理月时只读 std\\{YYYYMM}\\{name}；
    未指定则 std\\{YYYYMM}\\{name} 优先（月号大的优先），再回退 std 根目录扁平文件。"""
    if month:
        p = os.path.join(STD_DIR, month, name)
        return p if os.path.isfile(p) else os.path.join(STD_DIR, name)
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

# 两张表: 标准文件 -> (表名, 中文->英文字段映射, 计算列)
# 4 表方案（用户 2026-11-25 确定）：当年/去年分表，避免次年导入"去年"数据时
# 同 period_month 撞车覆盖（如 2027-11 导去年数据也是 202610）
QUANZE_COLS = {
    "月份": "period_month",
    "区域": "region",
    "立项编码": "lixiang_code",
    "考核项目": "assess_project",
    "法人公司": "legal_company",
    "项目状态": "project_status",
    "进场时间": "entry_date",
    "撤场时间": "exit_date",
    "折让金额": "discount_amount",
    "考核属性": "assess_attr",
    "业权属性": "ownership_attr",
    "营业收入": "revenue",
    "营业成本": "operating_cost",
    "月租停车收入": "monthly_parking_income",
    "临停收入": "temp_parking_income",
    "能源服务收入": "energy_service_income",
    "业务外包成本": "outsourcing_cost",
    "项目自有人力": "own_labor_cost",
    "工程费用": "engineering_cost",
    "能耗成本": "energy_cost",
    "管理费用": "management_expense",
    "考核净利润未含管理费": "assess_net_profit",
}
BSF_COLS = {
    "月份": "period_month",
    "区域": "region",
    "立项编码": "lixiang_code",
    "考核项目": "assess_project",
    "法人公司": "legal_company",
    "项目状态": "project_status",
    "进场时间": "entry_date",
    "撤场时间": "exit_date",
    "考核属性": "assess_attr",
    "累计回收现金收入不含税": "cash_income_excl_tax",
    "累计回收现金收入含税": "cash_income_incl_tax",
    "非经常性收入": "nonrecurring_income",
    "支出小计": "expense_subtotal",
    "销售费用": "sales_expense",
    "管理费用": "management_expense",
    "财务费用": "finance_expense",
    "所得税": "income_tax",
    "考核净利润未含管理费": "assess_net_profit",
}

TABLES = {
    "今年权责收支明细_标准.xlsx": {
        "table": "profit_pure_quanze_pnl_cur",
        "cols": dict(QUANZE_COLS),
        "computed": {"energy_minus_service": ("energy_cost", "-", "energy_service_income")},
    },
    "去年权责收支明细_标准.xlsx": {
        "table": "profit_pure_quanze_pnl_prev",
        "cols": dict(QUANZE_COLS),
        "computed": {"energy_minus_service": ("energy_cost", "-", "energy_service_income")},
    },
    "今年半收付收支明细_标准.xlsx": {
        "table": "profit_pure_banshoufu_pnl_cur",
        "cols": dict(BSF_COLS),
        "computed": {},
    },
    "去年半收付收支明细_标准.xlsx": {
        "table": "profit_pure_banshoufu_pnl_prev",
        "cols": dict(BSF_COLS),
        "computed": {},
    },
}

DDL_TEMPLATE = """
CREATE TABLE IF NOT EXISTS `{db}`.`{tbl}` (
  id BIGINT AUTO_INCREMENT COMMENT '技术主键',
  period_month CHAR(6) NOT NULL COMMENT '数据月份YYYYMM',
  {fields}
  load_time DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '入库时间',
  PRIMARY KEY (id),
  KEY idx_month_code (period_month, lixiang_code),
  KEY idx_month (period_month)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci
  COMMENT='{comment}'
"""

# 字段类型定义（与实体标准 md 一致，含列名）
COL_TYPES = {
    "region": "region VARCHAR(128) NULL COMMENT '区域'",
    "lixiang_code": "lixiang_code VARCHAR(64) NOT NULL COMMENT '立项编码'",
    "assess_project": "assess_project VARCHAR(255) NULL COMMENT '考核项目'",
    "legal_company": "legal_company VARCHAR(255) NULL COMMENT '法人公司'",
    "project_status": "project_status VARCHAR(64) NULL COMMENT '项目状态(台账快照)'",
    "entry_date": "entry_date DATE NULL COMMENT '进场时间(台账快照)'",
    "exit_date": "exit_date DATE NULL COMMENT '撤场时间(台账快照)'",
    "discount_amount": "discount_amount DECIMAL(18,2) NULL COMMENT '折让金额'",
    "assess_attr": "assess_attr VARCHAR(128) NULL COMMENT '考核属性'",
    "ownership_attr": "ownership_attr VARCHAR(128) NULL COMMENT '业权属性'",
    "revenue": "revenue DECIMAL(18,2) NULL COMMENT '营业收入'",
    "operating_cost": "operating_cost DECIMAL(18,2) NULL COMMENT '营业成本'",
    "monthly_parking_income": "monthly_parking_income DECIMAL(18,2) NULL COMMENT '月租停车收入'",
    "temp_parking_income": "temp_parking_income DECIMAL(18,2) NULL COMMENT '临停收入'",
    "energy_service_income": "energy_service_income DECIMAL(18,2) NULL COMMENT '能源服务收入'",
    "outsourcing_cost": "outsourcing_cost DECIMAL(18,2) NULL COMMENT '业务外包成本'",
    "own_labor_cost": "own_labor_cost DECIMAL(18,2) NULL COMMENT '项目自有人力'",
    "engineering_cost": "engineering_cost DECIMAL(18,2) NULL COMMENT '工程费用'",
    "energy_cost": "energy_cost DECIMAL(18,2) NULL COMMENT '能耗成本'",
    "management_expense": "management_expense DECIMAL(18,2) NULL COMMENT '管理费用'",
    "assess_net_profit": "assess_net_profit DECIMAL(18,2) NULL COMMENT '考核净利润未含管理费'",
    "energy_minus_service": "energy_minus_service DECIMAL(18,2) NULL COMMENT '能耗成本-能源服务收入'",
    "cash_income_excl_tax": "cash_income_excl_tax DECIMAL(18,2) NULL COMMENT '累计回收现金收入(不含税)'",
    "cash_income_incl_tax": "cash_income_incl_tax DECIMAL(18,2) NULL COMMENT '累计回收现金收入(含税)'",
    "nonrecurring_income": "nonrecurring_income DECIMAL(18,2) NULL COMMENT '非经常性损益-收入'",
    "expense_subtotal": "expense_subtotal DECIMAL(18,2) NULL COMMENT '支出小计(半收付表)'",
    "sales_expense": "sales_expense DECIMAL(18,2) NULL COMMENT '销售费用(半收付表)'",
    "management_expense": "management_expense DECIMAL(18,2) NULL COMMENT '管理费用(半收付表)'",
    "finance_expense": "finance_expense DECIMAL(18,2) NULL COMMENT '财务费用(半收付表)'",
    "income_tax": "income_tax DECIMAL(18,2) NULL COMMENT '所得税(半收付表,不含管理费口径)'",
}


def keep_std_row(rec):
    """入库行准入（2026-11-27 用户确认）：立项编码非空即入；
    去年表的「区域净利润调整行」编码为空但考核项目/区域有值（如 所得税调整、空间所得税调整），
    与今年 JKS999 调整行同口径纳入，编码写空串（列 NOT NULL）。
    区域为「合计/总计」的表尾汇总行仍剔除。"""
    if not rec.get("period_month"):
        return False
    code = str(rec.get("lixiang_code") or "").strip()
    if code:
        return True
    proj = str(rec.get("assess_project") or "").strip()
    rg = str(rec.get("region") or "").strip()
    if proj and rg and "合计" not in rg and "总计" not in rg:
        rec["lixiang_code"] = ""
        return True
    return False


def load_std_rows(std_path, cols):
    wb = openpyxl.load_workbook(std_path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    headers = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
    missing = [h for h in cols if h not in headers]
    if missing:
        raise SystemExit(f"[ERROR] {os.path.basename(std_path)} 缺列: {missing}")
    rows = []
    for r in range(2, ws.max_row + 1):
        rec = {}
        for c, h in enumerate(headers, start=1):
            if h in cols:
                v = ws.cell(row=r, column=c).value
                rec[cols[h]] = v
        if keep_std_row(rec):
            rows.append(rec)
    wb.close()
    return rows


def apply_computed(rows, computed):
    """计算列: 能耗成本-能源服务收入 等；任一操作数为空则结果为空"""
    for out_col, (a, op, b) in computed.items():
        for r in rows:
            va, vb = r.get(a), r.get(b)
            r[out_col] = (va - vb if op == "-" else va + vb) if (va is not None and vb is not None) else None
    return rows


def import_table(cur, table, rows, all_cols):
    months = sorted({r["period_month"] for r in rows})
    results = []
    for month in months:
        batch = [r for r in rows if r["period_month"] == month]
        cur.execute(f"DELETE FROM `{DB_NAME}`.`{table}` WHERE period_month=%s", (month,))
        sql = (f"INSERT INTO `{DB_NAME}`.`{table}` ({','.join(all_cols)}) "
               f"VALUES ({','.join(['%s'] * len(all_cols))})")
        cur.executemany(sql, [tuple(r.get(c) for c in all_cols) for r in batch])
        results.append((month, len(batch)))
    return results


def resolve_month():
    """处理月参数 YYYYMM；缺省上一自然月。仅用于选择 std\\{YYYYMM} 标准表。"""
    args = [a.strip() for a in sys.argv[1:2] if a.strip()]
    if args:
        if not re.match(r"^\d{6}$", args[0]):
            raise SystemExit(f"[ERROR] 处理月格式应为 YYYYMM: {args[0]}")
        return args[0]
    today = datetime.date.today()
    y, m = (today.year - 1, 12) if today.month == 1 else (today.year, today.month - 1)
    return f"{y}{m:02d}"


def main():
    print("=" * 70)
    print(f"第2步-3 纯净表入库 MySQL: {DB_NAME}")
    print(f"时间: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}")
    month = resolve_month()
    print(f"处理月: {month}（只导入该批次，不触碰其他月份）")

    conn = pymysql.connect(host=MYSQL_HOST, port=MYSQL_PORT, user=MYSQL_USER,
                           password=MYSQL_PASSWORD, charset="utf8mb4",
                           cursorclass=pymysql.cursors.DictCursor)
    ok = True
    try:
        with conn.cursor() as cur:
            for std_name, cfg in TABLES.items():
                std_path = find_std_file(std_name, month)
                if not os.path.exists(std_path):
                    print(f"[ERROR] 标准表不存在: {std_path}，请先运行 step2_2_pure_std.py")
                    return 1
                # 英文字段列表: cols 映射的值(英文) + 计算列
                all_cols = list(cfg["cols"].values()) + list(cfg["computed"].keys())
                # 建表
                fields = ",\n  ".join(COL_TYPES[c] for c in all_cols if c in COL_TYPES) + ",\n  "
                cur.execute(DDL_TEMPLATE.format(db=DB_NAME, tbl=cfg["table"], fields=fields,
                                                comment=cfg["table"]))
                # 已存在表缺列则补列（如后期新增 legal_company）
                cur.execute(
                    f"SELECT COLUMN_NAME FROM information_schema.COLUMNS "
                    f"WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s", (DB_NAME, cfg["table"]))
                existing = {r["COLUMN_NAME"] for r in cur.fetchall()}
                for c in all_cols:
                    if c in COL_TYPES and c not in existing:
                        cur.execute(f"ALTER TABLE `{DB_NAME}`.`{cfg['table']}` "
                                    f"ADD COLUMN {COL_TYPES[c]}")
                        print(f"  [补列] {cfg['table']}.{c} 已添加")
                # 读取 + 计算 + 幂等导入
                rows = load_std_rows(std_path, cfg["cols"])
                rows = apply_computed(rows, cfg["computed"])
                res = import_table(cur, cfg["table"], rows, all_cols)
                conn.commit()
                print(f"\n[{cfg['table']}] 导入批次: {res} (旧批次已清除)")
                # 校验（编码重复属正常，只校验行数）
                for month, n in res:
                    cur.execute(f"SELECT COUNT(*) n FROM `{DB_NAME}`.`{cfg['table']}` WHERE period_month=%s", (month,))
                    tn = cur.fetchone()["n"]
                    match = tn == n
                    ok = ok and match
                    print(f"  [校验] {month}: 表内{tn} vs 源{n} 行数{'一致' if tn == n else '不一致!'}")
                cur.execute(f"SELECT period_month, COUNT(*) n FROM `{DB_NAME}`.`{cfg['table']}` GROUP BY period_month ORDER BY period_month")
                print(f"  [批次分布] {[(r['period_month'], r['n']) for r in cur.fetchall()]}")
        print(f"\n[结论] {'✅ 纯净表四表入库成功' if ok else '⛔ 存在校验不一致，请检查'}")
        return 0 if ok else 2
    except Exception as e:
        conn.rollback()
        print(f"[ERROR] 导入失败已回滚: {e}")
        return 1
    finally:
        conn.close()


if __name__ == "__main__":
    sys.exit(main())
