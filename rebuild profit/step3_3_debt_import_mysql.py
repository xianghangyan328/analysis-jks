# -*- coding: utf-8 -*-
r"""
重塑 第3步-3：欠费明细系入库 MySQL
==========================================================
依据标准: D:\rebuild profit\rules\monthly sample\欠费明细标准.md (v1.0)
         D:\rebuild profit\rules\database\欠费明细实体标准.md
输入: std\{处理月}\{今年|去年|前年|去年欠费明细-目标月}_标准.xlsx（step3_2 产物，
      分年月文件夹；兼容回退 std 根目录扁平文件）
建表: ai database search . profit_debt_cur / _prev / _before_prev / _target
导入: 按 period_month 先删后插（幂等），整月单事务，导入后行数校验
前置: step3_2 异常清单必须清零（检查日志文件结论行）
"""
import os
import re
import sys
import datetime

import pymysql
import openpyxl

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

MYSQL_HOST, MYSQL_PORT, MYSQL_USER, MYSQL_PASSWORD = "localhost", 3306, "root", "morelove2"
DB_NAME = "ai database search"
STD_DIR = r"D:\sandbox\analysis\profit\std"
LOG_PATH = os.path.join(STD_DIR, "logs", "欠费标准化_异常清单.txt")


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

# 字段类型定义（含列名；与实体标准 md 一致）
COL_TYPES = {
    "region": "region VARCHAR(128) NULL COMMENT '区域'",
    "lixiang_code": "lixiang_code VARCHAR(128) NOT NULL COMMENT '立项编码'",
    "project_name": "project_name VARCHAR(255) NULL COMMENT '项目名称'",
    "legal_entity": "legal_entity VARCHAR(255) NULL COMMENT '法人名称'",
    "assess_attr": "assess_attr VARCHAR(128) NULL COMMENT '考核属性'",
    "service_mode": "service_mode VARCHAR(128) NULL COMMENT '获取方式/服务权属'",
    "ownership_attr": "ownership_attr VARCHAR(128) NULL COMMENT '业权属性'",
    "year_label": "year_label VARCHAR(32) NULL COMMENT '年度'",
    "served_not_occupied": "served_not_occupied DECIMAL(18,2) NULL COMMENT '物业已接未入住'",
    "served_occupied": "served_occupied DECIMAL(18,2) NULL COMMENT '物业已接已入住'",
    "sold_not_served": "sold_not_served DECIMAL(18,2) NULL COMMENT '物业已售未接'",
    "owner_subtotal": "owner_subtotal DECIMAL(18,2) NULL COMMENT '小业主欠费小计'",
    "big_owner_type": "big_owner_type VARCHAR(128) NULL COMMENT '大业主分类'",
    "related_party_type": "related_party_type VARCHAR(128) NULL COMMENT '关联方分类'",
    "developer": "developer DECIMAL(18,2) NULL COMMENT '开发商'",
    "demo_area": "demo_area DECIMAL(18,2) NULL COMMENT '示范区'",
    "opening_cost": "opening_cost DECIMAL(18,2) NULL COMMENT '开办费'",
    "outsourced_mgmt_fee": "outsourced_mgmt_fee DECIMAL(18,2) NULL COMMENT '外接管理费'",
    "unit_repair": "unit_repair DECIMAL(18,2) NULL COMMENT '分户返修'",
    "greening": "greening DECIMAL(18,2) NULL COMMENT '绿化园林'",
    "engineering_fix": "engineering_fix DECIMAL(18,2) NULL COMMENT '工程补位整改'",
    "resettlement_housing": "resettlement_housing DECIMAL(18,2) NULL COMMENT '安置房等物业费'",
    "venue_service": "venue_service DECIMAL(18,2) NULL COMMENT '场地特约服务费'",
    "remuneration_mgmt_fee": "remuneration_mgmt_fee DECIMAL(18,2) NULL COMMENT '酬金制管理费'",
    "offset_house_payment": "offset_house_payment DECIMAL(18,2) NULL COMMENT '抵房款'",
    "matched_house_payment": "matched_house_payment DECIMAL(18,2) NULL COMMENT '搭房款'",
    "misc": "misc DECIMAL(18,2) NULL COMMENT '零星'",
    "big_owner_subtotal": "big_owner_subtotal DECIMAL(18,2) NULL COMMENT '大业主欠费小计'",
    "assess_debt_total": "assess_debt_total DECIMAL(18,2) NULL COMMENT '考核欠费合计'",
    "unreached_amount": "unreached_amount DECIMAL(18,2) NULL COMMENT '其中：大业主未到账期金额'",
    "project_status": "project_status VARCHAR(64) NULL COMMENT '项目状态(台账快照)'",
    "entry_date": "entry_date DATE NULL COMMENT '进场时间(台账快照)'",
    "exit_date": "exit_date DATE NULL COMMENT '撤场时间(台账快照)'",
}

# ---- 字段精简（2026-11-26 用户定稿，v1.3）----
# 仅保留 年月 + 旧流水线实际消费字段 + 台账快照 3 列（B07 筛选用）。
# 消费依据: B07 利润状态 / 撤场催缴 / 账期分析 三条消费链盘点。
SNAP = {"project_status": "项目状态", "entry_date": "进场时间", "exit_date": "撤场时间"}
UNREACHED = {"unreached_amount": "其中：大业主未到账期金额"}

TABLES = {
    "今年欠费明细_标准.xlsx": {
        "table": "profit_debt_cur",
        "cols": {"region": "区域", "lixiang_code": "立项编码", "project_name": "项目名称",
                 "legal_entity": "法人名称", "assess_attr": "考核属性",
                 "ownership_attr": "业权属性", "year_label": "年度",
                 "related_party_type": "关联方分类",
                 "owner_subtotal": "小业主欠费小计", "demo_area": "示范区",
                 "big_owner_subtotal": "大业主欠费小计", **UNREACHED, **SNAP},
    },
    "去年欠费明细_标准.xlsx": {
        "table": "profit_debt_prev",
        "cols": {"region": "区域", "lixiang_code": "立项编码", "assess_attr": "考核属性",
                 "ownership_attr": "业权属性", **UNREACHED, **SNAP},
    },
    "前年欠费明细_标准.xlsx": {
        "table": "profit_debt_before_prev",
        "cols": {"region": "区域", "lixiang_code": "立项编码", "assess_attr": "考核属性",
                 "ownership_attr": "业权属性", **UNREACHED, **SNAP},
    },
    "去年欠费明细-目标月_标准.xlsx": {
        "table": "profit_debt_target",
        # 2026-11-26 用户确定：目标月表由台账回填业权属性（其余欠费表自带该列）
        "cols": {"region": "区域", "lixiang_code": "立项编码", "legal_entity": "法人名称",
                 "assess_attr": "考核属性", "ownership_attr": "业权属性",
                 **UNREACHED, **SNAP},
    },
}

# 历史遗留列一次性清理（ALTER DROP；数据随精简决策废弃，源表重跑可恢复）
DROP_COLS = {
    "profit_debt_cur": ["service_mode", "big_owner_type", "served_not_occupied",
                        "served_occupied", "sold_not_served", "developer", "opening_cost",
                        "outsourced_mgmt_fee", "unit_repair", "greening", "engineering_fix",
                        "resettlement_housing", "venue_service", "remuneration_mgmt_fee",
                        "offset_house_payment", "matched_house_payment", "misc",
                        "assess_debt_total"],
    "profit_debt_prev": ["project_name", "service_mode", "year_label",
                         "big_owner_type", "related_party_type",
                         "served_not_occupied", "served_occupied", "sold_not_served",
                         "owner_subtotal", "developer", "demo_area", "opening_cost",
                         "outsourced_mgmt_fee", "unit_repair", "greening",
                         "engineering_fix", "resettlement_housing", "venue_service",
                         "remuneration_mgmt_fee", "offset_house_payment",
                         "matched_house_payment", "misc", "big_owner_subtotal",
                         "assess_debt_total"],
    "profit_debt_before_prev": ["project_name", "service_mode", "year_label",
                                "big_owner_type", "related_party_type",
                                "served_not_occupied", "served_occupied", "sold_not_served",
                                "owner_subtotal", "developer", "demo_area", "opening_cost",
                                "outsourced_mgmt_fee", "unit_repair", "greening",
                                "engineering_fix", "resettlement_housing", "venue_service",
                                "remuneration_mgmt_fee", "offset_house_payment",
                                "matched_house_payment", "misc", "big_owner_subtotal",
                                "assess_debt_total"],
    "profit_debt_target": ["project_name", "service_mode", "year_label", "big_owner_type",
                           "related_party_type", "served_not_occupied", "served_occupied",
                           "sold_not_served", "owner_subtotal", "developer", "demo_area",
                           "opening_cost", "outsourced_mgmt_fee", "unit_repair", "greening",
                           "engineering_fix", "resettlement_housing", "venue_service",
                           "remuneration_mgmt_fee", "offset_house_payment",
                           "matched_house_payment", "misc", "big_owner_subtotal",
                           "assess_debt_total"],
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
  COMMENT='{tbl}'
"""


def check_std_clean():
    """前置：step3_2 异常清单必须为 0 异常"""
    if not os.path.exists(LOG_PATH):
        return False, f"未找到 {LOG_PATH}，请先运行 step3_2_debt_std.py"
    with open(LOG_PATH, encoding="utf-8") as f:
        head = f.read(400)
    ok = "异常总数: 0" in head
    return ok, "异常清单已清零" if ok else "step3_2 异常清单未清零，禁止入库"


def load_std_rows(path, cols):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    headers = [str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
    idx = {}
    for eng, chn in cols.items():  # cols: 英文字段名 -> 中文表头
        if chn in headers:
            idx[eng] = headers.index(chn) + 1
    missing = [chn for eng, chn in cols.items() if eng not in idx]
    if missing:
        raise RuntimeError(f"{os.path.basename(path)} 缺少列: {missing}")
    rows = []
    for r in range(2, ws.max_row + 1):
        first = ws.cell(row=r, column=1).value
        if first is None:
            continue
        rec = {"period_month": str(first).strip()}
        for eng, c in idx.items():
            if eng == "period_month":
                continue
            v = ws.cell(row=r, column=c).value
            rec[eng] = v
        if not rec.get("lixiang_code"):
            continue
        rows.append(rec)
    wb.close()
    return rows


def import_table(cur, table, rows, all_cols):
    months = sorted({r["period_month"] for r in rows})
    for m in months:
        cur.execute(f"DELETE FROM `{DB_NAME}`.`{table}` WHERE period_month=%s", (m,))
    sql = (f"INSERT INTO `{DB_NAME}`.`{table}` "
           f"({','.join(all_cols)}) VALUES ({','.join(['%s'] * len(all_cols))})")
    data = [tuple(r.get(c) for c in all_cols) for r in rows]
    cur.executemany(sql, data)
    return [(m, sum(1 for r in rows if r["period_month"] == m)) for m in months]


def main():
    print("=" * 70)
    print(f"第3步-3 欠费明细系入库 MySQL: {DB_NAME}")
    print(f"时间: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}")

    ok, msg = check_std_clean()
    print(f"[前置] {msg}")
    if not ok:
        return 2

    conn = pymysql.connect(host=MYSQL_HOST, port=MYSQL_PORT, user=MYSQL_USER,
                           password=MYSQL_PASSWORD, charset="utf8mb4",
                           cursorclass=pymysql.cursors.DictCursor)
    all_ok = True
    try:
        cur = conn.cursor()
        for std_name, cfg in TABLES.items():
            std_path = find_std_file(std_name)
            if not os.path.exists(std_path):
                print(f"[跳过] {std_name} 不存在")
                all_ok = False
                continue
            print(f"\n[{cfg['table']}]")
            cur.execute(DDL_TEMPLATE.format(db=DB_NAME, tbl=cfg["table"],
                                            fields=",\n  ".join(COL_TYPES[c] for c in cfg["cols"] if c in COL_TYPES) + ",\n  "))
            # 已存在表缺列则补列（如后期新增台账快照列）
            cur.execute(
                f"SELECT COLUMN_NAME FROM information_schema.COLUMNS "
                f"WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s", (DB_NAME, cfg["table"]))
            existing = {r["COLUMN_NAME"] for r in cur.fetchall()}
            for c in cfg["cols"]:
                if c in COL_TYPES and c not in existing:
                    cur.execute(f"ALTER TABLE `{DB_NAME}`.`{cfg['table']}` "
                                f"ADD COLUMN {COL_TYPES[c]}")
                    print(f"  [补列] {cfg['table']}.{c} 已添加")
            # 字段精简（v1.3）：废弃列一次性 DROP
            for c in DROP_COLS.get(cfg["table"], []):
                if c in existing:
                    cur.execute(f"ALTER TABLE `{DB_NAME}`.`{cfg['table']}` DROP COLUMN `{c}`")
                    print(f"  [废弃列清理] {cfg['table']}.{c} 已删除")
            rows = load_std_rows(std_path, cfg["cols"])
            all_cols = ["period_month"] + list(cfg["cols"].keys())
            res = import_table(cur, cfg["table"], rows, all_cols)
            conn.commit()
            print(f"  导入批次: {res} (旧批次已清除)")
            for month, n in res:
                cur.execute(f"SELECT COUNT(*) n FROM `{DB_NAME}`.`{cfg['table']}` WHERE period_month=%s", (month,))
                tn = cur.fetchone()["n"]
                match = tn == n
                all_ok = all_ok and match
                print(f"  [校验] {month}: 表内{tn} vs 源{n} 行数{'一致' if match else '不一致!'}")
            cur.execute(f"SELECT period_month, COUNT(*) n FROM `{DB_NAME}`.`{cfg['table']}` GROUP BY period_month ORDER BY period_month")
            print(f"  [批次分布] {[(r['period_month'], r['n']) for r in cur.fetchall()]}")
        print(f"\n[结论] {'✅ 欠费明细系四表入库成功' if all_ok else '⛔ 存在校验不一致，请检查'}")
        return 0 if all_ok else 2
    except Exception as e:
        conn.rollback()
        print(f"[ERROR] 导入失败已回滚: {e}")
        return 2
    finally:
        conn.close()


if __name__ == "__main__":
    sys.exit(main())
