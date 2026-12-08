# -*- coding: utf-8 -*-
r"""
重塑 第4步-1：法人过滤配置（方案A·查询时过滤）
==========================================================
依据: 旧流水线 Step 3.9 (filter_legal_entity.py) 原逻辑反推（用户 2026-11-25 确定方案A）
原逻辑: 分析前删除"法人公司/法人名称"包含关键字(金宸)的整行；
新方案: 数据照常入库，过滤改为查询时排除 —— H5/分析 SQL 统一
      NOT EXISTS 命中 profit_filter_config 中 enabled=1 的关键字。

本脚本: 建 `profit_filter_config` 配置表 + 种子数据（金宸）+ 全量表命中行数盘点
表结构见: rules\database\法人过滤配置标准.md
"""
import os
import sys
import datetime

import pymysql

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

MYSQL_HOST, MYSQL_PORT, MYSQL_USER, MYSQL_PASSWORD = "localhost", 3306, "root", "morelove2"
DB_NAME = "ai database search"

# 种子数据（源自旧流水线 过滤法人.txt 原文）
SEED_KEYWORDS = [
    ("legal_entity", "金宸", "内江市金宸智慧物业服务有限公司（旧流水线 Step 3.9 过滤清单原文）"),
]

DDL = """
CREATE TABLE IF NOT EXISTS `{db}`.`profit_filter_config` (
  id BIGINT AUTO_INCREMENT COMMENT '技术主键',
  filter_type VARCHAR(64) NOT NULL COMMENT '过滤类型: legal_entity=法人名称/法人公司',
  keyword VARCHAR(255) NOT NULL COMMENT '过滤关键字(子串匹配,命中即排除)',
  enabled TINYINT NOT NULL DEFAULT 1 COMMENT '是否生效 1=是 0=否',
  remark VARCHAR(255) NULL COMMENT '备注(命中目标说明)',
  load_time DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '入库时间',
  PRIMARY KEY (id),
  KEY idx_type_enabled (filter_type, enabled)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci
  COMMENT='利润分析过滤配置(查询时排除,原 Step 3.9 法人过滤方案A化)'
"""

# 业务表与法人列盘点（命中关键字行数统计）
CHECK_TABLES = [
    ("profit_pure_quanze_pnl_cur", None),
    ("profit_pure_quanze_pnl_prev", None),
    ("profit_pure_banshoufu_pnl_cur", None),
    ("profit_pure_banshoufu_pnl_prev", None),
    ("profit_debt_cur", "legal_entity"),
    ("profit_debt_prev", "legal_entity"),
    ("profit_debt_before_prev", "legal_entity"),
    ("profit_debt_target", "legal_entity"),
]


def main():
    print("=" * 70)
    print(f"第4步-1 法人过滤配置（方案A） MySQL: {DB_NAME}")
    print(f"时间: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}")
    conn = pymysql.connect(host=MYSQL_HOST, port=MYSQL_PORT, user=MYSQL_USER,
                           password=MYSQL_PASSWORD, charset="utf8mb4",
                           cursorclass=pymysql.cursors.DictCursor)
    try:
        cur = conn.cursor()
        cur.execute(DDL.format(db=DB_NAME))
        conn.commit()
        print(f"[建表] profit_filter_config ✅")

        # 幂等种子: 按 (filter_type, keyword) 存在即跳过
        for ftype, kw, remark in SEED_KEYWORDS:
            cur.execute(
                f"SELECT id FROM `{DB_NAME}`.`profit_filter_config` "
                f"WHERE filter_type=%s AND keyword=%s", (ftype, kw))
            if cur.fetchone():
                print(f"[种子] {kw} 已存在，跳过")
            else:
                cur.execute(
                    f"INSERT INTO `{DB_NAME}`.`profit_filter_config` (filter_type, keyword, remark) "
                    f"VALUES (%s, %s, %s)", (ftype, kw, remark))
                conn.commit()
                print(f"[种子] 新增过滤关键字: {kw}")

        # 生效关键字清单
        cur.execute(f"SELECT filter_type, keyword FROM `{DB_NAME}`.`profit_filter_config` "
                    f"WHERE enabled=1 ORDER BY filter_type, id")
        active = cur.fetchall()
        print(f"[生效清单] {[(r['filter_type'], r['keyword']) for r in active]}")

        # 业务表命中行数盘点
        print("-" * 70)
        kws = [r["keyword"] for r in active if r["filter_type"] == "legal_entity"]
        total = 0
        for tbl, col in CHECK_TABLES:
            try:
                if col is None:
                    # 纯净表法人信息在台账 join 才有，先按编码占位统计不了——标注说明
                    print(f"  {tbl:<32} 法人在台账（join 后过滤，本表无需统计）")
                    continue
                cond = " OR ".join([f"{col} LIKE %s" for _ in kws])
                cur.execute(f"SELECT COUNT(*) n FROM `{DB_NAME}`.`{tbl}` WHERE {cond}",
                            tuple(f"%{k}%" for k in kws))
                n = cur.fetchone()["n"]
                total += n
                cur.execute(f"SELECT COUNT(*) n FROM `{DB_NAME}`.`{tbl}`")
                t = cur.fetchone()["n"]
                print(f"  {tbl:<32} 命中 {n:>4} / {t} 行（查询时排除）")
            except Exception as e:
                print(f"  {tbl:<32} 检查失败: {e}")
        print(f"[结论] ✅ 过滤配置就绪。命中合计 {total} 行将在此后分析/H5 查询中排除"
              f"（数据保留在库，可审计）")
        return 0
    except Exception as e:
        conn.rollback()
        print(f"[ERROR] {e}")
        return 2
    finally:
        conn.close()


if __name__ == "__main__":
    sys.exit(main())
