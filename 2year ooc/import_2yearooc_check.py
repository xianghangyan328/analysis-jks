r"""
导入 Excel -> MySQL 表 2yearooc_check
数据源: D:/sandbox/analysis/2year ooc/data/2年以上欠费去化-check.xlsx
"""
import sys
import pandas as pd
import pymysql
from datetime import datetime

# ===================== 配置 =====================
EXCEL_PATH = r"D:\sandbox\analysis\2year ooc\data\2年以上欠费去化-check.xlsx"
DB_CONFIG = dict(
    host="localhost",
    port=3306,
    user="root",
    password="morelove2",
    charset="utf8mb4",
)
DATABASE = "ai search database"
TABLE_NAME = "2yearooc_check"
BATCH_SIZE = 5000  # 每批插入行数

# ===================== 读取 Excel =====================
print(f"[1/4] 读取 Excel: {EXCEL_PATH} ...")
t0 = datetime.now()
df = pd.read_excel(EXCEL_PATH)
elapsed = (datetime.now() - t0).total_seconds()
print(f"  完成: {df.shape[0]:,} 行 × {df.shape[1]} 列 (耗时 {elapsed:.1f}s)")
print(f"  列名: {list(df.columns)}")

# ===================== 连接 MySQL =====================
print(f"\n[2/4] 连接 MySQL ...")
conn = pymysql.connect(**DB_CONFIG, connect_timeout=10)
cur = conn.cursor()
cur.execute(f"USE `{DATABASE}`")
print(f"  已连接: {DB_CONFIG['user']}@{DB_CONFIG['host']}:{DB_CONFIG['port']}/{DATABASE}")

# ===================== 建表 =====================
print(f"\n[3/4] 创建表 `{TABLE_NAME}` ...")

# 先删除旧表（如果存在）
cur.execute(f"DROP TABLE IF EXISTS `{TABLE_NAME}`")

create_sql = f"""
CREATE TABLE `{TABLE_NAME}` (
    `id` BIGINT AUTO_INCREMENT PRIMARY KEY,
    `唯一值` DOUBLE DEFAULT NULL COMMENT '唯一值',
    `参与2026年考核的项目` VARCHAR(500) DEFAULT NULL COMMENT '参与2026年考核的项目',
    `匹配` VARCHAR(500) DEFAULT NULL COMMENT '匹配键',
    `截止26年6月底全量欠费金额` DECIMAL(18,2) DEFAULT NULL COMMENT '全量欠费金额',
    `截止26年6月底冻结金额` DECIMAL(18,2) DEFAULT NULL COMMENT '冻结金额',
    `截止26年6月底开发商欠费` DECIMAL(18,2) DEFAULT NULL COMMENT '开发商欠费',
    INDEX `idx_match` (`匹配`(200))
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
COMMENT='2年以上欠费去化-check 核对表'
"""
cur.execute(create_sql)
print(f"  表 `{TABLE_NAME}` 创建完成")

# ===================== 插入数据 =====================
print(f"\n[4/4] 批量插入数据（每批 {BATCH_SIZE:,} 行）...")

# 列映射: Excel 列名 → 表列名（同名直接对应）
cols_excel = list(df.columns)
cols_db = [f"`{c}`" for c in cols_excel]
placeholders = ", ".join(["%s"] * len(cols_excel))
insert_sql = f"INSERT INTO `{TABLE_NAME}` ({', '.join(cols_db)}) VALUES ({placeholders})"

total = len(df)
inserted = 0
t_start = datetime.now()

for start in range(0, total, BATCH_SIZE):
    end = min(start + BATCH_SIZE, total)
    batch = df.iloc[start:end]
    # NaN → None (MySQL NULL)，逐值判断避免 float64 列 NaN 无法转为 None
    rows = [
        tuple(None if pd.isna(v) else v for v in row)
        for row in batch.to_numpy()
    ]
    cur.executemany(insert_sql, rows)
    conn.commit()
    inserted += len(rows)
    pct = inserted / total * 100
    elapsed = (datetime.now() - t_start).total_seconds()
    speed = inserted / elapsed if elapsed > 0 else 0
    eta = (total - inserted) / speed if speed > 0 else 0
    print(f"  {inserted:>7,}/{total:,} ({pct:.1f}%)  "
          f"速度 {speed:,.0f} 行/s  预计剩余 {eta:.0f}s", end="\r")

print(f"\n  导入完成: {inserted:,} 行 (总耗时 {(datetime.now()-t_start).total_seconds():.1f}s)")

# ===================== 校验 =====================
print(f"\n[校验] 核对行数...")
cur.execute(f"SELECT COUNT(*) FROM `{TABLE_NAME}`")
db_count = cur.fetchone()[0]
if db_count == total:
    print(f"  ✓ 行数一致: {db_count:,}")
else:
    print(f"  ✗ 行数不一致: Excel={total:,}, MySQL={db_count:,}")

# 抽样
cur.execute(f"SELECT * FROM `{TABLE_NAME}` LIMIT 3")
print(f"\n[抽样] 前 3 行:")
for r in cur.fetchall():
    print(f"  {r}")

cur.close()
conn.close()
total_elapsed = (datetime.now() - t0).total_seconds()
print(f"\n{'=' * 50}")
print(f"全部完成，总耗时: {total_elapsed:.1f}s")
print(f"{'=' * 50}")
