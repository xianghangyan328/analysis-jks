# -*- coding: utf-8 -*-
r"""
step1: 建库建表 + 导入数据
==========================

1. 建库 translate，建表 flow_data / sample_map
2. 导入 sample.xlsx -> sample_map(模板id -> 流程说明id)
3. 流式读 select数据.csv -> 批量 INSERT flow_data(大字段 MEDIUMTEXT)
4. 导入完成后建 idx_tpl 索引(先插后建更快)

CSV 表头: 流程编码 / 流程模板名称 / 流程模板ID / 流程标题 / 流程实例ID / 大字段
(列顺序以表头为准，不写死位置)

用法:
  python step1_import.py                 # 全量导入
  python step1_import.py --limit 2000    # 只导前 2000 行(试跑)
  python step1_import.py --recreate      # 清空重建 flow_data
"""

import os
import sys
import csv
import time
import argparse

import openpyxl

from db_common import (
    DATABASE, CSV_FILE, SAMPLE_FILE, TABLE, SAMPLE_TABLE,
    CSV_COLUMNS, log, get_conn, ensure_database, has_index, register_cesu8,
)

# 各列入库长度上限(与 DDL 一致)，超出截断，避免整批失败
LIMITS = {
    "流程编码": 128,
    "流程模板名称": 500,
    "流程模板ID": 128,
    "流程标题": 1000,
    "流程实例ID": 128,
}

BATCH_ROWS = 2000         # 每批行数上限
BATCH_BYTES = 24 * 1024 * 1024  # 每批累计字节上限(max_allowed_packet=64MB，留转义余量)
LOG_EVERY = 20000         # 进度打印间隔


# ---------------------------- DDL ----------------------------
DDL_FLOW = f"""
CREATE TABLE IF NOT EXISTS `{TABLE}` (
  `id` BIGINT AUTO_INCREMENT PRIMARY KEY,
  `流程编码` VARCHAR(128),
  `流程模板名称` VARCHAR(500),
  `流程模板ID` VARCHAR(128),
  `流程标题` VARCHAR(1000),
  `流程实例ID` VARCHAR(128),
  `大字段` MEDIUMTEXT,
  `流程说明` MEDIUMTEXT
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
"""

# 幂等修正历史表的列长(标题可能超过 255)
DDL_WIDEN = f"""
ALTER TABLE `{TABLE}`
  MODIFY `流程编码` VARCHAR(128),
  MODIFY `流程模板名称` VARCHAR(500),
  MODIFY `流程模板ID` VARCHAR(128),
  MODIFY `流程标题` VARCHAR(1000),
  MODIFY `流程实例ID` VARCHAR(128)
"""

DDL_SAMPLE = f"""
CREATE TABLE IF NOT EXISTS `{SAMPLE_TABLE}` (
  `模板id` VARCHAR(64) PRIMARY KEY,
  `请示分类` VARCHAR(255),
  `流程说明id` VARCHAR(64)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
"""


def init_tables(recreate: bool) -> None:
    ensure_database()
    conn, cur = get_conn()
    try:
        cur.execute(DDL_FLOW)
        cur.execute(DDL_SAMPLE)
        conn.commit()
        cur.execute(DDL_WIDEN)      # 修正历史表列长
        conn.commit()
        if recreate:
            log(f"--recreate: 清空 {TABLE} / {SAMPLE_TABLE}")
            cur.execute(f"TRUNCATE TABLE `{TABLE}`")
            cur.execute(f"TRUNCATE TABLE `{SAMPLE_TABLE}`")
            conn.commit()
    finally:
        conn.close()
    log("建表完成")


def import_sample() -> int:
    """sample.xlsx -> sample_map，返回条数。"""
    wb = openpyxl.load_workbook(SAMPLE_FILE, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    ci_tid = header.index("模板id") + 1
    ci_sid = header.index("流程说明id") + 1
    ci_cat = header.index("请示分类") + 1

    # 去重: 同一模板id 可能出现多行，后者覆盖前者
    uniq = {}
    for r in rows[1:]:
        r = list(r) + [None] * 6
        tid = (str(r[ci_tid - 1]).strip() if r[ci_tid - 1] else "")
        if not tid:
            continue
        uniq[tid] = (str(r[ci_cat - 1]).strip() if r[ci_cat - 1] else "",
                     str(r[ci_sid - 1]).strip() if r[ci_sid - 1] else "")
    data = [(k, v[0], v[1]) for k, v in uniq.items()]

    conn, cur = get_conn()
    try:
        cur.execute(f"TRUNCATE TABLE `{SAMPLE_TABLE}`")
        cur.executemany(
            f"INSERT INTO `{SAMPLE_TABLE}` (`模板id`, `请示分类`, `流程说明id`) "
            f"VALUES (%s, %s, %s)", data
        )
        conn.commit()
    finally:
        conn.close()
    log(f"sample_map 导入 {len(data)} 条")
    return len(data)


def import_csv(limit: int = 0) -> int:
    """流式读 CSV -> 批量 INSERT，返回导入行数。"""
    csv.field_size_limit(10 ** 9)
    register_cesu8()   # 修复 CESU-8 emoji(ED A0 BC ED B8 B7 等)

    conn, cur = get_conn()
    # 导入期降低刷盘频率，加快写入
    try:
        cur.execute("SET SESSION innodb_flush_log_at_trx_commit = 0")
    except Exception as e:
        log(f"[提示] 未能调整刷盘参数(忽略): {e}")

    t0 = time.time()
    total = 0
    truncated = [0]
    batch, batch_bytes = [], 0

    def flush():
        nonlocal batch, batch_bytes
        if not batch:
            return
        cur.executemany(
            f"INSERT INTO `{TABLE}` (`{'`, `'.join(CSV_COLUMNS)}`) "
            f"VALUES ({', '.join(['%s'] * len(CSV_COLUMNS))})", batch
        )
        conn.commit()
        batch, batch_bytes = [], 0

    try:
        with open(CSV_FILE, "r", encoding="utf-8-sig", errors="cesu8", newline="") as f:
            reader = csv.reader(f)
            header = [h.strip() for h in next(reader)]
            idx = {c: header.index(c) for c in CSV_COLUMNS}
            log(f"CSV 表头: {header}")
            log(f"列定位: {idx}")

            for row in reader:
                vals = []
                for c in CSV_COLUMNS:
                    v = row[idx[c]] if idx[c] < len(row) else ""
                    lim = LIMITS.get(c)
                    if lim and len(v) > lim:
                        v = v[:lim]
                        truncated[0] += 1
                    vals.append(v)
                batch.append(vals)
                batch_bytes += sum(len(v) for v in vals)
                total += 1

                if len(batch) >= BATCH_ROWS or batch_bytes >= BATCH_BYTES:
                    flush()
                if total % LOG_EVERY == 0:
                    log(f"  已读 {total} 行, 用时 {time.time() - t0:.0f}s")
                if limit and total >= limit:
                    log(f"达到 --limit {limit}，停止读取")
                    break
        flush()
    finally:
        conn.close()

    log(f"CSV 导入完成: {total} 行, 超长截断 {truncated[0]} 处, 用时 {time.time() - t0:.0f}s")
    return total


def add_index() -> None:
    """导入后建索引(幂等)。"""
    if has_index(TABLE, "idx_tpl"):
        log("idx_tpl 已存在，跳过")
        return
    t0 = time.time()
    conn, cur = get_conn()
    try:
        cur.execute(f"ALTER TABLE `{TABLE}` ADD KEY `idx_tpl` (`流程模板ID`)")
        conn.commit()
    finally:
        conn.close()
    log(f"idx_tpl 建立完成, 用时 {time.time() - t0:.0f}s")


def main() -> int:
    ap = argparse.ArgumentParser(description="step1 导入")
    ap.add_argument("--limit", type=int, default=0, help="只导入前 N 行(试跑)")
    ap.add_argument("--recreate", action="store_true", help="清空重建表")
    a = ap.parse_args()

    log("=" * 50)
    log("step1 start")
    for p in (CSV_FILE, SAMPLE_FILE):
        if not os.path.exists(p):
            log(f"[错误] 文件不存在: {p}")
            return 1

    init_tables(a.recreate)
    import_sample()
    n = import_csv(a.limit)
    add_index()

    conn, cur = get_conn()
    cur.execute(f"SELECT COUNT(*) FROM `{TABLE}`")
    cnt = cur.fetchone()[0]
    conn.close()
    log(f"step1 完成: {TABLE} 现有 {cnt} 行 (本次导入 {n} 行)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
