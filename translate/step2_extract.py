# -*- coding: utf-8 -*-
r"""
step2: SQL 批量提取流程说明
===========================

用 UPDATE ... JOIN 完成: 按"流程模板ID"关联 sample_map 拿到"流程说明id"，
再从"大字段"XML 中取出该 key 的值，写入 flow_data.`流程说明`。

取值(纯字符串函数，不用正则，避免 MySQL 8 无 subexpr、以及 . 不匹配换行的问题):
  KEY  = <string>{说明id}</string>
  SEG  = SUBSTRING_INDEX(大字段, KEY, -1)        -- KEY 之后的全部内容
  TAIL = SUBSTRING(SEG, LOCATE('<string>', SEG) + 8)   -- 去掉首个 <string>
  VAL  = SUBSTRING_INDEX(TAIL, '</string>', 1)   -- 取到 </string> 为止

两级:
  1) 主 key:  <string>{说明id}</string><string>值</string>
  2) 兜底:    {说明_id}_record 列表中最后一次填写的 data

分块提交(默认每块 20000 行)，避免大事务、便于看进度。

用法:
  python step2_extract.py
  python step2_extract.py --chunk 5000
  python step2_extract.py --reset      # 先清空流程说明再提取
"""

import sys
import time
import argparse

from db_common import DATABASE, TABLE, SAMPLE_TABLE, log, get_conn

CHUNK = 20000
LEN_TAG = 8   # len('<string>')

# 实体还原: 先 lt/gt/&#13;/&#10;，最后 amp(避免二次转义)
ENTITY = (
    "REPLACE(REPLACE(REPLACE(REPLACE(REPLACE({v}, '&#13;', CHAR(10)), "
    "'&#10;', CHAR(10)), '&lt;', '<'), '&gt;', '>'), '&amp;', '&')"
)

KEY = "CONCAT('<string>', s.`流程说明id`, '</string>')"
KEY_REC = "CONCAT('<string>', s.`流程说明id`, '_record</string>')"

SEG = f"SUBSTRING_INDEX(d.`大字段`, {KEY}, -1)"
SEG_REC = f"SUBSTRING_INDEX(d.`大字段`, {KEY_REC}, -1)"
TAIL_REC = f"SUBSTRING_INDEX({SEG_REC}, '<string>data</string>', -1)"


def take_value(seg_expr: str) -> str:
    """从片段中取第一个 <string>...</string> 的值。"""
    tail = f"SUBSTRING({seg_expr}, LOCATE('<string>', {seg_expr}) + {LEN_TAG})"
    return f"SUBSTRING_INDEX({tail}, '</string>', 1)"


EXPR_MAIN = ENTITY.format(v=take_value(SEG))
EXPR_FALLBACK = ENTITY.format(v=take_value(TAIL_REC))


def build_update(expr: str, lo: int, hi: int, extra: str, null_cond: str) -> str:
    where = [f"d.`id` BETWEEN {lo} AND {hi}", null_cond]
    if extra:
        where.append(extra)
    return (
        f"UPDATE `{TABLE}` d "
        f"JOIN `{SAMPLE_TABLE}` s ON d.`流程模板ID` = s.`模板id` "
        f"SET d.`流程说明` = {expr} "
        f"WHERE " + " AND ".join(where)
    )


def run_update(conn, cur, expr: str, extra: str, chunk: int, tag: str,
               null_cond: str = "d.`流程说明` IS NULL") -> int:
    cur.execute(f"SELECT MIN(`id`), MAX(`id`) FROM `{TABLE}`")
    lo_min, hi_max = cur.fetchone()
    if lo_min is None:
        log("表为空，跳过")
        return 0

    t0 = time.time()
    done = 0
    lo = lo_min
    while lo <= hi_max:
        hi = min(lo + chunk - 1, hi_max)
        n = cur.execute(build_update(expr, lo, hi, extra, null_cond))
        conn.commit()
        done += n
        log(f"  [{tag}] id {lo}-{hi}: 更新 {n} 行, 累计 {done}, 用时 {time.time() - t0:.0f}s")
        lo = hi + 1
    return done


def stat(cur) -> None:
    cur.execute(f"SELECT COUNT(*) FROM `{TABLE}`")
    total = cur.fetchone()[0]
    cur.execute(f"SELECT COUNT(*) FROM `{TABLE}` WHERE `流程说明` IS NOT NULL")
    filled = cur.fetchone()[0]
    cur.execute(
        f"SELECT COUNT(*) FROM `{TABLE}` "
        f"WHERE `流程说明` IS NULL OR `流程说明` = ''"
    )
    empty = cur.fetchone()[0]
    cur.execute(
        f"SELECT COUNT(*) FROM `{TABLE}` d LEFT JOIN `{SAMPLE_TABLE}` s "
        f"ON d.`流程模板ID` = s.`模板id` WHERE s.`模板id` IS NULL"
    )
    no_tpl = cur.fetchone()[0]
    log(f"总行数 {total} | 已取到说明 {filled} | 仍为空 {empty} | 模板未匹配 {no_tpl}")


def main() -> int:
    ap = argparse.ArgumentParser(description="step2 SQL 提取流程说明")
    ap.add_argument("--chunk", type=int, default=CHUNK, help="每块行数")
    ap.add_argument("--reset", action="store_true", help="先清空流程说明列")
    ap.add_argument("--fill-empty", action="store_true",
                    help="主key取到空值时，也尝试用 _record 审批记录补全")
    a = ap.parse_args()

    log("=" * 50)
    log("step2 start")
    conn, cur = get_conn()
    try:
        if a.reset:
            cur.execute(f"UPDATE `{TABLE}` SET `流程说明` = NULL")
            conn.commit()
            log("已清空 流程说明 列")

        t0 = time.time()
        n1 = run_update(conn, cur, EXPR_MAIN, f"LOCATE({KEY}, d.`大字段`) > 0",
                        a.chunk, "主key")
        log(f"主key 提取 {n1} 行, 用时 {time.time() - t0:.0f}s")

        t1 = time.time()
        fb_cond = ("(d.`流程说明` IS NULL OR d.`流程说明` = '')"
                   if a.fill_empty else "d.`流程说明` IS NULL")
        n2 = run_update(conn, cur, EXPR_FALLBACK, f"LOCATE({KEY_REC}, d.`大字段`) > 0",
                        a.chunk, "兜底record", fb_cond)
        log(f"_record 兜底 {n2} 行, 用时 {time.time() - t1:.0f}s")

        stat(cur)
    finally:
        conn.close()
    log("step2 完成")
    return 0


if __name__ == "__main__":
    sys.exit(main())
