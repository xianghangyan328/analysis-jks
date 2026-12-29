# -*- coding: utf-8 -*-
r"""
第1步-5：把 Step1-4 导入的项目标签更新到项目台账

表：ai database search.profit_project_baseinfo
新增字段（仅首次缺失时加，不会每月重复加）：
  is_highbeidi    TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否高备低收项目'
  is_price_adjust TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否调价项目'
  is_baofaqi      TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否爆发期项目'

标签源：ai database search.profit_project_tag（Step1-4 导入）
按目标月份用 LEFT JOIN + COALESCE 更新全部台账行：
  命中标签表 → 取标签表 0/1；未命中 → 0

默认 dry-run；--apply 才真正加字段并更新。
"""
import os, sys, io, argparse, datetime
import pymysql

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

DB_HOST, DB_PORT, DB_USER, DB_PASS, DB_NAME = "localhost", 3306, "root", "morelove2", "ai database search"
STD_DIR = r"D:\sandbox\analysis\profit\std"
COL_DEFS = {
    "is_highbeidi": "TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否高备低收项目'",
    "is_price_adjust": "TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否调价项目'",
    "is_baofaqi": "TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否爆发期项目'",
}


def conn_db():
    return pymysql.connect(host=DB_HOST, port=DB_PORT, user=DB_USER, password=DB_PASS,
                           database=DB_NAME, charset="utf8mb4", autocommit=False,
                           cursorclass=pymysql.cursors.DictCursor)


def check_columns(cur):
    cur.execute("SHOW FULL COLUMNS FROM `ai database search`.`profit_project_baseinfo`")
    existing = {r["Field"] for r in cur.fetchall()}
    return [c for c in COL_DEFS if c not in existing]


def get_stats(cur, month):
    cur.execute("SELECT COUNT(*) n FROM `ai database search`.`profit_project_baseinfo` WHERE period_month=%s", (month,))
    base_n = int(cur.fetchone()["n"] or 0)
    cur.execute("SELECT COUNT(*) total, SUM(is_highbeidi) hb, SUM(is_price_adjust) pa, SUM(is_baofaqi) bf, "
                "SUM(CASE WHEN is_highbeidi=1 AND is_price_adjust=1 THEN 1 ELSE 0 END) both_cnt, "
                "SUM(CASE WHEN is_highbeidi=0 AND is_price_adjust=0 THEN 1 ELSE 0 END) zero_cnt "
                "FROM `ai database search`.`profit_project_tag` WHERE period_month=%s", (month,))
    t = cur.fetchone()
    tag = {"total": int(t["total"] or 0), "hb": int(t["hb"] or 0), "pa": int(t["pa"] or 0),
           "bf": int(t["bf"] or 0), "both": int(t["both_cnt"] or 0),
           "zero": int(t["zero_cnt"] or 0)}
    return base_n, tag


def add_missing_columns(cur, missing):
    for col in missing:
        cur.execute(f"ALTER TABLE `ai database search`.`profit_project_baseinfo` "
                    f"ADD COLUMN {col} {COL_DEFS[col]}")


def update_baseinfo(cur, month):
    cur.execute(
        "UPDATE `ai database search`.`profit_project_baseinfo` b "
        "LEFT JOIN `ai database search`.`profit_project_tag` t "
        "  ON b.period_month = t.period_month AND b.lixiang_code = t.lixiang_code "
        "SET b.is_highbeidi = COALESCE(t.is_highbeidi, 0), "
        "    b.is_price_adjust = COALESCE(t.is_price_adjust, 0), "
        "    b.is_baofaqi = COALESCE(t.is_baofaqi, 0) "
        "WHERE b.period_month = %s", (month,))
    return cur.rowcount


def verify_baseinfo(cur, month, base_n, tag):
    cur.execute("SELECT COUNT(*) n, SUM(is_highbeidi) hb, SUM(is_price_adjust) pa, SUM(is_baofaqi) bf, "
                "SUM(CASE WHEN is_highbeidi=1 AND is_price_adjust=1 THEN 1 ELSE 0 END) both_cnt, "
                "SUM(CASE WHEN is_highbeidi=0 AND is_price_adjust=0 THEN 1 ELSE 0 END) zero_cnt "
                "FROM `ai database search`.`profit_project_baseinfo` WHERE period_month=%s", (month,))
    r = cur.fetchone()
    got = {"n": int(r["n"] or 0), "hb": int(r["hb"] or 0), "pa": int(r["pa"] or 0),
           "bf": int(r["bf"] or 0), "both": int(r["both_cnt"] or 0), "zero": int(r["zero_cnt"] or 0)}
    # zero 统计的是「高备低收=0 且 调价=0」的台账行；爆发期新增项目（H=0/P=0/B=1）也计入其中，
    # 故按 H∪P 的去重项目数计算，而非标签表总行数。
    expected = {"n": base_n, "hb": tag["hb"], "pa": tag["pa"], "bf": tag["bf"],
                "both": tag["both"], "zero": base_n - (tag["hb"] + tag["pa"] - tag["both"])}
    if got != expected:
        raise RuntimeError(f"台账标签校验失败: got={got}, expected={expected}")
    return got


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("month", nargs="?", default="")
    ap.add_argument("--out-dir", default="", help="日志根目录（默认 std）")
    ap.add_argument("--apply", action="store_true", help="真正加字段并更新台账；默认dry-run")
    args = ap.parse_args()
    month = args.month.strip()
    if not month:
        raise SystemExit("[ERROR] 请传入处理月 YYYYMM")

    conn = conn_db()
    cur = conn.cursor()
    try:
        missing = check_columns(cur)
        # 标签表必须存在
        cur.execute("SHOW TABLES LIKE 'profit_project_tag'")
        if not cur.fetchone():
            raise RuntimeError("profit_project_tag 不存在，请先运行 step1_4_project_tag_import.py")
        base_n, tag = get_stats(cur, month)
        if base_n <= 0:
            raise RuntimeError(f"profit_project_baseinfo.{month} 无数据，请先运行 step1_1/step1_2")
        print(f"Step1-5 {'APPLY' if args.apply else 'DRY-RUN'} {datetime.datetime.now():%Y-%m-%d %H:%M:%S}")
        print(f"处理月: {month}")
        print(f"台账 {month} 行数: {base_n}")
        no_hb_pa = base_n - (tag["hb"] + tag["pa"] - tag["both"])
        print(f"标签源 profit_project_tag.{month}: 有效项目={tag['total']} 高备低收={tag['hb']} 调价={tag['pa']} "
              f"爆发期={tag['bf']} 双标签={tag['both']} 高备低收/调价均否={no_hb_pa}")
        print(f"待新增字段: {missing if missing else '无（三个字段已存在，不会重复加）'}")
        if not args.apply:
            print("DRY-RUN 校验通过，未加字段、未更新台账。")
            return
        # DDL 会自动提交；先加缺失字段，再在事务内做 UPDATE + 校验
        if missing:
            add_missing_columns(cur, missing)
            conn.commit()
            print("已新增字段:", missing)
        updated = update_baseinfo(cur, month)
        got = verify_baseinfo(cur, month, base_n, tag)
        conn.commit()
        print(f"台账更新完成: 影响 {updated} 行；核验={got}")
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    log_dir = os.path.join(args.out_dir.strip() or STD_DIR, "logs")
    os.makedirs(log_dir, exist_ok=True)
    log_path = os.path.join(log_dir, f"step1_5_项目台账标签更新_{month}.txt")
    with open(log_path, "w", encoding="utf-8") as f:
        f.write(f"Step1-5 台账标签更新完成 {datetime.datetime.now():%Y-%m-%d %H:%M:%S}\n")
        f.write(f"处理月: {month}\n")
        f.write(f"新增字段: {missing}\n")
        f.write(f"台账行数: {base_n}\n")
        f.write(f"标签源: {tag}\n")
        f.write(f"更新后台账核验: {got}\n")
    print("日志:", log_path)


if __name__ == "__main__":
    main()
