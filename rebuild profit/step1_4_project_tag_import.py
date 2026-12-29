# -*- coding: utf-8 -*-
r"""
第1步-4：项目标签入库（一张表、三个0/1字段、不建视图）

输入：std\{YYYYMM}\高备低收项目清单_标准.xlsx
      Sheet: 高备低收项目 / 调价项目 / 爆发期项目，每个 Sheet 两列：月份、立项编码
表：ai database search.profit_project_tag
    一行一个 (period_month, lixiang_code)
    is_highbeidi=1 高备低收；is_price_adjust=1 调价项目；is_baofaqi=1 爆发期
    爆发期清单中若已在高备低收/调价清单，保留原标签并同时置 is_baofaqi=1；
    不在原清单的项目则新增行，is_highbeidi=0、is_price_adjust=0、is_baofaqi=1。

默认 dry-run：只校验和打印计划，不建表、不写库；加 --apply 才真正执行。
字段仅在首次缺失时 DDL 新增一次，之后每月只更新数据。
"""
import os, sys, io, argparse, datetime
import openpyxl
import pymysql

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

STD_DIR = r"D:\sandbox\analysis\profit\std"
DB_HOST, DB_PORT, DB_USER, DB_PASS, DB_NAME = "localhost", 3306, "root", "morelove2", "ai database search"
SHEET_NAMES = ["高备低收项目", "调价项目", "爆发期项目"]
DDL = r"""
CREATE TABLE IF NOT EXISTS `ai database search`.`profit_project_tag` (
  id BIGINT AUTO_INCREMENT COMMENT '技术主键',
  period_month CHAR(6) NOT NULL COMMENT '数据月份YYYYMM',
  lixiang_code VARCHAR(64) NOT NULL COMMENT '立项编码',
  is_highbeidi TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否高备低收项目：0否 1是',
  is_price_adjust TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否调价项目：0否 1是',
  is_baofaqi TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否爆发期项目：0否 1是',
  created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '创建时间',
  updated_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP COMMENT '更新时间',
  PRIMARY KEY (id),
  UNIQUE KEY uk_month_code (period_month, lixiang_code),
  KEY idx_hb (period_month, is_highbeidi, lixiang_code),
  KEY idx_pa (period_month, is_price_adjust, lixiang_code),
  KEY idx_bf (period_month, is_baofaqi, lixiang_code)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci
  COMMENT='项目标签表（按月份积累高备低收/调价/爆发期项目，三个0/1字段）';
"""
NEW_COL_DDL = "ALTER TABLE `ai database search`.`profit_project_tag` ADD COLUMN is_baofaqi TINYINT(1) NOT NULL DEFAULT 0 COMMENT '是否爆发期项目：0否 1是'"


def clean(v):
    return "" if v is None else str(v).replace("\n", "").replace("\r", "").strip()


def read_sheet(ws, month):
    header = [clean(c.value) for c in ws[1]]
    if header[:2] != ["月份", "立项编码"]:
        raise ValueError(f"[{ws.title}] 表头不符: {header[:2]}")
    codes, seen, dups, bad_month, empty = [], {}, [], [], []
    for r in range(2, ws.max_row + 1):
        m, code = clean(ws.cell(r, 1).value), clean(ws.cell(r, 2).value)
        if not m and not code:
            continue
        if m != month:
            bad_month.append((r, m, code))
        if not code:
            empty.append(r)
            continue
        if code in seen:
            dups.append((code, seen[code], r))
        else:
            seen[code] = r
        codes.append(code)
    if bad_month or empty or dups:
        raise ValueError(f"[{ws.title}] 月份不符 {bad_month[:5]}，空编码 {empty[:5]}，重复编码 {dups[:5]}")
    return codes


def read_std(path, month):
    wb = openpyxl.load_workbook(path, data_only=True)
    if wb.sheetnames != SHEET_NAMES:
        raise ValueError(f"STD Sheet不符: {wb.sheetnames}，应为 {SHEET_NAMES}")
    hb = read_sheet(wb[SHEET_NAMES[0]], month)
    pa = read_sheet(wb[SHEET_NAMES[1]], month)
    bf = read_sheet(wb[SHEET_NAMES[2]], month)
    wb.close()
    return hb, pa, bf


def build_rows(month, hb, pa, bf):
    hb_set, pa_set, bf_set = set(hb), set(pa), set(bf)
    ordered = list(dict.fromkeys(hb + pa + bf))
    return [(month, code, 1 if code in hb_set else 0,
             1 if code in pa_set else 0, 1 if code in bf_set else 0) for code in ordered]


def check_ledger(month, codes):
    codes = set(codes)
    conn = pymysql.connect(host=DB_HOST, port=DB_PORT, user=DB_USER, password=DB_PASS,
                           database=DB_NAME, charset="utf8mb4", cursorclass=pymysql.cursors.DictCursor)
    cur = conn.cursor()
    cur.execute(f"SELECT lixiang_code, COUNT(*) n FROM `ai database search`.`profit_project_baseinfo` "
                f"WHERE period_month=%s GROUP BY lixiang_code", (month,))
    ledger = {clean(r["lixiang_code"]): int(r["n"]) for r in cur.fetchall()}
    conn.close()
    miss = sorted(c for c in codes if c not in ledger)
    dup = sorted(c for c in codes if ledger.get(c, 0) > 1)
    if miss or dup:
        raise ValueError(f"台账1v1校验失败: 未命中 {len(miss)} {miss[:10]}，重复 {len(dup)} {dup[:10]}")
    return len(ledger)


def write_db(month, rows, expected):
    conn = pymysql.connect(host=DB_HOST, port=DB_PORT, user=DB_USER, password=DB_PASS,
                           database=DB_NAME, charset="utf8mb4", autocommit=False,
                           cursorclass=pymysql.cursors.DictCursor)
    cur = conn.cursor()
    try:
        cur.execute(DDL.strip())
        cur.execute("SHOW COLUMNS FROM `ai database search`.`profit_project_tag`")
        if "is_baofaqi" not in {r["Field"] for r in cur.fetchall()}:
            cur.execute(NEW_COL_DDL)
        cur.execute("DELETE FROM `ai database search`.`profit_project_tag` WHERE period_month=%s", (month,))
        cur.executemany(
            "INSERT INTO `ai database search`.`profit_project_tag` "
            "(period_month, lixiang_code, is_highbeidi, is_price_adjust, is_baofaqi) VALUES (%s,%s,%s,%s,%s)",
            rows)
        cur.execute("SELECT COUNT(*) total, SUM(is_highbeidi) hb, SUM(is_price_adjust) pa, "
                    "SUM(is_baofaqi) bf, "
                    "SUM(CASE WHEN is_highbeidi=1 AND is_price_adjust=1 THEN 1 ELSE 0 END) both_cnt "
                    "FROM `ai database search`.`profit_project_tag` WHERE period_month=%s", (month,))
        got = cur.fetchone()
        counts = {"total": int(got["total"] or 0), "highbeidi": int(got["hb"] or 0),
                  "price_adjust": int(got["pa"] or 0), "baofaqi": int(got["bf"] or 0),
                  "both": int(got["both_cnt"] or 0)}
        if counts != expected:
            raise RuntimeError(f"入库校验失败: db={counts}, expected={expected}")
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
    return counts


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("month", nargs="?", default="")
    ap.add_argument("--src", default="", help="指定STD文件（试写用）")
    ap.add_argument("--out-dir", default="", help="指定STD根目录（试写用）")
    ap.add_argument("--apply", action="store_true", help="真正建表并入库；默认dry-run")
    args = ap.parse_args()
    month = args.month.strip()
    if not month:
        raise SystemExit("[ERROR] 请传入处理月 YYYYMM")
    src = args.src.strip() or os.path.join(args.out_dir.strip() or STD_DIR, month, "高备低收项目清单_标准.xlsx")
    if not os.path.isfile(src):
        raise FileNotFoundError(f"STD文件不存在: {src}")

    hb, pa, bf = read_std(src, month)
    rows = build_rows(month, hb, pa, bf)
    ledger_n = check_ledger(month, [r[1] for r in rows])
    overlap = set(hb) & set(pa)
    bf_overlap = set(bf) & (set(hb) | set(pa))
    expected = {"total": len(rows), "highbeidi": len(hb), "price_adjust": len(pa),
                "baofaqi": len(bf), "both": len(overlap)}
    print(f"Step1-4 {'APPLY' if args.apply else 'DRY-RUN'} {datetime.datetime.now():%Y-%m-%d %H:%M:%S}")
    print(f"处理月: {month}")
    print(f"STD: {src}")
    print(f"台账 {month} 编码数: {ledger_n}")
    print(f"高备低收: {len(hb)} 行；调价项目: {len(pa)} 行；爆发期: {len(bf)} 行（与现有标签重叠 {len(bf_overlap)} 个，新增 {len(bf) - len(bf_overlap)} 个）；"
          f"高备低收/调价重叠: {len(overlap)} 个；Rows合计(去重): {len(rows)} 行")
    if not args.apply:
        print("DRY-RUN 校验通过，未建表、未写库。")
        print("预计表: profit_project_tag（is_highbeidi / is_price_adjust / is_baofaqi，无视图）")
        return
    counts = write_db(month, rows, expected)
    print("入库完成:", counts)
    log_dir = os.path.join(args.out_dir.strip() or STD_DIR, "logs")
    os.makedirs(log_dir, exist_ok=True)
    log_path = os.path.join(log_dir, f"step1_4_项目标签入库_{month}.txt")
    with open(log_path, "w", encoding="utf-8") as f:
        f.write(f"Step1-4 入库完成 {datetime.datetime.now():%Y-%m-%d %H:%M:%S}\n")
        f.write(f"处理月: {month}\nSTD: {src}\n")
        f.write(f"高备低收={len(hb)} 调价项目={len(pa)} 爆发期={len(bf)}（与现有标签重叠={len(bf_overlap)}）"
                f"高备低收/调价重叠={len(overlap)} 去重写入={len(rows)}\n")
        f.write(f"入库统计: {counts}\n")
    print("日志:", log_path)


if __name__ == "__main__":
    main()
