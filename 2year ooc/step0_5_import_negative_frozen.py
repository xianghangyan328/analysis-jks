r"""
step0_5_import_negative_frozen.py — Step 0.5：把 Step0 拆解出的两张表导入 MySQL

源（Step0 产物，位于 <DATA_DIR> 根目录）:
    负数冻结金额-取数.xlsx       sheet「取数」      → MySQL 表 negfrozen
    负数冻结金额-同比取数.xlsx   sheet「同比取数」  → MySQL 表 negfrozen_tbfx

导入方式（与 step4/5/8/9 完全一致）:
    目标库: `ai search database`   (原样含空格，反引号包裹；不存在则自动创建)
    目标表: 已存在则 DROP 后重建
    类型推断: 全量扫描推断每列类型(int->BIGINT, float->DOUBLE, 其余->MEDIUMTEXT)
              对数值列若中途出现非数值，自动 ALTER 该列为 MEDIUMTEXT 后继续
    批量写入: executemany 分块(5000 行/批)

"数据一定要导入全"的三重保障:
    ① 写入循环内同步统计源文件的实际数据行数（含全空行），不做任何跳过，
       每一行原样 INSERT（含末尾全 NULL 行，与 step4 行为一致）。
    ② 导入后 SELECT COUNT(*) 与源行数逐一比对，不一致即判定失败（退出码 1）。
    ③ 单独统计并打印"全空行"数量，便于人工确认是真实空行还是 Excel 尾部虚高。
       若空行占比过高，脚本会给出警告但不擅自丢弃数据。

使用:
    python step0_5_import_negative_frozen.py
"""

import datetime
import os
import sys

import openpyxl

try:
    import pymysql
except ImportError:
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "pymysql", "-q"])
    import pymysql

import config as cfg


# ============================ 连接配置（与 step4/5/8/9 一致） ============================
DB = dict(
    host="localhost",
    port=3306,
    user="root",
    password="morelove2",
    charset="utf8mb4",
)
DATABASE = "ai search database"   # 目标库名（原样含空格）
# =======================================================================================

# (源文件, sheet 名, 目标表名)
TASKS = [
    (r"负数冻结金额-取数.xlsx", "取数", "negfrozen"),
    (r"负数冻结金额-同比取数.xlsx", "同比取数", "negfrozen_tbfx"),
]

CHUNK = 5000          # 每批写入行数
PROGRESS_STEP = 50000  # 进度打印间隔（行）


def src_path(filename):
    """源文件位于 <DATA_DIR> 根目录（Step0 的输出位置）。"""
    return os.path.join(cfg.DATA_DIR, filename)


def sanitize_header(raw, idx, used):
    """生成合法的 MySQL 列名（截断到 ≤60 字节，保证唯一）。"""
    if raw is None:
        name = f"col_{idx}"
    else:
        name = str(raw).strip()
        if name == "":
            name = f"col_{idx}"
    while len(name.encode("utf8")) > 60:
        name = name[:-1]
    base = name
    cand = name
    n = 1
    while cand.lower() in used:
        cand = f"{base}_{n}"
        n += 1
    used.add(cand.lower())
    return cand


def infer_types(path, sheet):
    """全量流式扫描，推断每列类型: 'int' / 'float' / 'text'。

    返回 (header, kinds, rows)。rows 为扫描到的数据行数（不含表头）。
    """
    print("  [1/5] 推断列类型(全量扫描)...", flush=True)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet]
    it = ws.iter_rows(values_only=True)
    header = list(next(it))
    ncol = len(header)
    kinds = [None] * ncol
    rownum = 0
    for row in it:
        rownum += 1
        for c in range(ncol):
            v = row[c] if c < len(row) else None
            if v is None or kinds[c] == "text":
                continue
            if isinstance(v, bool):
                kinds[c] = "text"
                continue
            if isinstance(v, int):
                if kinds[c] is None:
                    kinds[c] = "int"
            elif isinstance(v, float):
                kinds[c] = "float"
            else:
                kinds[c] = "text"
        if rownum % 100000 == 0:
            print(f"        已扫描 {rownum:,} 行", flush=True)
    wb.close()
    for c in range(ncol):
        if kinds[c] is None:
            kinds[c] = "text"
    print(f"        完成：{ncol} 列，{rownum:,} 行", flush=True)
    return header, kinds, rownum


def is_blank_row(row):
    """判断是否为全空行（None / 空字符串 / 纯空白字符串）。"""
    for v in row:
        if v is None:
            continue
        if isinstance(v, str) and v.strip() == "":
            continue
        return False
    return True


def coerce_batch(batch, col_kinds):
    """对一批数据做类型适配，返回 (新批次, 需转 TEXT 的列索引列表)。"""
    conversions = []
    new_batch = []
    for row in batch:
        new_row = list(row)
        for c, v in enumerate(row):
            k = col_kinds[c]
            if k in ("int", "float"):
                if v is None:
                    continue
                if isinstance(v, bool):
                    new_row[c] = int(v)
                    continue
                if isinstance(v, (int, float)):
                    continue
                try:
                    new_row[c] = float(v)
                except (ValueError, TypeError):
                    if c not in conversions:
                        conversions.append(c)
                    new_row[c] = v
            else:
                if isinstance(v, (datetime.datetime, datetime.date, datetime.time)):
                    new_row[c] = str(v)
                elif isinstance(v, bool):
                    new_row[c] = int(v)
                elif not isinstance(v, (str, int, float, type(None))):
                    new_row[c] = str(v)
        new_batch.append(new_row)
    return new_batch, conversions


def sql_type(k):
    return {"int": "BIGINT", "float": "DOUBLE", "text": "MEDIUMTEXT"}[k]


def flush_batch(cur, conn, batch, kinds, col_names, insert_sql, table):
    """写入一批数据；如遇非数值列则自适应转 MEDIUMTEXT。返回实际写入行数。"""
    batch, conversions = coerce_batch(batch, kinds)
    if conversions:
        for c in conversions:
            print(f"        [自适应] 列 `{col_names[c]}` 出现非数值，转为 MEDIUMTEXT", flush=True)
            cur.execute(f"ALTER TABLE `{table}` MODIFY `{col_names[c]}` MEDIUMTEXT")
            kinds[c] = "text"
        conn.commit()
    cur.executemany(insert_sql, batch)
    conn.commit()
    return len(batch)


def import_one(conn, cur, path, sheet, table):
    """导入单个文件。返回 (成功: bool, 源行数, 表行数, 空行数)。"""
    print("=" * 70)
    print(f"导入 {path}  sheet「{sheet}」 → 表 `{table}`")
    print("=" * 70)

    header, kinds, _ = infer_types(path, sheet)
    ncol = len(header)

    used = set()
    col_names = [sanitize_header(h, i, used) for i, h in enumerate(header)]
    print(f"  [2/5] 列名({ncol}): {col_names}", flush=True)

    col_defs = [f"`{col_names[i]}` {sql_type(kinds[i])}" for i in range(ncol)]
    create_sql = (
        f"CREATE TABLE `{table}` (\n  "
        + ",\n  ".join(col_defs)
        + "\n) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4"
    )
    insert_cols = ", ".join(f"`{n}`" for n in col_names)
    placeholders = ", ".join(["%s"] * ncol)
    insert_sql = f"INSERT INTO `{table}` ({insert_cols}) VALUES ({placeholders})"

    cur.execute(f"USE `{DATABASE}`")
    cur.execute(f"DROP TABLE IF EXISTS `{table}`")
    cur.execute(create_sql)
    conn.commit()
    print(f"  [3/5] 已 DROP 并重建表 `{table}`（{ncol} 列）", flush=True)

    # ---------- 逐行读入 + 写入（不做任何跳过，保证导入全） ----------
    print("  [4/5] 逐行写入中...", flush=True)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet]
    it = ws.iter_rows(values_only=True)
    next(it)  # 跳过表头

    total = 0        # 已写入 MySQL 的行数
    src_rows = 0     # 源文件数据行数（不含表头）
    blank_rows = 0   # 其中全空行数
    batch = []

    for row in it:
        src_rows += 1
        if is_blank_row(row):
            blank_rows += 1
        batch.append([(row[c] if c < len(row) else None) for c in range(ncol)])
        if len(batch) >= CHUNK:
            total += flush_batch(cur, conn, batch, kinds, col_names, insert_sql, table)
            batch = []
            if total % PROGRESS_STEP < CHUNK:
                print(f"        已导入 {total:,} 行", flush=True)

    if batch:
        total += flush_batch(cur, conn, batch, kinds, col_names, insert_sql, table)

    wb.close()

    # ---------- 完整性校验 ----------
    cur.execute(f"SELECT COUNT(*) FROM `{table}`")
    cnt = cur.fetchone()[0]

    print(f"  [5/5] 源数据行 {src_rows:,} | 已写入 {total:,} | 表中现 {cnt:,} 行"
          f" | 其中全空行 {blank_rows:,}", flush=True)

    ok = True
    if cnt != src_rows:
        print(f"  [ERROR] 行数不一致！源 {src_rows:,} 行，表中 {cnt:,} 行，"
              f"差 {src_rows - cnt:,} 行 —— 数据未导入全", flush=True)
        ok = False
    else:
        print(f"  [OK] 行数校验通过：{cnt:,} 行，与源文件一致", flush=True)

    if src_rows and blank_rows / src_rows > 0.05:
        print(f"  [WARN] 全空行占比 {blank_rows / src_rows * 100:.1f}%，"
              f"请确认 Excel 尾部是否存在大量空行（脚本已原样导入，未丢弃）", flush=True)

    return ok, src_rows, cnt, blank_rows


def run() -> bool:
    """依次导入两张表。全部成功返回 True。"""
    print("#" * 70)
    print("  Step 0.5: 导入 负数冻结金额（取数 / 同比取数）到 MySQL")
    print(f"  库: `{DATABASE}`   表: " + "、".join(f"`{t}`" for _, _, t in TASKS))
    print("#" * 70)

    conn = pymysql.connect(host=DB["host"], port=DB["port"], user=DB["user"],
                           password=DB["password"], charset=DB["charset"],
                           connect_timeout=30, read_timeout=7200, write_timeout=7200)
    cur = conn.cursor()
    cur.execute(f"CREATE DATABASE IF NOT EXISTS `{DATABASE}` DEFAULT CHARSET utf8mb4")
    # 大导入不因超时断开
    cur.execute("SET SESSION wait_timeout = 7200")
    cur.execute("SET SESSION interactive_timeout = 7200")
    cur.execute("SET SESSION net_read_timeout = 7200")
    cur.execute("SET SESSION net_write_timeout = 7200")

    results = []
    try:
        for filename, sheet, table in TASKS:
            path = src_path(filename)
            if not os.path.exists(path):
                print(f"[ERROR] 源文件不存在: {path}（请先执行 Step0 拆解）")
                return False
            ok, src_rows, cnt, blank = import_one(conn, cur, path, sheet, table)
            results.append((table, ok, src_rows, cnt, blank))
            if not ok:
                break
    finally:
        cur.close()
        conn.close()

    print()
    print("=" * 70)
    print("  Step 0.5 汇总")
    print("=" * 70)
    all_ok = len(results) == len(TASKS)
    for table, ok, src_rows, cnt, blank in results:
        flag = "[OK]" if ok else "[FAIL]"
        print(f"  {flag} `{table}`: 源 {src_rows:,} 行 → 表 {cnt:,} 行"
              f"（全空行 {blank:,}）")
    if all_ok and all(r[1] for r in results):
        print("  *** 两张表均已完整导入，行数与源文件一致 ***")
    else:
        print("  [WARN] 存在未通过校验的表，请检查上方日志。")
    return all_ok and all(r[1] for r in results)


if __name__ == "__main__":
    ok = run()
    raise SystemExit(0 if ok else 1)
