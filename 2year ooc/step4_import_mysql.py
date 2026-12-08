"""
step4_import_mysql.py — 第三步产出文件导入 MySQL

将 D:\\sandbox\\analysis\\2year ooc\\to database\\2年以上欠费去化.xlsx
（仅含「明细数」sheet，约 47.4 万行 × 53 列）导入 MySQL。

目标库: `ai search database`   (原样含空格，反引号包裹；不存在则自动创建)
目标表: 2yearooc               (已存在则 DROP 后重建)
类型推断: 全量扫描推断每列类型(int->BIGINT, float->DOUBLE, 其余->MEDIUMTEXT)
          对数值列若中途出现非数值，则自动 ALTER 该列为 MEDIUMTEXT 后继续
批量写入: executemany 分块(默认 5000 行/批)

使用前请填写下方 DB 连接信息。
"""

import datetime
import sys

import openpyxl

try:
    import pymysql
except ImportError:
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "pymysql", "-q"])
    import pymysql


# ============================ 连接配置（请填写） ============================
DB = dict(
    host="localhost",       # MySQL 主机
    port=3306,              # 端口
    user="root",            # 用户名
    password="morelove2",  # 密码
    charset="utf8mb4",
)
DATABASE = "ai search database"   # 目标库名（原样含空格）
TABLE = "2yearooc"                # 目标表名
# ==========================================================================

SRC = r"D:\sandbox\analysis\2year ooc\to database\2年以上欠费去化.xlsx"
SHEET = "明细数"
CHUNK = 5000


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
    """全量流式扫描，推断每列类型: 'int' / 'float' / 'text'。"""
    print("[1] 推断列类型(全量扫描)...")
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
            print(f"    已扫描 {rownum} 行")
    wb.close()
    for c in range(ncol):
        if kinds[c] is None:
            kinds[c] = "text"
    print(f"    完成，共 {ncol} 列，{rownum} 行")
    return header, kinds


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


def main():
    if not DB.get("password") and DB.get("user") == "root":
        print("[警告] 密码为空，若 root 无密码可忽略；否则请在 DB 中填写密码。")

    header, kinds = infer_types(SRC, SHEET)
    ncol = len(header)

    used = set()
    col_names = [sanitize_header(h, i, used) for i, h in enumerate(header)]

    def sql_type(k):
        return {"int": "BIGINT", "float": "DOUBLE", "text": "MEDIUMTEXT"}[k]

    col_defs = [f"`{col_names[i]}` {sql_type(kinds[i])}" for i in range(ncol)]
    create_sql = (
        f"CREATE TABLE `{TABLE}` (\n  "
        + ",\n  ".join(col_defs)
        + "\n) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4"
    )
    insert_cols = ", ".join(f"`{n}`" for n in col_names)
    placeholders = ", ".join(["%s"] * ncol)
    insert_sql = f"INSERT INTO `{TABLE}` ({insert_cols}) VALUES ({placeholders})"

    conn = pymysql.connect(host=DB["host"], port=DB["port"], user=DB["user"],
                           password=DB["password"], charset=DB["charset"],
                           connect_timeout=30, read_timeout=7200, write_timeout=7200)
    cur = conn.cursor()
    cur.execute(f"CREATE DATABASE IF NOT EXISTS `{DATABASE}` DEFAULT CHARSET utf8mb4")
    cur.execute(f"USE `{DATABASE}`")
    # 确保大导入不会因超时断开
    cur.execute("SET SESSION wait_timeout = 7200")
    cur.execute("SET SESSION interactive_timeout = 7200")
    cur.execute("SET SESSION net_read_timeout = 7200")
    cur.execute("SET SESSION net_write_timeout = 7200")
    print(f"[2] 已就绪：库 `{DATABASE}`，准备建表 `{TABLE}` (超时已设为 7200s)")

    cur.execute(f"DROP TABLE IF EXISTS `{TABLE}`")
    cur.execute(create_sql)
    conn.commit()
    print(f"[3] 已 DROP 并重建表 `{TABLE}`（{ncol} 列）")

    wb = openpyxl.load_workbook(SRC, read_only=True, data_only=True)
    ws = wb[SHEET]
    it = ws.iter_rows(values_only=True)
    next(it)  # 跳过表头

    total = 0
    batch = []
    for row in it:
        batch.append([(row[c] if c < len(row) else None) for c in range(ncol)])
        if len(batch) >= CHUNK:
            batch, conversions = coerce_batch(batch, kinds)
            if conversions:
                for c in conversions:
                    print(f"    [自适应] 列 `{col_names[c]}` 出现非数值，转为 MEDIUMTEXT")
                    cur.execute(f"ALTER TABLE `{TABLE}` MODIFY `{col_names[c]}` MEDIUMTEXT")
                    kinds[c] = "text"
                conn.commit()
            cur.executemany(insert_sql, batch)
            conn.commit()
            total += len(batch)
            batch = []
            if total % 50000 == 0:
                print(f"    已导入 {total} 行")

    if batch:
        batch, conversions = coerce_batch(batch, kinds)
        if conversions:
            for c in conversions:
                print(f"    [自适应] 列 `{col_names[c]}` 出现非数值，转为 MEDIUMTEXT")
                cur.execute(f"ALTER TABLE `{TABLE}` MODIFY `{col_names[c]}` MEDIUMTEXT")
                kinds[c] = "text"
            conn.commit()
        cur.executemany(insert_sql, batch)
        conn.commit()
        total += len(batch)

    wb.close()
    cur.execute(f"SELECT COUNT(*) FROM `{TABLE}`")
    cnt = cur.fetchone()[0]
    print(f"[4] 完成：共写入 {total} 行，表中现 {cnt} 行")
    cur.close()
    conn.close()


if __name__ == "__main__":
    main()
