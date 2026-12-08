# -*- coding: utf-8 -*-
"""
Step13: 直接读 MySQL 库 `ai search database`，
对两张结果表各 3 列（共 6 列）求数据总和，输出带表头的 xlsx。

  表 A (step6 结果): 2yearooc —— 截止本月口径三列
        「截止{yy}年{月}月底全量欠费金额 / 冻结金额 / 开发商欠费」
  表 B (step10 结果): 2yearooc_tbfx —— 同比口径三列
        「{前缀}-{yy}年{月}月底看{起点年%100}年及以前欠费」

列名按当前北京时间动态解析，与 step6 / step10 完全一致的口径。
输出: D:\\sandbox\\analysis\\2year ooc\\data\\step13_列合计.xlsx
（只读聚合查询，不改动数据库。）
"""
import os
import sys
import calendar

import config as cfg

try:
    import pymysql
except ImportError:
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "pymysql", "-q"])
    import pymysql

try:
    from openpyxl import Workbook
except ImportError:
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl", "-q"])
    from openpyxl import Workbook

# ---- 连接配置（与 step6 / step10 一致）----
DB = dict(
    host="localhost",
    port=3306,
    user="root",
    password="morelove2",
    charset="utf8mb4",
)
DATABASE = "ai search database"

TBL_A = "2yearooc"          # step6 结果表
TBL_B = "2yearooc_tbfx"     # step10 结果表

OUT = os.path.join(cfg.DATA_SUBDIR, "step13_列合计.xlsx")


# ============================ 列名解析 ============================
def get_columns(cur, table):
    cur.execute(
        "SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS "
        "WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s ORDER BY ORDINAL_POSITION",
        (DATABASE, table),
    )
    return [r[0] for r in cur.fetchall()]


def month_tokens(year, month):
    last_day = calendar.monthrange(year, month)[1]
    return [
        f"{month}月底",
        f"{month}{last_day}",
        f"{month}{last_day:02d}",
        f"{month:02d}{last_day:02d}",
        f"{month}月",
    ]


def resolve_a(target_cols):
    """表 A 三列（截止本月口径）：截止{yy}年{tk}{suffix}"""
    now = cfg.beijing_now()
    if now.month == 1:
        rep_year, rep_month = now.year - 1, 12
    else:
        rep_year, rep_month = now.year, now.month - 1
    yy = rep_year % 100
    colset = set(target_cols)
    tokens = month_tokens(rep_year, rep_month)
    out = []
    for suffix in ("全量欠费金额", "冻结金额", "开发商欠费"):
        found = None
        for tk in tokens:
            cand = f"截止{yy}年{tk}{suffix}"
            if cand in colset:
                found = cand
                break
        if not found:
            raise RuntimeError(
                f"[{TBL_A}] 未找到「{suffix}」对应列；已尝试: "
                + "、".join(f"截止{yy}年{tk}{suffix}" for tk in tokens)
            )
        out.append(found)
    return out, yy, rep_month


def resolve_b(target_cols):
    """表 B 三列（同比口径）：{prefix}-{tgt_yy}年{tgt_month}月底看{start_disp}年及以前欠费"""
    now = cfg.beijing_now()
    current_year = now.year
    reference_year = current_year - 1          # 参考年 = 当前年 − 1
    start_year = reference_year - 2             # 起点年 = 参考年 − 2
    locate_month = 12 if now.month == 1 else now.month - 1
    tgt_yy = reference_year % 100
    tgt_month = locate_month
    start_disp = start_year % 100
    colset = set(target_cols)
    out = []
    for prefix in ("欠费合计", "冻结欠费", "开发商欠费"):
        cand = f"{prefix}-{tgt_yy}年{tgt_month}月底看{start_disp}年及以前欠费"
        if cand not in colset:
            raise RuntimeError(f"[{TBL_B}] 未找到目标列: {cand}")
        out.append(cand)
    return out, tgt_yy, tgt_month, start_disp


def sum_col(cur, table, col):
    cur.execute(f"SELECT COALESCE(SUM(`{col}`+0), 0) FROM `{table}`")
    return float(cur.fetchone()[0])


def main():
    conn = pymysql.connect(
        host=DB["host"], port=DB["port"], user=DB["user"],
        password=DB["password"], charset=DB["charset"],
        database=DATABASE, connect_timeout=30,
        read_timeout=7200, write_timeout=7200,
    )
    cur = conn.cursor()
    try:
        cols_a, yy_a, m_a = resolve_a(get_columns(cur, TBL_A))
        cols_b, yy_b, m_b, sd_b = resolve_b(get_columns(cur, TBL_B))

        rows = []
        labels_a = ["全量欠费", "冻结", "开发商欠费"]
        for col, lab in zip(cols_a, labels_a):
            s = sum_col(cur, TBL_A, col)
            rows.append((TBL_A, f"截止本月口径(step6·{yy_a}年{m_a}月)", col, s))
        labels_b = ["全量欠费", "冻结", "开发商欠费"]
        for col, lab in zip(cols_b, labels_b):
            s = sum_col(cur, TBL_B, col)
            rows.append((TBL_B, f"同比口径(step10·{yy_b}年{m_b}月看{sd_b}年及以前)", col, s))

        # ---- 输出带表头的 xlsx ----
        wb = Workbook()
        ws = wb.active
        ws.title = "列合计"
        header = ["序号", "数据库表", "口径说明", "列名", "数据总和(元)", "数据总和(万元)"]
        ws.append(header)
        for i, (table, caliber, col, s) in enumerate(rows, 1):
            ws.append([i, table, caliber, col, round(s, 2), round(s / 10000.0, 4)])

        os.makedirs(cfg.DATA_SUBDIR, exist_ok=True)
        wb.save(OUT)

        print("=" * 70)
        print("Step13: 6 列数据总和（直接读 MySQL）")
        print("=" * 70)
        for i, (table, caliber, col, s) in enumerate(rows, 1):
            print(f"  {i}. [{table}] {col}")
            print(f"     合计 = {s:,.2f} 元  ({s/10000.0:,.4f} 万元)")
        print(f"\n输出文件: {OUT}")
    finally:
        cur.close()
        conn.close()


if __name__ == "__main__":
    main()
