# -*- coding: utf-8 -*-
"""
Step 2.5 — 欠费数据清稿

  从 filter.txt 读取需要清稿的项目名称（| 分隔），
  在 今年欠费明细.xlsx 中按「考核项目」列模糊匹配（子串包含），
  删除匹配的行。

  输入：
    - D:\sandbox\analysis\payment collection\datasource\filter.txt
    - D:\sandbox\analysis\payment collection\datasource\今年欠费明细.xlsx
  输出：
    - 直接覆写 今年欠费明细.xlsx（保留原有格式、合并单元格等）
"""

import os
import re
import openpyxl

# ---------- 路径 ----------
BASE = r"D:\sandbox\analysis\payment collection\datasource"
FILTER_TXT = os.path.join(BASE, "filter.txt")
ARREARS_XLSX = os.path.join(BASE, "今年欠费明细.xlsx")

# 考核项目列索引（0-based，对应 Excel row 3 / pandas header row）
COL_PROJECT_NAME = 3  # Row 2 中列名为 "考核项目"


def load_filter_names(txt_path: str) -> list:
    """读取 filter.txt，返回清洗后的项目名称列表。"""
    names = []
    with open(txt_path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            parts = line.split("|")
            names.extend(p.strip() for p in parts if p.strip())
    return names


def clean_arrears(excel_path: str, filter_names: list):
    """在 Excel 中删除 考核项目 包含 filter_names 中任一关键词的行（模糊匹配）。"""
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active

    # 数据从第 4 行开始（row index 0-1 标题，2 表头，3 起是数据）
    DATA_START = 4  # openpyxl 行号 = 1-based
    col = COL_PROJECT_NAME + 1  # openpyxl 列号 = 1-based

    rows_to_delete = []

    for row_idx in range(DATA_START, ws.max_row + 1):
        cell_val = ws.cell(row=row_idx, column=col).value
        if cell_val is None:
            continue
        name = str(cell_val).strip()
        if any(fn in name for fn in filter_names):
            rows_to_delete.append(row_idx)

    if not rows_to_delete:
        print(f"[Step 2.5] 未找到匹配项目，无需清稿。filter_names={filter_names}")
        wb.close()
        return

    # 从下往上删除，避免行号偏移
    for row_idx in reversed(rows_to_delete):
        name_deleted = str(ws.cell(row=row_idx, column=col).value or "")
        ws.delete_rows(row_idx)
        print(f"[Step 2.5] 已删除行 {row_idx}（考核项目={name_deleted}）")

    wb.save(excel_path)
    wb.close()
    print(f"[Step 2.5] 清稿完成，共删除 {len(rows_to_delete)} 行。filter_names={filter_names}")


def run():
    """供 payment_collection.py 调用。"""
    if not os.path.exists(FILTER_TXT):
        print(f"[Step 2.5] filter.txt 不存在：{FILTER_TXT}，跳过清稿。")
        return

    filter_names = load_filter_names(FILTER_TXT)
    if not filter_names:
        print("[Step 2.5] filter.txt 为空，跳过清稿。")
        return

    print(f"[Step 2.5] 加载待清稿项目：{filter_names}")
    clean_arrears(ARREARS_XLSX, filter_names)


if __name__ == "__main__":
    run()
