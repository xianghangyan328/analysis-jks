"""
transform_ledger.py
立项台账数据转化：将"政企、住宅表"sheet按标准模板格式整理。
- 模板: D:\sandbox\analysis\profit\test\rules\lixiang_rules.xlsx → muban sheet
- 源文件: D:\sandbox\analysis\profit\translation\datasource\立项台账.xlsx → 政企、住宅表 sheet
- 列名映射: 同目录下 ledger_mapping.json（源列名→模板列名）
- 策略: 以模板列为准，按列名精确匹配源数据；若源列名不一致，查 ledger_mapping.json
        模板有源没有的列 → 填空；源有模板没有的列 → 丢弃并警告
"""
import json
import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows

SRC_FILE = r"D:\sandbox\analysis\profit\translation\datasource\立项台账.xlsx"
TPL_FILE = r"D:\sandbox\analysis\profit\test\rules\lixiang_rules.xlsx"
SHEET_NAME = "住宅、政企项目"

# 映射配置文件路径（与脚本同目录）
MAPPING_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ledger_mapping.json")


def load_mapping():
    """从 JSON 文件加载列名映射（源列名 → 模板列名）"""
    with open(MAPPING_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


def run():
    # 1. 加载列名映射
    column_mapping = load_mapping()
    print(f"已加载映射配置: {len(column_mapping)} 条（{MAPPING_FILE}）")

    # 2. 读取模板列名
    tpl = pd.read_excel(TPL_FILE, sheet_name="muban")
    tpl_cols = list(tpl.columns)
    print(f"模板列数: {len(tpl_cols)}")

    # 3. 读取源数据
    src = pd.read_excel(SRC_FILE, sheet_name=SHEET_NAME)
    print(f"源数据: {src.shape[0]}行 x {src.shape[1]}列")

    # 4. 构建反向映射（模板列 → 源列）
    reverse_mapping = {tpl_name: src_name for src_name, tpl_name in column_mapping.items()}
    mapped_sources = set(column_mapping.keys())

    # 5. 先诊断：列出当前源与模板的差异
    tpl_set = set(tpl_cols)
    src_set = set(src.columns)
    unmapped_src = src_set - tpl_set - mapped_sources  # 源有、模板无、也不在映射里
    unmapped_tpl = tpl_set - src_set - set(reverse_mapping.keys())  # 模板有、源无、也不在映射里

    if unmapped_src:
        print(f"\n[WARNING] 源有但未映射到模板的列 ({len(unmapped_src)}列) — 将被丢弃:")
        for c in unmapped_src:
            print(f"  → {repr(c)}")

    if unmapped_tpl:
        print(f"\n[WARNING] 模板有但源没有的列 ({len(unmapped_tpl)}列) — 将填空:")
        for c in unmapped_tpl:
            print(f"  → {repr(c)}")

    # 6. 按模板列名逐列匹配并组装
    dst = pd.DataFrame(index=src.index)
    matched = mapped = empty = 0

    for tpl_col in tpl_cols:
        if tpl_col in src.columns:
            dst[tpl_col] = src[tpl_col]
            matched += 1
        elif tpl_col in reverse_mapping:
            src_col = reverse_mapping[tpl_col]
            if src_col in src.columns:
                dst[tpl_col] = src[src_col]
                mapped += 1
            else:
                dst[tpl_col] = None
                empty += 1
                print(f"  [ERROR] 映射源列 {repr(src_col)} 不存在，{repr(tpl_col)} 填空！请检查 ledger_mapping.json")
        else:
            dst[tpl_col] = None
            empty += 1

    print(f"\n转化结果: {dst.shape[0]}行 x {dst.shape[1]}列")
    print(f"  精确匹配: {matched}列 | 映射匹配: {mapped}列 | 填空: {empty}列")

    # 7. 写回原文件（保留其他sheet）
    wb = load_workbook(SRC_FILE)
    if SHEET_NAME in wb.sheetnames:
        del wb[SHEET_NAME]
    ws = wb.create_sheet(SHEET_NAME)
    for r in dataframe_to_rows(dst, index=False, header=True):
        ws.append(r)
    wb.save(SRC_FILE)
    wb.close()
    print(f"\n已更新 '{SHEET_NAME}' → {SRC_FILE}")
    print("转化完成。")


if __name__ == "__main__":
    run()
