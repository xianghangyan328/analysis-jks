# -*- coding: utf-8 -*-
r"""
法人过滤脚本 (Step 3.9)
========================

前置: Step 3 / 3.5 / 3.7 已生成 output 目录下的结果文件。

输入:
  - 待处理文件清单: D:\sandbox\analysis\profit\translation\过滤文件.txt  (以 | 分割)
  - 法人关键字清单: D:\sandbox\analysis\profit\translation\过滤法人.txt  (以 | 分割)

处理规则:
  - 每张表处理其"默认 sheet"(第一个 sheet)；
    纯净表(多于 1 个 sheet)则逐个 sheet 检查处理。
  - 扫描前 15 行寻找法人列表头("法人公司" 或 "法人名称")所在行；
    没有该表头的 sheet 直接跳过。
  - 表头行以下的每一行: 若该列单元格包含任一关键字 -> 删除整行。
  - 单元格为空的行保留。

输出: 直接写回 D:\sandbox\analysis\profit\translation\output\ 下的同名文件
日志: D:\sandbox\analysis\profit\translation\logs\法人过滤处理.txt

用法:
  python filter_legal_entity.py            # 正式执行
  python filter_legal_entity.py --dry-run  # 只统计不写文件
"""

import os
import sys
import openpyxl
from datetime import datetime

TRANSLATION_DIR = r"D:\sandbox\analysis\profit\translation"
OUTPUT_DIR = os.path.join(TRANSLATION_DIR, "output")
LOG_DIR = os.path.join(TRANSLATION_DIR, "logs")

FILE_LIST_TXT = os.path.join(TRANSLATION_DIR, "过滤文件.txt")
KEYWORD_TXT = os.path.join(TRANSLATION_DIR, "过滤法人.txt")
LOG_FILE = os.path.join(LOG_DIR, "法人过滤处理.txt")

# 法人列表头可能的名称（按顺序优先匹配）
HEADER_NAMES = ["法人公司", "法人名称"]
HEADER_NAME = HEADER_NAMES[0]
MAX_SCAN_ROWS = 15

# 纯表文件（含多个 sheet，需逐 sheet 检查）；留空则按 sheet 数量自动判定
PURE_TABLE_FILES = ["今年纯净表.xlsx", "去年纯净表.xlsx"]


def read_separated_txt(filepath, sep="|"):
    """读取以 | 分割的文本，返回去空白后的非空项列表"""
    if not os.path.exists(filepath):
        print("  [ERROR] 清单文件不存在: " + filepath)
        return []
    with open(filepath, "r", encoding="utf-8") as f:
        raw = f.read()
    items = [x.strip() for x in raw.replace("\r", "\n").replace("|", "\n").split("\n")]
    return [x for x in items if x]


def match_header_name(value):
    """表头单元格值是否命中法人列表头名，返回命中的名称或 None"""
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None
    for name in HEADER_NAMES:
        if text == name:
            return name
    # 兼容表头带前后缀的情况（如 "XX法人公司名称"）
    for name in HEADER_NAMES:
        if name in text:
            return text
    return None


def find_header_row(ws, max_scan_rows=MAX_SCAN_ROWS):
    """在前 max_scan_rows 行中寻找法人列表头所在行，返回 (行号, 表头名) 或 (None, None)"""
    max_scan_rows = min(max_scan_rows, ws.max_row)
    for r in range(1, max_scan_rows + 1):
        for c in range(1, ws.max_column + 1):
            matched = match_header_name(ws.cell(row=r, column=c).value)
            if matched:
                return r, matched
    return None, None


def filter_sheet(ws, keywords, log_lines, dry_run=False):
    """处理单个 sheet: 返回删除行数"""
    header_row, header_label = find_header_row(ws)
    if header_row is None:
        msg = "    [跳过] 未找到法人列表头 (%s)" % " / ".join(HEADER_NAMES)
        log_lines.append(msg)
        print(msg)
        return 0

    legal_col = None
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=header_row, column=c).value
        if v is not None and str(v).strip() == header_label:
            legal_col = c
            break
    if legal_col is None:
        log_lines.append("    [跳过] 未定位到'%s'列" % header_label)
        return 0

    log_lines.append("    表头行: Row %d, 法人列'%s': 第 %d 列" % (header_row, header_label, legal_col))
    print("    表头行: Row %d, 法人列'%s': 第 %d 列" % (header_row, header_label, legal_col))

    # 收集待删除行
    hit_rows = []
    hit_detail = []
    for r in range(header_row + 1, ws.max_row + 1):
        v = ws.cell(row=r, column=legal_col).value
        if v is None:
            continue
        text = str(v).strip()
        if not text:
            continue
        for kw in keywords:
            if kw in text:
                hit_rows.append(r)
                hit_detail.append("      Row %-6d %s" % (r, text))
                break

    if not hit_rows:
        log_lines.append("    [结果] 无匹配行，未删除")
        print("    [结果] 无匹配行，未删除")
        return 0

    log_lines.append("    [命中明细] 共 %d 行:" % len(hit_rows))
    log_lines.extend(hit_detail)

    if dry_run:
        log_lines.append("    [DRY-RUN] 未执行删除")
        print("    [DRY-RUN] 命中 %d 行，未写文件" % len(hit_rows))
        return len(hit_rows)

    # 从下往上删除，避免行号位移
    for r in sorted(hit_rows, reverse=True):
        ws.delete_rows(r, 1)

    log_lines.append("    [结果] 已删除 %d 行 (原 %d 行 -> 现 %d 行)"
                     % (len(hit_rows), ws.max_row + len(hit_rows), ws.max_row))
    print("    [结果] 已删除 %d 行" % len(hit_rows))
    return len(hit_rows)


def main():
    dry_run = "--dry-run" in sys.argv

    print("=" * 70)
    print("法人过滤处理 (Step 3.9)" + ("  [DRY-RUN 模式]" if dry_run else ""))
    print("=" * 70)
    start_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print("开始时间: " + start_time)

    log_lines = []
    log_lines.append("=" * 80)
    log_lines.append("操作: Step 3.9 法人过滤")
    log_lines.append("开始时间: " + start_time + ("  [DRY-RUN]" if dry_run else ""))
    log_lines.append("=" * 80)
    log_lines.append("")

    files = read_separated_txt(FILE_LIST_TXT)
    keywords = read_separated_txt(KEYWORD_TXT)

    if not files:
        print("[ERROR] 过滤文件清单为空，终止")
        return
    if not keywords:
        print("[ERROR] 法人关键字清单为空，终止")
        return

    log_lines.append("待处理文件清单 (%d):" % len(files))
    for f in files:
        log_lines.append("  - " + f)
    log_lines.append("法人关键字 (%d): %s" % (len(keywords), " / ".join(keywords)))
    log_lines.append("")
    print("待处理文件: %d 个" % len(files))
    print("法人关键字: " + " / ".join(keywords))
    print("")

    total_deleted = 0
    processed_files = 0
    skipped_files = []

    for fname in files:
        fpath = os.path.join(OUTPUT_DIR, fname)
        print("--- %s ---" % fname)
        log_lines.append("-" * 80)
        log_lines.append("[文件] " + fpath)

        if not os.path.exists(fpath):
            msg = "  [WARN] 文件不存在，跳过"
            print(msg)
            log_lines.append(msg)
            skipped_files.append(fname + " (文件不存在)")
            continue

        try:
            wb = openpyxl.load_workbook(fpath, data_only=False)
        except Exception as e:
            msg = "  [ERROR] 打开失败: " + str(e)
            print(msg)
            log_lines.append(msg)
            skipped_files.append(fname + " (打开失败)")
            continue

        # 纯净表（多 sheet / 名单内）逐 sheet 处理，其余只处理默认第一个 sheet
        if fname in PURE_TABLE_FILES or len(wb.sheetnames) > 1:
            target_sheets = wb.sheetnames
        else:
            target_sheets = wb.sheetnames[:1]

        log_lines.append("  [目标 sheet] " + " / ".join(target_sheets))
        file_deleted = 0
        for sheet_name in target_sheets:
            ws = wb[sheet_name]
            print("  [sheet] " + sheet_name)
            log_lines.append("  [sheet] " + sheet_name)
            file_deleted += filter_sheet(ws, keywords, log_lines, dry_run)

        if file_deleted > 0 and not dry_run:
            try:
                wb.save(fpath)
                print("  [OK] 已保存: " + fpath)
                log_lines.append("  [保存] " + fpath)
            except Exception as e:
                msg = "  [ERROR] 保存失败: " + str(e)
                print(msg)
                log_lines.append(msg)
                skipped_files.append(fname + " (保存失败)")
        else:
            log_lines.append("  [保存] 无变更，未写文件")
            print("  [跳过保存] 无删除行")

        wb.close()
        total_deleted += file_deleted
        processed_files += 1
        log_lines.append("  [小计] %s 删除 %d 行" % (fname, file_deleted))
        print("")

    log_lines.append("=" * 80)
    log_lines.append("[汇总] 处理文件 %d 个, 删除行合计 %d 行" % (processed_files, total_deleted))
    if skipped_files:
        log_lines.append("[跳过/异常] " + "; ".join(skipped_files))
    log_lines.append("结束时间: " + datetime.now().strftime("%Y-%m-%d %H:%M:%S"))

    os.makedirs(LOG_DIR, exist_ok=True)
    with open(LOG_FILE, "w", encoding="utf-8") as f:
        f.write("\n".join(log_lines))

    print("=" * 70)
    print("处理文件: %d 个, 删除行合计: %d 行" % (processed_files, total_deleted))
    print("日志: " + LOG_FILE)
    print("=== 完成 ===")


if __name__ == "__main__":
    main()
