# -*- coding: utf-8 -*-
r"""
重塑 第2步-1：纯净表拆解（sheet 级拆分 + 整表值化）
====================================================
依据标准: D:\rebuild profit\rules\monthly sample\纯净表标准.md (v1.1)
输入: datasource\今年纯净表.xlsx / 去年纯净表.xlsx
输出: std\pure_split\{今年|去年}{权责收支明细|半收付收支明细}.xlsx （4 个值化后的独立底表文件）

规则:
  - 每个纯净表只拆「权责收支明细表」「半收付收支明细表」两个 sheet（用户 2026-11-25 确定）
  - 拆解时整表值化（通用规则第6条）：公式→缓存值，简单引用自动解析，
    无缓存的复杂公式计异常 [公式无缓存]（记入异常清单，阻断后续步骤）
"""
import os
import re
import sys
import io
import datetime

import openpyxl
from openpyxl.utils import column_index_from_string

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

DATASOURCE_DIR = r"D:\sandbox\analysis\profit\translation\datasource"
SPLIT_DIR = r"D:\sandbox\analysis\profit\std\pure_split"
LOG_DIR = r"D:\sandbox\analysis\profit\std\logs"

SPLIT_TASKS = [
    ("今年纯净表.xlsx", "权责收支明细表", "今年权责收支明细.xlsx"),
    ("去年纯净表.xlsx", "权责收支明细表", "去年权责收支明细.xlsx"),
    ("今年纯净表.xlsx", "半收付收支明细表", "今年半收付收支明细.xlsx"),
    ("去年纯净表.xlsx", "半收付收支明细表", "去年半收付收支明细.xlsx"),
]

REF_RE = re.compile(r"^=([A-Z]{1,3})(\d+)$")


def resolve_month():
    """月份参数: 命令行第1个参数 YYYYMM（仅用于选择数据源文件夹）；缺省=上一自然月"""
    import datetime as _dt
    if len(sys.argv) > 1 and sys.argv[1].strip():
        m = sys.argv[1].strip()
        if not re.match(r"^\d{6}$", m):
            print(f"[ERROR] 月份参数格式应为 YYYYMM，收到: {m}")
            sys.exit(1)
        return m
    today = _dt.date.today()
    y, m = (today.year - 1, 12) if today.month == 1 else (today.year, today.month - 1)
    return f"{y}{m:02d}"


def pick_src(filename, month):
    """数据源定位（2026-11-26 用户确定：datasource 下文件夹按 YYYYMM 组织）：
    优先 datasource\\{month}\\{filename}，不存在回退 datasource\\{filename}（兼容旧放法）。"""
    p = os.path.join(DATASOURCE_DIR, month, filename)
    return p if os.path.exists(p) else os.path.join(DATASOURCE_DIR, filename)


def valueize_copy(ws_f, ws_v, label, anomalies):
    """整表值化：返回二维数组（缓存值优先 → 简单引用解析 → 复杂公式无缓存记异常置空）
    逐 500 行打印进度（同行刷新），大表不再像卡死（2026-11-26 用户反馈看不到拆解进度）"""
    grid = []
    stats = {"formula": 0, "no_cache": 0}
    total = ws_v.max_row
    for r in range(1, total + 1):
        if r % 50 == 0 or r == total:
            print(f"    [值化中] {r}/{total} 行", flush=True)
        row = []
        for c in range(1, ws_v.max_column + 1):
            v = ws_v.cell(row=r, column=c).value
            if v is None:
                raw = ws_f.cell(row=r, column=c).value
                if isinstance(raw, str) and raw.startswith("="):
                    stats["formula"] += 1
                    m = REF_RE.match(raw.strip())
                    if m:
                        ref = ws_v.cell(row=int(m.group(2)),
                                        column=column_index_from_string(m.group(1))).value
                        v = ref
                    if v is None:
                        stats["no_cache"] += 1
                        anomalies.append(f"[公式无缓存] {label} 第{r}行第{c}列 公式{raw!r} 无缓存值且无法解析，置空")
            row.append(v)
        grid.append(row)
    print(flush=True)  # 结束同行刷新，换行
    return grid, stats


def write_values(grid, out_path, sheet_name):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name  # 保留原 sheet 名，供 step2_2 按名定位
    for row in grid:
        ws.append(row)
    wb.save(out_path)
    wb.close()


def main():
    print("=" * 70)
    print("第2步-1 纯净表拆解（sheet 级拆分 + 整表值化）")
    print(f"时间: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}")
    month = resolve_month()
    print(f"[数据月份] {month}（数据源优先取 datasource\\{month}\\）")
    anomalies = []
    os.makedirs(SPLIT_DIR, exist_ok=True)

    for src_name, sheet_name, out_name in SPLIT_TASKS:
        src_path = pick_src(src_name, month)
        label = f"{src_name}/{sheet_name}"
        print(f"\n--- {label} ---")
        print(f"    [读取中] {src_path}（大文件加载需数秒~数十秒）", flush=True)
        if not os.path.exists(src_path):
            anomalies.append(f"[文件缺失] {src_path}")
            continue
        wb_f = openpyxl.load_workbook(src_path, data_only=False)
        if sheet_name not in wb_f.sheetnames:
            anomalies.append(f"[sheet缺失] {label}（纯净表标准要求两个明细 sheet 必须存在）")
            wb_f.close()
            continue
        wb_v = openpyxl.load_workbook(src_path, data_only=True)
        grid, stats = valueize_copy(wb_f[sheet_name], wb_v[sheet_name], label, anomalies)
        out_path = os.path.join(SPLIT_DIR, out_name)
        write_values(grid, out_path, sheet_name)
        print(f"  值化: 公式 {stats['formula']} 个（简单引用已解析）, 无缓存异常 {stats['no_cache']} 个")
        print(f"  [输出] {out_path}  {len(grid)}行 × {len(grid[0]) if grid else 0}列")
        wb_f.close()
        wb_v.close()

    print("\n" + "-" * 70)
    os.makedirs(LOG_DIR, exist_ok=True)
    log_path = os.path.join(LOG_DIR, "纯净表拆解_异常清单.txt")
    with open(log_path, "w", encoding="utf-8") as f:
        f.write(f"纯净表拆解异常清单  {datetime.datetime.now():%Y-%m-%d %H:%M:%S}\n")
        f.write(f"异常总数: {len(anomalies)}\n" + "=" * 70 + "\n")
        f.write("\n".join(anomalies) if anomalies else "（无异常）")
    for a in anomalies[:30]:
        print(a)
    if len(anomalies) > 30:
        print(f"... 其余 {len(anomalies) - 30} 条见 {log_path}")
    print(f"[异常清单] 共{len(anomalies)}条 -> {log_path}")
    print(f"[结论] {'✅ 拆解完成、异常清零，可进入 step2_2 标准化' if not anomalies else '⛔ 异常未清零，禁止进入 step2_2，请人工处理后重跑'}")
    return 0 if not anomalies else 2


if __name__ == "__main__":
    sys.exit(main())
