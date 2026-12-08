# -*- coding: utf-8 -*-
r"""
重塑 第3步-1：欠费明细系拆解 + 整表值化
==========================================================
依据标准: D:\rebuild profit\rules\monthly sample\欠费明细标准.md (v1.0)
输入: datasource\{今年|去年|前年}欠费明细.xlsx / 去年欠费明细-目标月.xlsx
处理: 固定取第一个 sheet，整表按数值读取（值化，通用规则第6条），
      写入 std\debt_split\ 同名文件（sheet 名保留原名）
输出: std\debt_split\*.xlsx + logs\欠费拆解_异常清单.txt
"""
import os
import re
import sys
import datetime

import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

SRC_DIR = r"D:\sandbox\analysis\profit\translation\datasource"
OUT_DIR = r"D:\sandbox\analysis\profit\std\debt_split"
LOG_DIR = r"D:\sandbox\analysis\profit\std\logs"
FILES = ["今年欠费明细.xlsx", "去年欠费明细.xlsx", "前年欠费明细.xlsx",
         "去年欠费明细-目标月.xlsx"]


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
    p = os.path.join(SRC_DIR, month, filename)
    return p if os.path.exists(p) else os.path.join(SRC_DIR, filename)

anomalies = []


def log(msg):
    print(msg)


class ValueReader:
    """整表值化（通用规则第6条）：缓存值优先 → 简单引用解析 → 复杂公式计异常"""

    def __init__(self, path, sheet_name, label):
        self.wb_f = openpyxl.load_workbook(path, data_only=False)
        self.wb_v = openpyxl.load_workbook(path, data_only=True)
        self.ws_f = self.wb_f[sheet_name]
        self.ws_v = self.wb_v[sheet_name]
        self.label = label
        self.formula_cnt = 0
        self.no_cache_cnt = 0

    def get(self, r, c):
        v = self.ws_v.cell(row=r, column=c).value
        if v is not None:
            return v
        raw = self.ws_f.cell(row=r, column=c).value
        if isinstance(raw, str) and raw.startswith("="):
            self.formula_cnt += 1
            m = re.match(r"^=\$?([A-Z]{1,3})\$?(\d+)$", raw.strip())
            if m:  # 简单引用 =XX{n}
                ref = self.ws_v.cell(row=int(m.group(2)),
                                     column=column_index_from_string(m.group(1))).value
                if ref is not None:
                    return ref
            self.no_cache_cnt += 1
            anomalies.append(
                f"[公式无缓存] {self.label} 第{r}行{get_column_letter(c)}列 "
                f"公式{raw!r} 无缓存值且无法解析，已按空值处理")
            return None
        return raw

    def close(self):
        self.wb_f.close()
        self.wb_v.close()


def split_one(src_file, month):
    """取第一个 sheet，整表值化后整格复制到输出文件"""
    label = src_file
    path = pick_src(src_file, month)
    if not os.path.exists(path):
        anomalies.append(f"[文件缺失] {path}")
        return False
    wb_probe = openpyxl.load_workbook(path, read_only=True)
    sheet = wb_probe.sheetnames[0]
    max_row, max_col = wb_probe[sheet].max_row, wb_probe[sheet].max_column
    wb_probe.close()
    reader = ValueReader(path, sheet, label)
    out_wb = openpyxl.Workbook()
    out_ws = out_wb.active
    out_ws.title = sheet  # sheet 名保留原名
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            v = reader.get(r, c)
            if v is not None:
                out_ws.cell(row=r, column=c, value=v)
    reader.close()
    out_path = os.path.join(OUT_DIR, src_file)
    out_wb.save(out_path)
    out_wb.close()
    log(f"[输出] {out_path}  {max_row}行×{max_col}列  "
        f"公式{reader.formula_cnt}个  无缓存异常{reader.no_cache_cnt}个")
    return True


def main():
    log("=" * 70)
    log("第3步-1 欠费明细系拆解 + 整表值化（依据 欠费明细标准.md v1.0）")
    log(f"时间: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}")
    os.makedirs(OUT_DIR, exist_ok=True)
    month = resolve_month()
    log(f"[数据月份] {month}（数据源优先取 datasource\\{month}\\）")
    ok = True
    for f in FILES:
        ok = split_one(f, month) and ok
    # 去重异常
    anomalies[:] = list(dict.fromkeys(anomalies))
    os.makedirs(LOG_DIR, exist_ok=True)
    log_path = os.path.join(LOG_DIR, "欠费拆解_异常清单.txt")
    with open(log_path, "w", encoding="utf-8") as fh:
        fh.write(f"欠费拆解异常清单  {datetime.datetime.now():%Y-%m-%d %H:%M:%S}\n")
        fh.write(f"异常总数: {len(anomalies)}\n" + "=" * 70 + "\n")
        fh.write("\n".join(anomalies) if anomalies else "（无异常）")
    for a in anomalies[:30]:
        log(a)
    log(f"[异常清单] 共{len(anomalies)}条 -> {log_path}")
    log(f"[结论] {'✅ 拆解完成、异常清零，可进入 step3_2 标准化' if ok and not anomalies else '⛔ 拆解存在异常，请处理后重跑'}")
    return 0 if ok and not anomalies else 2


if __name__ == "__main__":
    sys.exit(main())
