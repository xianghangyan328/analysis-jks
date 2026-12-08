# -*- coding: utf-8 -*-
"""校验 Step4/Step3 结果：数据块内部各列是否符合既有计算口径。

对 "今年 1~目标月" 每个数据块检查 5 条规则（口径取自
step3_compute_month.compute_block / step4_zero_small_owner.recalc_derived）：

  ① X月总欠费        = 小业主 + 大业主
  ② X月回款金额      = max(上月总欠费 − 本月总欠费, 0)
  ③ X月大业主回款    = max(上月大业主 − 本月大业主, 0)
  ④ X月小业主回款    = max(上月小业主 − 本月小业主, 0)
  ⑤ X月新增欠费      = 目标月且"本月新增"(新增时间年月 == 目标月) → 本月总欠费
                        本月总欠费为 0                          → 0
                        否则 max(本月总欠费 − 上月总欠费, 0)
    其中【目标月】沿用 Step3 完整规则；历史月块 Step4 只补差值、
    不重判"本月新增"（避免把手工历史值改成整月欠费），与本校验一致。

注意：②③④ 是三条【相互独立】的口径，不存在
      "X月回款金额 = 大业主回款 + 小业主回款" 的恒等式
      （各分项有增有减时不相等），切勿用合计关系去校验。

默认只校验 Step4 影响到的清单项目行；加 --all 则扫描全表。
"""
import datetime
import glob
import os
import sys

from openpyxl import load_workbook

from config import CONFIG_SHEET, DATASOURCE_DIR
from step4_zero_small_owner import load_sold_codes

ONLY_SOLD = "--all" not in sys.argv

# 用法: python verify_result.py ["文件名通配符"] [--all]
#   默认校验最新的 *_fixed_* 文件；补跑后校验最新 *_work_* 文件用:
#   python verify_result.py "*_work_*.xlsx"
_files = [a for a in sys.argv[1:] if not a.startswith("--")]
PATTERN = _files[0] if _files else "*_fixed_*.xlsx"
matches = sorted(glob.glob(os.path.join(DATASOURCE_DIR, PATTERN)))
if not matches:
    raise SystemExit(f"[ERROR] 未匹配到文件: {PATTERN}")
f = matches[-1]
print(f"校验文件: {os.path.basename(f)}")
print(f"校验范围: {'全表数据行' if not ONLY_SOLD else '仅债权出售清单项目行'}\n")

wb = load_workbook(f, data_only=True)
ws = wb[CONFIG_SHEET]
codes = load_sold_codes(os.path.join(DATASOURCE_DIR, "小业主债权出售项目清单.txt"))

DEC = 13                 # 截止2025年12月欠费数据（跨年旧块，作为 1 月的"上月"）
MONTHS = {1: 17, 2: 25, 3: 33, 4: 41, 5: 49, 6: 57, 7: 65, 8: 73}
YEAR, TARGET_MONTH = 2026, 8


def n(v):
    return float(v) if isinstance(v, (int, float)) else 0.0


def norm(v):
    s = str(v).strip() if v is not None else ""
    return s[:-2] if s.endswith(".0") and s[:-2].isdigit() else s


def ym(v):
    return (v.year, v.month) if isinstance(v, datetime.datetime) else None


checked = bad_rows = bad_cells = 0
for r in range(3, ws.max_row + 1):
    seq = ws.cell(row=r, column=1).value
    if not isinstance(seq, (int, float)):
        continue
    if ONLY_SOLD and norm(ws.cell(row=r, column=4).value) not in codes:
        continue
    checked += 1
    add_ym = ym(ws.cell(row=r, column=5).value)
    errs = []
    for m, s in MONTHS.items():
        prev_s = DEC if m == 1 else MONTHS[m - 1]
        xy, dy = n(ws.cell(row=r, column=s + 0).value), n(ws.cell(row=r, column=s + 1).value)
        zq, hk = n(ws.cell(row=r, column=s + 3).value), n(ws.cell(row=r, column=s + 4).value)
        dhk = n(ws.cell(row=r, column=s + 5).value)
        xhk = n(ws.cell(row=r, column=s + 6).value)
        xz = n(ws.cell(row=r, column=s + 7).value)
        pz = n(ws.cell(row=r, column=prev_s + 3).value)
        pdy = n(ws.cell(row=r, column=prev_s + 1).value)
        pxy = n(ws.cell(row=r, column=prev_s + 0).value)

        if abs(zq - (xy + dy)) > 0.01:                                   # ①
            errs.append(f"{m}月 总欠费{zq:,.2f} ≠ 小业主{xy:,.2f}+大业主{dy:,.2f}")
        if abs(hk - max(pz - zq, 0.0)) > 0.01:                           # ②
            errs.append(f"{m}月 回款金额{hk:,.2f} 应为 {max(pz - zq, 0.0):,.2f}"
                        f"（上月总{pz:,.2f}−本月总{zq:,.2f}）")
        if abs(dhk - max(pdy - dy, 0.0)) > 0.01:                         # ③
            errs.append(f"{m}月 大业主回款{dhk:,.2f} 应为 {max(pdy - dy, 0.0):,.2f}")
        if abs(xhk - max(pxy - xy, 0.0)) > 0.01:                         # ④
            errs.append(f"{m}月 小业主回款{xhk:,.2f} 应为 {max(pxy - xy, 0.0):,.2f}")

        # ⑤ 仅【目标月】应用"本月新增"规则；历史月块只做差值（与 Step4 实现一致）
        is_new_target = (m == TARGET_MONTH and add_ym == (YEAR, TARGET_MONTH))
        exp = round(zq, 2) if is_new_target else (0.0 if zq == 0 else max(zq - pz, 0.0))
        if abs(xz - exp) > 0.01:
            errs.append(f"{m}月 新增欠费{xz:,.2f} 应为 {exp:,.2f}")

    if errs:
        bad_rows += 1
        bad_cells += len(errs)
        print(f"✗ 序号{int(seq)} {ws.cell(row=r, column=2).value} "
              f"({norm(ws.cell(row=r, column=4).value)}) 新增时间={add_ym}")
        for e in errs:
            print(f"     {e}")

print(f"\n校验 {checked} 行 × {len(MONTHS)} 个月 → "
      + ("全部通过 ✅" if bad_rows == 0 else f"{bad_rows} 行 / {bad_cells} 处不符合 ❌"))
wb.close()
