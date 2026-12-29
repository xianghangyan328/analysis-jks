# -*- coding: utf-8 -*-
r"""
每月流水线编排器
================
用法:
  python run_month.py 202608            # 导入 202608（数据源放 datasource\202608\）
  python run_month.py 202608 202609     # 依次导入多个月
  python run_month.py                   # 缺省=上一自然月

每月按固定顺序执行 12 步（全部透传账期参数）:
  台账:   step1_1_ledger_std.py        -> step1_2_import_ledger_mysql.py
          -> step1_3_highbeidi_std.py（高备低收/调价/爆发期三清单，STD 三 Sheet）
          -> step1_4_project_tag_import.py --apply（三个 0/1 标签字段）
          -> step1_5_project_tag_update_baseinfo.py --apply
  纯净表: step2_1_pure_split.py        -> step2_2_pure_std.py         -> step2_3_pure_import_mysql.py
  欠费:   step3_1_debt_split.py        -> step3_2_debt_std.py         -> step3_3_debt_import_mysql.py
  AC表:   step8_1_ac_std.py

规则:
  - 数据源文件夹: datasource\{YYYYMM}\（按标准文件名放当月文件；某文件不在月份文件夹
    时自动回退 datasource\ 根目录，兼容旧放法）
  - 每步异常未清零（exit 2）即中断该月剩余步骤（后续步骤依赖前面产物），继续下一个月
  - 全程不重启 H5 服务（常驻），跑完刷新页面即可见新账期
"""
import os
import re
import sys
import io
import datetime
import subprocess

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

BASE = os.path.dirname(os.path.abspath(__file__))
DATASOURCE_DIR = r"D:\sandbox\analysis\profit\translation\datasource"

STEPS = [
    ("step1_1_ledger_std.py",         "台账标准化", []),
    ("step1_2_import_ledger_mysql.py", "台账入库", []),
    ("step1_3_highbeidi_std.py",      "高备低收/调价清单标准化", []),
    ("step1_4_project_tag_import.py", "项目标签入库", ["--apply"]),
    ("step1_5_project_tag_update_baseinfo.py", "台账最终标签更新", ["--apply"]),
    ("step2_1_pure_split.py",         "纯净表拆解", []),
    ("step2_2_pure_std.py",           "纯净表标准化", []),
    ("step2_3_pure_import_mysql.py",  "纯净表入库", []),
    ("step3_1_debt_split.py",         "欠费拆解", []),
    ("step3_2_debt_std.py",           "欠费标准化", []),
    ("step3_3_debt_import_mysql.py",  "欠费入库", []),
    ("step8_1_ac_std.py",             "AC表一条龙", []),
]


def resolve_months():
    """账期列表: 命令行参数（可多个 YYYYMM）；缺省=上一自然月"""
    args = [a.strip() for a in sys.argv[1:] if a.strip()]
    for a in args:
        if not re.match(r"^\d{6}$", a):
            sys.exit(f"[ERROR] 账期格式应为 YYYYMM: {a}")
    if args:
        return args
    today = datetime.date.today()
    y, m = (today.year - 1, 12) if today.month == 1 else (today.year, today.month - 1)
    return [f"{y}{m:02d}"]


def check_sources(month):
    """检查该月数据源文件夹与关键文件，打印定位情况（文件可在月份文件夹或根目录）"""
    mdir = os.path.join(DATASOURCE_DIR, month)
    key = ["立项台账.xlsx", "高备低收项目清单.xlsx", "爆发期项目清单.xlsx", "今年纯净表.xlsx", "今年欠费明细.xlsx", "AC表.xlsx"]
    found = []
    for f in key:
        in_m = os.path.exists(os.path.join(mdir, f))
        in_root = os.path.exists(os.path.join(DATASOURCE_DIR, f))
        found.append(f"{f}: {'月份文件夹' if in_m else ('根目录' if in_root else '缺失!')}")
    print(f"[数据源] {'存在' if os.path.isdir(mdir) else '不存在'}: {mdir}")
    for f in found:
        print(f"         {f}")


def run_month(month):
    """执行一个月的 12 步流水线，返回全部成功与否"""
    print("\n" + "=" * 70)
    print(f"账期 {month}  开始: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}")
    print("=" * 70)
    check_sources(month)
    # 子进程输出不缓冲（2026-11-26 用户反馈看不到拆解进度）：PYTHONUNBUFFERED 实时透传进度
    env = {**os.environ, "PYTHONUNBUFFERED": "1"}
    results = []
    for script, name, extra in STEPS:
        print(f"\n--- [{month}] {name}（{script}）进行中... {datetime.datetime.now():%H:%M:%S}", flush=True)
        t0 = datetime.datetime.now()
        r = subprocess.run([sys.executable, os.path.join(BASE, script), month] + extra,
                           cwd=BASE, encoding="utf-8", errors="replace", env=env)
        cost = (datetime.datetime.now() - t0).total_seconds()
        ok = r.returncode == 0
        results.append((name, "✅" if ok else f"⛔ exit {r.returncode}"))
        print(f"[{name}] {'完成' if ok else '失败'} 耗时 {cost:.1f} 秒", flush=True)
        if not ok:
            print(f"\n[中断] {name} 未通过（异常未清零或出错），账期 {month} 剩余步骤跳过。"
                  f"处理 std\\logs\\ 异常清单后重跑 python run_month.py {month}")
            break
    print("\n" + "-" * 70)
    print(f"账期 {month} 汇总:")
    for name, st in results:
        print(f"  {st} {name}")
    print("-" * 70)
    return len(results) == len(STEPS) and all(s == "✅" for _, s in results)


def main():
    months = resolve_months()
    print(f"月度流水线编排  账期: {'、'.join(months)}")
    summary = []
    for month in months:
        ok = run_month(month)
        summary.append((month, "✅ 全部通过" if ok else "⛔ 存在失败"))
    print("\n" + "=" * 70)
    print(f"总汇总  结束: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}")
    for month, st in summary:
        print(f"  {month}: {st}")
    print("H5 服务常驻无需重启，刷新页面即可查看新账期。")
    print("=" * 70)
    return 0 if all("✅" in s for _, s in summary) else 1


if __name__ == "__main__":
    sys.exit(main())
