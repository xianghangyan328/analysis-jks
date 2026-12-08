# -*- coding: utf-8 -*-
"""
run_pipeline.py — 2年以上欠费分析 全流水线主控脚本

功能：
  1. 依次调用 Step 1 ~ 13，每步有清晰的分隔线和时间戳
  2. 每步执行前打印 [N/13] 进度标识
  3. 每步结束后打印耗时、退出码、成功/失败状态
  4. 任一步失败立即停止，打印汇总
  5. 所有输出带时间戳，方便追踪长时间任务

使用：
  python run_pipeline.py              # 执行全部 13 步
  python run_pipeline.py --dry-run    # 预览步骤，不执行
  python run_pipeline.py --start 6    # 从 Step 6 开始执行
"""

import argparse
import os
import subprocess
import sys
import time
from datetime import datetime

# ======================== 配置 ========================
HERE = os.path.dirname(os.path.abspath(__file__))

# ---- 编码统一：控制台 + 子进程 + 日志 全部 UTF-8，避免中文乱码 ----
# Windows 下 Python 输出重定向到管道时默认用 GBK(cp936)，而终端/日志按 UTF-8 显示，
# 于是中文变成乱码。这里强制本进程 stdout/stderr 为 UTF-8，
# 并通过 PYTHONIOENCODING 让子进程同样输出 UTF-8（父进程按 UTF-8 解码）。
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

# 流水线总日志（UTF-8 带 BOM，Excel/记事本打开均不乱码）
LOG_PATH = os.path.join(HERE, "pipeline_run.log")
if not os.path.exists(LOG_PATH):
    with open(LOG_PATH, "w", encoding="utf-8-sig"):
        pass


class _Tee:
    """把输出同时写到控制台与 pipeline_run.log（实时刷新）。"""

    def __init__(self, path, stream):
        self._f = open(path, "a", encoding="utf-8")
        self._s = stream

    def write(self, data):
        self._s.write(data)
        self._f.write(data)
        self._f.flush()

    def flush(self):
        self._s.flush()
        self._f.flush()


if not isinstance(sys.stdout, _Tee):
    sys.stdout = _Tee(LOG_PATH, sys.stdout)

STEPS = [
    # (编号, 脚本名, 描述)
    (0,   "step0_split_negative_frozen.py",   "拆解 负数冻结金额.xlsx → 取数/同比取数"),
    (0.5, "step0_5_import_negative_frozen.py", "导入 负数冻结金额 两张表 → MySQL"),
    (1,   "step1_copy_data.py",               "复制数据源 (data\\ → 根目录)"),
    (2,  "step2_add_project_house.py",      "追加 PreinctNameAndHouseName 关联列"),
    (3,  "step3_prepare_file.py",           "提取「明细数」「总表」→ to database\\"),
    (4,  "step4_import_mysql.py",           "导入 2yearooc 到 MySQL"),
    (5,  "step5_import_mysql.py",           "导入 techthisyear 到 MySQL"),
    (6,  "step6_update_2yearooc.py",        "回填 2yearooc「截止本月」三项欠费列 ★核心★"),
    (7,  "step7_prepare_yoy.py",            "提取同比「底数」「总表」→ to database\\"),
    (8,  "step8_import_tbfx.py",            "导入 2yearooc_tbfx 到 MySQL"),
    (9,  "step9_import_lastyear.py",        "导入 techlastyear 到 MySQL"),
    (10, "step10_update_2yearooc_tbfx.py",  "回填 2yearooc_tbfx「同比」三项欠费列 ★核心★"),
    (11, "step11_export.py",                "导出 2yearooc → xlsx"),
    (12, "step12_export.py",                "导出 2yearooc_tbfx → xlsx"),
    (13, "step13_sum_columns.py",           "6 列求和汇总 → step13_列合计.xlsx"),
]

TOTAL = len(STEPS)
# 步骤编号范围（Step 0 起）
FIRST_STEP = STEPS[0][0]
LAST_STEP = STEPS[-1][0]

# 每步最大等待时间（秒），大文件处理/导入/聚合可能很长，不做限制
STEP_TIMEOUT = {
    0:   3600,  # 拆解负数冻结金额（约 40 万行 Excel 读写）
    0.5: 7200,  # 导入 negfrozen / negfrozen_tbfx
    2:  7200,  # 追加关联列（大 Excel 读写）
    3:  7200,  # 提取 Sheet（大 Excel 读写）
    4:  7200,  # 47 万行导入
    5:  7200,  # 41 万行导入
    6:  7200,  # 聚合+回填
    7:  7200,  # 提取同比 Sheet
    8:  7200,  # 同比表导入
    9:  7200,  # 去年表导入
    10: 7200,  # 同比聚合+回填
    11: 7200,  # 导出 2yearooc
    12: 7200,  # 导出 tbfx
}
DEFAULT_TIMEOUT = 7200  # 默认 2 小时，不做限制


def ts():
    """带时间戳的当前时间字符串"""
    return datetime.now().strftime("%H:%M:%S")


def banner(text, char="=", width=70):
    """打印分隔横幅"""
    print()
    print(char * width)
    print(f"  {text}")
    print(char * width)
    print()


def run_step(step_num, script_name, description):
    """执行单个 step，返回 (success: bool, elapsed_sec: float)"""
    script_path = os.path.join(HERE, script_name)
    if not os.path.exists(script_path):
        print(f"[{ts()}] [FAIL] Step {step_num}: 脚本不存在 -> {script_path}")
        return False, 0.0

    banner(f">> Step {step_num}/{TOTAL}: {description}", "-")
    print(f"[{ts()}] 脚本: {script_path}")
    print(f"[{ts()}] 启动中...（不限超时）")
    sys.stdout.flush()

    t_start = time.time()
    try:
        # 子进程环境变量：强制 UTF-8 输出，保证父进程按 utf-8 解码不乱码
        child_env = dict(os.environ)
        child_env["PYTHONIOENCODING"] = "utf-8"
        child_env["PYTHONUTF8"] = "1"

        # 使用 Popen 实时输出 stdout，同时捕获 stderr
        proc = subprocess.Popen(
            [sys.executable, "-u", script_path],  # -u 禁用 stdout 缓冲
            cwd=HERE,
            env=child_env,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
        )

        # 实时打印输出（边读边打，用户能看到进度）
        output_lines = []
        try:
            while True:
                line = proc.stdout.readline()
                if not line:
                    break
                line = line.rstrip("\n\r")
                if line:
                    print(f"  [{ts()}] {line}")
                output_lines.append(line)
        except Exception:
            pass

        try:
            proc.wait()
        except Exception:
            proc.kill()

        elapsed = time.time() - t_start

        if proc.returncode == 0:
            print(f"[{ts()}] [OK] Step {step_num} 完成 (耗时 {elapsed:.1f}s)")
            return True, elapsed
        else:
            print(f"[{ts()}] [FAIL] Step {step_num} 失败 (退出码={proc.returncode}, 耗时 {elapsed:.1f}s)")
            return False, elapsed

    except Exception as e:
        elapsed = time.time() - t_start
        print(f"[{ts()}] [FAIL] Step {step_num} 异常: {e}")
        return False, elapsed


def main():
    parser = argparse.ArgumentParser(description="2年以上欠费分析 - 全流水线主控")
    parser.add_argument("--dry-run", action="store_true",
                        help="仅预览步骤列表，不执行")
    parser.add_argument("--start", type=int, default=FIRST_STEP,
                        help=f"从第 N 步开始执行 (默认 {FIRST_STEP})")
    args = parser.parse_args()

    if args.start < FIRST_STEP or args.start > LAST_STEP:
        print(f"[ERROR] --start 必须在 {FIRST_STEP}~{LAST_STEP} 之间")
        sys.exit(1)

    # 筛选要执行的步骤
    active_steps = [(n, s, d) for n, s, d in STEPS if n >= args.start]

    print("=" * 70)
    print("  2年以上欠费分析 - 全流水线")
    print(f"  启动时间: {datetime.now():%Y-%m-%d %H:%M:%S}")
    print(f"  脚本目录: {HERE}")
    print(f"  共 {TOTAL} 步，本次执行 {len(active_steps)} 步 (Step {args.start}~{LAST_STEP})")
    print(f"  日志文件: {LOG_PATH}  (UTF-8)")
    print("=" * 70)

    # 预览模式
    if args.dry_run:
        print("\n  [DRY-RUN] 步骤预览:")
        for step_num, script_name, description in active_steps:
            timeout = STEP_TIMEOUT.get(step_num, DEFAULT_TIMEOUT)
            print(f"    Step {step_num}: {description}")
            print(f"           脚本: {script_name}  超时: {timeout//60}min")
        print("\n  预览完成，未执行任何步骤。")
        return

        

    # 检查前置条件
    data_dir = r"D:\sandbox\analysis\2year ooc\data"
    if not os.path.isdir(data_dir):
        print(f"\n[WARN] 数据目录不存在 -> {data_dir}")
        print("   请确认 4 个原始 xlsx 文件已放入该目录。")

    # 记录各步结果
    results = []
    pipeline_start = time.time()

    for step_num, script_name, description in active_steps:
        ok, elapsed = run_step(step_num, script_name, description)
        results.append((step_num, description, ok, elapsed))
        if not ok:
            print(f"\n[{ts()}] [STOP] 流水线在 Step {step_num} 中止（失败/超时）")
            break

    # ======================== 汇总报告 ========================
    pipeline_elapsed = time.time() - pipeline_start
    banner("== 流水线执行汇总 ==", "=")
    print(f"  总耗时: {pipeline_elapsed:.1f}s ({pipeline_elapsed/60:.1f} 分钟)")
    print(f"  执行步骤: {len(results)}/{len(active_steps)} (目标 {TOTAL} 步)")
    print()

    success_count = sum(1 for _, _, ok, _ in results if ok)
    fail_count = len(results) - success_count

    for step_num, description, ok, elapsed in results:
        icon = "[OK]" if ok else "[FAIL]"
        print(f"  {icon} Step {step_num}: {description}  ({elapsed:.1f}s)")

    print()
    if fail_count == 0 and len(results) == len(active_steps):
        print("  *** 全部步骤执行成功！***")
    elif fail_count > 0:
        print(f"  [WARN] {fail_count} 步失败，请检查上方日志。")
    else:
        print(f"  [WARN] 流水线提前终止，已完成 {success_count} 步。")

    # 输出文件清单
    if success_count > 0:
        print()
        print("  输出文件:")
        out_files = [
            r"D:\sandbox\analysis\2year ooc\负数冻结金额-取数.xlsx",
            r"D:\sandbox\analysis\2year ooc\负数冻结金额-同比取数.xlsx",
            r"D:\sandbox\analysis\2year ooc\data\2yearooc_导出.xlsx",
            r"D:\sandbox\analysis\2year ooc\data\2yearooc_tbfx_导出.xlsx",
            r"D:\sandbox\analysis\2year ooc\data\step13_列合计.xlsx",
        ]
        for f in out_files:
            if os.path.exists(f):
                size_kb = os.path.getsize(f) / 1024
                print(f"    [OK] {f}  ({size_kb:,.1f} KB)")
            else:
                print(f"    [ -] {f}  (未生成)")


if __name__ == "__main__":
    main()
