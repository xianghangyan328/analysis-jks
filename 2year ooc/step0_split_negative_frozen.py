r"""
step0_split_negative_frozen.py — 第零步：拆解「负数冻结金额.xlsx」

源文件（用户放置区，永不改动）:
    <DATA_DIR>\data\负数冻结金额.xlsx
    ├── sheet「取数」      约 24.0 万行 × 22 列
    └── sheet「同比取数」  约 16.4 万行 × 22 列

输出（写到 <DATA_DIR> 根目录，作为工作副本，每个文件只保留一个 sheet）:
    负数冻结金额-取数.xlsx       ← 仅保留 sheet「取数」
    负数冻结金额-同比取数.xlsx   ← 仅保留 sheet「同比取数」

设计说明:
  - 与 Step1 保持一致的分工: data\ 是用户原始区，只读；根目录是工作区，
    后续步骤只在根目录副本上操作。
  - 大文件处理: read_only 流式读 + write_only 流式写，内存占用与文件大小无关，
    不把整表读进内存（此前 write_only 写损坏文件的坑是出在「追加列后回写」场景，
    本步只是整行原样搬运，不涉及对已有单元格的修改，安全）。
  - 写盘前清洗单元格值: NaN/inf → None，字符串去掉 Excel/XML 非法控制字符，
    防止生成打不开的损坏文件。
  - run() 返回 bool，可被 run_pipeline.py 或其它脚本 import 调用。

使用:
    python step0_split_negative_frozen.py
"""

import math
import os
import re
import shutil
import time

from openpyxl import load_workbook, Workbook

import config as cfg

# ---------------------------- 配置 ----------------------------
SRC_PATH = os.path.join(cfg.DATA_SUBDIR, "负数冻结金额.xlsx")

# (源 sheet 名, 输出文件名)；输出文件的 sheet 名沿用源 sheet 名
TASKS = [
    ("取数", "负数冻结金额-取数.xlsx"),
    ("同比取数", "负数冻结金额-同比取数.xlsx"),
]

OUT_DIR = cfg.DATA_DIR          # 输出目录（根目录工作副本区）
PROGRESS_STEP = 50000           # 进度打印间隔（行）

# Excel/XML 非法控制字符（保留 \t \n \r）
_ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _clean(v):
    """清洗单元格值，确保能被 openpyxl 安全写出。"""
    if v is None:
        return None
    if isinstance(v, float):
        if math.isnan(v) or math.isinf(v):
            return None
        return v
    if isinstance(v, str):
        return _ILLEGAL.sub("", v)
    return v


def split_sheet(src_wb, sheet_name, dst_path):
    """把源工作簿中指定的一个 sheet 单独写成只含该 sheet 的 xlsx。

    返回写入行数（含表头）；失败抛异常。
    """
    t0 = time.time()
    print(f"\n[处理] sheet「{sheet_name}」 -> {dst_path}", flush=True)

    src_ws = src_wb[sheet_name]
    n = src_ws.max_row
    cols = src_ws.max_column
    print(f"       源规模: {n:,} 行 × {cols} 列", flush=True)

    dst_wb = Workbook(write_only=True)
    dst_ws = dst_wb.create_sheet(title=sheet_name)

    cnt = 0
    for row in src_ws.iter_rows(values_only=True):
        dst_ws.append([_clean(v) for v in row])
        cnt += 1
        if cnt % PROGRESS_STEP == 0:
            print(f"       已写入 {cnt:,}/{n:,} 行  ({time.time() - t0:.0f}s)", flush=True)

    print(f"       开始写盘... ({time.time() - t0:.0f}s)", flush=True)
    dst_wb.save(dst_path)
    size_kb = os.path.getsize(dst_path) / 1024
    print(f"       已保存: {cnt:,} 行, {size_kb:,.1f} KB, 耗时 {time.time() - t0:.1f}s", flush=True)
    return cnt


def run() -> bool:
    """拆解 负数冻结金额.xlsx 的两个 sheet 为两个独立 xlsx。成功返回 True。"""
    print("=" * 68)
    print("Step0: 拆解 负数冻结金额.xlsx（取数 / 同比取数）")
    print("=" * 68)

    if not os.path.exists(SRC_PATH):
        print(f"  [ERROR] 源文件不存在: {SRC_PATH}")
        return False

    if not os.path.isdir(OUT_DIR):
        os.makedirs(OUT_DIR, exist_ok=True)

    src_wb = load_workbook(SRC_PATH, read_only=True, data_only=True)
    print(f"  源文件: {SRC_PATH}")
    print(f"  现有 sheet: {src_wb.sheetnames}")
    print(f"  输出目录: {OUT_DIR}")

    try:
        missing = [s for s, _ in TASKS if s not in src_wb.sheetnames]
        if missing:
            print(f"  [ERROR] 源文件中缺少 sheet: {missing}")
            print(f"  现有 sheet: {src_wb.sheetnames}")
            return False

        done = 0
        for sheet_name, out_name in TASKS:
            dst_path = os.path.join(OUT_DIR, out_name)
            try:
                split_sheet(src_wb, sheet_name, dst_path)
                done += 1
            except Exception as e:
                print(f"  [ERROR] 拆解 sheet「{sheet_name}」失败: {e}")
                # 清理可能写了一半的损坏文件
                if os.path.exists(dst_path):
                    try:
                        os.remove(dst_path)
                        print(f"  [清理] 已删除不完整文件: {dst_path}")
                    except OSError:
                        pass
                return False
    finally:
        src_wb.close()

    print(f"\n  Step0 完成，共生成 {done}/{len(TASKS)} 个文件。")
    return done == len(TASKS)


if __name__ == "__main__":
    ok = run()
    raise SystemExit(0 if ok else 1)
