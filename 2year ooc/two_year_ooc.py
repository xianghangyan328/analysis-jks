"""
two_year_ooc.py — 2年以上欠费分析主模块

数据目录见 config.DATA_DIR。
流程概述:
  1) 读取基础数据表(科技提供-今年 / 科技提供-去年) 的 "总表" sheet
  2) 按用户后续给出的取数规则，更新各目标表的 "明细数" / "底数" sheet
     — 目标表: 2年以上欠费去化 / 2年以上欠费去化-同比分析 /
                 科技提供-今年 / 科技提供-去年
  3) 时间基准 = 当前北京时间 (config.beijing_now)

说明:
  - 具体的取数/计算规则由用户逐步给出；下方各 update_* 为占位函数，
    待规则明确后填充。
  - 更新直接写在 Step1 复制过来的根目录副本上（每次运行 Step1 都会
    重新从 data\\ 覆盖根目录），故不再额外备份；根副本即一次性工作文件。
"""

import os
import datetime

from openpyxl import load_workbook

import config as cfg
from step1_copy_data import run as step1_run
from step2_add_project_house import run as step2_run


# ----------------------------------------------------------------------
# 通用工具
# ----------------------------------------------------------------------
def load_sheet_rows(path: str, sheet: str):
    """读取指定 sheet，返回 (header:list, rows:list[dict])。read_only 模式。"""
    wb = load_workbook(path, read_only=True, data_only=True)
    if sheet not in wb.sheetnames:
        wb.close()
        raise KeyError(f"文件 {os.path.basename(path)} 中找不到 sheet: {sheet!r} "
                       f"(现有: {wb.sheetnames})")
    ws = wb[sheet]
    it = ws.iter_rows(values_only=True)
    try:
        header = list(next(it))
    except StopIteration:
        wb.close()
        return [], []
    rows = []
    for r in it:
        # 跳过整行全空的行
        if all(v is None for v in r):
            continue
        rows.append(dict(zip(header, r)))
    wb.close()
    return header, rows


def open_target(path: str):
    """打开根目录下的目标表用于原地写入，返回 workbook（调用方 save 回同一路径）。"""
    if not os.path.exists(path):
        raise FileNotFoundError(f"目标文件不存在: {path}")
    return load_workbook(path)


def beijing_ref() -> datetime.datetime:
    return cfg.beijing_now()


# ----------------------------------------------------------------------
# 读取基础数据
# ----------------------------------------------------------------------
def load_base_data():
    """读取两个基础数据表的 '总表' sheet，返回 {年份: (header, rows)}。"""
    result = {}
    for tag, path in cfg.BASE_SOURCES.items():
        header, rows = load_sheet_rows(path, cfg.SHEET_ZONG)
        print(f"  [读取] 基础数据表({tag}) 总表: {len(rows)} 行, "
              f"列数 {len(header)}")
        result[tag] = (header, rows)
    return result


# ----------------------------------------------------------------------
# 各目标表更新（占位，待用户给出取数规则后填充）
# ----------------------------------------------------------------------
def update_quhua(ref_time, base):
    """更新 2年以上欠费去化.xlsx 的 明细数 / 底数 sheet。

    TODO: 等待用户给出取数规则。
    """
    print("  [TODO] update_quhua — 待用户给出规则")
    raise NotImplementedError("update_quhua 规则待定")


def update_quhua_tongbi(ref_time, base):
    """更新 2年以上欠费去化-同比分析.xlsx 的 明细数 / 底数 sheet。

    TODO: 等待用户给出取数规则。
    """
    print("  [TODO] update_quhua_tongbi — 待用户给出规则")
    raise NotImplementedError("update_quhua_tongbi 规则待定")


def update_keji_jin(ref_time, base):
    """更新 科技提供-今年.xlsx 的 明细数 / 底数 sheet。

    TODO: 等待用户给出取数规则。
    """
    print("  [TODO] update_keji_jin — 待用户给出规则")
    raise NotImplementedError("update_keji_jin 规则待定")


def update_keji_qu(ref_time, base):
    """更新 科技提供-去年.xlsx 的 明细数 / 底数 sheet。

    TODO: 等待用户给出取数规则。
    """
    print("  [TODO] update_keji_qu — 待用户给出规则")
    raise NotImplementedError("update_keji_qu 规则待定")


# ----------------------------------------------------------------------
# 主流程
# ----------------------------------------------------------------------
def main():
    print("=" * 60)
    print("2年以上欠费分析 (2year ooc)")
    print("=" * 60)
    ref = beijing_ref()
    print(f"  时间基准(北京时间): {ref:%Y-%m-%d %H:%M:%S}")

    # Step1: 复制数据源 data\ -> 根目录（覆盖），作为工作副本
    if not step1_run():
        print("数据源复制失败，流程终止。")
        return

    # Step2: 两张 科技提供 表总表追加 projectAndHouseName 列
    if not step2_run():
        print("Step2 执行异常，流程终止。")
        return

    base = load_base_data()

    # 按用户后续规则逐表更新（当前为占位，规则明确后再填充）。
    # 未实现(update_* 抛 NotImplementedError)的步跳过，不影响已完成的 Step1/2。
    _safe_update("update_quhua", update_quhua, ref, base)
    _safe_update("update_quhua_tongbi", update_quhua_tongbi, ref, base)
    _safe_update("update_keji_jin", update_keji_jin, ref, base)
    _safe_update("update_keji_qu", update_keji_qu, ref, base)

    print("\n完成。")


def _safe_update(name: str, fn, ref, base):
    """调用更新函数；未实现(NotImplementedError)时跳过并提示，不中断流程。"""
    try:
        fn(ref, base)
    except NotImplementedError as e:
        print(f"  [TODO] {name} 跳过: {e}")


if __name__ == "__main__":
    main()
