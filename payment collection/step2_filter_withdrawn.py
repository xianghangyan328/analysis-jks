"""
step2_filter_withdrawn.py
Step 2: 从立项台账中筛选已撤场项目
         - 项目状态：列名含"更新后项目状态"或"项目状态" = "已撤场"（按列名自适应查找）
         - 撤场时间：匹配列名含"撤场时间"和"确认已撤场时间"的列（存在哪个用哪个），
                     取并集，筛选上月范围内

说明：台账结构曾升级过（旧版有"更新后项目状态"列 + 索引59/60两个时间列；
     新版改为"项目状态"列 + 仅"撤场时间"列），本脚本一律按列名查找，
     不依赖列顺序，兼容新旧两种结构。
"""

from datetime import datetime, timedelta
import pandas as pd
from config import LEDGER_DST, WITHDRAWN_OUT


def _find_status_col(df):
    """定位状态列（兼容新旧台账），显式优先级：
    1) 更新后项目状态  （旧台账）
    2) 项目状态         （新台账）
    两列并存时优先"更新后项目状态"，避免按列顺序误取。"""
    for kw in ["更新后项目状态", "项目状态"]:
        cols = [c for c in df.columns if kw in str(c)]
        if cols:
            return cols[0]
    return None


def _filter_withdrawn(df, prev_month_start, prev_month_end):
    """核心筛选逻辑（供 run 与测试共用）：
    1) 状态列 = '已撤场'
    2) 任一撤场时间列（撤场时间 / 确认已撤场时间）落在 [上月1号0点, 本月1号0点) 区间，取并集
    """
    # 定位状态列
    g_col = _find_status_col(df)
    if g_col is None:
        print("  [ERROR] 未找到项目状态相关列（查找过：更新后项目状态 / 项目状态）")
        print(f"  [INFO] 当前列名: {list(df.columns)}")
        return None

    # 撤场时间：按列名匹配"撤场时间"和"确认已撤场时间"列（存在哪个用哪个），取并集
    time_cols = [c for c in df.columns if '撤场时间' in str(c)]
    if not time_cols:
        print("  [ERROR] 未找到撤场时间相关列")
        return None

    # 筛选 状态 = "已撤场"
    withdrawn = df[df[g_col] == "已撤场"].copy()
    print(f"  状态列'{g_col}'='已撤场': {len(withdrawn)} 条")

    matched_indices = set()       # 匹配到的行索引（去重并集）
    match_sources = {}            # 行索引 -> 来源列标签

    for col in time_cols:
        label = col
        if col not in withdrawn.columns:
            print(f"  {label}列: 不存在，跳过")
            continue
        # 解析为日期，筛选上月范围内（半开区间 [上月1号0点, 本月1号0点)）
        dates = pd.to_datetime(withdrawn[col], errors='coerce')
        mask = (dates >= prev_month_start) & (dates < prev_month_end)
        count = mask.sum()
        print(f"  {label}列'{col}': 已撤场{len(withdrawn)}行, 目标月范围内{count}行")
        for idx in withdrawn[mask].index:
            matched_indices.add(idx)
            if idx not in match_sources:
                match_sources[idx] = label

    if not matched_indices:
        print("  [WARNING] 撤场时间列均未匹配到目标月范围内的撤场数据，返回空表")
        return withdrawn.iloc[0:0]

    # 取并集
    withdrawn = withdrawn.loc[list(matched_indices)].copy()
    withdrawn['来源列'] = withdrawn.index.map(lambda i: match_sources.get(i, ''))
    print(f"  合并后（{'、'.join(time_cols)}列并集）: {len(withdrawn)} 条")

    if len(withdrawn) > 0:
        print(f"  撤场时间分布:")
        for _, row in withdrawn.iterrows():
            # 根据来源列取对应的原始时间值
            time_val = row[row['来源列']] if row['来源列'] in time_cols else ''
            print(f"    {row['立项名称']} | 撤场: {time_val} | 来源: {row['来源列']}")
    return withdrawn


def run(target_month=None):
    """Step 2: 筛选立项台账中 状态='已撤场'，且撤场时间在【目标月】范围内的项目。

    target_month: 目标月（1-12）；None 时取当前时间的上一个月（常规每月跑数）。
                  补跑历史月份时必须显式指定，否则筛的还是"上个月"，
                  会与目标月不一致，导致 Step3-1 拿不到新增项目。
    """
    print("=" * 60)
    print("Step 2: 筛选已撤场项目")
    print("=" * 60)

    # 直接读取默认（第一个）sheet
    df = pd.read_excel(LEDGER_DST, sheet_name=0)
    print(f"  立项台账 总行数: {len(df)}")

    # 计算目标月时间范围：目标月1号0点 ~ 次月1号0点（半开区间）
    # 注意：边界必须去掉时分秒，否则运行时刻的时分秒会残留在边界上，
    # 导致撤场时间恰为目标月1号0点的项目被漏掉。
    today = datetime.now()
    if target_month is not None:
        m = int(target_month)
        # 指定的月份若还没到（当前 10 月却指定 12 月），视为去年该月
        y = today.year if m <= today.month else today.year - 1
        prev_month_start = datetime(y, m, 1)
        tag = "（命令行指定）"
    else:
        first_of_this_month = today.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
        prev_month_start = (first_of_this_month - timedelta(days=1)).replace(day=1)
        tag = "（当前时间的上一个月）"
    if prev_month_start.month == 12:
        prev_month_end = datetime(prev_month_start.year + 1, 1, 1)
    else:
        prev_month_end = datetime(prev_month_start.year, prev_month_start.month + 1, 1)
    prev_month_last_day = prev_month_end - timedelta(days=1)
    print(f"  当前日期: {today.strftime('%Y-%m-%d')}")
    print(f"  目标月份范围 {tag}: "
          f"{prev_month_start.strftime('%Y-%m-%d')} ~ {prev_month_last_day.strftime('%Y-%m-%d')}")

    # 核心筛选（状态=已撤场 + 撤场时间在上月范围）
    withdrawn = _filter_withdrawn(df, prev_month_start, prev_month_end)
    if withdrawn is None:
        return None

    # 保存中间结果（保留"来源列"便于追溯数据来自哪个时间列）
    try:
        withdrawn.to_excel(WITHDRAWN_OUT, index=False)
        print(f"\n  已保存至: {WITHDRAWN_OUT}")
    except PermissionError:
        print(f"\n  [WARNING] 无法写入文件（可能被Excel占用），请关闭后重试: {WITHDRAWN_OUT}")
    print("\nStep 2 完成。\n")
    return withdrawn


if __name__ == "__main__":
    run()
