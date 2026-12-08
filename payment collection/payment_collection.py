"""
payment_collection.py
撤场项目欠费分析 — 计算公司所有撤场项目的欠费情况。

流程：
  Step 1:   复制数据源到工作目录
  Step 2:   从立项台账中筛选已撤场项目（G列"更新后项目状态"有值）
  Step 2.5: 欠费数据清稿 —— 按 filter.txt 中的项目名删行
  Step 3:   基础信息填充 + 月份计算 + 追加列
  Step 4:   小业主债权出售项目处理 —— 按清单立项编码，
            将今年1月~目标月的小业主金额置0并重算X月总欠费
  Step 5:   大业主债权出售项目处理 —— 与 Step 4 同构（置零大业主、
            重算X月总欠费），按 大业主债权出售项目清单.txt 匹配

Step 3 内部【必须按顺序】执行，否则计算结果错误：
  3-1  step3_fill_basic_info : 追加本月新增项目行(标黄) + 写 col5 新增时间
                              —— 这是 3-2/3-3 的输入前提
  3-2  step3_compute_month  : 计算每个项目的月份数据块（依赖 3-1 的标黄/新增时间）
  3-3  (同文件) 追加未到账期/总欠费列 —— 依赖 3-2 先写好 offset3 总欠费

  注意：3-1 与 3-2/3-3 必须串联在【同一个文件】上，
        本流程统一用 work_path 工作副本，原始文件全程不改动。
"""

import os
import datetime

from step1_copy_datasource import run as step1_run
from step2_filter_withdrawn import run as step2_run
from step2_5_clean_arrears import run as step2_5_run
from step3_fill_basic_info import run as step3_run
from step3_compute_month import run as step3b_run
from step4_zero_small_owner import run as step4_run
from step5_zero_daye_owner import run as step5_run
from config import CONFIG_TARGET


def main(target_month=None):
    """主流程

    target_month: 目标月（1-12）。
        - None（默认）：各步骤取"当前时间的上一个月"，即正常每月跑数。
        - 指定时：用于【补跑历史月份】（如当前已是 10 月但要补/重跑 8 月），
          必须统一透传给 3-1 / 3-2 / Step4 三个环节，否则新增时间、
          计算月、债权出售处理范围会各用各的月份，结果必然错乱。
    """
    print("撤场项目欠费分析\n")
    if target_month is not None:
        target_month = int(target_month)
        print(f"★ 补跑模式：目标月 = {target_month} 月（已统一透传至 3-1/3-2/Step4）\n")

    if not step1_run():
        print("数据源复制失败，流程终止。")
        return

    withdrawn_df = step2_run(target_month=target_month)
    if withdrawn_df is None:
        print("筛选已撤场项目失败，流程终止。")
        return

    # Step 2.5: 欠费数据清稿（按 filter.txt 删除指定项目行）
    step2_5_run()

    # Step 3 三小步必须按 3-1 -> 3-2 -> 3-3 顺序，且作用于同一文件。
    # 统一用带时间戳的工作副本，原始文件（CONFIG_TARGET）全程不改动。
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    work_path = os.path.splitext(CONFIG_TARGET)[0] + f"_work_{stamp}.xlsx"

    step3_run(out_path=work_path,                # 3-1: 原始->work，写标黄/新增时间
              target_month=target_month)
    step3b_run(target_path=work_path,            # 3-2/3-3: 读 work(含标黄)，写回 work
               out_path=work_path,
               target_month=target_month)

    # Step 4: 小业主债权出售项目处理（基于 3-2/3-3 计算结果，改同一 work 副本）
    step4_run(target_path=work_path,
              out_path=work_path,
              target_month=target_month)

    # Step 5: 大业主债权出售项目处理（与 Step 4 同构，置零大业主，改同一 work 副本）
    step5_run(target_path=work_path,
              out_path=work_path,
              target_month=target_month)

    print(f"\nStep 3/4 已按顺序完成，结果在（原始文件未改动）:")
    print(f"  {work_path}")


if __name__ == "__main__":
    import sys
    m = int(sys.argv[1]) if len(sys.argv) > 1 else None
    main(target_month=m)
