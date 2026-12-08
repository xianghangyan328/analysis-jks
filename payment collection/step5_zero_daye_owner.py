"""step5_zero_daye_owner.py
Step 5: 大业主债权出售项目处理

与 Step 4（小业主债权出售，step4_zero_small_owner.py）逻辑完全同构，
仅把置零对象从【小业主】换成【大业主】：

  datasource 目录下 大业主债权出售项目清单.txt 记录了一些立项编码（每行一个，
  以 | 结尾，可能有重复）。对这些项目（通过立项编码在计算好的 compute 文件中匹配）：
    1) 将"今年 1 月 ~ 目标月"每个月数据块中的【大业主】金额全部置为 0；
       （目标月 = 当前时间上一个月，与 3-2/3-3 计算月一致）
    2) 重新计算【X月总欠费】= 当月小业主 + 当月大业主（大业主已置 0，
       故 = 当月小业主）。
  跨年旧块（如"截止2025年12月欠费数据"）不属于今年 1~目标月，不处理。
  衍生列（X月回款金额 / 大业主回款 / X月新增欠费）同步重算，
  上月基准取置零前快照；独立追加列 "{M}月总欠费" 一并同步。

实现上复用 step4_zero_small_owner.run 的通用引擎（owner="daye"），
本文件只做薄封装，保证主流程与单跑入口一致。

输入：
  - D:\\sandbox\\analysis\\payment collection\\datasource\\大业主债权出售项目清单.txt
  - 计算好的 compute 文件（未指定时自动取最新 _computed_ 文件；
    主流程 payment_collection.py 传入 work_path 时直接在该副本上处理）
输出：
  - 副本 {原名}_sold_daye_{YYYYMMDD_HHMMSS}.xlsx（默认，原始 compute 文件不动）
  - 或 out_path 与 target_path 相同时直接覆盖（主流程传入 work_path 时）
"""

from step4_zero_small_owner import run as _run_zero


def run(target_path=None, out_path=None, target_month=None):
    """Step 5: 大业主债权出售项目处理（复用 Step 4 通用引擎）。"""
    return _run_zero(target_path=target_path, out_path=out_path,
                     target_month=target_month, owner="daye")


if __name__ == "__main__":
    run()
