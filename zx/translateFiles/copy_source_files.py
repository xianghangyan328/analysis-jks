"""
拷贝利润分析源文件脚本
功能：每月将员工提供的4个固定格式源文件从数据目录拷贝到对应的测试目录
- 今年纯净表.xlsx → D:\sandbox\analysis\profit\test\puredata\
- 去年纯净表.xlsx → D:\sandbox\analysis\profit\test\puredata\
- AC表.xlsx → D:\sandbox\analysis\profit\test\
- E团餐数据公示.xlsx → D:\sandbox\analysis\profit\test\
- 去年欠费明细.xlsx → D:\sandbox\analysis\paymentTerm\puredata\lastyear.xlsx
- 今年欠费明细.xlsx → D:\sandbox\analysis\paymentTerm\puredata\thisyear.xlsx
"""

import os
import shutil
from datetime import datetime

# ============ 配置区域 ============
# 源文件目录
SOURCE_DIR = r"D:\sandbox\analysis\profit\data"

# 目标目录
TARGET_PUREDATA_DIR = r"D:\sandbox\analysis\profit\test\puredata"
TARGET_TEST_DIR = r"D:\sandbox\analysis\profit\test"
TARGET_PAYMENTTERM_PUREDATA_DIR = r"D:\sandbox\analysis\paymentTerm\puredata"

# 文件映射：源文件名 -> (目标目录, 目标文件名)
# 目标文件名默认为源文件名，可自定义
FILE_MAPPING = {
    "今年纯净表.xlsx": (TARGET_PUREDATA_DIR, "今年纯净表.xlsx"),
    "去年纯净表.xlsx": (TARGET_PUREDATA_DIR, "去年纯净表.xlsx"),
    "AC表.xlsx": (TARGET_TEST_DIR, "AC表.xlsx"),
    "E团餐数据公示.xlsx": (TARGET_TEST_DIR, "E团餐数据公示.xlsx"),
    # 欠费明细文件分发到 paymentTerm\puredata 目录，并重命名
    "去年欠费明细.xlsx": (TARGET_PAYMENTTERM_PUREDATA_DIR, "lastyear.xlsx"),
    "今年欠费明细.xlsx": (TARGET_PAYMENTTERM_PUREDATA_DIR, "thisyear.xlsx"),
}
# ============ 配置区域结束 ============


def ensure_dir(dir_path: str):
    """确保目标目录存在，不存在则创建"""
    if not os.path.exists(dir_path):
        os.makedirs(dir_path)
        print(f"[创建目录] {dir_path}")


def copy_source_files():
    """执行文件拷贝主逻辑"""
    print(f"========== 利润源文件拷贝 ==========")
    print(f"执行时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"源目录: {SOURCE_DIR}")
    print("-" * 50)

    if not os.path.exists(SOURCE_DIR):
        print(f"[错误] 源目录不存在: {SOURCE_DIR}")
        print("请确认员工已将源文件放入该目录。")
        return

    success_count = 0
    fail_count = 0

    for src_filename, mapping in FILE_MAPPING.items():
        # 兼容旧格式（直接是目录字符串）
        if isinstance(mapping, str):
            target_dir = mapping
            dst_filename = src_filename
        else:
            target_dir, dst_filename = mapping

        src_path = os.path.join(SOURCE_DIR, src_filename)
        dst_path = os.path.join(target_dir, dst_filename)

        # 检查源文件是否存在
        if not os.path.exists(src_path):
            print(f"[跳过] 源文件不存在: {src_filename}")
            fail_count += 1
            continue

        # 确保目标目录存在
        ensure_dir(target_dir)

        try:
            shutil.copy2(src_path, dst_path)
            if src_filename == dst_filename:
                print(f"[成功] {src_filename} -> {target_dir}")
            else:
                print(f"[成功] {src_filename} -> {dst_filename} (位于 {target_dir})")
            success_count += 1
        except Exception as e:
            print(f"[失败] {src_filename} 拷贝出错: {e}")
            fail_count += 1

    print("-" * 50)
    print(f"拷贝完成: 成功 {success_count} 个, 失败/跳过 {fail_count} 个")
    print(f"======================================\n")


if __name__ == "__main__":
    copy_source_files()
