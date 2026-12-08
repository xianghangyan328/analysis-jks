r"""
step1_copy_data.py — 第一步：复制数据源

将用户放置在 <DATA_DIR>\data 下的 4 个原始表，
复制到 <DATA_DIR> 根目录（覆盖同名文件），作为后续计算的工作副本。

这样每次运行都用用户最新放入 data\ 的源文件；计算只改根目录副本，
原始文件（data\ 下）始终不动。
"""

import os
import shutil

import config as cfg


def run() -> bool:
    r"""复制 data\ 下的 4 个表到根目录。成功返回 True。"""
    src_dir = cfg.DATA_SUBDIR
    dst_dir = cfg.DATA_DIR

    print("=" * 60)
    print("Step1: 复制数据源 (data\\ -> 根目录)")
    print("=" * 60)

    if not os.path.isdir(src_dir):
        print(f"  [ERROR] 源目录不存在: {src_dir}")
        return False

    os.makedirs(dst_dir, exist_ok=True)

    copied = 0
    for fn in cfg.ALL_FILES:
        sp = os.path.join(src_dir, fn)
        dp = os.path.join(dst_dir, fn)
        if not os.path.exists(sp):
            print(f"  [WARNING] 源文件缺失，跳过: {fn}")
            continue
        shutil.copy2(sp, dp)
        print(f"  [复制] {fn}  ->  {dst_dir}")
        copied += 1

    if copied == 0:
        print("  [ERROR] 未复制任何文件，请检查 data\\ 目录内容。")
        return False

    print(f"  Step1 完成，共复制 {copied} 个文件。")
    return True


if __name__ == "__main__":
    run()
