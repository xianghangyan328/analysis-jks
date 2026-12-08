"""
step1_copy_datasource.py
Step 1: 将欠费表和立项台账复制到 datasource 目录
"""

import os
import shutil
from config import ARREARS_SRC, ARREARS_DST, LEDGER_SRC, LEDGER_DST, DATASOURCE_DIR


def run():
    """Step 1: 将欠费表和立项台账复制到 datasource 目录"""
    print("=" * 60)
    print("Step 1: 复制数据源")
    print("=" * 60)

    os.makedirs(DATASOURCE_DIR, exist_ok=True)

    if os.path.exists(ARREARS_SRC):
        shutil.copy2(ARREARS_SRC, ARREARS_DST)
        print(f"  [OK] 欠费明细: {ARREARS_SRC} -> {ARREARS_DST}")
    else:
        print(f"  [ERROR] 源文件不存在: {ARREARS_SRC}")
        return False

    if os.path.exists(LEDGER_SRC):
        shutil.copy2(LEDGER_SRC, LEDGER_DST)
        print(f"  [OK] 立项台账: {LEDGER_SRC} -> {LEDGER_DST}")
    else:
        print(f"  [ERROR] 源文件不存在: {LEDGER_SRC}")
        return False

    print("\nStep 1 完成。\n")
    return True


if __name__ == "__main__":
    run()
