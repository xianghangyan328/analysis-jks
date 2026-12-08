# -*- coding: utf-8 -*-
"""
Step12: 导出数据库表 2yearooc_tbfx 全表到 xlsx。
复用 export_2yearooc_tbfx.py（只读查询，不改动数据库）。
"""
import subprocess
import sys
import os
import time

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPT = os.path.join(HERE, "export_2yearooc_tbfx.py")


def main():
    print("=" * 70)
    print("Step12: export database table 2yearooc_tbfx -> xlsx")
    print("=" * 70)
    t0 = time.time()
    rc = subprocess.call([sys.executable, SCRIPT], cwd=HERE)
    if rc != 0:
        print("[Step12] export FAILED rc=%d" % rc)
        sys.exit(rc)
    print("[Step12] done, elapsed %.1fs" % (time.time() - t0))


if __name__ == "__main__":
    main()
