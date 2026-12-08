# -*- coding: utf-8 -*-
# Step11: 导出本次汇算的结果表 2yearooc (由 Step6 更新) -> xlsx
# 复用已写好的导出脚本 export_2yearooc.py（只读查询，不改动数据库）。
# 2yearooc_tbfx 的导出单独放在 step12_export.py。
import subprocess
import sys
import time
import os

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPT = os.path.join(HERE, "export_2yearooc.py")


def main():
    t0 = time.time()
    print("=" * 68)
    print("Step11: export database table 2yearooc -> xlsx")
    print("=" * 68)

    if not os.path.exists(SCRIPT):
        print("[Step11] not found: %s" % SCRIPT)
        sys.exit(1)

    print("[Step11] start 2yearooc (python %s)" % os.path.basename(SCRIPT))
    rc = subprocess.call([sys.executable, SCRIPT], cwd=HERE)
    if rc != 0:
        print("[Step11] export FAILED rc=%d" % rc)
        sys.exit(rc)

    print("[Step11] done, elapsed %.1fs" % (time.time() - t0))


if __name__ == "__main__":
    main()
