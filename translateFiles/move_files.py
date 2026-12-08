# -*- coding: utf-8 -*-
"""复制文件：将待撤场台账.xlsx 和 立项台账.xlsx 从 datasource 复制到上级目录"""
import shutil
import os

SOURCE_DIR = r"D:\sandbox\analysis\profit\translation\datasource"
TARGET_DIR = r"D:\sandbox\analysis\profit\translation"

FILES = ["待撤场台账.xlsx", "立项台账.xlsx"]

for fname in FILES:
    src = os.path.join(SOURCE_DIR, fname)
    dst = os.path.join(TARGET_DIR, fname)

    if not os.path.exists(src):
        print(f"[跳过] 源文件不存在: {src}")
        continue

    # 覆盖目标已存在的同名文件
    shutil.copy2(src, dst)
    print(f"[OK] {fname} -> {dst}")

print("完成")
