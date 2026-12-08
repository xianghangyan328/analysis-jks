"""
2year ooc 模块 — 共享路径与常量配置

数据目录: D:\sandbox\analysis\2year ooc
参与分析的 4 个表:
  基础数据表(源): 科技提供-今年.xlsx, 科技提供-去年.xlsx
  目标表(待更新): 2年以上欠费去化.xlsx, 2年以上欠费去化-同比分析.xlsx,
                    科技提供-今年.xlsx, 科技提供-去年.xlsx

取数规则:
  - 基础数据表 取 "总表" sheet
  - 目标表 更新到 "明细数" / "底数" sheet
  - 时间基准: 当前北京时间 (Asia/Shanghai)
"""

import os
from datetime import datetime, timezone, timedelta

# 数据根目录（计算工作目录，复制目标）
DATA_DIR = r"D:\sandbox\analysis\2year ooc"
# 用户放置原始 4 表的子目录（复制来源）
DATA_SUBDIR = os.path.join(DATA_DIR, "data")

# ---- 文件路径 ----
KEJI_JIN = os.path.join(DATA_DIR, "科技提供-今年.xlsx")          # 基础数据表(源) / 目标表
KEJI_QU = os.path.join(DATA_DIR, "科技提供-去年.xlsx")           # 基础数据表(源) / 目标表
QUHUA = os.path.join(DATA_DIR, "2年以上欠费去化.xlsx")           # 目标表
QUHUA_TONGI = os.path.join(DATA_DIR, "2年以上欠费去化-同比分析.xlsx")  # 目标表

# ---- sheet 名常量 ----
SHEET_ZONG = "总表"          # 基础数据表取数 sheet
SHEET_MINGXI = "明细数"       # 目标表更新 sheet
SHEET_DISHU = "底数"          # 目标表更新 sheet

# 基础数据表(源)
BASE_SOURCES = {
    "今年": KEJI_JIN,
    "去年": KEJI_QU,
}

# 目标表(待更新明细数/底数)
TARGET_TABLES = {
    "2年以上欠费去化": QUHUA,
    "2年以上欠费去化-同比分析": QUHUA_TONGI,
    "科技提供-今年": KEJI_JIN,
    "科技提供-去年": KEJI_QU,
}

# 参与复制的 4 个文件名（data\ -> 根目录）。
# 注意：此清单同时为"基础数据表"与"目标表"，复制后用根目录副本做计算/更新。
ALL_FILES = [
    "科技提供-今年.xlsx",
    "科技提供-去年.xlsx",
    "2年以上欠费去化.xlsx",
    "2年以上欠费去化-同比分析.xlsx",
]


def beijing_now() -> datetime:
    """当前北京时间 (Asia/Shanghai, UTC+8)。"""
    return datetime.now(timezone(timedelta(hours=8)))
