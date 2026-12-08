"""
共享路径配置
"""

import os

# 工作目录
WORKSPACE_DIR = r"C:\Users\admin\CodeBuddy\AI Analysis\payment collection"
DATASOURCE_DIR = r"D:\sandbox\analysis\payment collection\datasource"

# 源文件路径
ARREARS_SRC = r"D:\sandbox\analysis\profit\data\今年欠费明细.xlsx"
LEDGER_SRC = r"D:\sandbox\analysis\profit\translation\立项台账.xlsx"

# 目标文件路径
ARREARS_DST = os.path.join(DATASOURCE_DIR, "今年欠费明细.xlsx")
LEDGER_DST = os.path.join(DATASOURCE_DIR, "立项台账.xlsx")

# 中间输出
WITHDRAWN_OUT = os.path.join(DATASOURCE_DIR, "已撤场项目.xlsx")

# 取数口径目标文件（含取数口径）
CONFIG_TARGET = os.path.join(DATASOURCE_DIR, "撤场项目欠费清单（含取数口径）.xlsx")
CONFIG_SHEET = "撤场项目欠费清单-取数口径"

# Step 4: 小业主债权出售项目清单（每行一个立项编码，以 | 结尾）
SOLD_LIST = os.path.join(DATASOURCE_DIR, "小业主债权出售项目清单.txt")

# Step 5: 大业主债权出售项目清单（格式与小业主清单相同）
SOLD_LIST_DAYE = os.path.join(DATASOURCE_DIR, "大业主债权出售项目清单.txt")
