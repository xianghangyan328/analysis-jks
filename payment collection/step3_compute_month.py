"""
step3_compute_month.py
Step 3 子步骤 2: 计算"撤场项目欠费清单-取数口径"sheet 中
【之前已经有的项目数据】的"截至上一个月欠费数据"各列。

====================================================================
用户当前已说明的规则（先记下来，各列计算逻辑后续再给）
====================================================================
1) 目标 sheet 表头为双层：
   第 1 行：大类（如 "截止6月欠费数据"、"截止2025年12月欠费数据"）
   第 2 行：子列（小业主 / 大业主 / 其中：示范区 / X月总欠费 /
                         X月回款金额 / 大业主回款 / 小业主回款 / X月新增欠费）
   数据从第 3 行起。

2) 每个月对应一个数据块（标准 8 列；"截止2025年12月欠费数据"为旧块仅 4 列：
   小业主 / 大业主 / 其中：示范区 / 12月总欠费）。

3) 需要计算的不是全部月份，而是【上一个月】的数据块：
   例如今天是 2026-07，则计算 2026-06，即 "截止6月欠费数据" 这一块；
   今天是 2026-01，则计算 2025-12，即 "截止2025年12月欠费数据"。

4) 所有数据行（含 Step3-1 新增标黄行）都参与计算月块的 8 列取值；
   【标黄行（本次新增项目）特殊处理】：
   - 其所有"早于计算月"的历史数据块中填 '/'（表示当时尚未入表、无数据），
     计算月块及之后正常计算；
   - 公式中引用到 '/' 时按 0 处理（读值逻辑：非数字即视为 0）。
   既有（非标黄）行的历史块保持原值不动。

5) 数据块内各子列顺序（偏移 0..width-1）：
   0  小业主
   1  大业主
   2  其中：示范区
   3  X月总欠费
   4  X月回款金额
   5  大业主回款
   6  小业主回款
   7  X月新增欠费
   （旧 4 列块只有 0..3）

6) 各子列的具体计算逻辑用户后续逐列提供，已实现的列在 compute_block() 中
   返回数值，未实现的列返回 None（不写入，避免写错数据）。

7) 数据来源：今年欠费明细.xlsx（sheet "欠费分类分关联方明细表-管理口径"，
   表头在第 3 行）。该 sheet 关键列：
     col3  = 立项编码（一个单元格可能含多个编码，用 "." 分隔）
     col13 = 小业主欠费小计
     col31 = 大业主欠费小计
     col32 = 考核欠费合计
   同一立项编码可能对应多行，需按立项编码汇总（sum）。

8) 已确认的取值逻辑（按服务团队 + 撤场服务状态 区分三类）：
   1) 住宅服务 + 示范区：
      小业主 = 0
      其中：示范区 = 底表"示范区"列合计
      大业主 = 其中：示范区（同上）
   2) 住宅服务 + 非示范区：
      小业主 = 底表"小业主欠费小计"合计
      其中：示范区 = 0
      大业主 = 底表"大业主欠费小计"合计 - "示范区"合计 - "{yy}年{MM}月未到账期"
   3) 政企服务：
      小业主 = 底表"小业主欠费小计"合计
      其中：示范区 = 底表"示范区"列合计
      大业主 = 底表"大业主欠费小计"合计 - "{yy}年{MM}月未到账期"
   X月总欠费（offset 3）：本行 大业主（offset 1）的值 + 小业主（offset 0）的值
       减去"{yyyy}年{MM}月未到账期"追加列的值（未到账期列值 = DAIZHANG_MAP[code]）。
   大业主回款（offset 5）：与 X月回款金额同理（按用户规则）：
       - 本行"加入时间"年月 == 当前计算周期年月（本月新增）：大业主回款 = 0；
       - 否则：上个月数据块中 大业主(offset1) 金额
         减去 本月数据块中 大业主(offset1) 金额（上月块动态定位，不写死月份，
         跨年也正确处理：prev_block_start 由 prev_year/prev_month 定位）；
         计算结果为负时记为 0。
   小业主回款（offset 6）：与大业主回款 / X月回款金额同理（按用户规则）：
       - 本行"加入时间"年月 == 当前计算周期年月（本月新增）：小业主回款 = 0；
       - 否则：上个月数据块中 小业主(offset0) 金额
         减去 本月数据块中 小业主(offset0) 金额（动态定位，跨年也正确）；
         计算结果为负时记为 0。
   X月回款金额（offset 4）：若本行"加入时间"年月 == 当前计算周期年月
       （本月新增），则 = 0；否则 = 上一个月数据块 总欠费(offset3)
       减去 本月总欠费(offset3)（上月块动态定位，跨年也正确）；
       计算结果为负时记为 0。
   X月新增欠费（offset 7）：按本行"新增时间"(col5) 与【当前计算周期
       (year,month)】比较动态判断（不写死月份）：
       - 新增时间年月 == 计算周期年月（本月新增）：值 = 本月总欠费(offset3)；
       - 否则（之前新增）：
          a) 本月总欠费 == 0：值 = 0；
          b) 本月总欠费 != 0：值 = 本月总欠费(offset3) − 上月总欠费(offset3)，
             为负记 0。
   未到账期（表格最右追加列，[3-3]）：列名"{yyyy}年{MM}月未到账期"（计算月），
       按立项编码匹配今年欠费明细，取"其中：大业主未到账期金额"（col33）合计；
       同名列已存在则复用更新（幂等，可重跑）。
   总欠费（表格最右追加列，[3-3]）：列名"{MM}月总欠费"，值取本行
       "X月总欠费"(offset3) 复制过来（即当前计算月总欠费）。
====================================================================
"""

import datetime
import os
import shutil
import pandas as pd
from openpyxl import load_workbook
from config import CONFIG_TARGET, CONFIG_SHEET, ARREARS_DST

# 今年欠费明细 sheet 名（表头在第 3 行，即 header=2）
DETAIL_SHEET = "欠费分类分关联方明细表-管理口径"

# 逐列实现中：compute_block 已实现的列返回数值，未实现的列返回 None（不写入）。
# 因此脚本始终可安全运行，已给逻辑的列才会被写出。

# 目标 sheet 基础信息列（1-based）
COL_SEQ = 1          # 序号
COL_CODE = 4         # 立项编码
COL_ADD_TIME = 5     # 新增时间（Step3-1 写入，取计算月第一天，如算6月=2026/6/1）
COL_SERVICE_STATUS = 8  # 撤场服务状态
COL_TEAM = 9           # 服务团队
YELLOW_RGB = "FFFF00"  # Step3-1 新增行黄色填充标识

# 从今年欠费明细预构建的映射（立项编码 -> 合计值），在 run() 中填充
XIAOYE_MAP = {}      # 小业主欠费小计 合计（按立项编码汇总，已处理单元格内多编码）
SHIFAN_MAP = {}      # 示范区 合计（明细表 S 列 / 第19列"示范区"，按立项编码汇总）
DAIZHANG_MAP = {}    # 大业主未到账期金额 合计（明细表 col33"其中：大业主未到账期金额"）
DAYE_MAP = {}        # 大业主欠费小计 合计（明细表 col31，按立项编码汇总）

# 数据块内子列偏移
SUB_XIAOYEZHU = 0    # 小业主
SUB_DAYEZHU = 1       # 大业主
SUB_SHIFANQU = 2       # 其中：示范区
SUB_ZONG_QIANFEI = 3  # X月总欠费
SUB_HUIKUAN = 4        # X月回款金额
SUB_DAYE_HUIKUAN = 5  # 大业主回款
SUB_XIAOYE_HUIKUAN = 6 # 小业主回款
SUB_XINZENG = 7        # X月新增欠费


def target_year_month(now=None):
    """返回需要计算的 (年, 月) = 当前时间的上一个月。"""
    now = now or datetime.datetime.now()
    y, m = now.year, now.month - 1
    if m == 0:
        y, m = y - 1, 12
    return y, m


def find_month_block(ws, year, month):
    """在第 1 行查找目标月数据块起始列。返回列号或 None。"""
    candidates = [f"截止{month}月欠费数据",
                  f"截止{year}年{month}月欠费数据"]
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=c).value
        if v is None:
            continue
        s = str(v).strip()
        if s in candidates:
            return c
    return None


def list_month_blocks(ws):
    """列出第 1 行所有"截止X月欠费数据"数据块，按列升序返回
    [(start_col, width), ...]。用于标黄行"早于计算月的历史块填 '/'"。
    """
    blocks = []
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=c).value
        if v is None:
            continue
        s = str(v).strip()
        if "截止" in s and "欠费数据" in s:
            blocks.append((c, detect_block_width(ws, c)))
    return sorted(blocks)


def detect_block_width(ws, block_start):
    """判断数据块宽度：标准 8 列；若第 5 个子位(row2)不是回款类，则为旧 4 列块。"""
    if block_start + 4 <= ws.max_column:
        v = ws.cell(row=2, column=block_start + 4).value
        if v is not None and "回款金额" in str(v):
            return 8
    return 4


def cell_year_month(value):
    """从单元格值解析 (年, 月)。支持 datetime / 'YYYY/M/D' / 'YYYY-MM-DD' 等。
    无法解析返回 None。"""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, (datetime.datetime, datetime.date)):
        return value.year, value.month
    s = str(value).strip()
    if s in ("", "nan", "NaT"):
        return None
    # 尝试按 / 或 - 或 . 分割取前两段
    for sep in ("/", "-", "."):
        if sep in s:
            parts = s.split(sep)
            try:
                y = int(float(parts[0]))
                m = int(float(parts[1]))
                return y, m
            except (ValueError, IndexError):
                continue
    return None


def is_new_row(ws, row):
    """序号列黄色填充 = Step3-1 新增行，跳过。"""
    fill = ws.cell(row=row, column=COL_SEQ).fill
    if fill is not None and fill.fill_type == "solid":
        rgb = fill.fgColor.rgb
        if rgb is not None and str(rgb).endswith(YELLOW_RGB):
            return True
    return False


def build_detail_maps():
    """从今年欠费明细.xlsx 预构建 立项编码 -> 各合计 的映射。

    处理要点：
      - 立项编码列一个单元格可能含多个编码（用 "." 分隔），逐个计入。
      - 同一立项编码可能对应多行，按立项编码汇总（sum）。
    结果写入模块级全局 XIAOYE_MAP 等。
    """
    global XIAOYE_MAP
    XIAOYE_MAP = {}
    try:
        df = pd.read_excel(ARREARS_DST, sheet_name=DETAIL_SHEET, header=2)
    except Exception as e:
        print(f"  [WARNING] 读取今年欠费明细失败，小业主等列将无法取值: {e}")
        return
    for need in ["立项编码", "小业主欠费小计", "示范区", "其中：大业主未到账期金额", "大业主欠费小计"]:
        if need not in df.columns:
            print(f"  [ERROR] 今年欠费明细缺少列: {need}")
            return
    df["小业主欠费小计"] = pd.to_numeric(df["小业主欠费小计"], errors="coerce").fillna(0)
    df["示范区"] = pd.to_numeric(df["示范区"], errors="coerce").fillna(0)
    df["其中：大业主未到账期金额"] = pd.to_numeric(df["其中：大业主未到账期金额"], errors="coerce").fillna(0)
    df["大业主欠费小计"] = pd.to_numeric(df["大业主欠费小计"], errors="coerce").fillna(0)

    for _, row in df.iterrows():
        field = str(row["立项编码"]).strip()
        if field in ("", "nan"):
            continue
        codes = [c.strip() for c in field.split(".") if c.strip()]
        xval = float(row["小业主欠费小计"])
        sval = float(row["示范区"])
        dval = float(row["其中：大业主未到账期金额"])
        dyval = float(row["大业主欠费小计"])
        for code in codes:
            XIAOYE_MAP[code] = XIAOYE_MAP.get(code, 0.0) + xval
            SHIFAN_MAP[code] = SHIFAN_MAP.get(code, 0.0) + sval
            DAIZHANG_MAP[code] = DAIZHANG_MAP.get(code, 0.0) + dval
            DAYE_MAP[code] = DAYE_MAP.get(code, 0.0) + dyval
    print(f"  已构建小业主/示范区/大业主/大业主未到账期映射，覆盖 {len(XIAOYE_MAP)} 个立项编码。")


def compute_block(ws, row, block_start, width, year, month, prev_block_start=None):
    """计算某一行在目标月数据块中各子列的值。

    返回 list，长度 = width，顺序对应块内偏移 0..width-1。
    已实现的列返回数值；未实现的列返回 None（不写入）。
    """
    vals = [None] * width

    # 当前行的立项编码（目标 sheet col4）
    code = ws.cell(row=row, column=COL_CODE).value
    code = str(code).strip() if code is not None else ""

    # ---- 子列 0/1/2: 小业主 / 大业主 / 其中：示范区 ----
    # 新规则（按服务团队 + 撤场服务状态 区分三类）：
    #   1) 住宅服务 + 示范区：小业主=0，示范区=底表示范区合计，大业主=示范区
    #   2) 住宅服务 + 非示范区：小业主=底表小业主欠费小计合计，示范区=0，
    #      大业主=大业主欠费小计合计 - 示范区合计 - YY年MM月未达账期
    #   3) 政企服务：小业主=底表小业主欠费小计合计，示范区=底表示范区合计，
    #      大业主=大业主欠费小计合计 - YY年MM月未达账期
    #   无立项编码时全填 0。
    service_status = str(ws.cell(row=row, column=COL_SERVICE_STATUS).value or "").strip()
    team = str(ws.cell(row=row, column=COL_TEAM).value or "").strip()
    is_shifan = (service_status == "示范区")
    is_zhuzhai = (team == "住宅服务")

    if not code:
        vals[SUB_XIAOYEZHU] = 0
        vals[SUB_SHIFANQU] = 0
        vals[SUB_DAYEZHU] = 0
    elif is_zhuzhai and is_shifan:
        # 住宅服务 + 示范区
        vals[SUB_XIAOYEZHU] = 0
        vals[SUB_SHIFANQU] = round(SHIFAN_MAP.get(code, 0.0), 2)
        vals[SUB_DAYEZHU] = round(vals[SUB_SHIFANQU], 2)
    elif is_zhuzhai and not is_shifan:
        # 住宅服务 + 非示范区
        vals[SUB_XIAOYEZHU] = round(XIAOYE_MAP.get(code, 0.0), 2)
        vals[SUB_SHIFANQU] = 0
        vals[SUB_DAYEZHU] = round(
            DAYE_MAP.get(code, 0.0)
            - SHIFAN_MAP.get(code, 0.0)
            - DAIZHANG_MAP.get(code, 0.0), 2)
    elif team == "政企服务":
        # 政企服务
        vals[SUB_XIAOYEZHU] = round(XIAOYE_MAP.get(code, 0.0), 2)
        vals[SUB_SHIFANQU] = round(SHIFAN_MAP.get(code, 0.0), 2)
        vals[SUB_DAYEZHU] = round(
            DAYE_MAP.get(code, 0.0)
            - DAIZHANG_MAP.get(code, 0.0), 2)
    else:
        vals[SUB_XIAOYEZHU] = 0
        vals[SUB_SHIFANQU] = 0
        vals[SUB_DAYEZHU] = 0

    # ---- 子列 3: X月总欠费 ----
    # 逻辑：大业主(offset 1) + 小业主(offset 0)
    if code:
        vals[SUB_ZONG_QIANFEI] = round(
            (vals[SUB_DAYEZHU] or 0) + (vals[SUB_XIAOYEZHU] or 0), 2)
    else:
        vals[SUB_ZONG_QIANFEI] = 0

    # ---- 子列 5: 大业主回款 ----
    # 逻辑（与 X月回款金额同理，按用户规则）：
    #   - 若本行"加入时间"(COL_ADD_TIME) 年月 == 当前计算周期(year, month)
    #     （即本月新增项目），则 大业主回款 = 0；
    #   - 否则 = 上个月块 大业主(offset1) 金额 − 本月块 大业主(offset1) 金额。
    #   上月大业主金额取自已算好的上个月块单元格（动态定位，跨年也正确：
    #   run() 中 prev_block_start 由 prev_year/prev_month 定位，已处理 1月→上年12月）。
    #   计算结果为负时记为 0。
    prev_daye = 0.0
    if prev_block_start is not None:
        pv = ws.cell(row=row, column=prev_block_start + SUB_DAYEZHU).value
        if isinstance(pv, (int, float)):
            prev_daye = float(pv)
    add_ym = cell_year_month(ws.cell(row=row, column=COL_ADD_TIME).value)
    is_current_month_new = (add_ym == (year, month))
    if code:
        if is_current_month_new:
            vals[SUB_DAYE_HUIKUAN] = 0
        else:
            v = round(prev_daye - (vals[SUB_DAYEZHU] or 0), 2)
            vals[SUB_DAYE_HUIKUAN] = v if v > 0 else 0
    else:
        vals[SUB_DAYE_HUIKUAN] = 0

    # ---- 子列 6: 小业主回款 ----
    # 逻辑（与 大业主回款 / X月回款金额 同理，按用户规则）：
    #   - 若本行"加入时间"年月 == 当前计算周期年月（本月新增），则 小业主回款 = 0；
    #   - 否则 = 上个月数据块中 小业主(offset0) 金额
    #       − 本月数据块中 小业主(offset0) 金额(vals[SUB_XIAOYEZHU])。
    #   上月小业主金额取自已算好的上个月块单元格（动态定位，跨年也正确：
    #   prev_block_start 由 run() 中的 prev_year/prev_month 定位）。
    #   计算结果为负时记为 0。
    prev_xiaoye = 0.0
    if prev_block_start is not None:
        px = ws.cell(row=row, column=prev_block_start + SUB_XIAOYEZHU).value
        if isinstance(px, (int, float)):
            prev_xiaoye = float(px)
    if code:
        if is_current_month_new:
            vals[SUB_XIAOYE_HUIKUAN] = 0
        else:
            v = round(prev_xiaoye - (vals[SUB_XIAOYEZHU] or 0), 2)
            vals[SUB_XIAOYE_HUIKUAN] = v if v > 0 else 0
    else:
        vals[SUB_XIAOYE_HUIKUAN] = 0

    # ---- 子列 4: X月回款金额 ----
    # 逻辑（按用户新规则）：
    #   - 若本行"加入时间"(COL_ADD_TIME) 的年月 == 当前计算周期(year, month)
    #     （即本月新增项目），则 X月回款金额 = 0；
    #   - 否则 = 上一个月数据块中 总欠费(offset3) − 本月总欠费(offset3)。
    #   上月总欠费取自已算好的上个月块单元格（动态定位，跨年由
    #   run() 的 prev_block_start 处理，已覆盖 1月→上年12月）。
    #   若计算结果为负，则记为 0。
    prev_zong = 0.0
    if prev_block_start is not None:
        pz = ws.cell(row=row, column=prev_block_start + SUB_ZONG_QIANFEI).value
        if isinstance(pz, (int, float)):
            prev_zong = float(pz)
    add_ym = cell_year_month(ws.cell(row=row, column=COL_ADD_TIME).value)
    is_current_month_new = (add_ym == (year, month))
    if code:
        if is_current_month_new:
            vals[SUB_HUIKUAN] = 0
        else:
            v = round(prev_zong - (vals[SUB_ZONG_QIANFEI] or 0), 2)
            vals[SUB_HUIKUAN] = v if v > 0 else 0
    else:
        vals[SUB_HUIKUAN] = 0

    # ---- 子列 7: X月新增欠费 ----
    # 逻辑：依据本行"新增时间"(col5) 与【当前计算周期(year,month)】比较：
    #   - 新增时间年月 == 计算周期年月（本月新增）：
    #       X月新增欠费 = 本月总欠费(offset3)
    #   - 否则（之前新增），分两种情况：
    #       a) X月总欠费 == 0：直接取 0；
    #       b) X月总欠费 != 0：总欠费(offset3) − 上月总欠费(offset3)，
    #          差为负则记为 0。
    #   翻年由 prev_block_start 自动处理：run() 中用 prev_year/prev_month
    #   定位上个月块（已覆盖 1月→上年12月），故 X-1月总欠费取数正确。
    #   prev_zong 已在子列4中读出（上月总欠费），此处直接复用。
    add_ym = cell_year_month(ws.cell(row=row, column=COL_ADD_TIME).value)
    is_current_month_new = (add_ym == (year, month))
    cur_zong = vals[SUB_ZONG_QIANFEI] or 0
    if code:
        if is_current_month_new:
            vals[SUB_XINZENG] = round(cur_zong, 2)
        elif cur_zong == 0:
            vals[SUB_XINZENG] = 0
        else:
            v = round(cur_zong - prev_zong, 2)
            vals[SUB_XINZENG] = v if v > 0 else 0
    else:
        vals[SUB_XINZENG] = 0

    return vals


def find_col_by_header(ws, name, row=2):
    """在第 row 行查找指定表头名，返回【最右】匹配列号或 None。

    取最右匹配的原因：
      - "{MM}月总欠费"与月份数据块内的同名子列(offset3)重名，
        最右的才是 3-3 真正追加的成对列；
      - 重跑时也能正确复用最右侧已追加列，避免重复加列（幂等）。
    """
    found = None
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=row, column=c).value
        if v is not None and str(v).strip() == name:
            found = c
    return found


def append_month_cols(ws, year, month, block_start=None, block_width=None):
    """[3-3] 在表格最右追加（或复用已存在）两列：
        {year}年{month}月未到账期 -> 按立项编码匹配今年欠费明细，
            取"其中：大业主未到账期金额"合计；
        {month}月总欠费           -> 取本行"X月总欠费"(offset3) 的值复制过来
            （即当前计算月的总欠费，当前计算月 = 当前时间上一个月）。
    若同名列已存在（且不在月份数据块内）则复用并更新其值（幂等，可重跑不重复加列）。

    注意：{month}月总欠费 与月份数据块内的同名子列(offset3)重名，
        find_col_by_header 现返回【最右】匹配，故重跑时能复用最右侧已追加列；
        但若当前仅命中块内子列(尚未追加过)，需跳过它强制追加到末尾，
        否则会误写回月份块子列、且表格末尾缺失独立成对列（即"只有1列"的问题）。
    """
    name_daizhang = f"{year}年{month}月未到账期"
    name_zong = f"{month}月总欠费"

    col_daizhang = find_col_by_header(ws, name_daizhang)
    col_zong = find_col_by_header(ws, name_zong)
    # 若找到的"总欠费"列正好落在月份数据块内（与 3-2 生成的子列重名），
    # 那不是 3-3 的追加成对列，忽略，强制在末尾新增。
    if (col_zong is not None and block_start is not None
            and block_width is not None
            and block_start <= col_zong < block_start + block_width):
        col_zong = None

    if col_daizhang is None:
        col_daizhang = ws.max_column + 1
        ws.cell(row=2, column=col_daizhang, value=name_daizhang)
        # 第 1 行对应位置留空（与既有"未到账期/总欠费"成对列一致）
    if col_zong is None:
        col_zong = ws.max_column + 1
        ws.cell(row=2, column=col_zong, value=name_zong)

    filled = 0
    for r in range(3, ws.max_row + 1):
        seq = ws.cell(row=r, column=COL_SEQ).value
        if not isinstance(seq, (int, float)):
            continue
        # 不再跳过标黄(新增)行：3-2 已为新增行计算月份块(offset3 总欠费)，
        # 且新增行也有立项编码可匹配未到账期，故两列均应按编码填充（与既有行一致）。
        code = ws.cell(row=r, column=COL_CODE).value
        code = str(code).strip() if code is not None else ""
        if code:
            ws.cell(row=r, column=col_daizhang,
                    value=round(DAIZHANG_MAP.get(code, 0.0), 2))
        else:
            ws.cell(row=r, column=col_daizhang, value=0)
        # 总欠费列：复制本行"X月总欠费"(offset3) 的值（当前计算月总欠费）
        if block_start is not None:
            zq = ws.cell(row=r, column=block_start + SUB_ZONG_QIANFEI).value
            ws.cell(row=r, column=col_zong,
                    value=round(float(zq), 2) if isinstance(zq, (int, float)) else 0)
        filled += 1

    print(f"  [3-3] 未到账期列: {name_daizhang} (col{col_daizhang})，"
          f"总欠费列: {name_zong} (col{col_zong})，已填 {filled} 行（未到账期+总欠费）。")


def find_latest_fill_copy():
    """在 CONFIG_TARGET 同目录查找最新的 3-1(_fill_) 副本。

    返回最新文件的绝对路径；找不到返回 None。
    仅匹配纯 3-1 副本（文件名前缀 "{原名}_fill_" 且不含 "_computed_"），
    排除 3-2/3-3 自身产出的 "_fill_…_computed_…" 文件，避免串错。
    """
    base_name = os.path.basename(CONFIG_TARGET)
    prefix = os.path.splitext(base_name)[0] + "_fill_"
    ext = os.path.splitext(base_name)[1]
    d = os.path.dirname(CONFIG_TARGET)
    if not os.path.isdir(d):
        return None
    candidates = []
    for fn in os.listdir(d):
        if not (fn.startswith(prefix) and fn.endswith(ext)):
            continue
        if "_computed_" in fn:   # 这是 3-2/3-3 的产物，不是 3-1 副本
            continue
        full = os.path.join(d, fn)
        try:
            candidates.append((os.path.getmtime(full), full))
        except OSError:
            continue
    if not candidates:
        return None
    candidates.sort(reverse=True)
    return candidates[0][1]


def run(target_path=None, target_sheet=None, out_path=None, target_month=None):
    """计算目标月欠费数据并写入。

    target_month: 目标月（1-12）；None 时取当前时间的上一个月。
                  补跑历史月份时必须显式指定（并由 payment_collection.py
                  统一透传给 3-1 / 3-2 / Step4，保证三者口径一致）。

    out_path: 结果输出文件路径。
        - 为 None 时：先把原始 target_path 复制一份带时间戳的副本
          （{原名}_computed_{YYYYMMDD_HHMMSS}.xlsx），所有计算与保存
          仅作用于副本，原始 Excel 文件完全不动。
        - 指定路径且与 target_path 相同：会直接覆盖原始文件（慎用）。

    自动串联：调用方未显式指定 target_path（例如直接 `python step3_compute_month.py`）
        时，自动在 CONFIG_TARGET 同目录查找最新的 3-1(_fill_) 副本作为输入，
        保证 3-2/3-3 与 3-1 作用于同一文件，避免单独跑本步骤导致新增行丢失。
        主流程 payment_collection.py 会显式传入 work_path，不受此影响。
    """
    if target_path is None:
        auto = find_latest_fill_copy()
        if auto is not None:
            print(f"  [自动串联] 未指定 target_path，自动采用最新 3-1 副本(含新增行):")
            print(f"           {auto}")
            target_path = auto
    target_path = target_path or CONFIG_TARGET
    target_sheet = target_sheet or CONFIG_SHEET

    # 保护原始文件：未指定输出时，先复制一份副本，后续只读/写副本。
    if out_path is None:
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        base, ext = os.path.splitext(target_path)
        out_path = f"{base}_computed_{stamp}{ext}"
    if os.path.abspath(out_path) != os.path.abspath(target_path):
        try:
            shutil.copy2(target_path, out_path)
            print(f"  [保护] 已复制原始文件到副本，计算仅作用于副本（原文件不动）:")
            print(f"           {out_path}")
        except Exception as e:
            print(f"  [ERROR] 复制副本失败: {e}")
            return
    else:
        print(f"  [警告] out_path 与原始文件相同，将直接覆盖原始文件: {target_path}")

    print("=" * 60)
    print(f"Step 3-2/3-3: 计算上月欠费数据（填月份块 + 追加未到账期/总欠费列） ({target_sheet})")
    print("=" * 60)

    year, month = target_year_month()
    if target_month is not None:
        month = int(target_month)
    tm_tag = "（命令行指定）" if target_month is not None else "（当前时间的上一个月）"
    print(f"  当前时间: {datetime.datetime.now():%Y-%m-%d %H:%M}  ->  "
          f"目标月: {year}年{month}月 {tm_tag}")

    # 预读缓存值：月份数据块中可能有 VLOOKUP 公式，openpyxl 不计算公式，
    #   后续读上月值（如回款计算依赖上月总欠费）会拿到公式字符串而非数值。
    #   先用 data_only=True 取得缓存值，再写回替换掉公式，兼容既有数值和公式。
    print("  [公式→值] 预读所有月份数据块缓存值...")
    cache_vals = {}  # {(row, col): cached_value}
    try:
        wb_cache = load_workbook(out_path, data_only=True)
        ws_cache = wb_cache[target_sheet]
        all_blocks_cache = list_month_blocks(ws_cache)
        for r in range(3, ws_cache.max_row + 1):
            for (b_start, b_w) in all_blocks_cache:
                for i in range(b_w):
                    v = ws_cache.cell(row=r, column=b_start + i).value
                    if v is not None:
                        cache_vals[(r, b_start + i)] = v
        wb_cache.close()
        print(f"  [公式→值] 缓存 {len(cache_vals)} 个单元格值，待替换公式。")
    except Exception as e:
        print(f"  [WARNING] 预读缓存值失败: {e}")

    try:
        wb = load_workbook(out_path)
    except FileNotFoundError:
        print(f"  [ERROR] 目标文件不存在: {out_path}")
        return
    if target_sheet not in wb.sheetnames:
        print(f"  [ERROR] sheet 不存在: {target_sheet}（现有: {wb.sheetnames}）")
        return
    ws = wb[target_sheet]

    # 将月份数据块中的公式单元格替换为缓存值，数值单元格保持不变
    if cache_vals:
        fixed = 0
        for (r, c), val in cache_vals.items():
            cell = ws.cell(row=r, column=c)
            if isinstance(cell.value, str) and str(cell.value).startswith('='):
                cell.value = val
                fixed += 1
        if fixed:
            print(f"  [公式→值] 已转换 {fixed} 个公式为值。")

    block_start = find_month_block(ws, year, month)
    if block_start is None:
        print(f"  [ERROR] 未在第 1 行找到 \"截止{month}月欠费数据\" 数据块。")
        return
    width = detect_block_width(ws, block_start)
    sub_headers = [ws.cell(row=2, column=block_start + i).value for i in range(width)]
    print(f"  数据块起始列: {block_start}，宽度: {width}")
    print(f"  子列: {[str(h) for h in sub_headers]}")

    # 上一个月（用于"大业主回款"等取上月金额，动态定位不写死）
    prev_year, prev_month = (year - 1, 12) if month == 1 else (year, month - 1)
    prev_block_start = find_month_block(ws, prev_year, prev_month)
    if prev_block_start is None:
        print(f"  [提示] 未找到上月({prev_year}年{prev_month}月)数据块，"
              f"大业主回款等将按上月大业主=0 处理。")
    else:
        print(f"  上月数据块: {prev_year}年{prev_month}月 (col{prev_block_start})")

    # 预构建明细表映射（立项编码 -> 各合计）
    build_detail_maps()

    # 列出所有数据块（按列升序），供标黄行"早于计算月的历史块填 '/'"
    all_blocks = list_month_blocks(ws)

    # 顺序自检：本步骤依赖 3-1（step3_fill_basic_info）先写好的标黄行与
    #   新增时间(col5)。若当前文件里一条标黄行都没有，多半是没先跑 3-1、
    #   或单独跑了本步骤（跳过了 3-1），此时"本月新增/往月"判断与历史块
    #   填"/"逻辑会失效，计算结果错误。给出醒目警告。
    yellow_count = sum(
        1 for r in range(3, ws.max_row + 1)
        if isinstance(ws.cell(row=r, column=COL_SEQ).value, (int, float))
        and is_new_row(ws, r)
    )
    if yellow_count == 0:
        print(f"  [⚠ 顺序警告] 当前文件未检测到 3-1 标黄行（本月新增项目）。")
        print(f"      本步骤依赖 3-1 的标黄行与新增时间(col5)；请确认已先执行")
        print(f"      step3_fill_basic_info（3-1），并通过主流程 payment_collection.py")
        print(f"      串联执行，避免单独跑本步骤导致结果错误。")

    # 遍历所有数据行（第 3 行起，跳过空行；标黄行也参与计算月块）
    processed = 0
    updated = 0
    for r in range(3, ws.max_row + 1):
        seq = ws.cell(row=r, column=COL_SEQ).value
        if not isinstance(seq, (int, float)):
            continue  # 空行 / 非数据行
        is_new = is_new_row(ws, r)

        # 标黄行（本月新增项目）：其"早于计算月"的所有历史数据块填 '/'
        #   （表示该项目当时尚未入表、无数据）；计算月块及之后正常计算。
        #   公式中引用到 '/' 时按 0 处理（compute_block 读值：非数字即视为 0）。
        if is_new:
            for (b_start, b_w) in all_blocks:
                if b_start < block_start:
                    for i in range(b_w):
                        ws.cell(row=r, column=b_start + i, value="/")

        processed += 1

        vals = compute_block(ws, r, block_start, width, year, month, prev_block_start)
        wrote = 0
        for i, v in enumerate(vals):
            if v is None:
                continue
            ws.cell(row=r, column=block_start + i, value=v)
            wrote += 1
        if wrote:
            updated += 1

    # [3-3] 追加（或复用）未到账期/总欠费两列（针对计算月）
    append_month_cols(ws, year, month, block_start, width)

    print(f"  数据行（待计算，含本次新增标黄行）: {processed}")
    try:
        wb.save(out_path)
        print(f"  成功写入 {updated} 行的 {month}月欠费数据块（仅已实现的列），"
              f"标黄行早于 {month}月的历史块已填 '/'，并追加/更新未到账期列。")
        print(f"  已保存至副本: {out_path}")
        print(f"  原始文件未改动: {target_path}")
    except PermissionError:
        print(f"  [WARNING] 无法写入（可能被 Excel 占用），请关闭后重试: {out_path}")
    print("\nStep 3-2/3-3 完成。\n")


if __name__ == "__main__":
    run()
