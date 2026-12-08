"""
step3_fill_basic_info.py
Step 3 子步骤 1: 将 Step2 生成的待撤场项目及其关键信息，写入
        取数口径文件（撤场项目欠费清单-取数口径 sheet）的基础信息列。

写入前先【联合去重】：用立项台账的【立项编码 + 一级项目业态名称】
去匹配目标表格的【立项编码(col4) + 撤场服务状态(col8)】，两者都相同
才算已存在；组合查不到的才新增。
（同一立项编码可能同时存在"示范区"与非示范区两条记录，
 只按立项编码去重会把另一条漏掉，故必须联合判断。）

写入字段映射（源 已撤场项目.xlsx -> 目标 sheet 列）:
  序号                  -> 当前最大序号 +1 依次递增
  项目名称 (col1)      -> 项目名称
  财务名称 (col2)      -> 项目名称（同项目名称）
  立项编码 (col3)      -> 立项编码
  新增时间 (col5)      -> 当前时间的上个月第一天（如 2026/7/9 -> 2026/6/1）
  区域     (col6)      -> 项目接管所属区域公司名称，去掉“区域公司”四字
  权属     (col7)      -> 获取方式
  撤场服务状态 (col8)  -> 一级项目业态名称
  服务团队 (col9)      -> 接管后服务团队
  撤场时间 (col10)     -> 确认已撤场时间（若源有该列）优先，否则/为空取撤场时间
  关联方类型 (col11)   -> 今年欠费明细.xlsx 的“关联方分类”，按立项编码匹配，
                          同编码多行时取年度最大（时间最新）的一行
  欠费类型 (col12)     -> 业权属性

新增的数据行填充黄色背景，便于追溯。
"""

import os
import shutil
import pandas as pd
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from config import WITHDRAWN_OUT, CONFIG_TARGET, CONFIG_SHEET, ARREARS_DST
from step3_compute_month import target_year_month

# 今年欠费明细 sheet 名（表头在第 3 行，即 header=2）
DETAIL_SHEET = "欠费分类分关联方明细表-管理口径"

# 目标 sheet 基础信息列的 1-based 列号
COL_SEQ = 1       # 序号
COL_NAME = 2       # 项目名称
COL_FIN = 3       # 财务名称
COL_CODE = 4       # 立项编码
COL_ADD_TIME = 5   # 新增时间
COL_REGION = 6     # 区域
COL_OWNER = 7      # 权属
COL_SERVICE = 8    # 撤场服务状态
COL_TEAM = 9       # 服务团队
COL_EXIT = 10      # 撤场时间
COL_RELATED = 11   # 关联方类型
COL_ARREARS = 12   # 欠费类型（单一/多业权）

# 黄色高亮（新增数据标识）
YELLOW = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")


def is_blank(v):
    """判定是否为空：None / NaN / 0 / 1900年前的零日期 都视为空。
    说明：Excel 日期列中的空单元格常被 pandas 读成 0 或 1899/1900 年的零日期。"""
    if v is None:
        return True
    try:
        if pd.isna(v):
            return True
    except (TypeError, ValueError):
        pass
    if isinstance(v, (int, float)) and v == 0:
        return True
    if isinstance(v, datetime) and v.year < 2000:
        return True
    return False


def _norm_code(v):
    """规范化立项编码，用于去重比较：
    - None / NaN / 空字符串 -> None
    - 数字编码去掉浮点尾巴（12345.0 -> 12345）
    保证表格已有编码与本次待写编码按同一规则比较，避免漏判/误判。"""
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    s = str(v).strip()
    if s == "" or s.lower() in ("nan", "none"):
        return None
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s


def _norm_text(v):
    """规范化文本型联合键（业态名称等）：None / NaN -> 空串，其余去首尾空格。
    与目标 sheet 已有行的取值按同一规则比较，避免因空格/空值导致误判。"""
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    return str(v).strip()


def _to_scalar(v):
    """转成可写入的标量，空值视为空字符串。"""
    if is_blank(v):
        return ""
    return v


def run(target_path=None, target_sheet=None, out_path=None, target_month=None):
    """Step 3-1: 写入待撤场项目基础信息（追加标黄行 + col5 新增时间）。

    target_month: 目标月（1-12）；None 时取当前时间的上一个月（与 3-2 一致）。
                  补跑历史月份时必须显式指定，否则新增时间会错写成上个月。

    out_path: 结果输出文件路径。
        - 为 None 时：先复制原始 target_path 到带时间戳的副本，
          写入仅作用于副本，原始文件不动。
        - 指定路径且与 target_path 相同：直接覆盖原始文件（慎用）。
    注意：本步骤是 3-2/3-3 的输入前提（标黄行、新增时间必须先生效），
          必须与后续步骤作用于【同一个文件】，切勿单独跑后另存。
    """
    target_path = target_path or CONFIG_TARGET
    target_sheet = target_sheet or CONFIG_SHEET

    # 解析输出副本路径（用于保护原始文件）
    if out_path is None:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        base, ext = os.path.splitext(target_path)
        out_path = f"{base}_fill_{stamp}{ext}"

    print("=" * 60)
    print(f"Step 3-1: 写入待撤场项目基础信息到 {target_sheet}")
    print("=" * 60)

    # 0) 读取 Step2 筛选出的撤场数据
    #    - 文件不存在（Step2 未跑/未产出）→ 视为无筛选结果；
    #    - 行数为 0（目标月没有新撤场项目）→ 也无行可写。
    #    两种情况都要【保证 out_path 副本存在】：主流程把同一份 out_path
    #    作为参数传给 3-2/Step4，若此处不生成副本，后续步骤会因找不到
    #    输入文件而整个中断（历史行的月份重算也会一起丢失）。
    try:
        src = pd.read_excel(WITHDRAWN_OUT)
    except FileNotFoundError:
        print(f"  [WARNING] 未找到筛选出的撤场数据文件（{WITHDRAWN_OUT}），视为无新增。")
        src = None
    if src is None:
        n_new = 0
    else:
        n_new = len(src)
        print(f"  待撤场项目行数: {n_new}")

    # 1) 保护原始文件：未指定输出时，先复制一份副本，后续只读/写副本。
    if os.path.abspath(out_path) != os.path.abspath(target_path):
        try:
            shutil.copy2(target_path, out_path)
            print(f"  [保护] 已复制原始文件到副本，写入仅作用于副本（原文件不动）:")
            print(f"           {out_path}")
        except Exception as e:
            print(f"  [ERROR] 复制副本失败: {e}")
            return
    else:
        print(f"  [警告] out_path 与原始文件相同，将直接覆盖原始文件: {target_path}")

    if n_new == 0:
        print("  [提示] 目标月无新增撤场项目，本步骤不写入任何行，"
              "但副本已生成，后续 3-2/Step4 可正常计算存量行。")
        print("\nStep 3-1 完成（无新增行）。\n")
        return
    # 必填列检查（兼容新旧台账）：
    #   旧台账有"确认已撤场时间"列，新台账没有，因此该列不作为必填，
    #   存在则优先使用，不存在则直接用"撤场时间"。
    for need in ["立项编码", "项目名称", "获取方式", "一级项目业态名称",
                  "接管后服务团队", "撤场时间", "业权属性",
                  "项目接管所属区域公司名称"]:
        if need not in src.columns:
            print(f"  [ERROR] 源文件缺少列: {need}")
            return
    has_confirm = "确认已撤场时间" in src.columns

    # 1.1) 新增时间：目标月的第一天（默认当前时间的上一个月，与 3-2 保持一致）
    year_for_add = target_year_month()[0]
    month_for_add = int(target_month) if target_month is not None else target_year_month()[1]
    add_time = datetime(year_for_add, month_for_add, 1)
    print(f"  新增时间统一取: {add_time.strftime('%Y/%m/%d')}（目标月第一天）")

    # 1.2) 关联方类型映射：今年欠费明细.xlsx -> 按立项编码匹配，取年度最新
    related_map = {}
    try:
        detail = pd.read_excel(ARREARS_DST, sheet_name=DETAIL_SHEET, header=2)
        for c in ["立项编码", "年度", "关联方分类"]:
            if c not in detail.columns:
                raise KeyError(c)
        # 年度列可能是 "2026年" 这种带"年"字的文本，先去"年"再转数值，
        # 否则 pd.to_numeric 会全部变成 NaN，导致 dropna 误删所有行。
        detail["年度"] = (
            detail["年度"].astype(str).str.replace("年", "", regex=False).str.strip()
        )
        detail["年度"] = pd.to_numeric(detail["年度"], errors="coerce")
        detail = detail.dropna(subset=["立项编码", "年度"])
        # 年度降序，取每个立项编码的第一条（年度最大）
        detail = detail.sort_values("年度", ascending=False)
        latest = detail.drop_duplicates(subset=["立项编码"], keep="first")
        for code, val in zip(latest["立项编码"], latest["关联方分类"]):
            code = _norm_code(code)
            if code is None:
                continue
            if pd.isna(val) or str(val).strip() == "":
                continue
            related_map[code] = str(val).strip()
        print(f"  今年欠费明细读取成功，可匹配 {len(related_map)} 个立项编码的关联方类型。")
    except FileNotFoundError:
        print(f"  [WARNING] 今年欠费明细不存在（{ARREARS_DST}），关联方类型留空。")
    except Exception as e:
        print(f"  [WARNING] 读取今年欠费明细失败，关联方类型留空: {e}")

    # 1.5) 预读缓存值：已有行中所有列都可能是公式（如 VLOOKUP），
    #       openpyxl 只存公式不计算；保存后缓存值也会丢失，后续 compute
    #       读到公式字符串会视为 0，导致回款等依赖上月值的计算全部错误。
    #       因此必须在此处：先用 data_only=True 取得缓存值，再用正常模式
    #       打开后把所有公式替换为缓存值（数值单元格原样保留），最终
    #       _fill_ 文件不再包含任何公式。
    print("  [公式→值] 预读已有数据行所有列的缓存值...")
    cache_vals = {}  # {(row, col): cached_value}
    cash_total = 0
    try:
        wb_cache = load_workbook(out_path, data_only=True)
        ws_cache = wb_cache[target_sheet]
        for r in range(3, ws_cache.max_row + 1):
            for c in range(1, ws_cache.max_column + 1):
                v = ws_cache.cell(row=r, column=c).value
                if v is not None:
                    cache_vals[(r, c)] = v
                    cash_total += 1
        wb_cache.close()
        print(f"  [公式→值] 缓存 {cash_total} 个单元格值，待替换公式。")
    except Exception as e:
        print(f"  [WARNING] 预读缓存值失败，跳过公式转换: {e}")

    # 2) 打开目标文件（副本，正常模式用于写入）
    try:
        wb = load_workbook(out_path)
    except FileNotFoundError:
        print(f"  [ERROR] 目标文件不存在: {out_path}")
        return
    if target_sheet not in wb.sheetnames:
        print(f"  [ERROR] sheet 不存在: {target_sheet}（现有: {wb.sheetnames}）")
        return
    ws = wb[target_sheet]

    # 2.5) 将已有行中的所有公式单元格替换为缓存值，数值单元格不动
    fixed = 0
    for (r, c), val in cache_vals.items():
        cell = ws.cell(row=r, column=c)
        if isinstance(cell.value, str) and str(cell.value).startswith('='):
            cell.value = val
            fixed += 1
    if fixed:
        print(f"  [公式→值] 已转换 {fixed} 个公式单元格为值。")

    # 3) 计算当前最大序号（数据从第 3 行起，即 row>=3；前两行为双层表头），
    #    并收集已有行的【联合去重键】(立项编码, 撤场服务状态)：
    #    对应源侧的 (立项编码, 一级项目业态名称)，两者都相同才算已存在。
    max_seq = 0
    existing_keys = set()
    for r in range(3, ws.max_row + 1):
        v = ws.cell(row=r, column=COL_SEQ).value
        if isinstance(v, (int, float)):
            max_seq = max(max_seq, int(v))
        code_v = _norm_code(ws.cell(row=r, column=COL_CODE).value)
        if code_v:
            status_v = _norm_text(ws.cell(row=r, column=COL_SERVICE).value)
            existing_keys.add((code_v, status_v))
    print(f"  目标 sheet 当前最大序号: {max_seq}")
    print(f"  目标 sheet 已有（立项编码, 撤场服务状态）组合: {len(existing_keys)} 个（用于联合去重）")

    # 4) 逐行写入（联合去重：立项编码 + 一级项目业态名称 已在表格中存在则跳过）
    added = 0
    skipped = 0
    for i, row in src.iterrows():
        # 关联方类型：按立项编码匹配今年欠费明细，取年度最新一行
        code = _norm_code(row["立项编码"]) or ""
        status = _norm_text(row["一级项目业态名称"])
        key = (code, status)

        # 联合去重：(立项编码, 业态) 组合已存在 -> 不增加
        if code and key in existing_keys:
            print(f"  [跳过] 立项编码 {code} + 业态「{status}」"
                  f"（{row['项目名称']}）已存在于表格中，不重复增加")
            skipped += 1
            continue

        new_seq = max_seq + added + 1
        # 撤场时间：优先取"确认已撤场时间"（若存在该列），为空则取"撤场时间"
        exit_time = row["撤场时间"]
        if has_confirm:
            confirm_time = row["确认已撤场时间"]
            if not is_blank(confirm_time):
                exit_time = confirm_time
        exit_time = _to_scalar(exit_time)

        # 区域：项目接管所属区域公司名称，去掉"区域公司"四字
        region = _to_scalar(row["项目接管所属区域公司名称"])
        if isinstance(region, str):
            region = region.replace("区域公司", "")

        related = related_map.get(code, "")

        values = {
            COL_SEQ: new_seq,
            COL_NAME: _to_scalar(row["项目名称"]),
            COL_FIN: _to_scalar(row["项目名称"]),
            COL_CODE: _to_scalar(row["立项编码"]),
            COL_ADD_TIME: add_time,
            COL_REGION: region,
            COL_OWNER: _to_scalar(row["获取方式"]),
            COL_SERVICE: _to_scalar(row["一级项目业态名称"]),
            COL_TEAM: _to_scalar(row["接管后服务团队"]),
            COL_EXIT: exit_time,
            COL_RELATED: related,
            COL_ARREARS: _to_scalar(row["业权属性"]),
        }

        target_row = ws.max_row + 1
        for col, val in values.items():
            cell = ws.cell(row=target_row, column=col, value=val)
            cell.fill = YELLOW
        added += 1
        # 写入后立即登记，保证同一批次内的重复组合也不会被写两遍
        if code:
            existing_keys.add(key)

    # 5) 保存
    try:
        wb.save(out_path)
        print(f"  成功写入 {added} 行（序号 {max_seq + 1} ~ {max_seq + added}），已标黄。")
        if skipped:
            print(f"  [去重跳过] {skipped} 行：（立项编码 + 业态）组合已存在于表格中，未重复增加。")
        print(f"  已保存至副本: {out_path}")
        print(f"  原始文件未改动: {target_path}")
    except PermissionError:
        print(f"  [WARNING] 无法写入（可能被 Excel 占用），请关闭后重试: {out_path}")
    print("\nStep 3-1 完成。\n")


if __name__ == "__main__":
    run()
