# -*- coding: utf-8 -*-
"""
step4_zero_small_owner.py
Step 4: 小业主债权出售项目处理

需求（用户规则）：
  datasource 目录下 小业主债权出售项目清单.txt 记录了一些立项编码（每行一个，
  以 | 结尾，可能有重复）。对这些项目（通过立项编码在计算好的 compute 文件中匹配）：
    1) 将"今年 1 月 ~ 目标月"每个月数据块中的【小业主】金额全部置为 0；
       （目标月 = 当前时间上一个月，与 3-2/3-3 计算月一致；
         例：目标月为 3 月时，调整 1 月、2 月、3 月三个块）
    2) 重新计算【X月总欠费】= 当月小业主 + 当月大业主（小业主已置 0，
       故 = 当月大业主）。
  跨年旧块（如"截止2025年12月欠费数据"）不属于今年 1~目标月，不处理。

  同时尽量同步更新表格最右侧追加的"{M}月总欠费"列（3-3 生成的独立列，
  与块内总欠费保持一致；若某月追加列不存在则跳过）。

  ★ 衍生列同步重算（本步骤的关键要求）：
    上面 1)/2) 改动后，块内还有三列是"本月 vs 上月"的差值口径
    （与 step3_compute_month.compute_block 同源），若不跟着重算，
    表格会自相矛盾 —— 典型症状：某项目 8月新增欠费残留着小业主置零前的
    旧值（如永州金科桃李郡 8月新增欠费 = 7,850,163.49，而 8月总欠费已被
    重算为 878,056.66，实际应为 0）。因此必须一并重算：
      - X月回款金额(offset 4) = max(上月总欠费 − 本月总欠费, 0)
      - 小业主回款   (offset 6) = max(上月小业主 − 本月小业主, 0)
      - X月新增欠费  (offset 7) = 见 recalc_derived() 说明
    ★ 上月基准口径（2026-11-12 用户确认）：一律取【置零后的表格现值】——
    视同小业主/大业主从未欠费，回款不会因债权出售被虚增。
    （历史版本曾用"置零前快照"，在历史块首次置零时会把出售金额
     逐月重复体现为回款，已废弃。）

输入：
  - D:\\sandbox\\analysis\\payment collection\\datasource\\小业主债权出售项目清单.txt
  - 计算好的 compute 文件（step3_compute_month 的输出；未指定时自动取最新
    _computed_ 文件，与 3-2/3-3 自动串联模式一致）
输出：
  - 副本 {原名}_sold_{YYYYMMDD_HHMMSS}.xlsx（默认，原始 compute 文件不动）
  - 或 out_path 与 target_path 相同时直接覆盖（主流程 payment_collection.py
    传入 work_path 时）
"""

import datetime
import os
import re
import shutil

from openpyxl import load_workbook

from config import CONFIG_TARGET, CONFIG_SHEET, DATASOURCE_DIR, SOLD_LIST, SOLD_LIST_DAYE
from step3_compute_month import (
    detect_block_width,
    find_col_by_header,
    target_year_month,
    cell_year_month,
    SUB_XIAOYEZHU,
    SUB_DAYEZHU,
    SUB_ZONG_QIANFEI,
    SUB_HUIKUAN,
    SUB_DAYE_HUIKUAN,
    SUB_XIAOYE_HUIKUAN,
    SUB_XINZENG,
)

COL_CODE = 4   # 立项编码列（1-based，与 3-2 一致）
COL_SEQ = 1    # 序号列（1-based，用于跳过空行）
COL_ADD_TIME = 5   # 新增时间（与 3-2 一致，用于"本月新增"判定）

# ── 债权出售处理对象配置 ──
# 'xiao' = Step 4 小业主置零；'daye' = Step 5 大业主置零。逻辑完全同构，只换对象。
OWNER_KINDS = {
    "xiao": {
        "label": "小业主",
        "step_label": "Step 4",
        "zero_sub": SUB_XIAOYEZHU,           # 置 0 的子列
        "keep_sub": SUB_DAYEZHU,             # 重算总欠费时保留的子列
        "owner_hk_sub": SUB_XIAOYE_HUIKUAN,  # 对应的"X业主回款"衍生列
        "list_path": SOLD_LIST,
        "suffix": "_sold_",                  # 单跑时的副本后缀
    },
    "daye": {
        "label": "大业主",
        "step_label": "Step 5",
        "zero_sub": SUB_DAYEZHU,
        "keep_sub": SUB_XIAOYEZHU,
        "owner_hk_sub": SUB_DAYE_HUIKUAN,
        "list_path": SOLD_LIST_DAYE,
        "suffix": "_sold_daye_",
    },
}


def load_sold_codes(txt_path):
    """读取小业主债权出售项目清单.txt，返回规范化后的立项编码集合（自动去重）。"""
    codes = set()
    with open(txt_path, "r", encoding="utf-8") as f:
        for line in f:
            for part in line.split("|"):
                code = part.strip()
                if code:
                    codes.add(code)
    return codes


def norm_code(v):
    """规范化立项编码（与 3-1/3-3 同规则：去空、去 .0 尾巴）。"""
    if v is None:
        return ""
    s = str(v).strip()
    if not s or s.lower() == "nan":
        return ""
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s


def parse_block_ym(title):
    """从块标题解析 (年, 月)：
       '截止2025年12月欠费数据' -> (2025, 12)
       '截止7月欠费数据'       -> (None, 7)   （年由目标年补充）
       无法解析返回 None。"""
    m = re.match(r"截止(\d{4})年(\d{1,2})月欠费数据", title)
    if m:
        return int(m.group(1)), int(m.group(2))
    m = re.match(r"截止(\d{1,2})月欠费数据", title)
    if m:
        return None, int(m.group(1))
    return None


def list_month_blocks_with_ym(ws, target_year):
    """返回所有月份数据块 [(start_col, width, year, month), ...]。
    不带年份的块视为目标年份（今年）的块。"""
    blocks = []
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=c).value
        if v is None:
            continue
        s = str(v).strip()
        if "截止" in s and "欠费数据" in s:
            ym = parse_block_ym(s)
            if ym is None:
                continue
            year, month = ym
            if year is None:
                year = target_year
            width = detect_block_width(ws, c)
            blocks.append((c, width, year, month))
    return blocks


def read_num(v):
    """读取数值：数字直接返回，字符串尝试转 float，否则按 0。"""
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        try:
            return float(v.strip())
        except (ValueError, TypeError):
            return 0.0
    return 0.0


def find_prev_year_dec_block(all_blocks, year):
    """在上一年 12 月数据块中取起始列（作为 1 月块的"上月"），找不到返回 None。"""
    for (c, w, y, m) in all_blocks:
        if y == year - 1 and m == 12:
            return c
    return None


def recalc_derived(ws, row, target_blocks, block_month_of,
                   year, target_month, prev12_start=None, kind=None):
    """重算 【X月回款金额 / X业主回款 / X月新增欠费】 三列。

    前提：调用前本步骤已把 target_blocks 各月份的【置零对象】置 0、
    【X月总欠费】重算为保留子列的值 且写入工作表（本函数直接读取重算后的当前值）。

    参数：
      target_blocks  : [(start_col, width), ...]，须按月份升序
      block_month_of : {start_col: month}
      year, target_month : 目标年月（本步骤的处理月份范围上限）
      prev12_start   : 上一年 12 月块起始列（作为 1 月块的"上月"）
      kind           : OWNER_KINDS 中的一项（置零对象配置）；None 时按小业主

    口径（与 step3_compute_month.compute_block 同源）：
      X月回款金额  (offset4) = max(上月总欠费 − 本月总欠费, 0)
      X业主回款           = max(上月X业主 − 本月X业主, 0)，本月X业主已置 0
      X月新增欠费 (offset7)：
        - 【目标月块】沿用 compute_block 完整规则：
            本行"新增时间"年月 == (year, target_month) → = 本月总欠费（本月新增），
            回款两列随之置 0；否则走下面的差值。
        - 【历史月块(1 ~ target_month-1)】只做差值补充，不再重判"本月新增"，
            避免把手工历史数据（xx月新增欠费=0）误改成整月新增。
        - 差值：本月总欠费 == 0 → 0；否则 max(本月总欠费 − 上月总欠费, 0)

    ★ 上月基准（2026-11-12 用户确认）：一律取【置零后的表格现值】，
    不再用置零前快照——视同置零对象从未欠费，避免债权出售金额
    被逐月重复体现为回款（与 verify_result.py 校验口径一致）。

    返回写入的单元格数。
    """
    if kind is None:
        kind = OWNER_KINDS["xiao"]
    zero_sub = kind["zero_sub"]
    owner_hk_sub = kind["owner_hk_sub"]

    add_ym = cell_year_month(ws.cell(row=row, column=COL_ADD_TIME).value)
    month_to_start = {block_month_of[s]: s for (s, w) in target_blocks}
    changed = 0

    for (b_start, b_w) in target_blocks:
        if b_w < 8:
            continue  # 旧 4 列块没有回款/新增子列，跳过
        b_month = block_month_of[b_start]

        # 本月（已被本步骤重算过的值）
        cur_zong = read_num(ws.cell(row=row, column=b_start + SUB_ZONG_QIANFEI).value)
        cur_owner = read_num(ws.cell(row=row, column=b_start + zero_sub).value)

        # 上月（置零后基准：一律读表格现值。target_blocks 升序处理时
        # 前一个月块已被置零/重算，读到的即置零后值；上年 12 月块
        # 本步骤不动，读到的为原始值）
        prev_start = None
        if b_month == 1:
            prev_start = prev12_start
        else:
            prev_start = month_to_start.get(b_month - 1)
        if prev_start is None:
            prev_zong = 0.0
            prev_owner = 0.0
        else:
            prev_zong = read_num(
                ws.cell(row=row, column=prev_start + SUB_ZONG_QIANFEI).value)
            prev_owner = read_num(
                ws.cell(row=row, column=prev_start + zero_sub).value)

        huikuan = round(max(prev_zong - cur_zong, 0.0), 2)
        owner_hk = round(max(prev_owner - cur_owner, 0.0), 2)

        is_target_month = (b_month == target_month)
        if is_target_month and add_ym == (year, target_month):
            # 本月新增：整月欠费即新增，回款为 0（与 3-2 口径一致）
            xinzeng = round(cur_zong, 2)
            huikuan = 0
            owner_hk = 0
        elif cur_zong == 0:
            xinzeng = 0
        else:
            xinzeng = round(max(cur_zong - prev_zong, 0.0), 2)

        ws.cell(row=row, column=b_start + SUB_HUIKUAN, value=huikuan)
        ws.cell(row=row, column=b_start + owner_hk_sub, value=owner_hk)
        ws.cell(row=row, column=b_start + SUB_XINZENG, value=xinzeng)
        changed += 3
    return changed


def find_latest_compute():
    """在 CONFIG_TARGET 同目录查找最新修改时间的 _computed_ 文件。
    找不到返回 None。"""
    base = os.path.basename(CONFIG_TARGET)
    prefix = os.path.splitext(base)[0]
    ext = os.path.splitext(base)[1]
    d = os.path.dirname(CONFIG_TARGET)
    if not os.path.isdir(d):
        return None
    candidates = []
    for fn in os.listdir(d):
        if fn.startswith(prefix) and fn.endswith(ext) and "_computed_" in fn:
            full = os.path.join(d, fn)
            try:
                candidates.append((os.path.getmtime(full), full))
            except OSError:
                continue
    if not candidates:
        return None
    candidates.sort(reverse=True)
    return candidates[0][1]


def run(target_path=None, out_path=None, target_month=None,
        owner="xiao", step_label="Step 4"):
    """债权出售项目处理（Step 4 小业主 / Step 5 大业主，逻辑同构）。

    owner       : 'xiao' 置零小业主；'daye' 置零大业主（见 OWNER_KINDS）。
    step_label  : 日志中显示的步骤名。
    target_path : 计算好的 compute 文件路径；None 时自动取最新 _computed_ 文件。
    out_path    : 结果输出路径；None 时复制一份 _sold_ 时间戳副本（原始文件不动）。
    target_month: 目标月（1-12）；None 时取当前时间上一个月（与 3-2/3-3 一致）。
    """
    kind = OWNER_KINDS[owner]
    label = kind["label"]
    if step_label == "Step 4":
        step_label = kind["step_label"]
    print("=" * 60)
    print(f"{step_label}: {label}债权出售项目处理")
    print("=" * 60)

    # 1) 读取债权出售清单
    list_path = kind["list_path"]
    if not os.path.exists(list_path):
        print(f"  [ERROR] 清单文件不存在: {list_path}")
        return
    sold_codes = load_sold_codes(list_path)
    print(f"  已读取{label}债权出售项目编码: {len(sold_codes)} 个（去重后）")

    # 2) 定位输入文件
    if target_path is None:
        auto = find_latest_compute()
        if auto is not None:
            print(f"  [自动串联] 未指定 target_path，自动采用最新 compute 文件:")
            print(f"           {auto}")
            target_path = auto
    target_path = target_path or CONFIG_TARGET

    # 3) 保护原始文件：未指定输出时复制 _sold_ 副本
    if out_path is None:
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        base, ext = os.path.splitext(target_path)
        out_path = f"{base}{kind['suffix']}{stamp}{ext}"
    if os.path.abspath(out_path) != os.path.abspath(target_path):
        try:
            shutil.copy2(target_path, out_path)
            print(f"  [保护] 已复制 compute 文件到副本，修改仅作用于副本:")
            print(f"           {out_path}")
        except Exception as e:
            print(f"  [ERROR] 复制副本失败: {e}")
            return
    else:
        print(f"  [警告] out_path 与输入相同，将直接覆盖: {target_path}")

    # 4) 目标月（默认当前时间上一个月）
    year, month = target_year_month()
    if target_month is not None:
        month = int(target_month)
    print(f"  目标月: {year}年{month}月  ->  将调整 1月~{month}月 的{label}金额")

    try:
        wb = load_workbook(out_path)
    except FileNotFoundError:
        print(f"  [ERROR] 文件不存在: {out_path}")
        return
    if CONFIG_SHEET not in wb.sheetnames:
        print(f"  [ERROR] sheet 不存在: {CONFIG_SHEET}（现有: {wb.sheetnames}）")
        return
    ws = wb[CONFIG_SHEET]

    # 5) 筛选今年 1~目标月 的数据块
    all_blocks = list_month_blocks_with_ym(ws, year)
    block_month_of = {s: m for (s, w, y, m) in all_blocks}   # start_col -> month
    target_blocks = [(s, w) for (s, w, y, m) in all_blocks
                     if y == year and 1 <= m <= month]
    target_blocks.sort(key=lambda b: block_month_of[b[0]])   # 按月份升序
    if not target_blocks:
        print(f"  [WARNING] 未找到 {year}年1月~{year}年{month}月 的数据块，无需处理。")
        return
    print(f"  待调整数据块 ({len(target_blocks)} 个):")
    for (s, w) in target_blocks:
        print(f"    col{s} 宽{w} ({block_month_of[s]}月)")

    # 1 月块的"上月"基准 = 上一年 12 月块
    prev12_start = find_prev_year_dec_block(all_blocks, year)
    if prev12_start is None:
        print(f"  [提示] 未找到 {year - 1}年12月数据块，1月的上月基准按 0 处理。")

    # 6) 定位追加列 "{M}月总欠费"（3-3 追加，最右匹配；可能缺失）
    extra_zong_cols = {}   # {month: col}
    for m in range(1, month + 1):
        col = find_col_by_header(ws, f"{m}月总欠费")
        if col is not None:
            extra_zong_cols[m] = col

    # 7) 遍历数据行，匹配清单编码并修改
    modified_rows = 0
    changed_cells = 0
    for r in range(3, ws.max_row + 1):
        seq = ws.cell(row=r, column=COL_SEQ).value
        if not isinstance(seq, (int, float)):
            continue  # 空行/非数据行
        code = norm_code(ws.cell(row=r, column=COL_CODE).value)
        if not code or code not in sold_codes:
            continue

        name = ws.cell(row=r, column=2).value or ""
        modified_rows += 1

        for (b_start, b_w) in target_blocks:
            b_month = block_month_of[b_start]
            # 置零对象置 0（小业主 / 大业主）
            ws.cell(row=r, column=b_start + kind["zero_sub"], value=0)
            changed_cells += 1
            # X月总欠费 = 置零对象(0) + 保留对象
            kept = read_num(ws.cell(row=r, column=b_start + kind["keep_sub"]).value)
            zong = round(kept, 2)
            ws.cell(row=r, column=b_start + SUB_ZONG_QIANFEI, value=zong)
            changed_cells += 1
            # 同步追加列 "{M}月总欠费"（若存在）
            ec = extra_zong_cols.get(b_month)
            if ec is not None:
                ws.cell(row=r, column=ec, value=zong)
                changed_cells += 1

        # 同步重算 X月回款金额 / X业主回款 / X月新增欠费 三列
        # （这三列是"本月 vs 上月"差值口径，置零后必须跟着改，
        #   否则会出现"总欠费已改、新增欠费残留旧值"的自相矛盾）
        n = recalc_derived(ws, r, target_blocks, block_month_of,
                           year, month, prev12_start, kind=kind)
        changed_cells += n
        print(f"  [修改] 立项编码 {code}（{name}）: "
              f"{len(target_blocks)} 个月块{label}置0、总欠费重算"
              f"（含 {n // 3} 个月的回款/新增欠费同步重算）。")

    if modified_rows == 0:
        print(f"  [WARNING] 清单中没有任何编码匹配到表格中的数据行。")

    try:
        wb.save(out_path)
        print(f"  匹配到并修改 {modified_rows} 行，共更新 {changed_cells} 个单元格。")
        print(f"  已保存至: {out_path}")
    except PermissionError:
        print(f"  [WARNING] 无法写入（可能被 Excel 占用），请关闭后重试: {out_path}")
        return
    print(f"\n{step_label} 完成。\n")


if __name__ == "__main__":
    run()
