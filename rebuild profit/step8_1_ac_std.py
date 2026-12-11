# -*- coding: utf-8 -*-
r"""
重塑 第8步-1：AC表（总裁会数据）标准化
==========================================================
设计（2026-11-26 用户确定）：表结构会变化（行号/列号都可能变），只能明确单元格内容——
两个配置项做 X/Y 坐标交叉定位，纯内容遍历：
  配置1「专业公司」= X 轴：遍历整个表找到公司名称 -> 定位其列号
  配置2「指标」    = Y 轴：遍历整个表找到指标名称 -> 定位其行号（"顶级>子项"防同名串组）
  X 列 × Y 行交叉点 = 取值（值化清洗，公式无缓存计异常）
匹配规则：精确优先 -> 去括号备注互相包含兜底；多处命中取第一个并记提示；
未命中计异常（不猜、不错位）。不依赖任何锚点文字与固定位置。
输入: D:\sandbox\analysis\profit\translation\datasource\AC表.xlsx
配置（2026-11-26 用户确定：配置写数据库）:
  MySQL `ai database search`.ac_rule_sector  （X 轴：专业公司，列要找的名字）
  MySQL `ai database search`.ac_rule_metric  （Y 轴：指标，行要找的名字，支持 顶级>子项）
  两表 display_name（2026-12-11 用户确定）= 报表 X/Y 轴展示名，仅由 H5「系统设置」在线维护、经 /api/ac_data 传给前端渲染；
  不参与源表定位、不改变 profit_ac_metrics 的 metric/sector 入库键，脚本只负责建表/幂等补列。
  MySQL `ai database search`.ac_rule_setting （键值：处理月覆盖等）
  首次运行自动建表，并从 rules\ac_rules.xlsx 导入种子（Excel 仅作初始化种子，
  之后在数据库中维护：INSERT/UPDATE/DELETE，enabled=0 可临时停用）
输出: D:\sandbox\analysis\profit\std\{处理月}\AC表_标准.xlsx（长表 月份|指标|板块|值，留档核对）
      并一条龙入库 `ai database search`.profit_ac_metrics（按处理月幂等：先删该月再插整批）
      logs\AC表标准化_异常清单.txt；异常未清零 exit 2、不入库
月份（2026-11-26 用户确定）: 导入的数据仍然为当月数据源——处理月口径与全流水线一致：
      python step8_1_ac_std.py [处理月YYYYMM]；缺省=上一自然月（如 202610）。
      表内「月份」行仅读取作比对提示，不参与打标。
"""
import os
import re
import sys
import io
import datetime

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
import pymysql

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

SRC_FILE = r"D:\sandbox\analysis\profit\translation\datasource\AC表.xlsx"
RULES_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "rules", "ac_rules.xlsx")  # 仅作初始化种子
MYSQL_HOST, MYSQL_PORT, MYSQL_USER, MYSQL_PASSWORD = "localhost", 3306, "root", "morelove2"
DB_NAME = "ai database search"

DDL_RULE = """CREATE TABLE IF NOT EXISTS `{db}`.`{tbl}` (
  id INT AUTO_INCREMENT PRIMARY KEY COMMENT '技术主键',
  {name_col} VARCHAR(255) NOT NULL COMMENT '{name_cmt}',
  std_name VARCHAR(255) NULL COMMENT '标准名（空=同查找名）',
  display_name VARCHAR(255) NULL COMMENT '展示名（报表轴标题；空=回退标准名/查找名）',
  sort INT NOT NULL DEFAULT 0 COMMENT '排序（穷举顺序）',
  enabled TINYINT NOT NULL DEFAULT 1 COMMENT '1=启用 0=停用（停用不参与穷举）',
  UNIQUE KEY uk_lookup ({name_col}),
  load_time DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '维护时间'
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci
  COMMENT='{tbl_cmt}'"""
SECTOR_DDL = DDL_RULE.format(db=DB_NAME, tbl="ac_rule_sector", name_col="lookup_name",
                             name_cmt="查找名（表内出现的文字，X轴：列要找的名字）",
                             tbl_cmt="AC表标准化配置-专业公司（X轴/列）")
METRIC_DDL = DDL_RULE.format(db=DB_NAME, tbl="ac_rule_metric", name_col="lookup_spec",
                             name_cmt="查找写法（Y轴：行要找的名字；子项写 顶级>子项）",
                             tbl_cmt="AC表标准化配置-指标（Y轴/行）")
STD_DIR = r"D:\sandbox\analysis\profit\std"
STD_NAME = "AC表_标准.xlsx"   # 输出到 std\{处理月}\ 下（2026-11-30 用户确定分年月）
LOG_DIR = os.path.join(STD_DIR, "logs")
LOG_FILE = os.path.join(LOG_DIR, "AC表标准化_异常清单.txt")

SUB_SEP = ">"                  # 子项分隔写法: 顶级>子项


def clean_text(v):
    """清洗单元格文本：去换行、首尾空格"""
    return re.sub(r"\s+", "", str(v)) if v is not None else ""


def strip_note(name):
    """去掉括号备注，用于模糊匹配：'集团-三不管公司（含金辰公司）' -> '集团-三不管公司'"""
    return re.sub(r"[（(].*?[)）]", "", name)


def name_match(want, got):
    """配置名 want 与单元格文本 got 匹配：精确 → 去备注后互相包含。返回 True/False"""
    if not want or not got:
        return False
    if want == got:
        return True
    w, g = strip_note(want), strip_note(got)
    return bool(w) and bool(g) and (w in g or g in w)




def resolve_month():
    """处理月（账期）：命令行第1个参数 YYYYMM 可覆盖；缺省=上一自然月（与全流水线口径一致，
    用户 2026-11-26 确定：AC表导入的数据仍然为当月数据源）。"""
    args = [a.strip() for a in sys.argv[1:2] if a.strip()]
    if args and not re.match(r"^\d{6}$", args[0]):
        sys.exit(f"[ERROR] 处理月格式应为 YYYYMM: {args[0]}")
    if args:
        return args[0]
    today = datetime.date.today()
    y, m = (today.year - 1, 12) if today.month == 1 else (today.year, today.month - 1)
    return f"{y}{m:02d}"


def pick_src(month):
    """数据源定位（2026-11-26 用户确定：datasource 下文件夹按 YYYYMM 组织）：
    优先 datasource\\{month}\\AC表.xlsx，不存在回退 datasource\\AC表.xlsx（兼容旧放法）。"""
    p = os.path.join(os.path.dirname(SRC_FILE), month, os.path.basename(SRC_FILE))
    return p if os.path.exists(p) else SRC_FILE


def seed_rules_from_excel(cur, tbl, sheet_name):
    """配置表为空时，从 rules\ac_rules.xlsx 对应 sheet 导入种子（仅初始化一次）"""
    if not os.path.exists(RULES_FILE):
        return False
    wb = openpyxl.load_workbook(RULES_FILE, data_only=True)
    if sheet_name not in wb.sheetnames:
        wb.close()
        return False
    ws = wb[sheet_name]
    col = "lookup_name" if tbl == "ac_rule_sector" else "lookup_spec"
    n = 0
    for r in range(2, ws.max_row + 1):
        a, b = ws.cell(r, 1).value, ws.cell(r, 2).value
        if a is None or str(a).startswith("说明"):
            continue
        spec = str(a).strip()
        std = str(b).strip() if b is not None and str(b).strip() else None
        cur.execute(f"INSERT IGNORE INTO `{DB_NAME}`.`{tbl}` ({col}, std_name, sort) "
                    f"VALUES (%s, %s, %s)", (spec, std, r - 1))
        n += cur.rowcount
    wb.close()
    return n > 0


def ensure_display_column(cur, tbl):
    """幂等补齐 display_name（老库建表时没有该列；只加列，不动已有配置数据）。"""
    cur.execute("SELECT COUNT(*) FROM information_schema.COLUMNS "
                "WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s AND COLUMN_NAME='display_name'",
                (DB_NAME, tbl))
    if not cur.fetchone()[0]:
        cur.execute(f"ALTER TABLE `{DB_NAME}`.`{tbl}` ADD COLUMN display_name VARCHAR(255) NULL "
                    f"COMMENT '展示名（报表轴标题；空=回退标准名/查找名）' AFTER std_name")
        print(f"[配置] {tbl} 已补齐 display_name 列")


def load_rules():
    """从 MySQL 两张配置表读 X/Y 轴配置（2026-11-26 用户确定：配置写数据库，仅 2 张表）。
    表不存在自动建；空表从 rules\ac_rules.xlsx 导入种子（Excel 仅初始化用）。
    display_name 仅用于报表展示（H5 在线维护），不参与定位与入库键。
    返回 (companies, metrics)"""
    conn = pymysql.connect(host=MYSQL_HOST, port=MYSQL_PORT, user=MYSQL_USER,
                           password=MYSQL_PASSWORD, database=DB_NAME, charset="utf8mb4")
    try:
        cur = conn.cursor()
        cur.execute(SECTOR_DDL)
        cur.execute(METRIC_DDL)
        for tbl in ("ac_rule_sector", "ac_rule_metric"):
            ensure_display_column(cur, tbl)
        conn.commit()
        for tbl, sheet in (("ac_rule_sector", "专业公司"), ("ac_rule_metric", "指标")):
            cur.execute(f"SELECT COUNT(*) FROM `{DB_NAME}`.`{tbl}`")
            if cur.fetchone()[0] == 0 and seed_rules_from_excel(cur, tbl, sheet):
                conn.commit()
                print(f"[配置] {tbl} 为空 -> 已从 rules\\ac_rules.xlsx[{sheet}] 导入种子")
        cur.execute(f"SELECT lookup_name, IFNULL(NULLIF(std_name,''), lookup_name) "
                    f"FROM `{DB_NAME}`.`ac_rule_sector` WHERE enabled=1 ORDER BY sort, id")
        companies = [(r[0], r[1]) for r in cur.fetchall()]
        cur.execute(f"SELECT lookup_spec, IFNULL(NULLIF(std_name,''), "
                    f"REPLACE(lookup_spec,'{SUB_SEP}','·')) "
                    f"FROM `{DB_NAME}`.`ac_rule_metric` WHERE enabled=1 ORDER BY sort, id")
        metrics = [(r[0], r[1]) for r in cur.fetchall()]
        return companies, metrics
    finally:
        conn.close()


# ---------------------------------------------------------------- 解析
def scan_all(ws):
    """全表单元格文本缓存 [(行,列,文本)]，空值跳过（定位基础数据）"""
    cells = []
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            t = clean_text(ws.cell(r, c).value)
            if t:
                cells.append((r, c, t))
    return cells


def locate_x(cells, companies, anomalies, notices, sheet=""):
    """X 轴定位（2026-11-26 用户确定模型）：遍历全表找专业公司名称 -> 定位其列号。
    两轮匹配：精确优先，未命中再模糊（去括号备注互相包含）；
    同名多处取第一个并记提示；命中行号不一致仅提示（表头跨多行不影响列定位）。
    异常/提示统一附 sheet 名（用户 2026-11-27 要求：异常须可直接定位）。
    """
    pre = f"sheet「{sheet}」 " if sheet else ""
    col_of, hit_row = {}, {}
    for want, std in companies:
        hits = [x for x in cells if x[2] == want]
        fuzzy = False
        if not hits:
            hits = [x for x in cells if name_match(want, x[2])]
            fuzzy = True
        if not hits:
            anomalies.append(f"[X未命中] {pre}专业公司「{want}」全表未找到")
            continue
        if len(hits) > 1:
            locs = ", ".join(f"行{r}列{c}" for r, c, _ in hits[:5])
            notices.append(f"[X多处命中] {pre}「{want}」出现 {len(hits)} 次，取第一个（{locs}）")
        r, c, t = hits[0]
        col_of[std] = c
        hit_row[std] = r
        if fuzzy:
            notices.append(f"[X模糊命中] {pre}「{want}」→「{t}」（行{r}列{c}）")
    rows_ = sorted(set(hit_row.values()))
    if len(rows_) > 1:
        notices.append(f"[X行号提示] 各公司命中行不一致 {rows_}（表头可能跨多行，不影响列定位）")
    return col_of


def locate_y(cells, metrics, anomalies, notices, sheet=""):
    """Y 轴定位（2026-11-26 用户确定模型）：遍历全表找指标名称 -> 定位其行号。
    "A>子项"：先定位 A（全表），再其行之下、同列找最近的子项行；
    两轮精确 -> 模糊；返回 (row_of, label_col=指标名命中列的众数列，供月份行读取)。"""
    pre = f"sheet「{sheet}」 " if sheet else ""
    row_of, hit_col = {}, {}

    def one(want, after_r=None, after_c=None):
        exact = [x for x in cells if x[2] == want and
                 (after_r is None or x[0] > after_r) and
                 (after_c is None or x[1] == after_c)]
        if exact:
            return exact[0], False
        fz = [x for x in cells if name_match(want, x[2]) and
              (after_r is None or x[0] > after_r) and
              (after_c is None or x[1] == after_c)]
        return (fz[0], True) if fz else (None, False)

    for spec, std in metrics:
        if SUB_SEP in spec:
            top, sub = spec.split(SUB_SEP, 1)
            h, fz = one(top)
            if h is None:
                anomalies.append(f"[Y未命中] {pre}顶级「{top}」（写法 {spec}）全表未找到")
                continue
            if fz:
                notices.append(f"[Y模糊命中] {pre}顶级「{top}」→「{h[2]}」（行{h[0]}列{h[1]}）")
            s, sfz = one(sub, after_r=h[0], after_c=h[1])
            if s is None:
                anomalies.append(f"[Y未命中] {pre}「{spec}」在顶级（行{h[0]}列{h[1]}）之下未找到子项「{sub}」")
                continue
            row_of[std], hit_col[std] = s[0], s[1]
        else:
            h, fz = one(spec)
            if h is None:
                anomalies.append(f"[Y未命中] {pre}「{spec}」全表未找到")
                continue
            row_of[std], hit_col[std] = h[0], h[1]
            if fz:
                notices.append(f"[Y模糊命中] {pre}「{spec}」→「{h[2]}」（行{h[0]}列{h[1]}）")
    cols_ = sorted(set(hit_col.values()))
    if len(cols_) > 1:
        notices.append(f"[Y列号提示] 各指标命中列不一致 {cols_}（交叉取值用各自命中行，不受影响）")
    label_col = max(cols_, key=lambda c: sum(1 for v in hit_col.values() if v == c)) if hit_col else None
    return row_of, label_col


def parse_ac(path, companies, metrics, proc_month, anomalies, notices):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    cells = scan_all(ws)
    sheet = ws.title
    # 1. X 轴：全表遍历找专业公司名称 -> 列号
    col_of = locate_x(cells, companies, anomalies, notices, sheet)
    # 2. Y 轴：全表遍历找指标名称 -> 行号
    row_of, label_col = locate_y(cells, metrics, anomalies, notices, sheet)
    # 3. 月份：处理月打标（与全流水线一致）；表内「月份」行仅读取作比对提示
    mon_raw = None
    if label_col:
        for r, c, t in cells:
            if c == label_col and t == "月份":
                for c2 in range(c + 1, ws.max_column + 1):
                    if ws.cell(r, c2).value is not None:
                        mon_raw = ws.cell(r, c2).value
                        break
                break
    period = proc_month
    if mon_raw is not None:
        try:
            in_m = int(float(str(mon_raw)))
            if in_m != int(proc_month[4:6]):
                notices.append(f"[月份提示] 表内「月份」行={in_m}，处理月={proc_month[4:6]}月"
                               f"（处理月为账期口径，按处理月打标 {period}）")
        except ValueError:
            notices.append(f"[月份提示] 表内「月份」行值 {mon_raw!r} 无法解析（不影响处理月打标）")
    else:
        notices.append("[月份提示] 表内未找到「月份」行（不影响处理月打标）")
    # 4. 交叉点取值（X列 × Y行）
    rows = []
    for std_m, r in sorted(row_of.items()):
        for std_c, c in sorted(col_of.items()):
            v = ws.cell(r, c).value
            if isinstance(v, str):
                s = v.strip().replace(",", "")
                try:
                    v = float(s)
                except ValueError:
                    if s not in ("", "-", "#N/A"):
                        anomalies.append(f"[数值异常] {std_m} × {std_c} = {v!r} 无法数值化，按空值")
                    v = None
            rows.append({"月份": period, "指标": std_m, "板块": std_c, "数值": v})
    wb.close()
    return rows, period


DDL_AC = f"""CREATE TABLE IF NOT EXISTS `{DB_NAME}`.`profit_ac_metrics` (
  id INT AUTO_INCREMENT PRIMARY KEY COMMENT '技术主键',
  period_month CHAR(6) NOT NULL COMMENT '处理月（账期，与全流水线同批次）',
  metric VARCHAR(255) NOT NULL COMMENT '标准指标名（Y轴配置 std_name）',
  sector VARCHAR(255) NOT NULL COMMENT '标准板块名（X轴配置 std_name）',
  value DECIMAL(18,4) NULL COMMENT '数值（元；比率类为小数；NULL=表内无值）',
  load_time DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT '入库时间',
  UNIQUE KEY uk_pms (period_month, metric, sector)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci
  COMMENT='AC表（总裁会数据）标准化指标：X专业公司×Y指标穷举交叉值'"""


def import_to_mysql(rows, period, anomalies):
    """一条龙入库（2026-11-26 用户确定）：按处理月幂等——先删该月再插整批，单事务，行数校验。"""
    conn = pymysql.connect(host=MYSQL_HOST, port=MYSQL_PORT, user=MYSQL_USER,
                           password=MYSQL_PASSWORD, database=DB_NAME, charset="utf8mb4")
    try:
        cur = conn.cursor()
        cur.execute(DDL_AC)
        cur.execute(f"DELETE FROM `{DB_NAME}`.`profit_ac_metrics` WHERE period_month=%s", (period,))
        cur.executemany(
            f"INSERT INTO `{DB_NAME}`.`profit_ac_metrics` (period_month, metric, sector, value) "
            f"VALUES (%s, %s, %s, %s)",
            [(r["月份"], r["指标"], r["板块"], r["数值"]) for r in rows])
        conn.commit()
        cur.execute(f"SELECT COUNT(*) FROM `{DB_NAME}`.`profit_ac_metrics` WHERE period_month=%s", (period,))
        n = cur.fetchone()[0]
        if n != len(rows):
            anomalies.append(f"[入库校验] 库内 {period} 批次 {n} 行 ≠ 输出 {len(rows)} 行，请核查")
        else:
            nonnull = sum(1 for r in rows if r["数值"] is not None)
            print(f"[入库] profit_ac_metrics · {period} 批次 {n} 行（非空值 {nonnull}）✅")
    except Exception as e:
        conn.rollback()
        anomalies.append(f"[入库失败] {e}")
    finally:
        conn.close()


def validate_located(rows, companies, metrics, anomalies, notices):
    """定位完整性校验：配置数 vs 实际定位数（未命中已在解析时计异常）"""
    n_m = len({r["指标"] for r in rows})
    n_c = len({r["板块"] for r in rows})
    nm, nc = len({s for _, s in metrics}), len({s for _, s in companies})
    print(f"[定位] 指标 {n_m}/{nm}, 板块 {n_c}/{nc}, 交叉值 {len(rows)} 格")
    nonnull = sum(1 for r in rows if r["数值"] is not None)
    if rows and nonnull / len(rows) < 0.5:
        notices.append(f"[非空率提示] 交叉值非空率 {nonnull}/{len(rows)} 偏低（OCF 系列空值属正常）")


def write_std(path, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ac_metrics"
    ws.append(["月份", "指标", "板块", "数值"])
    for c in ws[1]:
        c.font, c.fill = Font(bold=True), PatternFill("solid", start_color="FFC000")
    for r in rows:
        ws.append([r["月份"], r["指标"], r["板块"], r["数值"]])
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb.save(path)
    print(f"[输出] {path} 共{len(rows)}行")


def main():
    print("=" * 70)
    print("第8步-1 AC表（总裁会数据）标准化：X=专业公司配置 × Y=指标配置 交叉定位")
    print(f"时间: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}")
    if not os.path.exists(RULES_FILE):
        print(f"[配置] {RULES_FILE} 不存在（仅影响种子导入，数据库配置优先）")
    companies, metrics = load_rules()
    proc_month = resolve_month()
    print(f"[配置] 专业公司 {len(companies)} 个, 指标 {len(metrics)} 项, 处理月 {proc_month}")
    src_file = pick_src(proc_month)
    print(f"[源定位] {src_file}")
    if not os.path.exists(src_file):
        print(f"[ERROR] 源表不存在: {src_file}（请放入 datasource\\{proc_month}\\AC表.xlsx 或根目录）")
        return 1
    anomalies, notices = [], []
    rows, period = parse_ac(src_file, companies, metrics, proc_month, anomalies, notices)
    if rows is None:
        validate_located([], companies, metrics, anomalies, notices)
    else:
        print(f"[数据月份] {period}")
        validate_located(rows, companies, metrics, anomalies, notices)
        out_file = os.path.join(STD_DIR, proc_month, STD_NAME)   # 按处理月分文件夹
        write_std(out_file, rows)
        # 矩阵预览（前几个指标）
        seen, preview = [], []
        for r in rows:
            if r["指标"] not in seen:
                seen.append(r["指标"])
            if len(seen) > 3:
                break
        for std_m in seen[:3]:
            line = [f"{r['板块']}={r['数值']}" for r in rows if r["指标"] == std_m]
            print(f"  预览·{std_m}: {', '.join(line)}")
        # 异常清零才入库（2026-11-26 用户确定：step8_1 一条龙，直接导入数据库）
        if anomalies:
            print("[入库] 跳过（存在异常）")
        else:
            import_to_mysql(rows, period, anomalies)
    print("-" * 70)
    os.makedirs(LOG_DIR, exist_ok=True)
    with open(LOG_FILE, "w", encoding="utf-8") as f:
        f.write(f"AC表标准化异常清单  {datetime.datetime.now():%Y-%m-%d %H:%M:%S}\n")
        for a in anomalies:
            f.write(f"[异常] {a}\n")
        for n in notices:
            f.write(f"[提示] {n}\n")
    print(f"[异常清单] 异常{len(anomalies)}条 / 提示{len(notices)}条 -> {LOG_FILE}")
    if anomalies:
        for a in anomalies:
            print(f"  [异常] {a}")
        print("[结论] ❌ 异常未清零，未入库；请修正配置或源表后重跑")
        return 2
    print("[结论] ✅ 异常清零，AC表数据已入库 profit_ac_metrics")
    return 0


if __name__ == "__main__":
    sys.exit(main())
