# -*- coding: utf-8 -*-
r"""
第9步-1：原始数据源表标注版（独立运行，不接入 run_month.py）

用途：给用户提供的原始 Excel 生成一个「核对标注版」副本，保留原始全部列与行，
在最右侧追加系统实际使用的维度，便于直接拉原始表核对金额与口径：
  台账_项目状态 / 台账_进场时间 / 台账_撤场时间 / 台账_考核属性 / 台账_业权属性
  是否高备低收 / 是否调价项目 / 是否爆发期项目
  时间条件（24年及以前/2025年/2026年/未进场/异常） / 规则A归属类别

输入：datasource\{YYYYMM}\ 下 6 个原始数据文件（缺月回退 datasource\ 根目录）
输出：std\{YYYYMM}\核对标注\{文件名}_标注.xlsx（不修改原始文件）
关联：立项编码 → 台账最新批次快照 ledger_match.load_ledger_map()（与 Step2/3 同源）
      立项编码 → profit_project_tag 同月标签（与 H5 /api/rep_data 同源）
      时间条件 / 规则A 类别直接复用 step7_1_h5_server.window_hits / load_split_rule / split_group_of_rule

用法：python step9_1_source_annotate.py 202612
"""
import os, re, sys, io, datetime
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import step7_1_h5_server as S
from ledger_match import load_ledger_map

DATASOURCE_DIR = r"D:\sandbox\analysis\profit\translation\datasource"
STD_DIR = r"D:\sandbox\analysis\profit\std"
FILES = ["今年纯净表.xlsx", "去年纯净表.xlsx", "今年欠费明细.xlsx",
         "去年欠费明细.xlsx", "去年欠费明细-目标月.xlsx", "前年欠费明细.xlsx"]
APPEND_COLS = ["台账_项目状态", "台账_进场时间", "台账_撤场时间", "台账_考核属性", "台账_业权属性",
               "是否高备低收", "是否调价项目", "是否爆发期项目", "时间条件", "规则A归属类别"]
WIN_CN = {"past": "24年及以前", "prev": "2025年", "cur": "2026年", "none": "未进场"}
FILL = PatternFill("solid", fgColor="D9E1F2")
FONT = Font(bold=True, color="000000")


def clean(v):
    return "" if v is None else str(v).replace("\n", "").replace("\r", "").strip()


def pick_src(filename, month):
    p = os.path.join(DATASOURCE_DIR, month, filename)
    return p if os.path.isfile(p) else os.path.join(DATASOURCE_DIR, filename)


def find_code_col(ws, scan_rows=20):
    for r in range(1, min(ws.max_row, scan_rows) + 1):
        for c in range(1, min(ws.max_column, 40) + 1):
            if clean(ws.cell(r, c).value) == "立项编码":
                return r, c
    return None, None


def to_date(v):
    if v is None or v == "":
        return None
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    s = str(v).strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d"):
        try:
            return datetime.datetime.strptime(s[:10] if len(s) >= 10 else s, fmt).date()
        except ValueError:
            continue
    return None


def resolve_month():
    args = [a.strip() for a in sys.argv[1:] if a.strip()]
    if args and re.match(r"^\d{6}$", args[0]):
        return args[0]
    if args:
        raise SystemExit(f"[ERROR] 账期格式应为 YYYYMM: {args[0]}")
    today = datetime.date.today()
    y, m = (today.year - 1, 12) if today.month == 1 else (today.year, today.month - 1)
    return f"{y}{m:02d}"


def main():
    month = resolve_month()
    Y = int(month[:4])
    conn = S.get_conn()
    cur = conn.cursor()
    ledger_batch, ledger = load_ledger_map()
    cur.execute(f"SELECT lixiang_code, is_highbeidi, is_price_adjust, is_baofaqi "
                f"FROM `{S.DB_NAME}`.`profit_project_tag` WHERE period_month=%s", (month,))
    tags = {clean(r["lixiang_code"]): (int(r["is_highbeidi"] or 0),
                                       int(r["is_price_adjust"] or 0),
                                       int(r["is_baofaqi"] or 0)) for r in cur.fetchall() if clean(r["lixiang_code"])}
    rule = S.load_split_rule(cur, "A")
    rule_fields = [f for f, _ in rule["fields"]] if rule else []
    tag_map = S.load_tag_map(cur, month, rule_fields) if rule else {}
    rule_labels = {g["key"]: g["label"] for g in (rule["groups"] if rule else [])}
    conn.close()

    out_dir = os.path.join(STD_DIR, month, "核对标注")
    if os.environ.get("ANNOTATE_OUT_SUFFIX"):
        out_dir += "_" + os.environ["ANNOTATE_OUT_SUFFIX"].strip()
    os.makedirs(out_dir, exist_ok=True)
    print(f"原始表核对标注版  账期={month}  台账批次={ledger_batch}  "
          f"标签数={len(tags)}  规则A={rule['name'] if rule else '未配置'}")
    print(f"输出目录: {out_dir}\n")

    grand = {"rows": 0, "ledger": 0, "unmatched": 0, "tag": 0}
    for fn in FILES:
        src = pick_src(fn, month)
        if not os.path.isfile(src):
            print(f"[跳过] 源文件不存在：{fn}")
            continue
        wb = openpyxl.load_workbook(src, data_only=False)
        out_path = os.path.join(out_dir, fn.replace(".xlsx", "_标注.xlsx"))
        file_stat = {"rows": 0, "ledger": 0, "unmatched": 0, "tag": 0}
        unmatched_samples = []
        for ws in wb.worksheets:
            hr, cc = find_code_col(ws)
            if not cc:
                continue
            base = ws.max_column
            for j, name in enumerate(APPEND_COLS, 1):
                cell = ws.cell(hr, base + j, name)
                cell.fill, cell.font = FILL, FONT
                cell.alignment = Alignment(horizontal="center", vertical="center")
                ws.column_dimensions[get_column_letter(base + j)].width = 16
            for r in range(hr + 1, ws.max_row + 1):
                code = clean(ws.cell(r, cc).value)
                if not code:
                    continue
                file_stat["rows"] += 1
                hit = ledger.get(code)
                vals = [hit["项目状态"] or "", hit["进场时间"] or "", hit["撤场时间"] or "",
                        hit["考核属性"] or "", hit["业权属性"] or ""] if hit else ["未命中"] + [""] * 4
                if hit:
                    file_stat["ledger"] += 1
                else:
                    file_stat["unmatched"] += 1
                    if len(unmatched_samples) < 5:
                        unmatched_samples.append(f"第{r}行 编码={code} 项目={clean(ws.cell(r, max(1, cc - 1)).value)}")
                hb, pa, bf = tags.get(code, (0, 0, 0))
                vals += ["是" if hb else "否", "是" if pa else "否", "是" if bf else "否"]
                if hb or pa or bf:
                    file_stat["tag"] += 1
                st = (hit["项目状态"] or "").strip() if hit else ""
                wins = S.window_hits(st, to_date(hit["进场时间"]) if hit else None,
                                    to_date(hit["撤场时间"]) if hit else None, Y)
                vals.append("、".join(WIN_CN.get(w, w) for w in wins) if wins else "异常（未匹配时间窗）")
                if rule:
                    gkey = S.split_group_of_rule(rule, tag_map.get(code), len(rule_fields))
                    vals.append(rule_labels.get(gkey, gkey))
                else:
                    vals.append("")
                for j, v in enumerate(vals, 1):
                    ws.cell(r, base + j, v)
        wb.save(out_path)
        wb.close()
        for k in grand:
            grand[k] += file_stat[k]
        print(f"{fn} -> {os.path.basename(out_path)}  "
              f"明细行={file_stat['rows']} 台账命中={file_stat['ledger']} "
              f"未命中={file_stat['unmatched']} 有标签={file_stat['tag']}")
        for s in unmatched_samples:
            print(f"   [台账未命中] {s}")
    print(f"\n汇总：明细行={grand['rows']} 台账命中={grand['ledger']} "
          f"未命中={grand['unmatched']} 有标签={grand['tag']}")
    print("注：标注版不修改原始文件；时间窗与规则A类别复用 H5 同一套算法。")


if __name__ == "__main__":
    main()
