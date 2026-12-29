# -*- coding: utf-8 -*-
r"""
第1步-3：高备低收 / 调价 / 爆发期项目清单标准化（只保留月份 + 立项编码）

输入：D:\sandbox\analysis\profit\translation\datasource\{YYYYMM}\高备低收项目清单.xlsx
      （第1 Sheet=高备低收项目，第2 Sheet=调价项目；缺月回退 datasource 根目录）
      D:\sandbox\analysis\profit\translation\datasource\{YYYYMM}\爆发期项目清单.xlsx
      （按表头定位「立项编码」；缺月回退 datasource 根目录，缺失时记 [WARN] 按空清单处理）
输出：D:\sandbox\analysis\profit\std\{YYYYMM}\高备低收项目清单_标准.xlsx
      Sheet 固定：高备低收项目 / 调价项目 / 爆发期项目，每 Sheet 两列：月份、立项编码
"""
import os, sys, io, argparse, datetime, collections
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
import pymysql

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

DATASOURCE_DIR = r"D:\sandbox\analysis\profit\translation\datasource"
STD_DIR = r"D:\sandbox\analysis\profit\std"
DB_HOST, DB_PORT, DB_USER, DB_PASS, DB_NAME = "localhost", 3306, "root", "morelove2", "ai database search"
SHEET_TAGS = [("高备低收项目", "高备低收"), ("调价项目", "调价项目"), ("爆发期项目", "爆发期")]
BAOFA_FILE = "爆发期项目清单.xlsx"


def clean(v):
    return "" if v is None else str(v).replace("\n", "").replace("\r", "").strip()


def find_code_col(ws, scan_rows=20):
    for r in range(1, min(ws.max_row, scan_rows) + 1):
        for c in range(1, ws.max_column + 1):
            if clean(ws.cell(r, c).value) == "立项编码":
                return r, c
    return None, None


def read_codes(ws, label):
    hr, col = find_code_col(ws)
    if not col:
        raise ValueError(f"[{label}] 前20行未找到「立项编码」列，源文件不符合第1/2 Sheet标准")
    codes, seen, dups = [], {}, []
    for r in range(hr + 1, ws.max_row + 1):
        code = clean(ws.cell(r, col).value)
        if not code:
            continue
        if code in seen:
            dups.append((code, seen[code], r))
        else:
            seen[code] = r
        codes.append(code)
    return {"sheet": ws.title, "header_row": hr, "code_col": col, "codes": codes, "dups": dups}


def pick_sheets(wb, label):
    """按「Sheet 名称关键词 + 立项编码表头」定位高备低收/调价 Sheet，避免源表 Sheet 顺序变化导致错位。"""
    has_code = [ws for ws in wb.worksheets if find_code_col(ws)[1]]
    if not has_code:
        raise ValueError(f"[{label}] 所有 Sheet 前20行均未找到「立项编码」列，文件：{label}")
    def by_name(kw):
        return [ws for ws in has_code if kw in ws.title]
    hb = by_name("高备低收")
    pa = by_name("调价")
    if not hb:
        hb = [ws for ws in has_code if ws not in pa]
    if not pa:
        pa = [ws for ws in has_code if ws not in hb]
    if not hb or not pa or hb[0] is pa[0]:
        raise ValueError(f"[{label}] 未能区分高备低收/调价 Sheet，含「立项编码」的 Sheet：{[w.title for w in has_code]}")
    return hb[0], pa[0]


def load_ledger(month):
    conn = pymysql.connect(host=DB_HOST, port=DB_PORT, user=DB_USER, password=DB_PASS,
                           database=DB_NAME, charset="utf8mb4", cursorclass=pymysql.cursors.DictCursor)
    cur = conn.cursor()
    cur.execute(f"SELECT lixiang_code FROM `ai database search`.`profit_project_baseinfo` WHERE period_month=%s", (month,))
    rows = cur.fetchall()
    conn.close()
    cnt = collections.Counter(clean(r["lixiang_code"]) for r in rows if clean(r["lixiang_code"]))
    return set(cnt), {k: v for k, v in cnt.items() if v > 1}


def write_std(out_path, tag_data, month):
    wb = openpyxl.Workbook()
    fill = PatternFill("solid", fgColor="FFC000")
    font = Font(bold=True, color="000000")
    for idx, (sheet_name, _) in enumerate(SHEET_TAGS):
        ws = wb.active if idx == 0 else wb.create_sheet()
        ws.title = sheet_name
        ws.append(["月份", "立项编码"])
        for code in tag_data[idx]["codes"]:
            ws.append([month, code])
        for c in (1, 2):
            cell = ws.cell(1, c)
            cell.fill, cell.font = fill, font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(1)].width = 12
        ws.column_dimensions[get_column_letter(2)].width = 24
        ws.row_dimensions[1].height = 22
        ws.freeze_panes = "A2"
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    wb.save(out_path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("month", nargs="?", default="")
    ap.add_argument("--src", default="", help="指定高备低收源文件（试写用）")
    ap.add_argument("--baofa-src", default="", help="指定爆发期项目清单源文件（试写用）")
    ap.add_argument("--out-dir", default="", help="指定STD根目录（试写用，默认 std）")
    args = ap.parse_args()

    month = args.month.strip()
    if not month:
        raise SystemExit("[ERROR] 请传入处理月 YYYYMM，例如 python step1_3_highbeidi_std.py 202612")
    if not os.path.isdir(os.path.join(DATASOURCE_DIR, month)) and not args.src:
        month = ""  # 兼容旧放法时由 pick_src 决定

    src = args.src.strip()
    if not src:
        src = os.path.join(DATASOURCE_DIR, month, "高备低收项目清单.xlsx") if month else os.path.join(DATASOURCE_DIR, "高备低收项目清单.xlsx")
        if not os.path.isfile(src):
            src = os.path.join(DATASOURCE_DIR, "高备低收项目清单.xlsx")
    if not os.path.isfile(src):
        raise FileNotFoundError(f"源文件不存在: {src}")

    std_root = args.out_dir.strip() or STD_DIR
    out_path = os.path.join(std_root, month, "高备低收项目清单_标准.xlsx")
    log_dir = os.path.join(std_root, "logs")
    os.makedirs(log_dir, exist_ok=True)
    log_path = os.path.join(log_dir, f"step1_3_高备低收标准化_{month}.txt")

    wb = openpyxl.load_workbook(src, data_only=True)
    ws_hb, ws_pa = pick_sheets(wb, src)
    tag_data = [read_codes(ws_hb, SHEET_TAGS[0][1]),
                read_codes(ws_pa, SHEET_TAGS[1][1])]
    wb.close()

    # 爆发期项目清单（单 Sheet，按表头定位「立项编码」）
    bf_src = args.baofa_src.strip()
    if not bf_src:
        bf_src = os.path.join(DATASOURCE_DIR, month, BAOFA_FILE) if month else os.path.join(DATASOURCE_DIR, BAOFA_FILE)
        if not os.path.isfile(bf_src):
            bf_src = os.path.join(DATASOURCE_DIR, BAOFA_FILE)
    if os.path.isfile(bf_src):
        bf_wb = openpyxl.load_workbook(bf_src, data_only=True)
        bf_res = read_codes(bf_wb.worksheets[0], SHEET_TAGS[2][1])
        bf_wb.close()
        tag_data.append(bf_res)
    else:
        print(f"[WARN] 爆发期清单不存在，按空清单处理：{bf_src}")
        tag_data.append({"sheet": "", "header_row": 0, "code_col": 0, "codes": [], "dups": []})

    ledger_codes, ledger_dups = load_ledger(month)
    errors = []
    if not ledger_codes:
        errors.append(f"台账 {month} 批次无数据，请先运行 step1_1 / step1_2")
    if ledger_dups:
        errors.append(f"台账重复编码 {len(ledger_dups)} 个: {list(ledger_dups.items())[:10]}")
    for idx, (_, tag) in enumerate(SHEET_TAGS):
        d = tag_data[idx]
        if d["dups"]:
            errors.append(f"[{tag}] 源表重复编码 {len(d['dups'])} 个: {d['dups'][:10]}")
        miss = [c for c in d["codes"] if c not in ledger_codes]
        if miss:
            errors.append(f"[{tag}] 台账未命中 {len(miss)} 个: {miss[:10]}")
    if errors:
        with open(log_path, "w", encoding="utf-8") as f:
            f.write("\n".join(errors))
        for e in errors:
            print("[ERROR]", e)
        raise SystemExit(2)

    write_std(out_path, tag_data, month)
    overlap = set(tag_data[0]["codes"]) & set(tag_data[1]["codes"])
    lines = [
        f"Step1-3 高备低收/调价/爆发期项目清单标准化完成: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}",
        f"处理月: {month}",
        f"源文件: 高备低收/调价={src}；爆发期={bf_src if os.path.isfile(bf_src) else '（缺失，按空清单）'}",
        f"源Sheet: {tag_data[0]['sheet']} / {tag_data[1]['sheet']} / {tag_data[2]['sheet'] or '（空）'}",
        f"[{SHEET_TAGS[0][1]}] 表头行={tag_data[0]['header_row']} 编码列={tag_data[0]['code_col']} 行数={len(tag_data[0]['codes'])}",
        f"[{SHEET_TAGS[1][1]}] 表头行={tag_data[1]['header_row']} 编码列={tag_data[1]['code_col']} 行数={len(tag_data[1]['codes'])}",
        f"[{SHEET_TAGS[2][1]}] 表头行={tag_data[2]['header_row']} 编码列={tag_data[2]['code_col']} 行数={len(tag_data[2]['codes'])}",
        f"台账匹配: 全部 1v1（profit_project_baseinfo.{month}，共 {len(ledger_codes)} 个编码）",
        f"高备低收/调价重叠编码: {len(overlap)}（允许，Step1-4 打双标签）",
        f"爆发期与现有标签重叠: {len(set(tag_data[2]['codes']) & (set(tag_data[0]['codes']) | set(tag_data[1]['codes'])))}（保留原标签并打爆发期）",
        f"输出STD: {out_path}",
    ]
    with open(log_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print("\n".join(lines))


if __name__ == "__main__":
    main()
