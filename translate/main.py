# -*- coding: utf-8 -*-
r"""
流程大字段(XML)解析 -> 回填流程说明
===================================

背景:
  select数据.xlsx 的"大字段"列存放 Java XMLDecoder 导出的 HashMap XML，
  形如: <void method="put"><string>fd_xxx</string><string>说明内容</string></void>
  不同流程模板要取的 key(说明id)不同，需先用"流程模板ID"到 sample.xlsx
  查出该模板对应的"流程说明id"，再从 XML 中取该 key 的值。

流程:
  1. 读 sample.xlsx  -> {模板id: (请示分类, 流程说明id)}
  2. 读 select数据.xlsx，每行用"流程模板ID"查上表得到 说明id
  3. 解析该行"大字段"XML -> {key: value}，取 说明id 对应的值
  4. 写入"大字段"后一列(表头"流程说明")，另存为新表

关于模板ID用哪一列:
  按业务口径使用"流程模板ID"列匹配 sample。
  兼容处理: 早期样本中该列取值是实例级(每行不同)，真正模板级ID在"流程实例ID"
  列(两列表头曾标反)。故脚本主用"流程模板ID"，未命中时回退"流程实例ID"，
  并在日志中记录每行实际使用的列，便于核对源数据。
  (当前源数据已修正: 13 行全部由"流程模板ID"直接命中，回退不再触发。)

输入:
  D:\临时工作\sample.xlsx      (列: 请示分类 / 模板id / 流程说明id)
  D:\临时工作\select数据.xlsx  (列: 流程编号 / 流程实例ID / 流程标题 /
                                流程模板名称 / 流程模板ID / 大字段)

输出:
  默认  D:\临时工作\select数据_解析结果.xlsx
  加 --inplace 则写回原文件(先备份为 *_bak.xlsx)

用法:
  python main.py
  python main.py --inplace
  python main.py --sample <xlsx> --data <xlsx> --out <xlsx>
"""

import os
import re
import sys
import html
import shutil
import argparse
from datetime import datetime

import openpyxl
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter


# ---------------------------- 配置区 ----------------------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_DIR = os.path.join(BASE_DIR, "logs")
WORK_DIR = r"D:\临时工作"

SAMPLE_FILE = os.path.join(WORK_DIR, "sample.xlsx")        # 模板id -> 说明id 映射
DATA_FILE = os.path.join(WORK_DIR, "select数据.xlsx")      # 待解析数据
OUT_FILE = os.path.join(WORK_DIR, "select数据_解析结果.xlsx")

SHEET_SAMPLE = "Sheet1"
SHEET_DATA = "Sheet1"

# 列名 -> 兜底列号(1-based)
COL_SAMPLE_TID = ("模板id", 2)
COL_SAMPLE_SID = ("流程说明id", 3)
COL_SAMPLE_CAT = ("请示分类", 1)
COL_DATA_TID = ("流程模板ID", 5)      # 主用: 业务口径的模板ID列
COL_DATA_TID_FALLBACK = ("流程实例ID", 2)  # 回退: 当前数据中此列才是模板级ID
COL_DATA_XML = ("大字段", 6)

OUT_HEADER = "流程说明"               # 新增列的表头

# XML 取值正则: <void method="put"><string>key</string><string>value</string></void>
RE_PUT_STR = re.compile(
    r'<void\s+method="put">\s*<string>(.*?)</string>\s*<string>(.*?)</string>',
    re.S,
)
# 兜底: 说明id_record 列表里的 <string>data</string><string>值</string>
RE_RECORD_DATA = re.compile(
    r'<void\s+method="put">\s*<string>data</string>\s*<string>(.*?)</string>',
    re.S,
)


# ---------------------------- 工具函数 ----------------------------
def log(msg: str) -> None:
    """同时打印到控制台与日志文件。"""
    os.makedirs(LOG_DIR, exist_ok=True)
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{ts}] {msg}"
    print(line)
    with open(os.path.join(LOG_DIR, "run.log"), "a", encoding="utf-8") as f:
        f.write(line + "\n")


def col_index(header: list, name_default) -> int:
    """按列名找列号(1-based)，找不到则用兜底列号。"""
    name, default = name_default
    for i, h in enumerate(header, 1):
        if h is not None and str(h).strip() == name:
            return i
    return default


def cell(row: tuple, idx: int) -> str:
    """取单元格并转字符串(空 -> '')。"""
    if idx > len(row):
        return ""
    v = row[idx - 1]
    return "" if v is None else str(v).strip()


def parse_xml(text: str) -> dict:
    """解析 XMLDecoder 文本 -> {key: value}。

    只取 key/value 均为 <string> 的 put 对；&#13; 等实体会被还原。
    """
    if not text:
        return {}
    return {html.unescape(k): html.unescape(v) for k, v in RE_PUT_STR.findall(text)}


def load_sample(path: str) -> dict:
    """读 sample.xlsx -> {模板id: {'cat': 请示分类, 'sid': 流程说明id}}"""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[SHEET_SAMPLE] if SHEET_SAMPLE in wb.sheetnames else wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        raise RuntimeError(f"sample 表为空: {path}")

    header = [str(h) if h is not None else "" for h in rows[0]]
    ci_tid = col_index(header, COL_SAMPLE_TID)
    ci_sid = col_index(header, COL_SAMPLE_SID)
    ci_cat = col_index(header, COL_SAMPLE_CAT)
    log(f"sample 列定位: 模板id={ci_tid} 流程说明id={ci_sid} 请示分类={ci_cat}")

    mapping = {}
    for r in rows[1:]:
        tid, sid = cell(r, ci_tid), cell(r, ci_sid)
        if not tid:
            continue
        mapping[tid] = {"cat": cell(r, ci_cat), "sid": sid}
    log(f"sample 载入 {len(mapping)} 条模板映射")
    return mapping


def pick_value(xml_map: dict, sid: str, xml_text: str) -> tuple:
    """按说明id取值，返回 (值, 取值方式)。取不到时返回 ('', 原因)。"""
    if not sid:
        return "", "说明id为空"
    if sid in xml_map:
        return clean_value(xml_map[sid]), "直接命中"
    # 兜底1: sid_record 列表中最后一次填写的 data
    record_key = f"{sid}_record"
    if record_key in xml_map:
        seg = xml_map[record_key]
        data = RE_RECORD_DATA.findall(seg) if seg else []
        if data:
            return clean_value(html.unescape(data[-1])), f"取自{record_key}.data"
    # 兜底2: _record 段在原文中(正则未覆盖时)直接找
    m = re.search(re.escape(sid) + r"_record", xml_text)
    if m:
        seg = xml_text[m.start(): m.start() + 4000]
        data = RE_RECORD_DATA.findall(seg)
        if data:
            return clean_value(html.unescape(data[-1])), f"原文定位{record_key}.data"
    return "", f"XML 中无该键({sid})"


def clean_value(s: str) -> str:
    """统一换行为 \n，去掉首尾空白。"""
    return s.replace("\r\n", "\n").replace("\r", "\n").strip()


# ---------------------------- 主流程 ----------------------------
def run(sample_path: str, data_path: str, out_path: str, inplace: bool) -> int:
    mapping = load_sample(sample_path)

    if inplace:
        bak = data_path.replace(".xlsx", "_bak.xlsx")
        if not os.path.exists(bak):
            shutil.copy2(data_path, bak)
            log(f"已备份原文件 -> {bak}")
        out_path = data_path

    wb = openpyxl.load_workbook(data_path, data_only=False)
    ws = wb[SHEET_DATA] if SHEET_DATA in wb.sheetnames else wb.worksheets[0]
    header = [c.value for c in ws[1]]
    hdr = [str(h) if h is not None else "" for h in header]
    ci_tid = col_index(hdr, COL_DATA_TID)                # 流程模板ID(主用)
    ci_tid_fb = col_index(hdr, COL_DATA_TID_FALLBACK)    # 流程实例ID(回退)
    ci_xml = col_index(hdr, COL_DATA_XML)
    out_col = ws.max_column + 1
    log(f"数据表列定位: {COL_DATA_TID[0]}={ci_tid} "
        f"{COL_DATA_TID_FALLBACK[0]}(回退)={ci_tid_fb} 大字段={ci_xml} -> 写入第{out_col}列")

    ws.cell(row=1, column=out_col, value=OUT_HEADER)
    ws.cell(row=1, column=out_col).alignment = Alignment(vertical="center")

    ok = miss_tpl = miss_key = used_main = used_fb = 0
    for r in range(2, ws.max_row + 1):
        tid = str(ws.cell(row=r, column=ci_tid).value or "").strip()
        tid_fb = str(ws.cell(row=r, column=ci_tid_fb).value or "").strip()
        xml_text = str(ws.cell(row=r, column=ci_xml).value or "")

        # 主用"流程模板ID"，未命中则回退"流程实例ID"
        if tid in mapping:
            info, used = mapping[tid], COL_DATA_TID[0]
            used_main += 1
        elif tid_fb in mapping:
            info, used = mapping[tid_fb], COL_DATA_TID_FALLBACK[0]
            used_fb += 1
        else:
            miss_tpl += 1
            log(f"  第{r}行 未匹配模板id: {COL_DATA_TID[0]}={tid or '(空)'} "
                f"{COL_DATA_TID_FALLBACK[0]}={tid_fb or '(空)'}")
            ws.cell(row=r, column=out_col, value="")
            continue

        xml_map = parse_xml(xml_text)
        value, how = pick_value(xml_map, info["sid"], xml_text)
        if value:
            ok += 1
        else:
            miss_key += 1
            log(f"  第{r}行 取值失败({how}) 模板={info['cat']} 说明id={info['sid']}")

        c = ws.cell(row=r, column=out_col, value=value)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if used != COL_DATA_TID[0]:
            log(f"  第{r}行 提示: {COL_DATA_TID[0]} 未在 sample 中命中，"
                f"改用 {used} 匹配(两列疑似标反)")

    ws.column_dimensions[get_column_letter(out_col)].width = 60
    wb.save(out_path)
    log(f"完成: 成功{ok} 行, 模板未匹配{miss_tpl} 行, XML无该键{miss_key} 行")
    log(f"匹配来源: {COL_DATA_TID[0]} {used_main} 行, "
        f"{COL_DATA_TID_FALLBACK[0]}(回退) {used_fb} 行")
    log(f"输出: {out_path}")
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description="大字段XML解析并回填流程说明")
    ap.add_argument("--sample", default=SAMPLE_FILE)
    ap.add_argument("--data", default=DATA_FILE)
    ap.add_argument("--out", default=OUT_FILE)
    ap.add_argument("--inplace", action="store_true", help="写回原文件(自动备份)")
    a = ap.parse_args()

    log("start")
    for p in (a.sample, a.data):
        if not os.path.exists(p):
            log(f"[错误] 文件不存在: {p}")
            return 1
    return run(a.sample, a.data, a.out, a.inplace)


if __name__ == "__main__":
    sys.exit(main())
