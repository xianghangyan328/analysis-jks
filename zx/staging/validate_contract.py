# -*- coding: utf-8 -*-
"""数据契约校验器（第二套整改逻辑：标准化 staging 层的第一道闸门）。

用法：
    python staging/validate_contract.py --contract config/contracts/t1_sjy_sz.json \
        --file "D:\\sandbox\\analysis\\profit\\test\\当年S经营收支表.xlsx"

作用：
    1) 按契约定位 sheet 与表头行（固定 / 扫描）
    2) 用「标准列名 + 别名 + 排除词」反查实际列号，定位失败即报错
    3) 执行行级校验（最少行数 / 关键列填充率 / 枚举值 / 合计一致性）
    4) 输出 JSON 报告到 reports/，供人工确认后再进入下游

设计原则：
    - 只读文件，绝不修改源文件
    - 定位失败不静默：missing_required 非空 → exit code 1
"""
import argparse
import io
import json
import os
import re
import sys
from datetime import datetime

import openpyxl
from openpyxl.utils import get_column_letter

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REPORT_DIR = os.path.join(BASE, 'reports')


def clean(s):
    """列名归一化：去换行/空格，统一全角括号。
    注意：不删除括号内内容——「累计回收现金收入（含税）」与（不含税）靠括号区分。"""
    if s is None:
        return ''
    s = str(s).replace('\n', '').replace('\r', '').replace(' ', '').replace('\u3000', '')
    s = s.replace('（', '(').replace('）', ')')
    return s.strip()


def find_sheet(wb, spec):
    """按契约定位 sheet。fixed → 精确名；scan/cardinality → 第一个 sheet。"""
    mode = spec.get('mode', 'fixed')
    if mode == 'fixed':
        name = spec['name']
        if name in wb.sheetnames:
            return wb[name]
        # 模糊兜底：前 4 字匹配
        for n in wb.sheetnames:
            if n[:4] == name[:4]:
                return wb[n]
        raise SystemExit(f'[FATAL] sheet 不存在: {name}；实际: {wb.sheetnames[:8]}')
    return wb[wb.sheetnames[0]]


def find_header_row(ws, spec, max_col_probe=6):
    """按契约定位表头行。fixed → 直接用；scan → 前 N 行找 require_any 关键字。"""
    mode = spec.get('mode', 'scan')
    if mode == 'fixed':
        return int(spec['row'])
    keys = spec.get('require_any') or ['序号', '区域']
    limit = int(spec.get('search_rows', 20))
    for r in range(1, min(ws.max_row, limit) + 1):
        cells = [clean(ws.cell(row=r, column=c).value) for c in range(1, max_col_probe + 1)]
        if any(k in c for c in cells for k in keys):
            return r
    raise SystemExit(f'[FATAL] 表头行定位失败（前 {limit} 行未找到关键字 {keys}）')


def build_header(ws, header_row):
    """{归一化列名: [列号...]} 保留重复列位置，供 take=last 使用。"""
    hmap = {}
    for c in range(1, ws.max_column + 1):
        n = clean(ws.cell(row=header_row, column=c).value)
        if n:
            hmap.setdefault(n, []).append(c)
    return hmap


def resolve_columns(hmap, columns):
    """按标准列 → 别名顺序解析实际列号，返回 resolved/missing/ambiguous。"""
    resolved, missing, ambiguous = {}, [], []
    for col in columns:
        std = col['std']
        aliases = [clean(a) for a in col.get('aliases', [std])]
        excludes = [clean(x) for x in col.get('exclude', [])]
        take_last = col.get('take') == 'last'
        hit = None
        # 一级：别名精确命中
        for a in aliases:
            if a in hmap:
                cands = [c for c in hmap[a] if not any(e in a for e in excludes)]
                if cands:
                    hit = cands[-1] if take_last else cands[0]
                    break
        # 二级：包含命中（排除词过滤）
        if hit is None:
            cands = []
            for name, cols in hmap.items():
                if any(e in name for e in excludes):
                    continue
                if any(a and a in name for a in aliases):
                    cands.extend(cols)
            cands = sorted(set(cands))
            if len(cands) > 1:
                ambiguous.append({
                    'std': std,
                    'candidates': [f'{get_column_letter(c)}({ws_hdr(c, hmap)})' for c in cands],
                })
            if cands:
                hit = cands[-1] if take_last else cands[0]
        if hit is None:
            # python 计算列不要求在源表中存在，由代码自算（禁止依赖 Excel 公式缓存）
            if col.get('required') and col.get('computed_by') != 'python':
                missing.append(std)
        else:
            resolved[std] = hit
    return resolved, missing, ambiguous


def ws_hdr(col, hmap):
    for name, cols in hmap.items():
        if col in cols:
            return name
    return ''


def num(v):
    if v is None or v == '':
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def run_checks(ws, header_row, resolved, checks):
    """执行行级校验，返回结果列表。"""
    out = []
    max_row = ws.max_row
    data_rows = max_row - header_row
    for chk in checks:
        t = chk['type']
        if t == 'min_data_rows':
            ok = data_rows >= int(chk['value'])
            out.append({'check': f'数据行数 >= {chk["value"]}', 'pass': ok,
                        'detail': f'实际 {data_rows} 行'})
        elif t == 'non_empty_ratio':
            std = chk['std']
            col = resolved.get(std)
            if not col:
                out.append({'check': f'{std} 填充率', 'pass': False, 'detail': '列未定位'})
                continue
            filled = sum(1 for r in range(header_row + 1, max_row + 1)
                         if ws.cell(row=r, column=col).value not in (None, ''))
            ratio = filled / data_rows if data_rows else 0
            out.append({'check': f'{std} 填充率 >= {chk["min"]}',
                        'pass': ratio >= float(chk['min']), 'detail': f'实际 {ratio:.2%}'})
        elif t == 'value_in_set':
            std = chk['std']
            col = resolved.get(std)
            if not col:
                out.append({'check': f'{std} 取值集合', 'pass': False, 'detail': '列未定位'})
                continue
            allowed = set(chk['values'])
            seen = set()
            for r in range(header_row + 1, max_row + 1):
                v = ws.cell(row=r, column=col).value
                if v not in (None, ''):
                    seen.add(str(v).strip())
            bad = sorted(seen - allowed)
            out.append({'check': f'{std} 取值合法', 'pass': not bad,
                        'detail': f'非法值: {bad[:5]}' if bad else f'{len(seen)} 种取值全部合法'})
        elif t == 'sum_consistency':
            tcol = resolved.get(chk['target'])
            cols = [resolved.get(c) for c in chk['equals_sum_of']]
            if not tcol or any(c is None for c in cols):
                out.append({'check': f'{chk["target"]} 加总一致性', 'pass': False, 'detail': '相关列未全部定位'})
                continue
            total, parts = 0.0, 0.0
            for r in range(header_row + 1, max_row + 1):
                tv = num(ws.cell(row=r, column=tcol).value)
                if tv is not None:
                    total += tv
                for c in cols:
                    pv = num(ws.cell(row=r, column=c).value)
                    if pv is not None:
                        parts += pv
            diff_pct = abs(total - parts) / abs(total) * 100 if total else 0
            tol = float(chk.get('tolerance_pct', 0.5))
            out.append({'check': f'{chk["target"]} ≈ 分项之和（容差 {tol}%）',
                        'pass': diff_pct <= tol,
                        'detail': f'合计 {total:,.2f} vs 分项 {parts:,.2f}，偏差 {diff_pct:.3f}%'})
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--contract', required=True)
    ap.add_argument('--file', required=True)
    args = ap.parse_args()

    contract = json.load(open(args.contract, encoding='utf-8'))
    print('=' * 74)
    print(f'契约: {contract["id"]} — {contract["display"]}')
    print(f'文件: {args.file}')

    if not os.path.exists(args.file):
        raise SystemExit('[FATAL] 文件不存在')

    wb = openpyxl.load_workbook(args.file, data_only=True, read_only=True)
    ws = find_sheet(wb, contract['sheet'])
    header_row = find_header_row(ws, contract['header'])
    hmap = build_header(ws, header_row)
    print(f'sheet: {ws.title} | 表头行: {header_row} | 数据行: {ws.max_row - header_row} | 列数: {ws.max_column}')

    resolved, missing, ambiguous = resolve_columns(hmap, contract['columns'])

    # 列数契约
    colcount = contract.get('column_count')
    colcount_ok, colcount_detail = True, ''
    if colcount:
        exp, tol = colcount['expected'], colcount.get('tolerance', 0)
        colcount_ok = abs(ws.max_column - exp) <= tol
        colcount_detail = f'期望 {exp}±{tol}，实际 {ws.max_column}'

    print('\n-- 列定位结果 --')
    for col in contract['columns']:
        std = col['std']
        c = resolved.get(std)
        mark = 'OK ' if c else ('MISS' if col.get('required') else 'skip')
        where = f'{get_column_letter(c)}({c})' if c else '-'
        extra = ' [python 计算]' if col.get('computed_by') == 'python' else ''
        print(f'  [{mark:4}] {std:24} → {where}{extra}')

    checks = run_checks(ws, header_row, resolved, contract.get('row_checks', []))
    print('\n-- 行级校验 --')
    for chk in checks:
        print(f'  [{"PASS" if chk["pass"] else "FAIL"}] {chk["check"]}: {chk["detail"]}')

    hard_fail = bool(missing) or not colcount_ok or any(not c['pass'] for c in checks)
    report = {
        'contract': contract['id'],
        'file': args.file,
        'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'sheet': ws.title,
        'header_row': header_row,
        'data_rows': ws.max_row - header_row,
        'columns_actual': ws.max_column,
        'column_count': {'pass': colcount_ok, 'detail': colcount_detail},
        'resolved': {k: get_column_letter(v) for k, v in resolved.items()},
        'missing_required': missing,
        'ambiguous': ambiguous,
        'checks': checks,
        'result': 'FAIL' if hard_fail else 'PASS',
    }
    os.makedirs(REPORT_DIR, exist_ok=True)
    name = f"{contract['id']}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
    path = os.path.join(REPORT_DIR, name)
    json.dump(report, open(path, 'w', encoding='utf-8'), ensure_ascii=False, indent=2)

    print('\n-- 结论 --')
    if missing:
        print(f'  [FAIL] 必填列缺失: {missing}')
    if ambiguous:
        print(f'  [WARN] 列名歧义: {ambiguous}')
    print(f'  总体: {report["result"]}    报告: {os.path.relpath(path, BASE)}')
    wb.close()
    sys.exit(0 if report['result'] == 'PASS' else 1)


if __name__ == '__main__':
    main()
