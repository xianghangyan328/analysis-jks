# -*- coding: utf-8 -*-
import json, os, sys, traceback
import pandas as pd

try:
    SRC = r"D:\sandbox\analysis\profit\test\据项目状态分析表.xlsx"
    OUT = r"c:\Users\admin\CodeBuddy\AI Analysis\profit\bi_data.json"

    df = pd.read_excel(SRC, header=None)
    
    metric_names = {}
    max_col = df.shape[1] - 1
    for c in range(4, max_col):
        name = str(df.iloc[1, c])
        if name == "nan":
            continue
        if c % 2 == 0 and (c + 1) <= max_col:
            metric_names[c] = {"name": name, "last": c, "this": c + 1}

    data = []
    for r in range(3, df.shape[0]):
        row = df.iloc[r]
        if pd.isna(row[1]):
            continue
        entry = {
            "type": str(row[0]),
            "status": str(row[1]),
            "time": str(row[2]) if not pd.isna(row[2]) else "-",
            "region": str(row[3]),
        }
        for col_idx, info in metric_names.items():
            last_val = row[info["last"]]
            this_val = row[info["this"]]
            entry[f"{info['name']}_去年"] = float(last_val) if not pd.isna(last_val) else 0
            entry[f"{info['name']}_今年"] = float(this_val) if not pd.isna(this_val) else 0
        data.append(entry)

    types = sorted(set(d["type"] for d in data))
    statuses = sorted(set(d["status"] for d in data))
    region_order = ["重庆","华中","渝西","东部","云贵","四川","华北"]
    regions = [d["region"] for d in data 
               if d["region"] != "合计" and d["status"] == statuses[0] and d["type"] == types[0]]
    regions = sorted(set(regions), key=lambda x: region_order.index(x) if x in region_order else 999)

    metrics = []
    for info in metric_names.values():
        metrics.append({
            "label": info["name"],
            "lastKey": f"{info['name']}_去年",
            "thisKey": f"{info['name']}_今年"
        })

    result = {
        "types": types,
        "statuses": statuses,
        "regions": regions,
        "metrics": metrics,
        "data": data
    }

    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    print("OK: {}".format(OUT))

except Exception:
    traceback.print_exc()
