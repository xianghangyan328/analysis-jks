# -*- coding: utf-8 -*-
import json
p = r"C:\Users\admin\CodeBuddy\AI Analysis\rebuild profit\h5\china_geo.json"
out = r"C:\Users\admin\CodeBuddy\AI Analysis\rebuild profit\h5\china_geo_data.js"
raw = open(p, encoding="utf-8").read()
js = "/* 中国省级 GeoJSON（DataV，供 ECharts GL geo3D 使用，离线内嵌） */\nwindow.CHINA_GEO=" + raw.strip() + ";\n"
open(out, "w", encoding="utf-8").write(js)
print("OK", len(js) // 1024, "KB")
