# -*- coding: utf-8 -*-
"""下载 ECharts + echarts-gl + 中国 GeoJSON 到 h5/，供 3D 地图使用（离线可内嵌）。"""
import os
import urllib.request

D = r"C:\Users\admin\CodeBuddy\AI Analysis\rebuild profit\h5"
FILES = {
    "echarts.min.js": "https://cdn.jsdelivr.net/npm/echarts@5.5.0/dist/echarts.min.js",
    "echarts-gl.min.js": "https://cdn.jsdelivr.net/npm/echarts-gl@2.0.9/dist/echarts-gl.min.js",
}
for name, url in FILES.items():
    p = os.path.join(D, name)
    data = urllib.request.urlopen(url, timeout=40).read()
    with open(p, "wb") as f:
        f.write(data)
    print(f"OK {name} {len(data)/1024:.0f}KB")

url = "https://geo.datav.aliyun.com/areas_v3/bound/100000_full.json"
gj = urllib.request.urlopen(url, timeout=40).read().decode("utf-8")
with open(os.path.join(D, "china_geo.json"), "w", encoding="utf-8") as f:
    f.write(gj)
print(f"OK china_geo.json {len(gj)/1024:.0f}KB")
