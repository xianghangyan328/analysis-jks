# -*- coding: utf-8 -*-
"""把 DataV 全国省级 GeoJSON 简化为内嵌 JS 的中国地图轮廓数据。
输出 h5/china_map_data.js：window.CHINA_MAP = { viewBox, paths:[{name, d, cx, cy}] }
保留省级边界轮廓用于背景，坐标做等距投影 + 抽稀，离线单文件可用。"""
import json
import urllib.request
import math

URL = "https://geo.datav.aliyun.com/areas_v3/bound/100000_full.json"
OUT = r"C:\Users\admin\CodeBuddy\AI Analysis\rebuild profit\h5\china_map_data.js"

raw = urllib.request.urlopen(URL, timeout=30).read().decode("utf-8")
gj = json.loads(raw)

# 经纬度 → SVG 坐标：等距圆柱近似（中国范围 73~135E, 18~54N）
LON0, LON1, LAT0, LAT1 = 73.0, 135.0, 17.0, 55.0
W, H = 900, 640
PAD = 12


def project(lon, lat):
    x = PAD + (lon - LON0) / (LON1 - LON0) * (W - 2 * PAD)
    y = PAD + (LAT1 - lat) / (LAT1 - LAT0) * (H - 2 * PAD)
    return x, y


def simp(points, eps=0.35):
    """道格拉斯-普克抽稀（像素坐标）"""
    if len(points) < 3:
        return points

    def d2(p, a, b):
        dx, dy = b[0] - a[0], b[1] - a[1]
        if dx == dy == 0:
            return (p[0] - a[0]) ** 2 + (p[1] - a[1]) ** 2
        t = max(0, min(1, ((p[0] - a[0]) * dx + (p[1] - a[1]) * dy) / (dx * dx + dy * dy)))
        return (p[0] - a[0] - t * dx) ** 2 + (p[1] - a[1] - t * dy) ** 2

    keep = [False] * len(points)
    keep[0] = keep[-1] = True
    stack = [(0, len(points) - 1)]
    while stack:
        i, j = stack.pop()
        mx, mi = -1, None
        for k in range(i + 1, j):
            dd = d2(points[k], points[i], points[j])
            if dd > mx:
                mx, mi = dd, k
        if mi is not None and mx > eps * eps:
            keep[mi] = True
            stack.append((i, mi))
            stack.append((mi, j))
    return [p for p, k in zip(points, keep) if k]


def rings_to_path(rings, eps):
    parts = []
    for ring in rings:
        pts = simp([project(float(c[0]), float(c[1])) for c in ring], eps)
        if len(pts) < 3:
            continue
        parts.append("M" + "L".join(f"{x:.1f},{y:.1f}" for x, y in pts) + "Z")
    return "".join(parts)


paths = []
for feat in gj["features"]:
    geom = feat.get("geometry") or {}
    typ = geom.get("type")
    coords = geom.get("coordinates") or []
    name = feat.get("properties", {}).get("name", "")
    if typ == "Polygon":
        rings = coords
    elif typ == "MultiPolygon":
        rings = [r for poly in coords for r in poly]
    else:
        continue
    d = rings_to_path(rings, eps=0.5)
    if not d:
        continue
    # 锚点：取最大环的包围盒中心（用于未来省份标注，当前不用）
    pts = [project(float(c[0]), float(c[1])) for c in max(rings, key=len)]
    cx = sum(p[0] for p in pts) / len(pts)
    cy = sum(p[1] for p in pts) / len(pts)
    paths.append({"name": name, "d": d, "cx": round(cx, 1), "cy": round(cy, 1)})

js = ("/* 中国省级轮廓（DataV GeoJSON 简化内嵌，离线可用） */\n"
      "window.CHINA_MAP=" + json.dumps(
          {"viewBox": f"0 0 {W} {H}", "w": W, "h": H, "paths": paths},
          ensure_ascii=False, separators=(",", ":")) + ";\n")
with open(OUT, "w", encoding="utf-8") as f:
    f.write(js)
print(f"OK {OUT}  provinces={len(paths)}  size={len(js)/1024:.1f}KB")
