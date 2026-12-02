#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Extract text annotations, layer stats and geometry measurements from DXF.

Works with or without ezdxf installed:
- ezdxf present  -> full parser
- ezdxf missing  -> built-in dxf_lite (standard library only), same output shape

Usage:
    python analyze_dxf.py drawing.dxf
    python analyze_dxf.py drawing.dxf --json out.json
    python analyze_dxf.py drawing.dxf --layer "0-基坑轮廓"
"""
import argparse
import collections
import json
import math
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import dxf_lite

try:
    import ezdxf
    HAS_EZDXF = True
except ImportError:
    ezdxf = None
    HAS_EZDXF = False


def polyline_length(points, closed=False):
    if len(points) < 2:
        return 0.0
    total = sum(math.hypot(points[i + 1][0] - points[i][0],
                           points[i + 1][1] - points[i][1])
                for i in range(len(points) - 1))
    if closed and len(points) > 2:
        total += math.hypot(points[0][0] - points[-1][0],
                            points[0][1] - points[-1][1])
    return total


def analyze_with_ezdxf(path):
    doc = ezdxf.readfile(path)
    msp = doc.modelspace()
    texts = []
    layer_stats = collections.defaultdict(lambda: collections.Counter())
    layer_length = collections.defaultdict(float)
    polylines = []
    dimensions = []

    for e in msp:
        etype = e.dxftype()
        layer = e.dxf.layer
        layer_stats[layer][etype] += 1

        if etype == "TEXT" and e.dxf.text.strip():
            p = e.dxf.insert
            texts.append({"type": "TEXT", "x": round(p.x, 1), "y": round(p.y, 1),
                          "height": round(e.dxf.height, 2), "layer": layer,
                          "text": e.dxf.text.strip()})
        elif etype == "MTEXT" and e.text.strip():
            p = e.dxf.insert
            texts.append({"type": "MTEXT", "x": round(p.x, 1), "y": round(p.y, 1),
                          "height": round(e.dxf.char_height, 2), "layer": layer,
                          "text": e.text.strip()})
        elif etype == "DIMENSION":
            dimensions.append({"layer": layer, "text": e.dxf.get("text", ""),
                               "defpoint": [round(v, 1) for v in e.dxf.defpoint]})
        elif etype == "LINE":
            a, b = e.dxf.start, e.dxf.end
            layer_length[layer] += math.hypot(b.x - a.x, b.y - a.y)
        elif etype == "LWPOLYLINE":
            pts = [(x, y) for x, y, *_ in e.get_points("xy")]
            length = polyline_length(pts, e.closed)
            layer_length[layer] += length
            if pts:
                polylines.append({
                    "layer": layer, "closed": bool(e.closed), "points": len(pts),
                    "length_mm": round(length, 1),
                    # 首尾点必须留着：PDF 转 DWG 常把一个坑的轮廓拆成几段开放线，
                    # 只有端点才能把它们重新串成一个环，光看 bbox 串不起来。
                    "start": [round(pts[0][0], 1), round(pts[0][1], 1)],
                    "end": [round(pts[-1][0], 1), round(pts[-1][1], 1)],
                    "x_min": round(min(p[0] for p in pts), 1),
                    "x_max": round(max(p[0] for p in pts), 1),
                    "y_min": round(min(p[1] for p in pts), 1),
                    "y_max": round(max(p[1] for p in pts), 1),
                })

    texts.sort(key=lambda t: (-t["y"], t["x"]))
    return {
        "file": path, "dxf_version": doc.dxfversion, "parser": "ezdxf",
        "layers": [{"name": l.dxf.name, "entities": dict(layer_stats[l.dxf.name])}
                   for l in doc.layers],
        "texts": texts, "dimensions": dimensions,
        "polylines": sorted(polylines, key=lambda p: -p["length_mm"]),
        "layer_length_mm": {k: round(v, 1) for k, v in layer_length.items()},
    }


def analyze(path):
    if HAS_EZDXF:
        try:
            return analyze_with_ezdxf(path)
        except Exception as exc:
            print(f"[提示] ezdxf 解析失败（{type(exc).__name__}: {exc}），"
                  f"改用内置 dxf_lite 重试。图纸可能来自旧版 CAD 或经过手工编辑。",
                  file=sys.stderr)
    return dxf_lite.analyze(path)


def print_report(data, layer_filter=None):
    print(f"DXF: {data['file']}  version={data['dxf_version']}  parser={data.get('parser', '?')}")
    print("\n=== LAYERS ===")
    for layer in data["layers"]:
        print(f"  {layer['name']:24s} {layer['entities']}")
    print("\n=== TEXT ANNOTATIONS (by drawing position) ===")
    for t in data["texts"]:
        if layer_filter and t["layer"] != layer_filter:
            continue
        print(f"  [{t['type']}] y={t['y']} x={t['x']} h={t['height']} [{t['layer']}] {t['text']}")
    print("\n=== DIMENSIONS ===")
    for d in data["dimensions"]:
        print(f"  {d}")
    print("\n=== POLYLINES (longest first) ===")
    for p in data["polylines"][:60]:
        if layer_filter and p["layer"] != layer_filter:
            continue
        print(f"  {p['layer']:16s} closed={p['closed']} pts={p['points']:3d} "
              f"len={p['length_mm']/1000:8.2f}m "
              f"x[{p['x_min']/1000:.1f},{p['x_max']/1000:.1f}] "
              f"y[{p['y_min']/1000:.1f},{p['y_max']/1000:.1f}]")
    print("\n=== LAYER TOTAL LINE LENGTH ===")
    for layer, length in sorted(data["layer_length_mm"].items(), key=lambda kv: -kv[1]):
        print(f"  {layer:24s} {length/1000:10.1f} m")


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("dxf")
    ap.add_argument("--json", help="write structured JSON to this file")
    ap.add_argument("--layer", help="only print texts/polylines on this layer")
    args = ap.parse_args()

    if not HAS_EZDXF:
        print("[提示] 未安装 ezdxf，已切换到内置解析器 dxf_lite（纯标准库）。"
              "块引用不会展开，多段线圆弧按弦长计。", file=sys.stderr)

    data = analyze(args.dxf)
    if args.json:
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        print(f"JSON written to {args.json}")
    print_report(data, args.layer)


if __name__ == "__main__":
    main()
