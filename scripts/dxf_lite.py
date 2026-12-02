#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Zero-dependency DXF reader.

Reads the ENTITIES section of an ASCII DXF with nothing but the standard
library, and returns the same structure as analyze_dxf.analyze() so the rest
of the pipeline does not care which backend produced it.

Supported entities: LINE, LWPOLYLINE, POLYLINE (+VERTEX/SEQEND), TEXT, MTEXT,
DIMENSION, ARC, CIRCLE, INSERT (counted only).

Known limits versus ezdxf:
- Block references are counted, not exploded. Geometry drawn inside a block
  definition does not contribute to layer lengths unless it also appears in
  model space.
- Bulge (arc segments inside a polyline) is measured as a straight chord, so
  an arc-heavy polyline reads slightly short. For foundation pit outlines
  built from straight segments this makes no difference.
- Binary DXF is not supported; convert to ASCII DXF first.
"""
import math

_ENCODINGS = ("utf-8-sig", "utf-8", "gb18030", "latin-1")


def load_text(path):
    """Decode a DXF file, trying UTF-8 then GB18030 before falling back."""
    with open(path, "rb") as fh:
        raw = fh.read()
    if raw[:18] == b"AutoCAD Binary DXF":
        raise ValueError("二进制 DXF 不支持，请先转成 ASCII DXF（ODA 转换时选 ASCII）")
    for enc in _ENCODINGS:
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1", "replace"), "latin-1"


def read_pairs(text):
    """Parse group code / value pairs. Code lines carry the integer code."""
    lines = text.splitlines()
    pairs = []
    i = 0
    total = len(lines)
    while i < total - 1:
        code_raw = lines[i].strip()
        if not code_raw:
            i += 1
            continue
        try:
            code = int(code_raw)
        except ValueError:
            i += 1
            continue
        pairs.append((code, lines[i + 1].rstrip("\r")))
        i += 2
    return pairs


def split_sections(pairs):
    """Group pairs by section name (HEADER, TABLES, ENTITIES, ...)."""
    sections = {}
    current = None
    i = 0
    while i < len(pairs):
        code, value = pairs[i]
        text = value.strip()
        if code == 0 and text == "SECTION":
            name = None
            if i + 1 < len(pairs) and pairs[i + 1][0] == 2:
                name = pairs[i + 1][1].strip()
            current = name or "<unnamed>"
            sections.setdefault(current, [])
            i += 2
            continue
        if code == 0 and text == "ENDSEC":
            current = None
            i += 1
            continue
        if current is not None:
            sections[current].append((code, value))
        i += 1
    return sections


def split_entities(body):
    """Split a section body into entities keyed by their type."""
    entities = []
    current = None
    for code, value in body:
        if code == 0:
            if current is not None:
                entities.append(current)
            current = {"type": value.strip(), "data": []}
        elif current is not None:
            current["data"].append((code, value))
    if current is not None:
        entities.append(current)
    return entities


def _first(data, code, default=None):
    for c, v in data:
        if c == code:
            return v
    return default


def _all(data, code):
    return [v for c, v in data if c == code]


def _num(value, default=0.0):
    try:
        return float(value)
    except (TypeError, ValueError):
        return default


def _coord(data, code, default=0.0):
    return _num(_first(data, code, default))


def lw_points(data):
    """Vertices of a LWPOLYLINE: repeated 10 (x) / 20 (y) pairs."""
    points = []
    for code, value in data:
        if code == 10:
            points.append([_num(value), 0.0])
        elif code == 20 and points:
            points[-1][1] = _num(value)
    return [(p[0], p[1]) for p in points]


def mtext_body(data):
    """MTEXT stores text in one or more 3 groups followed by a final 1 group."""
    chunks = [v for c, v in data if c == 3]
    tail = _first(data, 1)
    if tail is not None:
        chunks.append(tail)
    raw = "".join(chunks)
    return raw.replace("\\P", "\n").replace("\\p", "\n").strip()


def polyline_length(points, closed=False):
    if len(points) < 2:
        return 0.0
    total = sum(
        math.hypot(points[i + 1][0] - points[i][0], points[i + 1][1] - points[i][1])
        for i in range(len(points) - 1)
    )
    if closed and len(points) > 2:
        total += math.hypot(points[0][0] - points[-1][0], points[0][1] - points[-1][1])
    return total


def dxf_version(header):
    for i, (code, value) in enumerate(header):
        if code == 9 and value.strip() == "$ACADVER":
            for c2, v2 in header[i + 1:i + 3]:
                if c2 == 1:
                    return v2.strip()
    return "unknown"


def layer_table(tables_body):
    names = []
    for ent in split_entities(tables_body):
        if ent["type"] == "LAYER":
            name = _first(ent["data"], 2)
            if name:
                names.append(name.strip())
    return names


def analyze(path):
    """Return the same dict shape as analyze_dxf.analyze()."""
    text, encoding = load_text(path)
    sections = split_sections(read_pairs(text))
    entities = split_entities(sections.get("ENTITIES", []))

    texts = []
    dimensions = []
    polylines = []
    layer_length = {}
    layer_count = {}

    i = 0
    while i < len(entities):
        ent = entities[i]
        etype = ent["type"]
        data = ent["data"]

        if etype == "POLYLINE":
            points = []
            j = i + 1
            while j < len(entities) and entities[j]["type"] == "VERTEX":
                vdata = entities[j]["data"]
                points.append((_coord(vdata, 10), _coord(vdata, 20)))
                j += 1
            if j < len(entities) and entities[j]["type"] == "SEQEND":
                j += 1
            layer = (_first(data, 8) or "0").strip()
            flag = int(_num(_first(data, 70, 0)))
            closed = bool(flag & 1)
            length = polyline_length(points, closed)
            layer_length[layer] = layer_length.get(layer, 0.0) + length
            layer_count.setdefault(layer, {})
            layer_count[layer]["POLYLINE"] = layer_count[layer].get("POLYLINE", 0) + 1
            if points:
                xs = [p[0] for p in points]
                ys = [p[1] for p in points]
                polylines.append({
                    "layer": layer, "closed": closed, "points": len(points),
                    "length_mm": round(length, 1),
                    "start": [round(points[0][0], 1), round(points[0][1], 1)],
                    "end": [round(points[-1][0], 1), round(points[-1][1], 1)],
                    "x_min": round(min(xs), 1), "x_max": round(max(xs), 1),
                    "y_min": round(min(ys), 1), "y_max": round(max(ys), 1),
                })
            i = j
            continue

        layer = (_first(data, 8) or "0").strip()
        layer_count.setdefault(layer, {})

        if etype == "TEXT":
            body = (_first(data, 1) or "").strip()
            layer_count[layer]["TEXT"] = layer_count[layer].get("TEXT", 0) + 1
            if body:
                texts.append({
                    "type": "TEXT", "x": round(_coord(data, 10), 1),
                    "y": round(_coord(data, 20), 1),
                    "height": round(_coord(data, 40), 2),
                    "layer": layer, "text": body,
                })

        elif etype == "MTEXT":
            body = mtext_body(data)
            layer_count[layer]["MTEXT"] = layer_count[layer].get("MTEXT", 0) + 1
            if body:
                texts.append({
                    "type": "MTEXT", "x": round(_coord(data, 10), 1),
                    "y": round(_coord(data, 20), 1),
                    "height": round(_coord(data, 40), 2),
                    "layer": layer, "text": body,
                })

        elif etype == "DIMENSION":
            layer_count[layer]["DIMENSION"] = layer_count[layer].get("DIMENSION", 0) + 1
            dimensions.append({
                "layer": layer,
                "text": (_first(data, 1) or "").strip(),
                "defpoint": [round(_coord(data, 10), 1),
                             round(_coord(data, 20), 1),
                             round(_coord(data, 30), 1)],
            })

        elif etype == "LINE":
            x1, y1 = _coord(data, 10), _coord(data, 20)
            x2, y2 = _coord(data, 11), _coord(data, 21)
            length = math.hypot(x2 - x1, y2 - y1)
            layer_length[layer] = layer_length.get(layer, 0.0) + length
            layer_count[layer]["LINE"] = layer_count[layer].get("LINE", 0) + 1

        elif etype == "LWPOLYLINE":
            layer_count[layer]["LWPOLYLINE"] = layer_count[layer].get("LWPOLYLINE", 0) + 1
            points = lw_points(data)
            closed = bool(int(_num(_first(data, 70, 0))) & 1)
            length = polyline_length(points, closed)
            layer_length[layer] = layer_length.get(layer, 0.0) + length
            if points:
                xs = [p[0] for p in points]
                ys = [p[1] for p in points]
                polylines.append({
                    "layer": layer, "closed": closed, "points": len(points),
                    "length_mm": round(length, 1),
                    "start": [round(points[0][0], 1), round(points[0][1], 1)],
                    "end": [round(points[-1][0], 1), round(points[-1][1], 1)],
                    "x_min": round(min(xs), 1), "x_max": round(max(xs), 1),
                    "y_min": round(min(ys), 1), "y_max": round(max(ys), 1),
                })

        elif etype == "ARC":
            layer_count[layer]["ARC"] = layer_count[layer].get("ARC", 0) + 1
            radius = _coord(data, 40)
            start = math.radians(_coord(data, 50))
            end = math.radians(_coord(data, 51))
            sweep = end - start if end >= start else end + 2 * math.pi - start
            layer_length[layer] = layer_length.get(layer, 0.0) + radius * sweep

        elif etype == "CIRCLE":
            layer_count[layer]["CIRCLE"] = layer_count[layer].get("CIRCLE", 0) + 1
            layer_length[layer] = layer_length.get(layer, 0.0) + 2 * math.pi * _coord(data, 40)

        elif etype == "INSERT":
            layer_count[layer]["INSERT"] = layer_count[layer].get("INSERT", 0) + 1

        i += 1

    texts.sort(key=lambda t: (-t["y"], t["x"]))

    declared = layer_table(sections.get("TABLES", []))
    names = []
    for name in declared + list(layer_count.keys()):
        if name not in names:
            names.append(name)

    return {
        "file": path,
        "dxf_version": dxf_version(sections.get("HEADER", [])),
        "encoding": encoding,
        "parser": "dxf_lite",
        "layers": [{"name": n, "entities": layer_count.get(n, {})} for n in names],
        "texts": texts,
        "dimensions": dimensions,
        "polylines": sorted(polylines, key=lambda p: -p["length_mm"]),
        "layer_length_mm": {k: round(v, 1) for k, v in layer_length.items()},
    }


if __name__ == "__main__":
    import json
    import sys

    if len(sys.argv) < 2:
        sys.exit("usage: python dxf_lite.py drawing.dxf [out.json]")
    result = analyze(sys.argv[1])
    if len(sys.argv) > 2:
        with open(sys.argv[2], "w", encoding="utf-8") as fh:
            json.dump(result, fh, ensure_ascii=False, indent=2)
        print("JSON written to", sys.argv[2])
    else:
        print(json.dumps(result, ensure_ascii=False, indent=2))
