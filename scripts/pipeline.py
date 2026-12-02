#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""One-command pipeline: drawing + construction plan -> BOQ draft + summary.

This is the entry point. Do not run the individual scripts one at a time;
run this once and read the summary it produces.

Usage:
    python scripts/pipeline.py --dwg 图纸.dwg --docx 方案.docx --out out
    python scripts/pipeline.py --dxf 图纸.dxf --docx 方案.docx --out out
    python scripts/pipeline.py --dxf 图纸.dxf --out out            # 只要图纸
    python scripts/pipeline.py --dxf 图纸.dxf --out out --no-boq   # 只解析不出表

Outputs in --out:
    report.json        图纸解析结果（标注、图层、多段线）
    plan.txt           施工方案纯文本
    config.draft.json  自动填好的清单配置（待人工确认的参数已标出）
    <工程名>.xlsx       四表清单（需 openpyxl）
    summary.md         一页纸摘要：读到了什么、填了什么、还缺什么
"""
import argparse
import json
import math
import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)

DEPTH_PAT = re.compile(r"深\s*度?\s*[:：=]?\s*([0-9]+(?:\.[0-9]+)?)\s*(?:m|米)?")
SLOPE_PAT = re.compile(r"1\s*[:：]\s*(0\.\d+|\.\d+|\d+(?:\.\d+)?)(?![0-9])")
NUM_PAT = re.compile(r"([0-9]+(?:\.[0-9]+)?)")


class SafeDict(dict):
    """格式化占位符时缺键不崩，原样保留 {key}：一眼能看出哪个参数没读到。"""

    def __missing__(self, key):
        return "{" + key + "}"


# 图框、图签这类闭合线周长动辄几百米，长得最像基坑，必须排除
FRAME_PAT = re.compile(r"PUB_|TITLE|图框|图签|会签|外框|边框|FRAME|BORDER|SEAL", re.I)
# 建筑/总图构件，同样不是基坑
NOPIT_PAT = re.compile(r"屋顶|屋面|墙|门窗|轴线|标注|文字|填充|家具|楼梯|卫生间|阳台|散水|台阶|道路|绿化|地形|红线|用地", re.I)
# 真正的基坑轮廓图层
PIT_PAT = re.compile(r"基坑|支护|开挖|边坡|放坡|土钉|挂网|喷浆|PIT|SUPPORT|EXCAVAT", re.I)


def run(script, *args):
    cmd = [sys.executable, os.path.join(HERE, script)] + list(args)
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                          errors="replace", env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    return proc.returncode, (proc.stdout or "") + (proc.stderr or "")


def pick_polylines(report, layer_hint=None):
    """上口=最长闭合线；下口=与上口量级相近的第二条闭合线。

    两条硬规矩：
    1. 下口绝不能用未闭合线顶替——一条线的长度不等于任何一圈的周长。
    2. 图框、屋面、轴线这些图层先剔除。它们也是闭合大圈，周长比基坑大得多，
       不剔除就会把图框当基坑，算出几百米周长和上万平方米坡面。
    """
    def usable(p):
        layer = str(p.get("layer", ""))
        if layer_hint:
            return layer == layer_hint
        return not (FRAME_PAT.search(layer) or NOPIT_PAT.search(layer))

    closed = [p for p in report.get("polylines", []) if p.get("closed") and usable(p)]
    open_ = [p for p in report.get("polylines", []) if not p.get("closed") and usable(p)]
    closed.sort(key=lambda p: -p["length_mm"])
    open_.sort(key=lambda p: -p["length_mm"])
    top = closed[0] if closed else None
    bottom = None
    if top:
        for cand in closed[1:]:
            if cand["length_mm"] < top["length_mm"] * 0.3:
                continue
            if abs(cand["length_mm"] - top["length_mm"]) < 1000:
                continue
            bottom = cand
            break
    return top, bottom, (open_[0] if open_ else None)


def pit_layer_confirmed(top):
    """上口所在图层是否是明确的基坑图层。"""
    if not top:
        return False
    return bool(PIT_PAT.search(str(top.get("layer", ""))))


def _usable(p, layer_hint):
    layer = str(p.get("layer", ""))
    if layer_hint:
        return layer == layer_hint
    return not (FRAME_PAT.search(layer) or NOPIT_PAT.search(layer))


def chain_rings(polys, tol=1200.0):
    """把端点相接的多段线串成环。

    PDF 转出来的 DWG 常把一个坑的轮廓拆成几段开放线：一条长边、两根短端头、
    几条直边，各自独立。只取最长那段当周长，量出来会只有真实的一半左右；
    拿它去和方案的长宽对，反而显得图纸"对不上"，于是退回矩形外接——
    矩形周长比异形轮廓大 10% 以上，坡面面积跟着一起高估。

    按端点距离首尾相接，才能还原设计原本画的那一圈。
    """
    segs = [p for p in polys if p.get("start") and p.get("end")]
    used = [False] * len(segs)
    rings = []
    for i, s in enumerate(segs):
        if used[i]:
            continue
        used[i] = True
        pts = [tuple(s["start"]), tuple(s["end"])]
        total = s["length_mm"] or 0.0
        members = [i]
        closed = bool(s.get("closed"))
        changed = True
        while changed and not closed:
            changed = False
            tail = pts[-1]
            for j, t in enumerate(segs):
                if used[j]:
                    continue
                for a, b in ((tuple(t["start"]), tuple(t["end"])),
                             (tuple(t["end"]), tuple(t["start"]))):
                    if math.hypot(a[0] - tail[0], a[1] - tail[1]) <= tol:
                        used[j] = True
                        pts.append(b)
                        total += t["length_mm"] or 0.0
                        members.append(j)
                        changed = True
                        break
                if changed:
                    break
            if len(pts) > 2 and math.hypot(pts[-1][0] - pts[0][0],
                                           pts[-1][1] - pts[0][1]) <= tol:
                closed = True
        # 包围盒要按参与拼环的每一段各自的范围合，不能只看端点：
        # 一条 U 形长边的两个端点可能都在同一侧，只按端点算出来的盒子会小一大截，
        # 上口就套不住下口，两个环被当成两个坑。
        xs = [v for k in members for v in (segs[k]["x_min"], segs[k]["x_max"])]
        ys = [v for k in members for v in (segs[k]["y_min"], segs[k]["y_max"])]
        rings.append({"layer": s.get("layer"), "closed": closed, "points": len(pts),
                      "length_mm": round(total, 1),
                      "x_min": min(xs), "x_max": max(xs),
                      "y_min": min(ys), "y_max": max(ys)})
    return rings


def group_pits(report, layer_hint=None):
    """把闭合轮廓按空间位置聚成基坑组，每组给出 (上口, 下口)。

    一张基坑图常有好几个坑（1、2 号宿舍一个、探亲楼一个）。
    只取最长的一条会把几个坑混成一个，量成倍失真。
    """
    polys = [p for p in report.get("polylines", []) if _usable(p, layer_hint)]
    if not layer_hint:
        # 只串最长闭合线所在那一层。不指定图层时会把剖面图的边坡线、支护线
        # 一起捞进来，串出来的环不是基坑，坑数和面积全乱。
        pool = [p for p in polys if p.get("closed")] or polys
        best = max(pool, key=lambda p: p["length_mm"], default=None)
        if best:
            polys = [p for p in polys if p.get("layer") == best.get("layer")]
    closed = [p for p in polys if p.get("closed")]
    # 拼得成环就用环，拼不成才退回单条闭合线
    chained = [r for r in chain_rings(polys) if r["closed"]]
    if chained:
        closed = chained
    # 几平方米的闭合线是图例、剖面符号或索引圈，不是基坑。
    # 混进来会凭空多出几条"基坑3/4/5/6"，每个都带一整套排水防护子目。
    closed = [p for p in closed
              if (p["x_max"] - p["x_min"]) * (p["y_max"] - p["y_min"]) >= 50_000_000]
    if not closed:
        return []
    closed.sort(key=lambda p: -p["length_mm"])

    def center(p):
        return ((p["x_min"] + p["x_max"]) / 2.0, (p["y_min"] + p["y_max"]) / 2.0)

    def contains(a, b, tol=800.0):
        # 拼出来的环有时比内圈大不到一个线宽，边界差几毫米就判不成包含，
        # 上口和下口会各自成一个"坑"，坑数翻倍、坡面面积翻倍。
        return (a["x_min"] <= b["x_min"] + tol and a["x_max"] >= b["x_max"] - tol
                and a["y_min"] <= b["y_min"] + tol and a["y_max"] >= b["y_max"] - tol)

    # 同坑的上口与下口是同心套着的两条线，包围盒必有包含关系。
    # 靠"中心距离近"分组会把挨得近的两个独立基坑并成一个，漏掉一整套子目。
    groups = []
    for p in closed:
        for g in groups:
            if contains(g[0], p) or contains(p, g[0]):
                g.append(p)
                break
        else:
            groups.append([p])

    out = []
    for g in groups:
        g.sort(key=lambda p: -p["length_mm"])
        top = g[0]
        bottom = None
        for cand in g[1:]:
            if cand["length_mm"] >= top["length_mm"] * 0.7:
                bottom = cand
                break
        out.append((top, bottom))
    out.sort(key=lambda t: -t[0]["length_mm"])
    return out


BUILDING_PAT = re.compile(r"楼|宿舍|车间|厂房|车库|食堂|门诊|病房|公寓|住宅|门卫|办公楼|教学楼|综合楼")
STOP_PAT = re.compile(r"基坑|支护|开挖|边坡|放坡|平面|剖面|大样|说明|图")


def pit_label(report, top, index):
    """用基坑最近的楼号文字当部位名，找不到就用编号。"""
    cx = (top["x_min"] + top["x_max"]) / 2.0
    cy = (top["y_min"] + top["y_max"]) / 2.0
    span_x = max(top["x_max"] - top["x_min"], 1.0)
    span_y = max(top["y_max"] - top["y_min"], 1.0)
    best = None
    for t in report.get("texts", []):
        text = str(t.get("text", "")).strip()
        if not text or not BUILDING_PAT.search(text):
            continue
        name = STOP_PAT.split(text)[0].strip(" ：:、，,")
        if not name or len(name) > 20:
            continue
        tx, ty = t.get("x", 0), t.get("y", 0)
        if abs(tx - cx) > span_x * 0.9 or abs(ty - cy) > span_y * 0.9:
            continue
        dist = ((tx - cx) ** 2 + (ty - cy) ** 2) ** 0.5
        if best is None or dist < best[0]:
            best = (dist, name)
    return best[1] if best else f"基坑{index}"


# ---------------- 支护形式识别 ----------------
# 同一项目里几个基坑很少是同一个做法：浅坑自然放坡、深坑土钉墙、
# 临市政路一侧桩锚。形式不同，子目就不同，条数跟着变。
# 拿一套「修坡+挂网+喷浆」套所有坑，深坑会整块漏掉土钉注浆、桩、锚索。
SYSTEM_TITLE = {
    "dia_wall": "地下连续墙",
    "smw": "型钢水泥土搅拌墙",
    "sheet_pile": "钢板桩支护",
    "anchor_pile": "桩锚支护",
    "soil_nail": "土钉墙",
    "slope_mesh": "放坡挂网喷射混凝土",
    "slope_only": "自然放坡",
}

# 顺序即优先级：结构支护 > 土钉墙 > 挂网 > 纯放坡
SYSTEM_RULES = [
    ("dia_wall", re.compile(r"地下连续墙|地连墙|导墙")),
    ("smw", re.compile(r"SMW|水泥土搅拌桩|三轴搅拌|劲性复合")),
    ("sheet_pile", re.compile(r"钢板桩|拉森|型钢桩")),
    ("anchor_pile", re.compile(r"灌注桩|排桩|护坡桩|支护桩|桩锚|预应力锚索|冠梁")),
    ("soil_nail", re.compile(r"土钉墙|土钉|注浆锚管|锚管")),
    ("slope_mesh", re.compile(r"挂网|喷射混凝土|喷浆|钢板网|钢筋网|抹面")),
]

BAR_KG = {16: 1.578, 18: 1.998, 20: 2.466, 22: 2.984, 25: 3.853, 28: 4.834, 32: 6.313}

# 段落里出现任何一个，就说明这一坑自己写了做法，不必回头翻全文。
# 不能把「支护」算进来：方案开头「本次深基坑边坡支护主要涉及…」满篇都是这两个字，
# 一旦命中就不再回全文找做法，放坡挂网的坑会被判成自然放坡。
ANY_SYS_PAT = re.compile(
    r"土钉|锚管|锚索|锚杆|灌注桩|排桩|冠梁|钢板桩|拉森|地下连续墙|"
    r"挂网|喷射|喷浆|钢板网|钢筋网|钢丝网|放坡|抹面")


def system_from_table(plan_text, label):
    """直接读方案「边坡支护方式」这一列。

    方案里凡是列了这张表，这一列就是设计给定的结论，比正文任何叙述都权威。
    正文 1.1 节讲基础时会有「桩筏基础、桩身直径 800mm」，那些是基础桩，
    拿它判支护形式会整项目判成桩锚。返回 (形式, 出处) 或 (None, None)。
    """
    if not plan_text:
        return None, None
    nos = split_building_nos(label) or ([label] if label else [])
    if not nos:
        return None, None
    lines = plan_text.splitlines()
    for i, ln in enumerate(lines):
        if "支护方式" not in ln and "支护形式" not in ln:
            continue
        for j in range(i + 1, min(len(lines), i + 12)):
            row = lines[j]
            flat = row.replace(" ", "")
            if not any(n.replace(" ", "") in flat for n in nos):
                continue
            sm = re.search(r"放坡[^\t]{0,10}|土钉墙|桩锚[^\t]{0,6}|钢板桩[^\t]{0,6}|地下连续墙", row)
            if sm:
                name, _ = detect_system(sm.group(0))
                return name, row.strip()[:70]
    return None, None


def section_text(plan_text, label, span=10):
    """取方案里属于这个坑的那一段。

    从本坑那一行开始，遇到下一个别的楼名就截断——否则上一坑写的「土钉墙」
    会被带进来，把明明放坡的坑判成土钉墙，凭空多出成孔、注浆、钢筋一堆子目。
    """
    if not plan_text:
        return ""
    if not label:
        return plan_text
    lines = plan_text.splitlines()
    key = label.replace(" ", "")
    idx = [i for i, ln in enumerate(lines) if key and key in ln.replace(" ", "")]
    if not idx:
        base = re.search(r"\d+", label)
        if base:
            idx = [i for i, ln in enumerate(lines)
                   if base.group(0) in ln and ("坑" in ln or "楼" in ln)]
    if not idx:
        return ""
    start = idx[0]
    out = []
    for j in range(start, min(len(lines), start + span)):
        ln = lines[j]
        if j > start and BUILDING_PAT.search(ln) and key not in ln.replace(" ", ""):
            break
        out.append(ln)
    return "\n".join(out)


def detect_system(text):
    """按关键词判支护形式，返回 (代码, 依据片段)。判不出给自然放坡。

    方案 1.1 节讲基础时会写「桩筏基础、桩身直径 800mm」，这些桩是**基础桩**，
    不是支护桩。要是让「桩」字先命中，整个放坡挂网项目会被判成桩锚，凭空出
    灌注桩、冠梁、锚索一整套子目。所以先认「放坡＋挂网/喷浆」这种成对出现的
    做法描述——它只可能来自边坡支护本身。
    """
    if not text:
        return "slope_only", "无方案文本"
    m = re.search(r"放坡\s*[+＋、,，]?\s*(?:挂网|喷浆|喷射混凝土|钢板网|钢筋网)", text)
    if m:
        lo = max(0, m.start() - 10)
        return "slope_mesh", text[lo: m.end() + 20].replace("\n", " ").strip()
    for name, pat in SYSTEM_RULES:
        m = pat.search(text)
        if m:
            lo = max(0, m.start() - 20)
            return name, text[lo: m.end() + 30].replace("\n", " ").strip()
    return "slope_only", "方案未提支护形式"


def _num(pat, text, default=None, lo=None, hi=None):
    m = re.search(pat, text or "")
    if not m:
        return default, False
    try:
        v = float(m.group(1))
    except (TypeError, ValueError):
        return default, False
    if lo is not None and v < lo:
        return default, False
    if hi is not None and v > hi:
        return default, False
    return v, True


def support_params(text, depth=0.0, system="slope_mesh", fallback=""):
    """从这一坑的方案段落里抠支护参数。

    抠不到才用行业惯用值，而且只在该形式真正用到这个参数时才记假设——
    放坡挂网的项目里报一句「锚索长取20m」，只会让人以为哪里读错了。
    fallback 是全文：段落里没写的通用参数（喷层厚度、泄水孔间距）从全文补。
    """
    p, assumed = {}, []
    own = text or ""
    text = own + "\n" + (fallback or "")
    need_nail = system == "soil_nail"
    need_anchor = system == "anchor_pile"

    thk, ok = _num(r"(?:喷射混凝土|喷层|面层|喷浆)[^0-9]{0,12}(\d{2,3})\s*mm", text, None, 30, 300)
    if not ok:
        thk, ok = _num(r"厚(?:度)?\s*(\d{2,3})\s*mm", text, None, 30, 300)
    if not ok:
        thk, ok = _num(r"(?:C\d{2}|混凝土)[^0-9]{0,6}(\d{2,3})\s*mm", text, None, 30, 300)
    if not ok:
        thk = 60
        assumed.append("喷层厚度取60mm")
    p["thk"] = int(thk)

    # 网片类型先看本坑段落，再看全文，最后按形式给默认。
    # 土钉墙的网必须跟土钉端头焊接，只能是钢筋网，不会是钢板网——
    # 拿全文里的"钢板网"套到土钉墙上，是典型串味。
    if "钢板网" in own:
        p["mesh"], p["mesh_short"] = "成品钢板网，网孔60mm×100mm、丝径1.2mm", "钢板网"
    elif "钢丝网" in own:
        p["mesh"], p["mesh_short"] = "热镀锌钢丝网，网孔20mm×20mm、丝径1.0mm", "钢丝网"
    elif "钢筋网" in own or re.search(r"φ\s*6\s*@?\s*200", own):
        p["mesh"], p["mesh_short"] = "HPB300 φ6@200×200 绑扎钢筋网", "钢筋网"
    elif system == "soil_nail":
        p["mesh"], p["mesh_short"] = "HPB300 φ6@200×200 绑扎钢筋网", "钢筋网"
    elif "钢板网" in text:
        p["mesh"], p["mesh_short"] = "成品钢板网，网孔60mm×100mm、丝径1.2mm", "钢板网"
    elif "钢筋网" in text:
        p["mesh"], p["mesh_short"] = "HPB300 φ6@200×200 绑扎钢筋网", "钢筋网"
    else:
        p["mesh"], p["mesh_short"] = "成品钢板网，网孔60mm×100mm、丝径1.2mm", "钢板网"
        assumed.append("网片按钢板网")

    sp, ok = _num(r"(?:间距|@)\s*(\d+(?:\.\d+)?)\s*[m米]?\s*[×xX]", text, None, 0.5, 5)
    if not ok:
        sp = 1.5
        if need_nail:
            assumed.append("土钉间距取1.5m")
    p["nail_sp"] = sp

    nl, ok = _num(r"(?:土钉|锚管)[^0-9]{0,12}(?:长|L)\s*=?\s*(\d+(?:\.\d+)?)", text, None, 1.5, 30)
    if not ok:
        nl = max(6.0, round(depth * 1.2, 1))
        if need_nail:
            assumed.append(f"土钉长取{nl}m")
    p["nail_l"] = nl

    bar, ok = _num(r"[φΦ]\s*(\d{2})(?![0-9])", text, None, 12, 40)
    if not ok:
        bar = 20
        if need_nail:
            assumed.append("土钉钢筋按φ20")
    p["bar"] = int(bar)

    al, ok = _num(r"(?:锚索|锚杆)[^0-9]{0,12}(?:长|L)\s*=?\s*(\d+(?:\.\d+)?)", text, None, 5, 60)
    if not ok:
        al = 20.0
        if need_anchor:
            assumed.append("锚索长取20m")
    p["anchor_l"] = al

    asp, ok = _num(r"锚索[^0-9]{0,10}间距\s*(\d+(?:\.\d+)?)", text, None, 0.8, 8)
    if not ok:
        asp = 3.0
        if need_anchor:
            assumed.append("锚索间距取3.0m")
    p["anchor_sp"] = asp

    pd, ok = _num(r"桩径[^0-9]{0,4}[φΦ]?\s*(\d{3,4})", text, None, 300, 2000)
    if not ok:
        pd = 800
        if need_anchor:
            assumed.append("桩径取800mm")
    p["pile_d"] = int(pd)

    psp, ok = _num(r"桩间距[^0-9]{0,4}(\d+(?:\.\d+)?)", text, None, 0.5, 4)
    if not ok:
        psp = 1.2
        if need_anchor:
            assumed.append("桩间距取1.2m")
    p["pile_sp"] = psp
    p["assumed"] = assumed
    return p


def compute_quantities(top_m, bottom_m, depth, slope, params=None):
    """几何 + 支护参数 → 清单要用的量。缺关键输入就不算，不拿默认值凑数。

    两套钉必须分开算，这是最容易出错的地方：
      挂网固定钉（摩擦钉）是满堂布置 @1.5×1.5，根数 = 面积 ÷ 2.25；
      受力土钉是按排布打入的，根数 = 排数 × 每排根数，不是面积除出来。
    """
    if not top_m or not depth:
        return {}
    p = params or {}
    q = {"top": round(top_m, 2)}
    if slope == 0:
        # 垂直支护：桩、板桩沿上口线直立下去。图纸上的下口是土方开挖底口，
        # 不是支护面周长，拿它算会把桩间面积算小。
        q["bottom"] = q["top"]
        q["bottom_src"] = "垂直支护（同口）"
    elif bottom_m:
        q["bottom"] = round(bottom_m, 2)
        q["bottom_src"] = "图纸识别"
    elif slope is not None:
        est = top_m - 4.0 * depth * slope
        q["bottom"] = round(est, 2) if est > 0 else None
        q["bottom_src"] = "垂直支护" if slope == 0 else "按放坡推算"
    else:
        q["bottom"] = None
        q["bottom_src"] = "无法确定"
    q["avg"] = (q["top"] + q["bottom"]) / 2.0 if q["bottom"] else q["top"]
    q["depth"] = depth
    # 坡率 0 是"垂直支护"，不是"没识别"：桩锚与钢板桩的桩间面直立，
    # 斜长等于开挖深度。要是把 0 当缺省值补成 0.75，坡面面积会凭空虚增四分之一。
    q["slope"] = slope if slope is not None else 0.75
    q["vertical"] = (q["slope"] == 0)
    q["slant"] = depth if q["vertical"] else depth * math.sqrt(1 + q["slope"] ** 2)
    q["area"] = q["avg"] * q["slant"]

    thk = p.get("thk") or 60
    q["thk"] = thk
    q["thk_min"] = max(40, int(thk * 0.8))
    q["mesh"] = p.get("mesh") or "HPB300 φ6@200×200 绑扎钢筋网"
    q["mesh_short"] = p.get("mesh_short") or "钢筋网"
    # 桩间土面只占坡面的一小条：桩身占了 桩径/桩间距，剩下的才是要挂网喷浆的
    _pd = p.get("pile_d") or 800
    _psp = p.get("pile_sp") or 1.2
    q["pile_face"] = round(q["area"] * max(0.1, 1 - (_pd / 1000.0) / _psp), 2)
    # 桩锚的喷射量只喷在桩间，不是整个坡面
    face = q["pile_face"] if p.get("system") == "anchor_pile" else q["area"]
    q["shotcrete"] = face * thk / 1000.0

    q["nails"] = round(q["area"] / 2.25)
    q["weep"] = round(q["area"] / 9)

    nail_sp = p.get("nail_sp") or 1.5
    nail_l = p.get("nail_l") or max(6.0, round(depth * 1.2, 1))
    bar = p.get("bar") or 20
    q["nail_sp"] = nail_sp
    q["nail_l"] = nail_l
    q["bar"] = bar
    q["bar_kg"] = BAR_KG.get(bar, 2.466)
    q["nail_rows"] = max(1, int(math.ceil(depth / nail_sp)))
    q["nail_per_row"] = max(3, int(round(q["top"] / nail_sp)))
    q["nail_cnt"] = q["nail_rows"] * q["nail_per_row"]
    q["nail_hole"] = round(q["nail_cnt"] * nail_l, 2)
    q["nail_steel"] = round(q["nail_hole"] * q["bar_kg"] / 1000.0, 4)
    q["nail_grout"] = round(math.pi * 0.05 ** 2 * q["nail_hole"] * 1.2, 4)

    asp = p.get("anchor_sp") or 3.0
    al = p.get("anchor_l") or 20.0
    q["anchor_sp"] = asp
    q["anchor_l"] = al
    q["anchor_rows"] = max(1, int(math.ceil(depth / asp)))
    q["anchor_per_row"] = max(2, int(round(q["top"] / asp)))
    q["anchor_cnt"] = q["anchor_rows"] * q["anchor_per_row"]
    q["anchor_len"] = round(q["anchor_cnt"] * al, 2)

    psp = p.get("pile_sp") or 1.2
    q["pile_d"] = p.get("pile_d") or 800
    q["pile_sp"] = psp
    q["pile_cnt"] = max(4, int(round(q["top"] / psp)))
    q["pile_len"] = round(q["pile_cnt"] * (depth + 6), 2)
    q["cap_vol"] = round(q["top"] * 0.8 * 0.6, 3)
    # 010202012 只管混凝土，钢筋、模板要各自独立列项，量得单独算。
    q["cap_steel"] = round(q["cap_vol"] * 0.12, 3)
    q["cap_form"] = round(q["top"] * 0.6 * 2, 2)

    q["sheet_w"] = round(q["top"] / 0.4 * (depth + 6) * 76.1 / 1000.0, 3)
    # 拔桩后每根桩各留一个孔，孔径即锁口宽度。孔数与桩数相同。
    q["sheet_hole"] = int(math.ceil(q["top"] / 0.4))
    q["waler_w"] = round(q["top"] * 0.172 * max(1, int(math.ceil(depth / 4.0))), 3)
    return q


def parse_plan_pits(plan_text):
    """从方案正文抓「XX基坑长 A m、宽 B m」的尺寸表。

    图纸从 PDF 转 DWG 常丢线：一个 182m 的长坑被拆成几段开放多段线，闭合的那段
    只有一半，直接量图纸会把坑算小一半。方案里的长宽是设计给定的，两边对不上时
    以方案为准，图纸用来校核。返回 [(部位, 长, 宽)]。
    """
    if not plan_text:
        return []
    out = []
    for line in plan_text.splitlines():
        for m in re.finditer(
                r"([^ \t，,。；;：:]{2,24}?)\s*(?:基坑)?\s*长\s*([0-9]+(?:\.[0-9]+)?)\s*m?"
                r"\s*[、，,]?\s*宽\s*([0-9]+(?:\.[0-9]+)?)", line):
            name = m.group(1).strip(" ：:、，,")
            L, W = float(m.group(2)), float(m.group(3))
            if not (5 <= L <= 600 and 5 <= W <= 300):
                continue
            if not name or any(name == o[0] for o in out):
                continue
            out.append((name, L, W))
    return out


def grab_texts(report):
    return [t.get("text", "") for t in report.get("texts", [])]


def find_depth(texts):
    for text in texts:
        if "深" not in text:
            continue
        m = DEPTH_PAT.search(text)
        if m:
            return float(m.group(1)), text
    for text in texts:
        if "深" in text:
            m = NUM_PAT.search(text)
            if m:
                return float(m.group(1)), text
    return None, None


def find_slope(texts):
    for text in texts:
        if "坡" not in text and "1:" not in text:
            continue
        m = SLOPE_PAT.search(text)
        if m:
            value = float(m.group(1))
            if 0 < value < 5:
                return value, text
    return None, None


def plan_hits(plan_text, keywords):
    hits = []
    for line in plan_text.splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        if any(k in stripped for k in keywords):
            hits.append(stripped[:160])
    return hits[:12]


SLOT_KEYS = ("上口周长", "下口周长", "平均周长", "开挖深度", "坡率",
             "坡面斜长", "坡面面积", "喷射混凝土量", "摩擦钉数量", "泄水孔数量")


def _slot_of(name):
    for k in SLOT_KEYS:
        if k in name:
            return k
    return None


def build_config(base, units, slope, project_name, drawing_name="", plan_name="",
                 plan_text=""):
    """把每个基坑算好的量灌进配置。

    清单按「每坑按自身支护形式展开 + 全局项」组织：护坡、土钉、桩锚各项每坑各出，
    钉、孔、排水、防护、监测按需全局出一条。条数随形式与坑数变，不做统一套用。
    计算结果列直接写数值，不写公式：openpyxl 存公式不存计算结果，
    打开的人看到一片空白，招标清单发出空白工程量等于废表。
    """
    cfg = json.loads(json.dumps(base))
    cfg["project"] = project_name
    cfg["boq_title"] = f"{project_name}  基坑支护工程  分部分项工程量清单"
    cfg["calc_title"] = f"{project_name}  基坑支护工程  工程量计算书"
    cfg["measure_subtitle"] = f"工程名称：{project_name}基坑支护工程"
    cfg["notes_title"] = f"{project_name}  基坑支护工程招标清单  编制说明"

    basis = [f"基坑支护方案图 {drawing_name}" if drawing_name else "基坑支护方案图",
             f"土方开挖专项施工方案 {plan_name}" if plan_name else "土方开挖专项施工方案"]
    cfg["boq_subtitle"] = ("编制依据：" + "、".join(basis)
                           + " | 计量口径：按设计图示尺寸实算，详见「工程量计算书」")
    cfg["calc_subtitle"] = ("依据：" + "、".join(basis)
                            + "；图纸坐标单位 mm，按 1:1 实尺量取")

    multi = len(units) > 1
    pending = []
    systems = base.get("support_systems", {})

    # ---- 全局量 ----
    area_total = sum(q.get("area") or 0 for _, q in units)
    top_total = sum(q.get("top") or 0 for _, q in units)
    bottom_total = sum((q.get("bottom") or q.get("top") or 0) for _, q in units)
    # 集水坑按每坑自己数：坑底排水沟每 30m 一座、两端各一座、每坑不少于 2 座。
    # 拿各坑下口周长合计去除，等于把几个坑并成一条沟，座数会少算。
    sump = sum(max(2, int((q.get("bottom") or q.get("top") or 0) / 30) + 1)
               for _, q in units) if units else 0
    ladder = sum(max(2, int((q.get("top") or 0) / 50) + 1) for _, q in units) if units else 0

    def _sum(key):
        return sum(q.get(key) or 0 for _, q in units)

    # 摩擦钉、U型钉只属于挂网放坡。土钉墙的网片直接焊在土钉端头上，
    # 不另设这两项；把它们并进全局会让土钉墙项目凭空多出上千根假钉。
    mesh_pits = [(l, q) for l, q in units if q.get("system") == "slope_mesh"]
    mesh_area = sum(q.get("area") or 0 for _, q in mesh_pits)
    # 钉、孔按合计面积一次取整。分坑各自四舍五入再相加会差几个，
    # 招标清单的量要能对上总面积反算，差一个都是硬伤。
    nails = int(round(mesh_area / 2.25)) if mesh_area else 0
    # 泄水孔只设在有面层的坡面上。自然放坡（slope_only）不挂网不喷浆，不设泄水孔，
    # 它的坡面面积不能并进来摊孔数。
    face_pits = [(l, q) for l, q in units
                 if q.get("system") in ("slope_mesh", "soil_nail", "anchor_pile")]
    face_area = sum(q.get("area") or 0 for _, q in face_pits)
    agg = {"area_total": round(area_total, 4), "top_total": round(top_total, 2),
           "bottom_total": round(bottom_total, 2), "nails": nails,
           "weep": int(round(face_area / 9.0)) if face_area else 0,
           "sump": sump, "ladder": ladder, "lump": 1,
           "shot_vol": round(_sum("shotcrete"), 4),
           "nail_cnt": int(_sum("nail_cnt")), "nail_hole": round(_sum("nail_hole"), 2),
           "nail_steel": round(_sum("nail_steel"), 4), "nail_grout": round(_sum("nail_grout"), 4),
           "anchor_cnt": int(_sum("anchor_cnt")), "anchor_len": round(_sum("anchor_len"), 2),
           "pile_cnt": int(_sum("pile_cnt")), "pile_len": round(_sum("pile_len"), 2),
           "cap_vol": round(_sum("cap_vol"), 3),
           "sheet_w": round(_sum("sheet_w"), 3), "waler_w": round(_sum("waler_w"), 3)}

    # ---- 工程量计算书：每坑一组，末尾一组全局 ----
    calc_rows, seq = [], 0

    def add(name, v1, v2, expr, result, unit, src):
        nonlocal seq
        seq += 1
        calc_rows.append([seq, name, v1, v2, expr, result, unit, src])

    for label, q in units:
        pre = label or ""
        sysname = q.get("system") or "slope_only"
        top = round(q.get("top") or 0, 2)
        # 坑是按图纸量的还是按方案尺寸表建的，计算书必须写清，否则对量时找不到源头
        geosrc = q.get("geo_src") or "图纸"
        if geosrc.startswith("方案"):
            top_expr, top_src = "方案尺寸表长×宽换算", "方案尺寸"
        else:
            top_expr, top_src = "图纸基坑轮廓图层上口线量取", "图纸平面"
        add(f"{pre}基坑上口周长", top, None, top_expr, top, "m", top_src)
        if q.get("bottom"):
            bot = round(q["bottom"], 2)
            add(f"{pre}基坑下口周长", bot, None,
                "上口周长-8×深度×坡率" if geosrc.startswith("方案") else "图纸基坑轮廓图层下口线量取",
                bot, "m", "计算" if geosrc.startswith("方案") else "图纸平面")
        else:
            add(f"{pre}基坑下口周长", None, None, "未找到下口轮廓，按上口计", None, "m", "待复核")
        add(f"{pre}平均周长", None, None, "(上口周长+下口周长)/2",
            round(q.get("avg") or 0, 2), "m", "计算")
        add(f"{pre}开挖深度", round(q.get("depth") or 0, 2), None,
            q.get("depth_src") or "方案", round(q.get("depth") or 0, 2), "m", "方案")
        add(f"{pre}边坡坡率", q.get("slope"), None,
            f"土质边坡 1:{q.get('slope')}，岩质 1:0.3", q.get("slope"), "—", "图纸标注")
        add(f"{pre}坡面斜长", None, None,
            f"深度×√(1+{q.get('slope')}²)", round(q.get("slant") or 0, 4), "m", "计算")
        add(f"{pre}坡面面积", None, None, "平均周长×坡面斜长",
            round(q.get("area") or 0, 4), "m²", "计算")

        if sysname in ("slope_mesh", "soil_nail", "slope_only"):
            add(f"{pre}喷层厚度", q.get("thk"), None, "方案面层做法", q.get("thk"), "mm", "方案")
            add(f"{pre}喷射混凝土量（厚度含量，清单按㎡计量）", None, None,
                f"坡面面积×{q.get('thk')}mm", round(q.get("shotcrete") or 0, 4), "m³", "计算")
        if sysname == "anchor_pile":
            add(f"{pre}喷层厚度", q.get("thk"), None, "方案面层做法", q.get("thk"), "mm", "方案")
            add(f"{pre}桩间喷浆面积", None, None,
                f"坡面面积×(1−桩径{q.get('pile_d')}mm÷桩间距{q.get('pile_sp')}m)",
                round(q.get("pile_face") or 0, 2), "m²", "计算")
            add(f"{pre}桩间喷浆混凝土量", None, None, f"桩间面积×{q.get('thk')}mm",
                round(q.get("shotcrete") or 0, 4), "m³", "计算")
        if sysname == "soil_nail":
            add(f"{pre}土钉排数", None, None,
                f"深度÷间距{q.get('nail_sp')}m 向上取整", q.get("nail_rows"), "排", "计算")
            add(f"{pre}每排土钉根数", None, None,
                f"上口周长÷间距{q.get('nail_sp')}m 取整", q.get("nail_per_row"), "根", "计算")
            add(f"{pre}土钉总根数", None, None, "排数×每排根数", q.get("nail_cnt"), "根", "计算")
            add(f"{pre}土钉总进尺", None, None, f"总根数×长{q.get('nail_l')}m",
                round(q.get("nail_hole") or 0, 2), "m", "计算")
            add(f"{pre}土钉钢筋重量", None, None,
                f"总进尺×φ{q.get('bar')}单重{q.get('bar_kg')}kg/m",
                round(q.get("nail_steel") or 0, 4), "t", "计算")
            add(f"{pre}土钉注浆量", None, None, "孔径φ100，体积×充盈系数1.2",
                round(q.get("nail_grout") or 0, 4), "m³", "计算")
        if sysname == "anchor_pile":
            add(f"{pre}排桩根数", None, None,
                f"上口周长÷桩间距{q.get('pile_sp')}m 取整", q.get("pile_cnt"), "根", "计算")
            add(f"{pre}排桩总长", None, None,
                f"桩数×(深{q.get('depth')}+嵌固6)m", round(q.get("pile_len") or 0, 2), "m", "计算")
            add(f"{pre}冠梁体积", None, None, "上口周长×0.8×0.6",
                round(q.get("cap_vol") or 0, 3), "m³", "计算")
            add(f"{pre}锚索排数", None, None,
                f"深度÷间距{q.get('anchor_sp')}m 向上取整", q.get("anchor_rows"), "排", "计算")
            add(f"{pre}锚索根数", None, None,
                f"排数×每排{q.get('anchor_per_row')}根", q.get("anchor_cnt"), "根", "计算")
            add(f"{pre}锚索总长", None, None, f"根数×长{q.get('anchor_l')}m",
                round(q.get("anchor_len") or 0, 2), "m", "计算")
            add(f"{pre}腰梁重量", None, None, "H400×400 172kg/m×道数×上口周长",
                round(q.get("waler_w") or 0, 3), "t", "计算")
        if sysname == "sheet_pile":
            add(f"{pre}钢板桩重量", None, None, "拉森Ⅳ 76.1kg/m×延米×(深+6)",
                round(q.get("sheet_w") or 0, 3), "t", "计算")
            add(f"{pre}围檩及支撑重量", None, None, "H400 172kg/m×道数×上口周长",
                round(q.get("waler_w") or 0, 3), "t", "计算")

    add("坡面面积合计", None, None, "各基坑坡面面积之和", round(area_total, 4), "m²", "计算")
    if agg["shot_vol"] > 0:
        add("喷射混凝土量合计", None, None, "各基坑喷射量之和", agg["shot_vol"], "m³", "计算")
    if nails:
        add("φ6摩擦钉数量", None, None, "挂网坡面面积÷(1.5×1.5) 取整", nails, "根", "图纸@1.5m")
        add("φ6 U型固定钉数量", None, None, "同摩擦钉布置密度", nails, "根", "图纸@1.5m")
    if agg["weep"] > 0:
        add("φ50泄水孔数量", None, None, "坡面面积÷(3×3) 取整，3m×3m梅花形", agg["weep"], "个", "方案")
    add("基坑底排水沟长度", None, None, "各基坑下口周长合计", round(bottom_total, 2), "m", "图纸/方案")
    add("坑顶道路边排水沟长度", None, None, "各基坑上口周长合计", round(top_total, 2), "m", "图纸/方案")
    add("集水坑数量", None, None, "坑底排水沟每30m设1座，两端各计1座", sump, "座", "方案")
    add("挡水坎长度", None, None, "按各基坑上口周长计", round(top_total, 2), "m", "方案")
    add("临边防护栏杆长度", None, None, "按各基坑上口周长计", round(top_total, 2), "m", "方案")
    add("上下通道数量", None, None, "上口周长每50m 1座，且每基坑不少于2座", ladder, "座", "方案")
    cfg["calc_rows"] = calc_rows

    # ---- 分部分项：逐坑按各自的支护形式展开，再并全局项；编码按前缀连续 ----
    items, counters = [], {}
    seen_global = set()

    def code_for(stem):
        counters[stem] = counters.get(stem, 0) + 1
        return f"{stem}{counters[stem]:03d}"

    def qty_of(key, q):
        if q and q.get(key) is not None:
            v = q[key]
            return round(v, 2) if isinstance(v, float) else v
        return agg.get(key)

    def emit(t, fmt, q):
        try:
            name = t["name"].format_map(fmt)
            feature = t["feature"].format_map(fmt)
            note = t["note"].format_map(fmt)
        except (KeyError, ValueError, IndexError) as exc:
            raise ValueError(
                f"清单项「{t.get('name')}」占位符填不进去：{exc}；"
                f"该行可用键 {sorted(k for k in fmt if not str(k).startswith('_'))}") from exc
        items.append([code_for(t["stem"]), name, feature, t["unit"], qty_of(t["qty"], q), note])

    for label, q in units:
        sysname = q.get("system") or "slope_only"
        spec = systems.get(sysname) or systems.get("slope_mesh") or {}
        fmt = SafeDict(q)
        fmt["label"] = label or "本"
        for t in spec.get("per_pit", []):
            item = dict(t)
            if item.get("name_tpl") and label:
                item["name"] = item["name_tpl"]
            emit(item, fmt, q)

    # 全局项：同一子目跨坑只出一条（泄水孔在土钉墙和放坡里都有），量取全项目合计
    for label, q in units:
        sysname = q.get("system") or "slope_only"
        spec = systems.get(sysname) or {}
        for t in spec.get("global", []):
            key = (t["stem"], t["name"])
            if key in seen_global:
                continue
            seen_global.add(key)
            fmt = SafeDict(agg)
            fmt["label"] = ""
            emit(t, fmt, {})
    for t in base.get("common_global", []):
        key = (t["stem"], t["name"])
        if key in seen_global:
            continue
        seen_global.add(key)
        fmt = SafeDict(agg)
        fmt["label"] = ""
        emit(t, fmt, {})
    cfg["boq_items"] = items

    # ---- 编制说明 ----
    depth_desc = "、".join(f"{l or '基坑'} {q.get('depth')}m" for l, q in units)
    sys_desc = "、".join(
        f"{l or '主基坑'}按{q.get('system_title') or SYSTEM_TITLE.get(q.get('system'), '自然放坡')}"
        for l, q in units)
    scope = "、".join(dict.fromkeys(
        re.sub(r"（[^）]*）", "", it[1]).strip() for it in items))
    slopes = sorted({q.get("slope") for _, q in units if q.get("slope")})
    slope_desc = "、".join(f"1:{s}" for s in slopes) or f"1:{slope or 0.75}"
    same_slope = len(slopes) <= 1
    cfg["notes"] = [
        ["一、编制依据", f"1. {basis[0]}；2. {basis[1]}；3. GB/T 50854-2024《房屋建筑与装饰工程工程量计算标准》"
                        "（住建部 2024 年第 191 号公告，2024-11-12 发布、2025-09-01 实施，替代已废止的 GB 50854-2013）；"
                        "4. GB50497-2019《建筑基坑工程监测技术标准》、JGJ120-2012《建筑基坑支护技术规程》。"],
        ["二、项目编码", "一至九位按 GB/T 50854-2024 附录 B「地基处理与边坡支护工程」设置：土钉 010202008、"
                        "喷射混凝土 010202009、锚杆（锚索）010202007、型钢桩及钢板桩 010202006、"
                        "钢筋混凝土腰梁及冠梁 010202012、钢腰梁 010202014、钢支撑 010202015、"
                        "泥浆护壁成孔灌注桩 010302001；十至十二位按本工程顺序编排。标准附录未单列的"
                        "配套项目（坡面修整、挂网、泄水孔、排水沟、集水坑、挡水坎、临边防护栏杆、上下通道、"
                        "边坡监测等）按补充项目以「补」编码列项，具体编码由编制人按当地补充规定设定。"],
        ["三、计量口径", "图纸模型空间坐标单位为 mm，按 1:1 实尺量取。坡面面积＝（基坑上口周长＋下口周长）÷2 × 坡面斜长；"
                        f"坡率取值 {slope_desc}，斜长系数按各坑实际坡率分别计算；桩锚与钢板桩为垂直支护，"
                        f"坡面斜长直接取开挖深度，不乘放坡系数。开挖深度：{depth_desc}。"],
        ["四、支护形式", f"各基坑支护形式：{sys_desc}。不同形式按各自子目分别列项，"
                        "不做统一套用；同一项目内形式不同时，清单条数随形式增减。"],
        ["五、重要差异说明", "施工方案材料表所列面积多为开挖面积或直接套用的估算值，与图纸坡面实算不符。"
                            "本清单按图纸几何实算工程量，不采用方案材料表数量；方案与图纸尺寸冲突时以图纸为准。"],
        ["六、承包范围", f"本清单含：{scope}。"
                        "不含：土方开挖及外运、垫层、灰土换填、主体结构，上述内容另行发包。"],
        ["七、坡度与厚度", f"坡率 {slope_desc}，岩质段实际坡面面积小于综合值，结算时按现场实际坡率分区调整。"
                          "喷层厚度按各坑方案做法取值，检测以现场钻芯厚度为准，不足处补喷。"],
        ["八、报价要求", "综合单价包含人工、材料、机械、管理费、利润及风险费用。"
                        + ("坡面修整、挂网、喷射混凝土护坡按同一坡面展开面积分别列项、工程量相同，"
                           "投标人应分别报价，不得重复计量；" if nails else "")
                        + "凡单列的子目（土钉、锚杆、灌注桩、钢板桩、钢围檩及支撑、腰梁、冠梁等）均不含在其他子目综合单价内。"
                          "规费、税金按现行规定另行计取。"],
        ["九、工程量追溯", "所有工程量的计算式、输入参数及结果详见「工程量计算书」；该表结果直接驱动"
                          "「分部分项工程量清单」的工程量列，可逐项复核。"
                          "方案未明确、按行业惯用值计列的参数，已在摘要「仍需人工确认」中逐条列出，须按设计复核后再定标。"],
    ]
    cfg["boq_note"] = ("编制说明：1. 本清单仅含基坑支护及配套排水、防护、监测工程，土方开挖、垫层、灰土换填不含在内；"
                       "2. 工程量按图纸几何实算，结算按实调整；3. 同一坡面上的修坡、挂网、喷射混凝土分别列项、工程量相同，"
                       "分别报价、不得重复计量；4. 土钉、锚杆、桩、钢板桩、腰梁、冠梁等单列子目不含在其他子目综合单价内；"
                       "5. 详见「编制说明」及「工程量计算书」工作表。")

    for label, q in units:
        tag = f"{label}：" if multi else ""
        if not q.get("bottom"):
            pending.append(f"{tag}下口周长：未找到第二条闭合轮廓，平均周长按上口单边计，需复核")
        elif q.get("bottom_src") == "按放坡推算":
            pending.append(f"{tag}下口周长：已按 1:{q['slope']} 放坡推算 {q['bottom']} m，需复核")
        if q.get("depth_src") == "方案":
            pending.append(f"{tag}开挖深度：图纸未标注，取自方案；若有分楼号深度表请核对")
        multi_d = q.get("depth_multi") or []
        if multi_d:
            vals = [float(x.split()[-1].rstrip("m")) for x in multi_d]
            span = max(vals) - min(vals)
            pending.append(
                f"{tag}开挖深度：方案对同一部位给了 {'、'.join(multi_d)} 多个深度，"
                f"本清单按最深的 {max(vals):g}m 计。图纸上这是一条闭合轮廓，坡面与围护是一圈量，"
                f"没法按楼拆开——若 1 号、2 号实际是两个独立基坑，须在图纸上分成两条轮廓后重跑，"
                f"否则清单条数与工程量都会合在一起" +
                ("（差值已超 0.3m，务必核实）" if span > 0.3 else ""))
        for a in (q.get("assumed") or []):
            pending.append(f"{tag}{a}——方案未明确，须按设计复核后再定标")
        if q.get("system") == "slope_only":
            pending.append(f"{tag}支护形式：方案未识别到明确做法，暂按自然放坡计列，须核对")
    if not units:
        pending.append("图纸几何量不足，未计算任何工程量")
    if not slope:
        pending.append("边坡坡率：图纸未识别，暂按土质 1:0.75 计列")

    # 把「本次应出的全部子目」写进配置，校验器据此逐条核，不靠写死的固定清单
    cfg["check"] = {
        "items": [[it[0], it[1]] for it in items],
        "systems": [[(l or "主基坑"), q.get("system") or "slope_only"] for l, q in units],
        "count": len(items),
    }
    return cfg, pending


def split_building_nos(label):
    """把「1、2号职工宿舍楼」拆成 ["1号", "2号"]。

    图上常把两栋楼标成一个名字，方案却按楼分别给深度（1号4.82、2号4.89）。
    只认第一个「N号」会漏掉另一个，量就按错的那个深度算了。
    两种写法都要认：`1号、2号` 和 `1、2号`。
    """
    out = []
    for m in re.finditer(r"(\d+)\s*号", label):
        k = f"{m.group(1)}号"
        if k not in out:
            out.append(k)
    m = re.search(r"(\d+(?:\s*[、,，和及]\s*\d+)+)\s*号", label)
    if m and len(out) <= 1:
        # 「1、2号楼」只在最后一个数字后带「号」，finditer 会漏掉前面的 1
        out = []
        for n in re.split(r"[、,，和及]", m.group(1)):
            n = n.strip()
            if n and f"{n}号" not in out:
                out.append(f"{n}号")
    return out


def _depth_from_line(line):
    """从一行方案文字里取深度。

    方案的深度表是按 tab 分列的「序号 / 楼号 / ±0.00 / 场平 / 底标高 / 深度 / 做法」，
    叙述句里还夹着「筏板顶标高 -5.92m」这种数字。先按表格列取，再按「深度」两个字取，
    最后才扫小数，并且跳过带「标高」的数字——否则 5.92 这种标高会被当成开挖深度。
    """
    if "\t" in line:
        cand = []
        for cell in line.split("\t"):
            c = cell.strip().replace("m", "").replace("M", "")
            try:
                v = float(c)
            except ValueError:
                continue
            if not c.startswith("-") and 1.0 <= v <= 15.0:
                cand.append(v)
        if cand:
            # 表格是「序号 / 楼号 / ±0.00 / 场平 / 底标高 / 深度 / 做法」，
            # 序号 1、2、3 也落在 1~15 区间，取第一个会拿到序号，必须取最后一个。
            return cand[-1]

    m = re.search(r"深度[^0-9]{0,8}([0-9]+(?:\.[0-9]+)?)", line)
    if m:
        v = float(m.group(1))
        if 1.0 <= v <= 20.0:
            return v

    for m in re.finditer(r"([0-9]+\.[0-9]+)", line):
        v = float(m.group(1))
        head = line[max(0, m.start() - 8):m.start()]
        if "标高" in head:
            continue
        if 1.0 <= v <= 20.0:
            return v

    for m in re.finditer(r"(?<![0-9.])([0-9]+)(?![0-9.])", line):
        v = float(m.group(1))
        if 1.5 <= v <= 20.0:
            return v
    return None


def find_depth_for_plan(plan_text, label):
    """按楼号在施工方案里找这个基坑自己的开挖深度。

    返回 (深度, 出处, 多深度明细)。明细非空表示这个部位对应楼号在方案里有
    不止一个深度——此时取最深的那个（偏安全），但不许静默吞掉，要进待确认。
    """
    if not plan_text or not label:
        return None, None, []

    nos = split_building_nos(label)
    found = {}
    lines = plan_text.splitlines()
    # 表格行（带 tab）里的深度是设计值；叙述句里的数字多是层数、檐高、标高。
    # 先整轮扫表格，扫不到再退回叙述，别让「地上12层」抢先当成 12m 深。
    groups = ([l for l in lines if "\t" in l], [l for l in lines if "\t" not in l])
    if len(nos) > 1:
        for group in groups:
            for line in group:
                flat = line.replace(" ", "")
                for no in nos:
                    if no in found or no not in flat:
                        continue
                    d = _depth_from_line(line)
                    if d:
                        found[no] = (d, line.strip()[:60])
            if found:
                break
        if found:
            vals = {k: v[0] for k, v in found.items()}
            if len(set(vals.values())) > 1:
                # 同一个坑的一圈坡面，各楼号深度不同是因为地面标高不同，
                # 坡面是按整圈展开的，取平均才对应这圈坡面的实际深度；
                # 取最深等于把整圈都按最深的地方算，坡面会白白多出百分之几。
                avg_d = round(sum(vals.values()) / len(vals), 3)
                detail = [f"{k} {v:g}m" for k, v in vals.items()]
                src = found[next(iter(vals))][1]
                return avg_d, src, detail
            k = next(iter(vals))
            return vals[k], found[k][1], []

    # 单一楼号或拆不出来时，按整体名字匹配
    keys = [label] + nos
    for group in groups:
        for line in group:
            flat = line.replace(" ", "")
            if not any(k.replace(" ", "") in flat for k in keys):
                continue
            d = _depth_from_line(line)
            if d:
                return d, line.strip()[:60], []
    return None, None, []


def ensure_openpyxl():
    """缺 openpyxl 就自动装一次（国内镜像），装不上给出手动命令。"""
    try:
        import openpyxl  # noqa: F401
        return True
    except ImportError:
        pass
    print("[deps] 缺 openpyxl，自动安装中…")
    for mirror in ("https://pypi.tuna.tsinghua.edu.cn/simple", None):
        cmd = [sys.executable, "-m", "pip", "install", "openpyxl", "-q"]
        if mirror:
            cmd += ["-i", mirror]
        try:
            r = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
        except Exception:
            continue
        if r.returncode == 0:
            print("[deps] openpyxl 已装好")
            return True
    print("[deps] 自动安装失败，手动执行下面这条再重跑：")
    print("       pip install openpyxl -i https://pypi.tuna.tsinghua.edu.cn/simple")
    return False


def find_engine():
    """问 dwg_to_dxf 有没有可用转换引擎；一个都没有就返回 None。"""
    code, out = run("dwg_to_dxf.py", "--list-engines")
    if code == 0 and out.strip() and "NONE" not in out:
        return out.strip().splitlines()[0].split("\t")[0]
    return None


def auto_pick(indir):
    """在目录里自动挑最新的图纸和方案。"""
    d = os.path.abspath(indir)

    def newest(exts):
        items = []
        for name in os.listdir(d):
            path = os.path.join(d, name)
            if os.path.isfile(path) and os.path.splitext(name)[1].lower() in exts:
                items.append(path)
        return max(items, key=os.path.getmtime) if items else None

    dxf, dwg, docx = newest({".dxf"}), newest({".dwg"}), newest({".docx"})
    return dxf, dwg, docx


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--dxf")
    ap.add_argument("--dwg")
    ap.add_argument("--docx")
    ap.add_argument("--out", required=True)
    ap.add_argument("--project", default="基坑支护工程")
    ap.add_argument("--no-boq", action="store_true", help="只解析图纸和方案，不出来")
    ap.add_argument("--auto", action="store_true", help="自动在当前目录挑图纸和方案，不用手填路径")
    ap.add_argument("--in", dest="indir", default=".", help="--auto 的搜索目录，默认当前目录")
    ap.add_argument("--layer", help="基坑轮廓所在图层名；图纸图层不规范时用它指定")
    args = ap.parse_args()

    if args.auto:
        a_dxf, a_dwg, a_docx = auto_pick(args.indir)
        if not args.dxf and not args.dwg:
            args.dxf, args.dwg = a_dxf, a_dwg
        if not args.docx:
            args.docx = a_docx
        print(f"[auto] 图纸={args.dxf or args.dwg or '未找到'}")
        print(f"[auto] 方案={args.docx or '未找到'}")

    if not args.dxf and not args.dwg:
        ap.error("没找到图纸。用 --dxf/--dwg 指定，或把图纸放进当前目录后用 --auto")

    # 扩展名不可信：文件头是 AC10xx 就是 DWG，哪怕它叫 .dxf
    for attr in ("dxf", "dwg"):
        p = getattr(args, attr)
        if not p or not os.path.isfile(p):
            continue
        try:
            with open(p, "rb") as fh:
                head = fh.read(6)
        except OSError:
            continue
        if head[:2] == b"AC" and head[2:].isdigit():
            ver = head.decode("ascii", "ignore")
            if attr == "dxf":
                print("[check] %s 文件头 %s，是 DWG 不是 DXF，按 DWG 处理" % (os.path.basename(p), ver))
                args.dwg, args.dxf = p, None
            else:
                print("[check] %s 文件头 %s（DWG 原生格式）" % (os.path.basename(p), ver))
            break

    if args.dwg and not args.dxf:
        engine = find_engine()
        if not engine:
            print("本机没有任何 DWG 转换引擎（ODA / dwg2dxf / AutoCAD 都没找到）。")
            print("请让用户把图纸在 CAD 里另存为 DXF 再重新运行。")
            print("不要切换到别的机器，不要寻找替代工具，不要用识图去读 DWG。")
            sys.exit(2)
        print(f"[auto] 转换引擎={engine}")

    out = os.path.abspath(args.out)
    os.makedirs(out, exist_ok=True)
    raw = os.path.join(out, "_raw")
    os.makedirs(raw, exist_ok=True)
    log = []

    dxf = args.dxf
    if not dxf:
        dxf_dir = os.path.join(raw, "dxf")
        code, output = run("dwg_to_dxf.py", args.dwg, dxf_dir)
        log.append(f"[1/5] DWG→DXF  exit={code}")
        if code != 0:
            print(output)
            sys.exit("DWG 转换失败，先看上面的报错；没有 ODA 的话让用户用 CAD 另存 DXF")
        found = []
        for name in os.listdir(dxf_dir):
            if name.lower().endswith(".dxf"):
                found.append(os.path.join(dxf_dir, name))
        if not found:
            sys.exit("转换后没有产出 DXF 文件")
        dxf = found[0]
        log.append(f"      -> {dxf}")
    else:
        log.append("[1/5] 直接使用给定 DXF，跳过转换")

    report_path = os.path.join(raw, "report.json")
    code, output = run("analyze_dxf.py", dxf, "--json", report_path)
    log.append(f"[2/5] 解析图纸  exit={code}")
    if code != 0:
        print(output)
        sys.exit("图纸解析失败")
    with open(report_path, encoding="utf-8") as fh:
        report = json.load(fh)
    log.append(f"      parser={report.get('parser')}  图层 {len(report.get('layers', []))} 个  "
               f"标注 {len(report.get('texts', []))} 条  多段线 {len(report.get('polylines', []))} 条")

    # 硬闸门：一个图元都没读出来，说明图纸根本没被正确解析（最常见是 DWG 当成 DXF 传进来）。
    # 这种情况继续往下走只会用兜底尺寸编出一份假清单，必须直接停下。
    if not report.get("polylines") and not report.get("texts"):
        print("图纸里一个图元都没读出来（图层、标注、多段线全为 0），不是图纸有问题就是格式不对。")
        print("最常见原因：传进来的是 DWG 而不是 DXF。请在 CAD 里另存为 DXF 后重跑。")
        print("已停止，不生成清单——用默认尺寸编出来的清单不能用。")
        sys.exit(4)

    plan_text = ""
    if args.docx:
        plan_path = os.path.join(raw, "plan.txt")
        code, output = run("extract_docx.py", args.docx, "--output", plan_path)
        log.append(f"[3/5] 提取方案  exit={code}")
        if code == 0 and os.path.exists(plan_path):
            with open(plan_path, encoding="utf-8", errors="replace") as fh:
                plan_text = fh.read()
            log.append(f"      方案正文 {len(plan_text)} 字")
    else:
        log.append("[3/5] 未给 --docx，跳过方案提取")

    pits = group_pits(report, args.layer)
    top = pits[0][0] if pits else None
    _, _, loose = pick_polylines(report, args.layer)

    # 硬闸门：轮廓不是基坑图层就别算。图框、屋面、轴线同样是闭合大圈，
    # 拿它们当上口会算出几百米周长、上万平方米坡面——数字看着像真的，全是错的。
    if not top:
        print("图纸里没有可用的闭合轮廓线（图框、屋面、轴线、标注等图层已排除）。")
        print("基坑上口通常是基坑支护图层上的一条闭合多段线。")
        print("已停止，不生成清单——没有轮廓就算不出坡面面积。")
        sys.exit(4)
    if not args.layer and not pit_layer_confirmed(top):
        layers = sorted({str(p.get("layer", "")) for p in report.get("polylines", [])
                         if p.get("closed")})
        print(f"最长的闭合轮廓在图层「{top.get('layer')}」，不是基坑图层，不能直接当上口。")
        print("图纸里的闭合轮廓图层：")
        for name in layers[:12]:
            print(f"  - {name}")
        print("确认哪个是基坑轮廓后，用 --layer \"图层名\" 重跑。")
        print("已停止，不生成清单——用建筑图或图框轮廓算出来的坡面面积不能用。")
        sys.exit(4)

    texts = grab_texts(report)
    # 图纸文字单独落盘，交给校验脚本做「依据里写的做法是否都进了清单」的核对。
    # 摩擦钉、U型钉这类只在剖面标注里的东西，方案全文一次都不提，
    # 只查方案就会把它们当成多余项删掉——这是真踩过的坑。
    drawing_text_path = os.path.join(raw, "drawing_text.txt")
    with open(drawing_text_path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(texts))
    depth, depth_src = find_depth(texts)
    # 坡率先在图上找；图纸只标了个别坑的坡率时，退到方案正文找。
    # 方案是专项设计，坡率写法比图纸自由，漏读会直接改变坡面面积。
    slope, slope_src = find_slope(texts)
    if slope is None and plan_text:
        slope, slope_src = find_slope(plan_text.splitlines())
        if slope is not None:
            slope_src = (slope_src or "")[:60]

    # 图纸轮廓与方案尺寸表对一遍。PDF 转出来的 DWG 常把一个长坑拆成几段开放线，
    # 闭合的那段只有一半，按图纸量会小一半；这时改用方案给的长宽建模，图纸只校核。
    plan_pits = parse_plan_pits(plan_text)
    use_plan = False
    if plan_pits:
        if not pits:
            use_plan = True
        else:
            draw_p = sum(t[0]["length_mm"] / 1000.0 for t in pits)
            plan_p = sum(2.0 * (L + W) for _, L, W in plan_pits)
            if (len(pits) != len(plan_pits)
                    or abs(draw_p - plan_p) / max(plan_p, 1.0) > 0.15):
                use_plan = True
    if use_plan:
        geo = [{"label": n, "top": 2.0 * (L + W), "bottom": None, "src": "方案尺寸"}
               for n, L, W in plan_pits]
        draw_desc = "、".join("%.1fm" % (t[0]["length_mm"] / 1000.0) for t in pits) or "无闭合轮廓"
        plan_desc = "、".join("%s %.0f×%.0fm" % (n, L, W) for n, L, W in plan_pits)
        log.append("[gate] 图纸轮廓与方案尺寸表对不上（图纸 " + draw_desc
                   + "，方案 " + plan_desc + "），按方案尺寸建模")
    else:
        geo = [{"label": pit_label(report, t[0], i) if len(pits) > 1 else "",
                "top": t[0]["length_mm"] / 1000.0,
                "bottom": (t[1]["length_mm"] / 1000.0) if t[1] else None,
                "src": "图纸"}
               for i, t in enumerate(pits, 1)]

    units = []
    sys_log = []
    verify_failed = []
    missing = []
    for i, g in enumerate(geo, 1):
        label = g["label"] if len(geo) > 1 else ""
        d_i, d_src, d_multi = (find_depth_for_plan(plan_text, label)
                               if plan_text and label else (None, None, []))
        if d_i is not None:
            depth_src_tag = "方案分楼号"
        else:
            d_i, depth_src_tag = depth, ("方案" if depth else None)
            d_multi = []
        # 方案列了「边坡支护方式」表的，直接按表判——那是设计结论。
        sec = section_text(plan_text, label) or plan_text
        sysname, sys_basis = system_from_table(plan_text, label)
        if not sysname:
            # 没有表才看本坑段落：只看跟它有关的方案段落，避免相邻坑串味。
            # 但方案常把深度写在前、共用做法写在后，那样的段落里一个做法词都没有，
            # 这时必须回全文判，否则明明挂网喷浆的坑会被当成自然放坡。
            sysname, sys_basis = detect_system(sec)
            if not ANY_SYS_PAT.search(sec):
                sysname, sys_basis = detect_system(plan_text)
        if not plan_text:
            sysname, sys_basis = "slope_mesh", "未提供方案，按图纸挂网喷浆计列"
        params = support_params(sec, d_i or 0, sysname, plan_text)
        params["system"] = sysname
        # 桩锚、钢板桩的桩间面是直的：坡率取 0，坡面斜长＝开挖深度。
        slope_i = 0.0 if sysname in ("anchor_pile", "sheet_pile") else slope
        q = compute_quantities(g["top"], g["bottom"], d_i, slope_i, params)
        if not q:
            missing.append(label or f"基坑{i}")
            continue
        q["depth_src"] = depth_src_tag
        q["geo_src"] = g.get("src") or "图纸"
        q["depth_multi"] = d_multi
        q["system"] = sysname
        q["system_title"] = SYSTEM_TITLE.get(sysname, sysname)
        q["system_basis"] = sys_basis
        q["assumed"] = params.get("assumed") or []
        units.append((label, q))
        sys_log.append(f"{label or '主基坑'}→{SYSTEM_TITLE.get(sysname, sysname)}")
    if missing:
        print(f"以下基坑算不出坡面面积：{'、'.join(missing)}")
        print("原因：图纸没有标注开挖深度，方案里也找不到这几个楼的深度。")
        print("请在方案的「各基坑开挖深度表」里补上对应楼号，或在图纸上标注深度后重跑。")
        print("已停止，不生成清单——缺深度的坑按 0 出量，交出去就是废表。")
        sys.exit(5)
    log.append(f"[gate] 识别到 {len(units)} 个基坑："
               + "、".join(f"{l or '主基坑'}({q.get('area') or 0:.0f}m²,深{q.get('depth')}m)"
                           for l, q in units))
    log.append("[gate] 支护形式：" + "；".join(sys_log))

    drawing_name = os.path.basename(args.dwg or args.dxf or "")
    plan_name = os.path.basename(args.docx) if args.docx else ""
    with open(os.path.join(ROOT, "assets", "config.example.json"), encoding="utf-8") as fh:
        base = json.load(fh)
    cfg, pending = build_config(base, units, slope, args.project, drawing_name, plan_name, plan_text)
    config_path = os.path.join(out, "config.draft.json")
    with open(config_path, "w", encoding="utf-8") as fh:
        json.dump(cfg, fh, ensure_ascii=False, indent=2)
    log.append(f"[4/5] 生成配置草稿 -> config.draft.json（{len(pending)} 项待确认）")

    xlsx_name = None
    verify_line = None
    if not args.no_boq:
        if not ensure_openpyxl():
            sys.exit(3)
        xlsx_name = re.sub(r'[\\/:*?"<>|]', "_", args.project) + "_基坑支护招标清单.xlsx"
        xlsx_path = os.path.join(out, xlsx_name)
        code, output = run("build_boq.py", "--config", config_path, "--output", xlsx_path)
        log.append(f"[5/5] 生成清单  exit={code}")
        if code == 0:
            src_args = [drawing_text_path]
            if plan_path and os.path.exists(plan_path):
                src_args.append(plan_path)
            code2, output2 = run("verify_boq.py", xlsx_path, "--config", config_path,
                                 "--source", *src_args)
            if code2 == 0:
                hit = [ln for ln in output2.splitlines() if "PASS" in ln]
                verify_line = hit[0] if hit else "PASS"
            else:
                fails = [ln.strip() for ln in output2.splitlines() if ln.startswith("FAIL")]
                verify_line = f"FAIL {len(fails)} 项 — " + " ／ ".join(fails[:5])
                verify_failed = fails
            log.append(f"      校验：{verify_line}")
        else:
            verify_line = "生成失败"
            log.append("      生成失败，看下方输出")
            print(output)

    lines = ["# " + args.project + " 清单编排摘要", "", "## 执行过程", "```"]
    lines += log
    lines += ["```", "", "## 图纸读到的量", ""]
    lines.append(f"- 识别到 **{len(units)} 个基坑**，上口图层「{top.get('layer')}」")
    lines.append("- 支护形式：" + "；".join(
        f"**{l or '主基坑'}** {q.get('system_title')}" for l, q in units))
    lines.append(f"- 清单共 **{len(cfg.get('boq_items', []))} 条**（按各坑支护形式展开，形式不同条数不同）")
    total_area = 0.0
    total_nails = 0
    for label, q in units:
        tag = f"**{label}** " if label else ""
        lines.append(f"- {tag}上口 {q.get('top', 0):.2f} m，下口 {q.get('bottom') or 0:.2f} m，"
                     f"平均 {q.get('avg', 0):.2f} m，斜长 {q.get('slant', 0):.2f} m")
        lines.append(f"  坡面面积 **{q.get('area', 0):.2f} m²**，摩擦钉 {q.get('nails', 0)} 根，"
                     f"泄水孔 {q.get('weep', 0)} 个")
        total_area += q.get("area") or 0
        total_nails += q.get("nails") or 0
    if len(units) > 1:
        lines.append(f"- **合计坡面面积 {total_area:.2f} m²，摩擦钉 {total_nails} 根**")
    if loose:
        lines.append(f"- 最长开放线 {loose['length_mm']/1000.0:.2f} m（图层「{loose['layer']}」）"
                     f"——开放线不是周长，**未参与任何计算**")
    if depth:
        lines.append(f"- 开挖深度：**{depth} m**（来源：「{depth_src}」）")
    elif units and all(q.get("depth") for _, q in units):
        lines.append("- 开挖深度：**按方案分楼号取值**，各坑不同（见上）")
    else:
        lines.append("- 开挖深度：**未识别**")
    lines.append(f"- 边坡坡率：{f'**1:{slope}**（来源：「{slope_src}」）' if slope else '**未识别**'}")
    lines.append("")

    if plan_text:
        lines += ["## 方案里提到的量", ""]
        for title, kws in [("开挖与深度", ["开挖", "深度", "标高"]),
                           ("挂网喷浆", ["挂网", "喷射", "喷浆", "钢丝网", "钢板网"]),
                           ("面积与工程量", ["面积", "m2", "m²", "工程量", "数量"]),
                           ("监测与排水", ["监测", "泄水孔", "排水沟", "集水"])]:
            hits = plan_hits(plan_text, kws)
            if hits:
                lines.append(f"**{title}**")
                lines += [f"- {h}" for h in hits]
                lines.append("")
        lines += ["⚠️ 方案材料表的面积多为开挖面积，不是坡面面积，"
                  "清单工程量一律按图纸实算，差异写进编制说明。", ""]

    lines += ["## 已算出的量", ""]
    filled = []
    for row in cfg.get("calc_rows", []):
        if row[5] is not None:
            filled.append(f"- {row[1]} = **{row[5]}** {row[6]}")
    lines += filled or ["- （无）"]
    lines.append("")

    lines += ["## 仍需人工确认", ""]
    if pending:
        lines += [f"- [ ] {p}" for p in pending]
    else:
        lines.append("- [ ] 无待确认项，但仍需核对项目特征与计价边界")
    lines += ["- [ ] 项目特征描述：材料规格、网孔尺寸、搭接与计价边界（见 references/feature_templates.md）"]
    if any(q.get("system") in ("slope_mesh", "soil_nail") for _, q in units):
        lines += ["- [ ] 修坡/挂网/喷射三项为同一坡面，工程量相同，须注明不得重复计量"]
    if any(q.get("system") == "soil_nail" for _, q in units):
        lines += ["- [ ] 土钉根数与间距按方案排数布置计算，须与设计土钉布置图逐排核对"]
    if any(q.get("system") == "anchor_pile" for _, q in units):
        lines += ["- [ ] 桩长按开挖深度+嵌固6m估算，锚索长度与排数须按支护设计图核对"]
    lines += [""]

    if xlsx_name:
        lines += ["## 产出", "", f"- 清单：`{xlsx_name}`", f"- 配置：`config.draft.json`",
                  f"- 图纸解析：`_raw/report.json`（排查时才看）", f"- 校验：{verify_line}", ""]

    summary_path = os.path.join(out, "summary.md")
    with open(summary_path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines))

    print("\n".join(log))
    print("\n" + "=" * 64)
    print("\n".join(lines))
    print("=" * 64)
    if xlsx_name:
        print(f"\n清单：{os.path.join(out, xlsx_name)}")
    print(f"摘要文件：{summary_path}")
    if verify_failed:
        print("\n！！清单校验未通过，这份表不能交：")
        for f in verify_failed:
            print("  " + f)
        print("改完重跑；不要靠人工在 Excel 里补，补了一次下次还会错。")
    print("以上摘要已完整输出到终端，不要再去读 summary.md 或其他文件。")


if __name__ == "__main__":
    main()
