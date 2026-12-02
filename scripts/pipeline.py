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
SLOPE_PAT = re.compile(r"1\s*[:：]\s*(0\.\d+|\.\d+|\d+\.\d+)")
NUM_PAT = re.compile(r"([0-9]+(?:\.[0-9]+)?)")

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


def group_pits(report, layer_hint=None):
    """把闭合轮廓按空间位置聚成基坑组，每组给出 (上口, 下口)。

    一张基坑图常有好几个坑（1、2 号宿舍一个、探亲楼一个）。
    只取最长的一条会把几个坑混成一个，量成倍失真。
    """
    closed = [p for p in report.get("polylines", []) if p.get("closed") and _usable(p, layer_hint)]
    if not closed:
        return []
    closed.sort(key=lambda p: -p["length_mm"])

    def center(p):
        return ((p["x_min"] + p["x_max"]) / 2.0, (p["y_min"] + p["y_max"]) / 2.0)

    def contains(a, b):
        return (a["x_min"] <= b["x_min"] and a["x_max"] >= b["x_max"]
                and a["y_min"] <= b["y_min"] and a["y_max"] >= b["y_max"])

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


def compute_quantities(top_m, bottom_m, depth, slope):
    """几何输入 → 清单要用的量。缺关键输入就不算，不拿默认值凑数。"""
    if not top_m or not depth:
        return {}
    q = {"top": round(top_m, 2)}
    if bottom_m:
        q["bottom"] = round(bottom_m, 2)
        q["bottom_src"] = "图纸识别"
    elif slope:
        est = top_m - 4.0 * depth * slope
        q["bottom"] = round(est, 2) if est > 0 else None
        q["bottom_src"] = "按放坡推算"
    else:
        q["bottom"] = None
        q["bottom_src"] = "无法确定"
    q["avg"] = (q["top"] + q["bottom"]) / 2.0 if q["bottom"] else q["top"]
    q["depth"] = depth
    q["slope"] = slope or 0.75
    q["slant"] = depth * math.sqrt(1 + q["slope"] ** 2)
    q["area"] = q["avg"] * q["slant"]
    q["shotcrete"] = q["area"] * 0.06
    q["nails"] = round(q["area"] / 2.25)
    q["weep"] = round(q["area"] / 9)
    return q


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

    清单按「每坑重复项 + 全局项」两类展开：护坡三项每坑一条，钉、孔、排水、
    防护、监测全局一条。全项十四条模板、两坑即十六条，一条不少。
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

    # ---- 全局量 ----
    area_total = sum(q.get("area") or 0 for _, q in units)
    top_total = sum(q.get("top") or 0 for _, q in units)
    bottom_total = sum((q.get("bottom") or q.get("top") or 0) for _, q in units)
    nails = int(round(area_total / 2.25)) if area_total else 0
    weep = int(round(area_total / 9.0)) if area_total else 0
    sump = int(bottom_total / 30) + 1 if bottom_total else 0
    ladder = sum(max(2, int((q.get("top") or 0) / 50) + 1) for _, q in units) if units else 0
    agg = {"area_total": area_total, "top_total": round(top_total, 2),
           "bottom_total": round(bottom_total, 2), "nails": nails, "weep": weep,
           "sump": sump, "ladder": ladder, "lump": 1}

    # ---- 工程量计算书：每坑一组，末尾一组全局 ----
    calc_rows, seq = [], 0

    def add(name, v1, v2, expr, result, unit, src):
        nonlocal seq
        seq += 1
        calc_rows.append([seq, name, v1, v2, expr, result, unit, src])

    for i, (label, q) in enumerate(units):
        pre = label or ""
        top = round(q.get("top") or 0, 2)
        add(f"{pre}基坑上口周长", top, None, "图纸基坑轮廓图层上口线量取", top, "m", "图纸平面")
        if q.get("bottom"):
            bot = round(q["bottom"], 2)
            add(f"{pre}基坑下口周长", bot, None, "图纸基坑轮廓图层下口线量取", bot, "m", "图纸平面")
        else:
            add(f"{pre}基坑下口周长", None, None, "未找到下口轮廓，按上口计", None, "m", "待复核")
        add(f"{pre}平均周长", None, None, "(上口周长+下口周长)/2",
            round(q.get("avg") or 0, 2), "m", "计算")
        add(f"{pre}开挖深度", round(q.get("depth") or 0, 2), None,
            q.get("depth_src") or "方案表", round(q.get("depth") or 0, 2), "m", "方案")
        if i == 0:
            add("边坡坡率", q.get("slope"), None,
                f"土质边坡 1:{q.get('slope')}，岩质 1:0.3", q.get("slope"), "—", "图纸标注")
        add(f"{pre}坡面斜长", None, None,
            f"深度×√(1+{q.get('slope')}²)", round(q.get("slant") or 0, 4), "m", "计算")
        add(f"{pre}坡面面积", None, None, "平均周长×坡面斜长",
            round(q.get("area") or 0, 4), "m²", "计算")

    add("坡面面积合计", None, None, "各基坑坡面面积之和", round(area_total, 4), "m²", "计算")
    add("C20喷射混凝土量", None, None, "坡面面积合计×0.06m",
        round(area_total * 0.06, 4), "m³", "图纸60mm厚")
    add("φ6摩擦钉数量", None, None, "坡面面积÷(1.5×1.5) 取整", nails, "根", "图纸@1.5m")
    add("φ6 U型固定钉数量", None, None, "坡面面积÷(1.5×1.5) 取整", nails, "根", "图纸@1.5m")
    add("φ50泄水孔数量", None, None, "坡面面积÷(3×3) 取整，3m×3m梅花形", weep, "个", "方案")
    add("基坑底排水沟长度", None, None, "各基坑下口周长合计", round(bottom_total, 2), "m", "图纸/方案")
    add("坑顶道路边排水沟长度", None, None, "各基坑上口周长合计", round(top_total, 2), "m", "图纸/方案")
    add("集水坑数量", None, None, "坑底排水沟每30m设1座，两端各计1座", sump, "座", "方案")
    add("挡水坎长度", None, None, "按各基坑上口周长计", round(top_total, 2), "m", "方案")
    add("临边防护栏杆长度", None, None, "按各基坑上口周长计", round(top_total, 2), "m", "方案")
    add("上下通道数量", None, None, "上口周长每50m 1座，且每基坑不少于2座", ladder, "座", "方案")
    cfg["calc_rows"] = calc_rows

    # ---- 分部分项：每坑重复项先展开，再全局项；编码按前缀连续 ----
    tmpl_items = list(cfg.get("boq_items", []))
    items, counters = [], {}

    def code_for(stem):
        counters[stem] = counters.get(stem, 0) + 1
        return f"{stem}{counters[stem]:03d}"

    def qty_of(key, q):
        if key == "area":
            return round(q.get("area") or 0, 2) or None
        return agg.get(key)

    for label, q in units:
        for t in tmpl_items:
            if t.get("scope") != "per_pit":
                continue
            fmt = dict(q)
            fmt["label"] = label or "本"
            if label and t.get("name_tpl"):
                item_name = t["name_tpl"].format(**fmt)
            else:
                item_name = f"{t['name']}（{label}）" if label else t["name"]
            items.append([code_for(t["stem"]), item_name,
                          t["feature"].format(**fmt), t["unit"], qty_of(t["qty"], q),
                          t["note"].format(**fmt)])
    for t in tmpl_items:
        if t.get("scope") != "global":
            continue
        fmt = dict(agg)
        fmt["label"] = ""
        items.append([code_for(t["stem"]), t["name"], t["feature"].format(**fmt),
                      t["unit"], qty_of(t["qty"], {}), t["note"].format(**fmt)])
    cfg["boq_items"] = items

    # ---- 编制说明 ----
    depth_desc = "、".join(f"{l or '基坑'} {q.get('depth')}m" for l, q in units)
    cfg["notes"] = [
        ["一、编制依据", f"1. {basis[0]}；2. {basis[1]}；3. GB50854-2013《房屋建筑与装饰工程工程量计算规范》、"
                        "GB50497-2019《建筑基坑工程监测技术标准》、JGJ120-2012《建筑基坑支护技术规程》。"],
        ["二、计量口径", "图纸模型空间坐标单位为 mm，按 1:1 实尺量取。坡面面积＝（基坑上口周长＋下口周长）÷2 × 坡面斜长；"
                        f"1:{slope or 0.75} 坡率对应斜长系数 {math.sqrt(1 + (slope or 0.75) ** 2):.4f}。开挖深度：{depth_desc}。"],
        ["三、重要差异说明", "施工方案材料表所列面积多为开挖面积或直接套用的估算值，与图纸坡面实算不符。"
                            "本清单按图纸几何实算工程量，不采用方案材料表数量；方案与图纸尺寸冲突时以图纸为准。"],
        ["四、承包范围", "本清单含：坡面修整、钢板网铺设、喷射混凝土护坡（含养护）、摩擦钉、U型钉、泄水孔、"
                        "基坑底排水沟、坑顶道路边排水沟、集水坑、挡水坎、临边防护栏杆、上下通道、基坑边坡监测。"
                        "不含：土方开挖及外运、灌注桩、桩间土开挖、垫层、灰土换填、主体结构，上述内容另行发包。"],
        ["五、坡度取值", f"图纸标注土质边坡 1:{slope or 0.75}、岩质边坡 1:0.3。清单按 1:{slope or 0.75} 综合计列；"
                        "岩质段实际坡面面积小于综合值，结算时按现场实际坡率分区计量调整。"],
        ["六、报价要求", "综合单价包含人工、材料、机械、管理费、利润及风险费用。坡面修整、钢板网铺设、喷射混凝土护坡"
                        "按同一坡面展开面积分别列项、工程量相同，投标人应分别报价，不得重复计量；"
                        "摩擦钉、U型钉、泄水孔单列计价，不含在护坡各项单价内。规费、税金按现行规定另行计取。"],
        ["七、工程量追溯", "所有工程量的计算式、输入参数及结果详见「工程量计算书」；该表结果直接驱动"
                          "「分部分项工程量清单」的工程量列，可逐项复核。"],
        ["八、清单拆分说明", "原「喷射混凝土护坡」综合项拆分为坡面修整、钢板网铺设、喷射混凝土护坡（含养护）三项，"
                            "各自按坡面展开面积计量、工程量相同；养护并入喷射混凝土项，不单独列项。"
                            "摩擦钉、U型钉、泄水孔维持单列，并在项目特征中明确计价边界。"],
    ]
    cfg["boq_note"] = ("编制说明：1. 本清单仅含基坑支护及配套排水、防护、监测工程，土方开挖、桩基、垫层、灰土换填不含在内；"
                       "2. 工程量按图纸几何实算，结算按实调整；3. 坡面修整、钢板网铺设、喷射混凝土护坡三项为同一坡面，"
                       "工程量相同，分别报价、不得重复计量；4. 摩擦钉、U型钉、泄水孔单列计价，不含在上述三项综合单价内；"
                       "5. 详见「编制说明」及「工程量计算书」工作表。")

    for label, q in units:
        tag = f"{label}：" if multi else ""
        if not q.get("bottom"):
            pending.append(f"{tag}下口周长：未找到第二条闭合轮廓，平均周长按上口单边计，需复核")
        elif q.get("bottom_src") == "按放坡推算":
            pending.append(f"{tag}下口周长：已按 1:{q['slope']} 放坡推算 {q['bottom']} m，需复核")
        if q.get("depth_src") in (None, "", "方案表"):
            pending.append(f"{tag}开挖深度：图纸未标注，取自方案；若有分楼号深度表请核对")
    if not units:
        pending.append("图纸几何量不足，未计算任何工程量")
    if not slope:
        pending.append("边坡坡率：图纸未识别，暂按土质 1:0.75 计列")
    return cfg, pending


def find_depth_for_plan(plan_text, label):
    """按楼号在施工方案里找这个基坑自己的开挖深度。

    同一个项目里几个基坑深度常常不同（1 号 4.82、2 号 4.89、探亲楼 4.43），
    全局取一个值会让部分基坑的面积算错。
    """
    if not plan_text or not label:
        return None, None
    keys = [label]
    m = re.search(r"\d+\s*号", label)
    if m:
        keys.append(m.group(0).replace(" ", ""))
    for line in plan_text.splitlines():
        flat = line.replace(" ", "")
        if not any(k.replace(" ", "") in flat for k in keys):
            continue
        # 优先取「深度」后面紧跟的数，避免把「1、2号」里的楼号当成深度
        m = re.search(r"深度[^0-9]{0,8}([0-9]+(?:\.[0-9]+)?)", line)
        if m:
            v = float(m.group(1))
            if 1.0 <= v <= 20.0:
                return v, line.strip()[:60]
        # 其次取带小数的数（深度几乎都带小数，楼号很少带）
        for num in re.findall(r"([0-9]+\.[0-9]+)", line):
            v = float(num)
            if 1.0 <= v <= 20.0:
                return v, line.strip()[:60]
        # 最后才接受整数，且排除楼号常见的小值
        for num in re.findall(r"(?<![0-9.])([0-9]+)(?![0-9.])", line):
            v = float(num)
            if 1.5 <= v <= 20.0:
                return v, line.strip()[:60]
    return None, None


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
    depth, depth_src = find_depth(texts)
    slope, slope_src = find_slope(texts)

    units = []
    for i, (ptop, pbottom) in enumerate(pits, 1):
        label = pit_label(report, ptop, i) if len(pits) > 1 else ""
        d_i, d_src_i = (find_depth_for_plan(plan_text, label)
                        if plan_text and label else (None, None))
        if d_i is None:
            d_i, d_src_i = depth, depth_src
        q = compute_quantities(ptop["length_mm"] / 1000.0,
                               (pbottom["length_mm"] / 1000.0) if pbottom else None,
                               d_i, slope)
        q["depth_src"] = d_src_i
        units.append((label, q))
    log.append(f"[gate] 识别到 {len(units)} 个基坑："
               + "、".join(f"{l or '主基坑'}({q.get('area') or 0:.0f}m²,深{q.get('depth')}m)"
                           for l, q in units))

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
            code2, output2 = run("verify_boq.py", xlsx_path)
            verify_line = [ln for ln in output2.splitlines() if "PASS" in ln or "ERROR" in ln.upper()]
            verify_line = verify_line[0] if verify_line else f"verify exit={code2}"
            log.append(f"      校验：{verify_line}")
        else:
            verify_line = "生成失败"
            log.append("      生成失败，看下方输出")
            print(output)

    lines = ["# " + args.project + " 清单编排摘要", "", "## 执行过程", "```"]
    lines += log
    lines += ["```", "", "## 图纸读到的量", ""]
    lines.append(f"- 识别到 **{len(units)} 个基坑**，上口图层「{top.get('layer')}」")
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
    lines += ["- [ ] 项目特征描述：材料规格、网孔尺寸、搭接与计价边界（见 references/feature_templates.md）",
              "- [ ] 护坡三项（修整/挂网/喷射）工程量相同，须注明不得重复计量",
              ""]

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
    print("以上摘要已完整输出到终端，不要再去读 summary.md 或其他文件。")


if __name__ == "__main__":
    main()
