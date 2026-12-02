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

    groups = []
    for p in closed:
        cx, cy = center(p)
        for g in groups:
            head = g[0]
            span = max(head["x_max"] - head["x_min"], head["y_max"] - head["y_min"], 1.0)
            gx, gy = center(head)
            if abs(cx - gx) < span * 0.35 and abs(cy - gy) < span * 0.35:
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


def build_config(base, units, depth, slope, project_name, drawing_name="", plan_name=""):
    """把每个基坑算好的量灌进配置，一坑一套。

    计算结果列直接写数值，不写公式：openpyxl 存公式不存计算结果，
    打开的人看到一片空白，招标清单发出空白工程量等于废表。
    """
    cfg = json.loads(json.dumps(base))
    cfg["project"] = project_name
    cfg["boq_title"] = f"{project_name}  基坑支护工程  分部分项工程量清单"
    cfg["calc_title"] = f"{project_name}  基坑支护工程  工程量计算书"
    cfg["measure_subtitle"] = f"工程名称：{project_name}"
    cfg["notes_title"] = f"{project_name}  基坑支护工程招标清单  编制说明"

    basis = [f"基坑支护方案图 {drawing_name}" if drawing_name else "基坑支护方案图",
             f"土方开挖专项施工方案 {plan_name}" if plan_name else "土方开挖专项施工方案"]
    cfg["boq_subtitle"] = "编制依据：" + "、".join(basis) + " | 计量口径：按设计图示尺寸实算"
    cfg["calc_subtitle"] = "依据图纸模型空间坐标 1:1 实尺量取；长度单位 m"

    multi = len(units) > 1
    pending = []

    # ---- 工程量计算书：每坑一套连续十行 ----
    tmpl_calc = list(cfg.get("calc_rows", []))
    calc_rows, seq = [], 0
    for label, q in units:
        values = {"上口周长": q.get("top"), "下口周长": q.get("bottom"), "平均周长": q.get("avg"),
                  "开挖深度": q.get("depth"), "坡率": q.get("slope"), "坡面斜长": q.get("slant"),
                  "坡面面积": q.get("area"), "喷射混凝土量": q.get("shotcrete"),
                  "摩擦钉数量": q.get("nails"), "泄水孔数量": q.get("weep")}
        for t in tmpl_calc:
            seq += 1
            key = _slot_of(str(t[1]))
            row = [seq, (f"{label}·" if multi else "") + str(t[1]), None, None, str(t[4]), None, t[6], t[7]]
            v = values.get(key)
            if v is not None:
                shown = round(v, 2) if isinstance(v, float) else v
                row[2] = shown if key in ("上口周长", "下口周长", "开挖深度", "坡率") else None
                row[5] = shown
            if key == "坡面斜长" and slope:
                row[4] = f"深度×√(1+{slope}²)"
            calc_rows.append(row)
    cfg["calc_rows"] = calc_rows

    # ---- 分部分项：每坑四项，编码连续 ----
    tmpl_items = list(cfg.get("boq_items", []))
    items, counters = [], {}
    for label, q in units:
        for t in tmpl_items:
            code, name, feature, unit, _, remark = t
            stem = code[:9] if not code.startswith("补") else "补"
            counters[stem] = counters.get(stem, 0) + 1
            new_code = f"{stem}{counters[stem]:03d}"
            new_name = f"{name}（{label}）" if multi else name
            new_feature = feature
            if label:
                new_feature = feature.replace("1.部位：基坑边坡", f"1.部位：{label}基坑边坡")
            if "坡面修整" in name or "钢板网" in name or "喷射混凝土" in name:
                qty = round(q["area"], 2) if q.get("area") else None
                note = f"平均周长 {q['avg']:.2f} m × 斜长 {q['slant']:.2f} m" if q.get("area") else "待复核"
            elif "土钉" in name or "摩擦钉" in name:
                qty = q.get("nails")
                note = f"坡面面积 {q['area']:.2f} ÷ 2.25" if q.get("area") else "待复核"
            else:
                qty, note = None, remark
            items.append([new_code, new_name, new_feature, unit, qty, note])
    cfg["boq_items"] = items

    for label, q in units:
        tag = f"{label}：" if multi else ""
        if not q.get("bottom"):
            pending.append(f"{tag}下口周长：未找到第二条闭合轮廓，平均周长按上口单边计，需复核")
        elif q.get("bottom_src") == "按放坡推算":
            pending.append(f"{tag}下口周长：已按 1:{q['slope']} 放坡推算 {q['bottom']} m，需复核")
    if not units:
        pending.append("图纸几何量不足，未计算任何工程量")
    if not depth:
        pending.append("开挖深度：图纸标注未识别，请从方案或剖面图确认")
    if not slope:
        pending.append("边坡坡率：图纸未识别，暂按土质 1:0.75 计列")

    for note in cfg.get("notes", []):
        if note[0].startswith("一、编制依据"):
            note[1] = f"1. {basis[0]}；2. {basis[1]}；3. GB50854-2013、GB50497-2019、JGJ120-2012。"
    return cfg, pending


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
        q = compute_quantities(ptop["length_mm"] / 1000.0,
                               (pbottom["length_mm"] / 1000.0) if pbottom else None,
                               depth, slope)
        units.append((label, q))
    log.append(f"[gate] 识别到 {len(units)} 个基坑："
               + "、".join(f"{l or '主基坑'}({q.get('area') or 0:.0f}m²)" for l, q in units))

    drawing_name = os.path.basename(args.dwg or args.dxf or "")
    plan_name = os.path.basename(args.docx) if args.docx else ""
    with open(os.path.join(ROOT, "assets", "config.example.json"), encoding="utf-8") as fh:
        base = json.load(fh)
    cfg, pending = build_config(base, units, depth, slope, args.project, drawing_name, plan_name)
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
    lines.append(f"- 开挖深度：{f'**{depth} m**（来源：「{depth_src}」）' if depth else '**未识别**'}")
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
