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


def run(script, *args):
    cmd = [sys.executable, os.path.join(HERE, script)] + list(args)
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                          errors="replace", env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    return proc.returncode, (proc.stdout or "") + (proc.stderr or "")


def pick_polylines(report):
    """Longest closed polyline (pit top outline) and longest open one."""
    closed = [p for p in report.get("polylines", []) if p.get("closed")]
    open_ = [p for p in report.get("polylines", []) if not p.get("closed")]
    closed.sort(key=lambda p: -p["length_mm"])
    open_.sort(key=lambda p: -p["length_mm"])
    return (closed[0] if closed else None), (open_[0] if open_ else None)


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


def build_config(base, top_len_m, bottom_len_m, depth, slope, project_name):
    cfg = json.loads(json.dumps(base))
    cfg["project"] = project_name
    cfg["boq_title"] = f"{project_name}  基坑支护工程  分部分项工程量清单"
    cfg["calc_title"] = f"{project_name}  基坑支护工程  工程量计算书"
    cfg["measure_subtitle"] = f"工程名称：{project_name}"
    cfg["notes_title"] = f"{project_name}  基坑支护工程招标清单  编制说明"

    pending = []
    for row in cfg.get("calc_rows", []):
        name = str(row[1])
        if "上口周长" in name and top_len_m:
            row[2] = round(top_len_m, 2)
        elif "下口周长" in name:
            if bottom_len_m:
                row[2] = round(bottom_len_m, 2)
            else:
                row[2] = None
                pending.append("基坑下口周长：图纸未找到第二条闭合轮廓，需按放坡推算或补量")
        elif "开挖深度" in name:
            if depth:
                row[2] = depth
            else:
                row[2] = None
                pending.append("开挖深度：图纸标注未识别，请从方案或剖面图确认")
        elif "坡率" in name:
            if slope:
                row[2] = slope
            else:
                row[2] = None
                pending.append("边坡坡率：图纸未识别，土质一般取 0.75")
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


def find_oda():
    """找 ODA File Converter；找不到就返回 None，不做任何绕路尝试。"""
    cand = []
    env = os.environ.get("ODA_CONVERTER")
    if env:
        cand.append(env)
    for base in (r"C:\Program Files\ODA", r"C:\Program Files (x86)\ODA"):
        if os.path.isdir(base):
            for root, _dirs, files in os.walk(base):
                if "ODAFileConverter.exe" in files:
                    cand.append(os.path.join(root, "ODAFileConverter.exe"))
    for c in cand:
        if os.path.exists(c):
            return c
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
        oda = find_oda()
        if not oda:
            print("没有找到 ODA File Converter，DWG 无法转换。")
            print("请让用户把图纸在 CAD 里另存为 DXF 再重新运行。")
            print("不要切换到别的机器，不要寻找替代工具，不要用识图去读 DWG。")
            sys.exit(2)
        print(f"[auto] ODA={oda}")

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
                found.append(os.path.join(out, "dxf", name))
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

    top, bottom = pick_polylines(report)
    texts = grab_texts(report)
    depth, depth_src = find_depth(texts)
    slope, slope_src = find_slope(texts)

    top_len_m = top["length_mm"] / 1000.0 if top else None
    bottom_len_m = bottom["length_mm"] / 1000.0 if bottom else None

    with open(os.path.join(ROOT, "assets", "config.example.json"), encoding="utf-8") as fh:
        base = json.load(fh)
    cfg, pending = build_config(base, top_len_m, bottom_len_m, depth, slope, args.project)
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
    if top:
        lines.append(f"- 上口周长 **{top_len_m:.2f} m**（图层「{top['layer']}」，闭合多段线 {top['points']} 点）")
    else:
        lines.append("- 上口周长：**未找到闭合多段线**，需人工确认轮廓图层")
    if bottom:
        lines.append(f"- 另一条多段线（未闭合，可能是坡顶线或分段线）{bottom_len_m:.2f} m，"
                     f"图层「{bottom['layer']}」")
    else:
        lines.append("- 下口轮廓：未找到第二条闭合线，按放坡推算")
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

    lines += ["## 已自动填好的参数", ""]
    filled = []
    for row in cfg.get("calc_rows", []):
        if row[2] is not None:
            filled.append(f"- {row[1]} = **{row[2]}**")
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
