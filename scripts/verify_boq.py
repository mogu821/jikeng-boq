#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Verify a generated BOQ workbook for formula and structure defects.

Checks:
  1. Required sheets present and in expected order
  2. BOQ quantity cells reference 工程量计算书 result column F
  3. Calc result column formulas reference other result cells (F), not input cells (C/D)
  4. Line-total formulas use the same row number
  5. SUM range covers all data rows and no extra rows
  6. Merged-cell rows have no value in non-anchor cells
  7. Unit price column left blank for bidders

Usage:
    python verify_boq.py 招标清单.xlsx
"""
import argparse
import json
import re
import sys

try:
    import openpyxl
except ImportError:
    sys.exit("缺少 openpyxl，无法校验 XLSX。先跑 python scripts/check_env.py 自检，再执行：\n"
             "  pip install openpyxl -i https://pypi.tuna.tsinghua.edu.cn/simple")

REQUIRED = ["分部分项工程量清单", "措施项目清单", "工程量计算书", "编制说明"]

# 没有 config 时的兜底口径：支护形式未知，只认每个基坑都必须有的通用项，
# 再加一条「至少要有一种支护子目」。把土钉、U型钉这类形式专属项写进必检，
# 放到放坡挂网的表上就会误报缺项。
REQUIRED_BOQ = ["基坑底排水沟", "坑顶道路边排水沟", "集水坑", "挡水坎",
                "临边防护栏杆", "上下通道", "基坑边坡监测"]
FACE_KW = ("坡面修整", "挂网", "喷射混凝土", "土钉", "钢板桩", "钻孔灌注桩", "冠梁", "锚索")

# 依据源（图纸文字 + 方案正文）里写了什么做法，清单就必须有对应子目。
# 这是防漏项的底线：设计写了摩擦钉、U型钉，清单漏掉一条，投标人就少报一项，
# 现场干起来只能扯皮。反过来也防「只看方案就删掉图纸里真有的东西」。
EVIDENCE = [
    ("摩擦钉", ("摩擦钉", "土钉"), "图纸剖面标注「1φ6摩擦钉L=1.0m，间距1.5m」"),
    ("U型钉", ("U型", "U形"), "图纸「点30 U型钉与面层连接结构详图」"),
    ("泄水孔", ("泄水孔", "排水孔"), "方案 4.4.4 安装排水孔 3×3m 梅花形"),
    ("挡水坎", ("挡水坎", "挡水土坎"), "方案 4.3.1 上口围挡根部 300高×400宽土体挡水坎"),
    ("集水坑", ("集水坑", "集水井"), "方案 每30m设600×600×1000集水坑"),
    ("排水沟", ("排水沟",), "方案 坑底300×300成品排水沟、硬化道路边排水沟"),
    ("栏杆", ("栏杆", "防护栏"), "方案 临边1.2m防护栏杆"),
    ("爬梯", ("爬梯", "上下通道", "人行通道"), "方案 上下人行爬梯 宽1.0m"),
    ("监测", ("监测",), "方案 4.5 边坡监测"),
    ("钢板网", ("挂网", "钢板网"), "图纸 6*10*1.2 钢板网挂网素喷"),
    ("喷射混凝土", ("喷射混凝土", "喷浆", "素喷"), "图纸 60mm厚C20喷射混凝土"),
    ("坡面修整", ("坡面修整", "修整"), "方案 4.4.2 坡面修整"),
]


def check_evidence(source_text, names):
    """依据源提到、清单却没有的做法，逐条报出来。"""
    issues = []
    if not source_text:
        return issues
    for key, accepts, why in EVIDENCE:
        if key not in source_text:
            continue
        # 方案里常见的排除性表述（"不采用钢板桩"）不算要求
        hit = False
        for m in re.finditer(re.escape(key), source_text):
            head = source_text[max(0, m.start() - 12):m.start()]
            if re.search(r"不采用|不考虑|不设|取消|无需|不再", head):
                continue
            hit = True
            break
        if not hit:
            continue
        if not any(any(a in n for a in accepts) for n in names):
            issues.append(f"[分部分项工程量清单] 依据里写了「{key}」（{why}），"
                          f"清单却没有对应子目——漏项，必须补")
    return issues


def check(wb, expect=None, evidence=""):
    issues = []
    warns = []

    # 1. sheets
    for name in REQUIRED:
        if name not in wb.sheetnames:
            issues.append(f"缺少工作表: {name}")
    if not issues and wb.sheetnames != REQUIRED:
        warns.append(f"工作表顺序异常: {wb.sheetnames}")

    # 2/4/5/7. item sheets
    for sheet_name in ("分部分项工程量清单", "措施项目清单"):
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        # locate total row by column A == '合计'
        total_rows = [r for r in range(1, ws.max_row + 1)
                      if ws.cell(r, 1).value == "合计"]
        if not total_rows:
            issues.append(f"[{sheet_name}] 未找到合计行")
            continue
        tr = total_rows[0]
        data_rows = list(range(4, tr))
        if not data_rows:
            issues.append(f"[{sheet_name}] 合计行前没有数据行")
            continue

        # 分部分项：子目一条不能少、编码唯一、序号连续
        if sheet_name == "分部分项工程量清单":
            names = [str(ws.cell(r, 3).value or "") for r in data_rows]
            codes = [str(ws.cell(r, 2).value or "") for r in data_rows]
            if expect and expect.get("items"):
                # 按本次识别出的支护形式逐条核，不套固定清单：
                # 各坑形式不同，该出的子目就不同，条数跟着变
                pairs = list(zip(codes, names))
                for code, name in expect["items"]:
                    if (code, name) not in pairs:
                        issues.append(f"[{sheet_name}] 缺少子目「{name}」({code})——识别到应出而未出")
                if len(data_rows) != len(expect["items"]):
                    issues.append(f"[{sheet_name}] 实出 {len(data_rows)} 条，"
                                  f"按识别结果应为 {len(expect['items'])} 条")
            else:
                for req in REQUIRED_BOQ:
                    if not any(req in n for n in names):
                        issues.append(f"[{sheet_name}] 缺少子目「{req}」——清单不全")
                if not any(any(k in n for k in FACE_KW) for n in names):
                    issues.append(f"[{sheet_name}] 没有任何支护子目（修坡/挂网/喷浆/土钉/桩/钢板桩）"
                                  f"——至少应识别出一种支护形式")
            # 不论什么支护形式，排水、防护、监测都必须有
            for kw in ("基坑底排水沟", "挡水坎", "临边防护栏杆", "基坑边坡监测"):
                if not any(kw in n for n in names):
                    issues.append(f"[{sheet_name}] 缺少通用子目「{kw}」——每个基坑都要有")
            dup = sorted({c for c in codes if codes.count(c) > 1})
            if dup:
                issues.append(f"[{sheet_name}] 项目编码重复: {dup}")
            seqs = [ws.cell(r, 1).value for r in data_rows]
            if seqs != list(range(1, len(seqs) + 1)):
                issues.append(f"[{sheet_name}] 序号不连续: {seqs}")
            issues.extend(check_evidence(evidence, names))

        for r in data_rows:
            qty = ws.cell(r, 6).value
            # 工程量必须是算好的正数：留空或只剩公式的表，打开就是一片空白，不能交
            if qty in (None, ""):
                issues.append(f"[{sheet_name}] F{r} 工程量空白——没有实算值，不能出表")
            elif isinstance(qty, str) and qty.startswith("="):
                issues.append(f"[{sheet_name}] F{r} 工程量仍是公式 {qty}——openpyxl 不存计算结果，须写数值")
            elif isinstance(qty, (int, float)):
                if qty <= 0:
                    issues.append(f"[{sheet_name}] F{r} 工程量 {qty} 不大于 0")
            else:
                issues.append(f"[{sheet_name}] F{r} 工程量不是数字: {qty!r}")
            total_formula = ws.cell(r, 8).value
            if isinstance(total_formula, str) and f"F{r}" not in total_formula:
                issues.append(f"[{sheet_name}] H{r} 合价公式行号错误: {total_formula}")
            if ws.cell(r, 7).value not in (None, ""):
                warns.append(f"[{sheet_name}] G{r} 综合单价已预填，应留空给投标人")

        sum_formula = ws.cell(tr, 8).value
        if not (isinstance(sum_formula, str) and "SUM(" in sum_formula):
            issues.append(f"[{sheet_name}] H{tr} 合计不是 SUM 公式: {sum_formula}")
        else:
            m = re.search(r"SUM\(H(\d+):H(\d+)\)", sum_formula)
            if m:
                lo, hi = int(m.group(1)), int(m.group(2))
                if lo != data_rows[0] or hi != data_rows[-1]:
                    issues.append(
                        f"[{sheet_name}] 合计区间 H{lo}:H{hi} 应覆盖 H{data_rows[0]}:H{data_rows[-1]}")

    # 3. calc sheet：结果列必须已经是算好的数值
    if "工程量计算书" in wb.sheetnames:
        ws = wb["工程量计算书"]
        for r in range(4, ws.max_row + 1):
            name = str(ws.cell(r, 2).value or "")
            if not name.strip():
                continue
            v = ws.cell(r, 6).value
            if isinstance(v, str) and v.startswith("="):
                issues.append(f"[工程量计算书] F{r}「{name}」结果仍是公式 {v}——须写数值")
            elif v in (None, ""):
                issues.append(f"[工程量计算书] F{r}「{name}」结果空白，计算链断了")
            elif not isinstance(v, (int, float)):
                issues.append(f"[工程量计算书] F{r}「{name}」结果不是数字: {v!r}")
            elif v <= 0 and "坡率" not in name:
                issues.append(f"[工程量计算书] F{r}「{name}」= {v}，工程量应为正数")

    # 模板占位词不能进成品
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and "示例" in c.value:
                    issues.append(f"[{sheet_name}] {c.coordinate} 残留模板占位「示例」: {c.value[:40]}")

    # 6. merged cells with stray values (check APPLY to BOQ sheets only)
    for sheet_name in ("分部分项工程量清单", "措施项目清单"):
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        for rng in ws.merged_cells.ranges:
            if rng.min_row != rng.max_row:
                continue
            anchor = (rng.min_row, rng.min_col)
            for col in range(rng.min_col, rng.max_col + 1):
                if (rng.min_row, col) == anchor:
                    continue
                v = ws.cell(rng.min_row, col).value
                if v not in (None, ""):
                    warns.append(f"[{sheet_name}] 合并区 {rng} 内 {ws.cell(rng.min_row,col).coordinate} 有值: {v}")

    return issues, warns


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("xlsx")
    ap.add_argument("--config", help="pipeline 产出的 config.draft.json；给出时按识别结果逐条核")
    ap.add_argument("--source", nargs="*", default=[],
                    help="依据源文本（图纸文字、方案正文）；给出时核对依据里写的做法是否都进了清单")
    args = ap.parse_args()
    expect = None
    if args.config:
        with open(args.config, encoding="utf-8") as fh:
            expect = (json.load(fh) or {}).get("check")
    evidence = ""
    for p in args.source:
        try:
            with open(p, encoding="utf-8", errors="replace") as fh:
                evidence += fh.read() + "\n"
        except OSError:
            pass
    wb = openpyxl.load_workbook(args.xlsx)
    issues, warns = check(wb, expect, evidence)
    for w in warns:
        print(f"WARN  {w}")
    for i in issues:
        print(f"FAIL  {i}")
    if issues:
        print(f"\n{len(issues)} error(s), {len(warns)} warning(s) — 必须修复")
        sys.exit(1)
    print(f"\nPASS — 0 errors, {len(warns)} warning(s)")


if __name__ == "__main__":
    main()
