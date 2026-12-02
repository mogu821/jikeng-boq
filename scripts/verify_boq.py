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
import re
import sys

try:
    import openpyxl
except ImportError:
    sys.exit("缺少 openpyxl，无法校验 XLSX。先跑 python scripts/check_env.py 自检，再执行：\n"
             "  pip install openpyxl -i https://pypi.tuna.tsinghua.edu.cn/simple")

REQUIRED = ["分部分项工程量清单", "措施项目清单", "工程量计算书", "编制说明"]


def check(wb):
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

        for r in data_rows:
            qty = ws.cell(r, 6).value
            if isinstance(qty, str) and qty.startswith("="):
                if "工程量计算书" in qty and not re.search(r"!F\d+", qty):
                    issues.append(f"[{sheet_name}] F{r} 引用计算书但非结果列F: {qty}")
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

    # 3. calc sheet
    # A formula like "=C4" in cell F4 is a legitimate same-row passthrough of an
    # input parameter. The defect to catch is a CROSS-ROW reference to input
    # columns C/D (e.g. F10 = "=C9"), which silently produces wrong quantities.
    if "工程量计算书" in wb.sheetnames:
        ws = wb["工程量计算书"]
        for r in range(4, ws.max_row + 1):
            formula = ws.cell(r, 6).value
            if not (isinstance(formula, str) and formula.startswith("=")):
                continue
            bad = [(col, int(row)) for col, row
                   in re.findall(r"(?<![A-Z0-9])([CD])(\d+)", formula)
                   if int(row) != r]
            if bad:
                issues.append(
                    f"[工程量计算书] F{r} 跨行引用输入列 {bad}: {formula} —— 应引用结果列F")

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
    args = ap.parse_args()
    wb = openpyxl.load_workbook(args.xlsx)
    issues, warns = check(wb)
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
