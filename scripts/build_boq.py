#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build a 4-sheet bid BOQ workbook from a JSON config.

Sheets: 分部分项工程量清单 / 措施项目清单 / 工程量计算书 / 编制说明
All quantities in the BOQ sheets reference formulas in 工程量计算书.

Usage:
    python build_boq.py --config config.json --output 招标清单.xlsx
"""
import argparse
import json
import sys

try:
    import openpyxl
except ImportError:
    sys.exit("缺少 openpyxl，无法生成 XLSX。先跑 python scripts/check_env.py 自检，再执行：\n"
             "  pip install openpyxl -i https://pypi.tuna.tsinghua.edu.cn/simple")

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def xl_color(css_hex):
    value = css_hex.lstrip("#").upper()
    if len(value) != 6:
        raise ValueError(f"Expected #RRGGBB, got {css_hex}")
    return "FF" + value


PRIMARY = xl_color("#4472C4")
DARK = xl_color("#2F5597")
LIGHT = xl_color("#D9E2F3")
CALC = xl_color("#F2F2F2")
BORDER_COLOR = xl_color("#BFBFBF")
WHITE = xl_color("#FFFFFF")
BLACK = xl_color("#1A1A1A")

thin = Side(style="thin", color=BORDER_COLOR)
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
F_TITLE = Font(name="微软雅黑", size=15, bold=True, color=WHITE)
F_SUB = Font(name="微软雅黑", size=10, color=BLACK)
F_HEAD = Font(name="微软雅黑", size=10, bold=True, color=WHITE)
F_BODY = Font(name="微软雅黑", size=10, color=BLACK)
F_SUM = Font(name="微软雅黑", size=10, bold=True, color=WHITE)
F_SECT = Font(name="微软雅黑", size=11, bold=True, color=DARK)
FILL_TITLE = PatternFill("solid", fgColor=DARK)
FILL_HEAD = PatternFill("solid", fgColor=PRIMARY)
FILL_LIGHT = PatternFill("solid", fgColor=LIGHT)
FILL_CALC = PatternFill("solid", fgColor=CALC)
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_L = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")


def style_title(ws, cell_range, text, height=36):
    ws.merge_cells(cell_range)
    c = ws[cell_range.split(":")[0]]
    c.value = text
    c.font = F_TITLE
    c.fill = FILL_TITLE
    c.alignment = AL_C
    ws.row_dimensions[c.row].height = height


def style_header(ws, row, heads):
    for j, h in enumerate(heads, 1):
        c = ws.cell(row, j, h)
        c.font = F_HEAD
        c.fill = FILL_HEAD
        c.alignment = AL_C
        c.border = BORDER


def style_total(ws, row, ncols, sum_col, data_start, data_end):
    ws.cell(row, 1, "合计")
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    ws.cell(row, sum_col, f"=SUM({get_column_letter(sum_col)}{data_start}:{get_column_letter(sum_col)}{data_end})")
    ws.cell(row, 9, "综合单价及合价由投标人填报")
    for j in range(1, ncols + 1):
        c = ws.cell(row, j)
        c.font = F_SUM
        c.fill = FILL_TITLE
        c.border = BORDER
        c.alignment = AL_L if j == 9 else AL_C
    ws.cell(row, sum_col).number_format = '¥#,##0.00'


def build_calc(wb, cfg):
    ws = wb.create_sheet("工程量计算书")
    ws.sheet_properties.tabColor = LIGHT
    style_title(ws, "A1:H1", cfg.get("calc_title", "基坑支护工程  工程量计算书"), 32)
    ws.merge_cells("A2:H2")
    ws["A2"] = cfg.get("calc_subtitle", "依据图纸模型空间坐标 1:1 实尺量取；单位 mm")
    ws["A2"].font = F_SUB
    ws["A2"].alignment = AL_L
    ws.row_dimensions[2].height = 26
    style_header(ws, 3, ["序号", "计算项目", "输入参数1", "输入参数2", "计算式说明", "计算结果", "单位", "依据来源"])
    for i, row in enumerate(cfg["calc_rows"], 4):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.font = F_BODY
            c.border = BORDER
            c.alignment = AL_L if j in (2, 5, 8) else (AL_R if j in (3, 4, 6) else AL_C)
            if j == 6:
                c.fill = FILL_CALC
                c.number_format = "#,##0.00"
            if j in (3, 4) and isinstance(v, (int, float)):
                c.number_format = "#,##0.00"
    for col, w in {"A": 6, "B": 26, "C": 13, "D": 13, "E": 44, "F": 14, "G": 9, "H": 16}.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:H{3+len(cfg['calc_rows'])}"
    return ws


def build_items_sheet(wb, name, cfg, title, subtitle, heads, items, widths, note=None):
    ws = wb.create_sheet(name)
    ws.sheet_properties.tabColor = PRIMARY
    style_title(ws, "A1:I1", title, 40)
    ws.merge_cells("A2:I2")
    ws["A2"] = subtitle
    ws["A2"].font = F_SUB
    ws["A2"].alignment = AL_L
    ws.row_dimensions[2].height = 26
    style_header(ws, 3, heads)
    for i, item in enumerate(items):
        r = 4 + i
        seq, code, item_name, feature, unit, qty, remark = item
        vals = [seq, code, item_name, feature, unit, qty, None,
                f'=IF(OR(F{r}="",G{r}=""),"",F{r}*G{r})', remark]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.font = F_BODY
            c.border = BORDER
            c.alignment = AL_L if j in (3, 4, 9) else (AL_R if j in (6, 7, 8) else AL_C)
            if j in (6, 8):
                c.number_format = "#,##0.00"
            if j == 7:
                c.number_format = '¥#,##0.00'
                c.fill = FILL_LIGHT
    total_row = 4 + len(items)
    style_total(ws, total_row, 9, 8, 4, total_row - 1)
    nr = total_row + 2
    if note:
        ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=9)
        ws.cell(nr, 1, note)
        ws.cell(nr, 1).font = F_SUB
        ws.cell(nr, 1).alignment = AL_L
        ws.row_dimensions[nr].height = 46
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:I{total_row-1}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:3"
    ws.print_area = f"A1:I{nr if note else total_row}"
    return ws


def build_notes(wb, cfg):
    ws = wb.create_sheet("编制说明")
    ws.merge_cells("A1:B1")
    ws["A1"] = cfg.get("notes_title", "基坑支护工程招标清单  编制说明")
    ws["A1"].font = F_TITLE
    ws["A1"].fill = FILL_TITLE
    ws["A1"].alignment = AL_C
    ws.row_dimensions[1].height = 36
    r = 3
    for title, body in cfg["notes"]:
        ws.cell(r, 1, title).font = F_SECT
        ws.cell(r, 1).alignment = AL_L
        ws.cell(r, 2, body).font = F_BODY
        ws.cell(r, 2).alignment = AL_L
        ws.cell(r, 1).border = BORDER
        ws.cell(r, 2).border = BORDER
        ws.row_dimensions[r].height = 62
        r += 1
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 118
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def build(cfg, output):
    wb = Workbook()
    wb.remove(wb.active)
    wb.properties.title = cfg.get("project", "基坑支护工程招标清单")
    wb.properties.creator = cfg.get("creator", "造价编制")

    build_calc(wb, cfg)

    boq_items = []
    for i, item in enumerate(cfg["boq_items"], 1):
        boq_items.append(tuple([i] + list(item)))
    build_items_sheet(
        wb, "分部分项工程量清单", cfg,
        cfg["boq_title"], cfg.get("boq_subtitle", ""),
        ["序号", "项目编码", "项目名称", "项目特征描述", "计量单位", "工程量", "综合单价（元）", "合价（元）", "工程量计算式 / 备注"],
        boq_items,
        {"A": 6, "B": 17, "C": 28, "D": 95, "E": 9, "F": 12, "G": 15, "H": 15, "I": 34},
        note=cfg.get("boq_note"),
    )

    measure_items = []
    for i, item in enumerate(cfg["measure_items"], 1):
        measure_items.append(tuple([i] + list(item)))
    build_items_sheet(
        wb, "措施项目清单", cfg,
        cfg.get("measure_title", "基坑支护工程  措施项目清单"),
        cfg.get("measure_subtitle", ""),
        ["序号", "项目编码", "项目名称", "项目特征 / 计费说明", "计量单位", "数量", "综合单价（元）", "合价（元）", "备注"],
        measure_items,
        {"A": 6, "B": 17, "C": 24, "D": 56, "E": 9, "F": 11, "G": 15, "H": 15, "I": 24},
    )

    build_notes(wb, cfg)
    wb._sheets = [wb["分部分项工程量清单"], wb["措施项目清单"],
                  wb["工程量计算书"], wb["编制说明"]]
    wb.save(output)
    print(f"Saved {output}: {len(cfg['boq_items'])} BOQ items, "
          f"{len(cfg['measure_items'])} measure items, {len(cfg['calc_rows'])} calc rows")


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--config", required=True, help="JSON config file")
    ap.add_argument("--output", required=True, help="output xlsx path")
    args = ap.parse_args()
    with open(args.config, encoding="utf-8") as f:
        cfg = json.load(f)
    for key in ("boq_title", "boq_items", "measure_items", "calc_rows", "notes"):
        if key not in cfg:
            sys.exit(f"Missing required config key: {key}")
    build(cfg, args.output)


if __name__ == "__main__":
    main()
