#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Render DXF regions to PNG for visual dimension reading.

Usage:
    # Render full drawing
    python render_dxf.py drawing.dxf --output-dir ./png

    # Render named regions (coords in drawing units, usually mm)
    python render_dxf.py drawing.dxf --output-dir ./png \
        --region plan:85000,215000,260000,265000 \
        --region section:365000,520000,238000,263000
"""
import argparse
import os
import sys

try:
    import ezdxf
except ImportError:
    sys.exit("渲染 PNG 需要 ezdxf。先跑 python scripts/check_env.py 自检，再执行：\n"
             "  pip install ezdxf matplotlib -i https://pypi.tuna.tsinghua.edu.cn/simple\n"
             "（只出清单不需要渲染，本脚本可跳过）")
try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from ezdxf.addons.drawing import Frontend, RenderContext
    from ezdxf.addons.drawing.matplotlib import MatplotlibBackend
except ImportError:
    sys.exit("渲染 PNG 需要 matplotlib。先跑 python scripts/check_env.py 自检，再执行：\n"
             "  pip install matplotlib -i https://pypi.tuna.tsinghua.edu.cn/simple")


def render(doc, msp, name, bounds, output_dir, figsize=(18, 10), dpi=130, aspect="equal"):
    x0, x1, y0, y1 = bounds
    fig = plt.figure(figsize=figsize, dpi=dpi)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_facecolor("white")
    Frontend(RenderContext(doc), MatplotlibBackend(ax)).draw_layout(msp, finalize=True)
    ax.set_xlim(x0, x1)
    ax.set_ylim(y0, y1)
    ax.set_aspect(aspect)
    ax.axis("off")
    path = os.path.join(output_dir, f"{name}.png")
    fig.savefig(path, facecolor="white")
    plt.close(fig)
    print(f"  {path}  ({os.path.getsize(path):,} bytes)")


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("dxf")
    ap.add_argument("--output-dir", default="./rendered")
    ap.add_argument("--region", action="append", default=[],
                    help="name:x0,x1,y0,y1 (repeatable); omit to render whole drawing")
    ap.add_argument("--aspect", default="equal", choices=["equal", "auto"])
    args = ap.parse_args()

    doc = ezdxf.readfile(args.dxf)
    msp = doc.modelspace()
    os.makedirs(args.output_dir, exist_ok=True)

    if args.region:
        for spec in args.region:
            try:
                name, coords = spec.split(":", 1)
                bounds = tuple(float(v) for v in coords.split(","))
                if len(bounds) != 4:
                    raise ValueError
            except ValueError:
                sys.exit(f"Invalid region '{spec}'. Expected name:x0,x1,y0,y1")
            render(doc, msp, name, bounds, args.output_dir, aspect=args.aspect)
    else:
        # Auto bounds from entity extents
        from ezdxf import bbox
        ext = bbox.extents(msp)
        if ext.has_data:
            exmin, exmax = ext.extmin, ext.extmax
            padx = (exmax.x - exmin.x) * 0.02
            pady = (exmax.y - exmin.y) * 0.02
            bounds = (exmin.x - padx, exmax.x + padx, exmin.y - pady, exmax.y + pady)
        else:
            bounds = (0, 1000, 0, 1000)
        render(doc, msp, "full", bounds, args.output_dir, aspect=args.aspect)


if __name__ == "__main__":
    main()
