#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Environment self-check: what this skill needs, what is missing, what is optional.

Run this first. It tells you in one screen whether the skill can produce a BOQ
on this machine, and the exact command to fix anything that is missing.

Usage:
    python scripts/check_env.py
"""
import glob
import importlib
import os
import platform
import sys

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

MIRROR = "https://pypi.tuna.tsinghua.edu.cn/simple"

REQUIRED = [
    ("openpyxl", "openpyxl", "生成 XLSX 清单"),
]
OPTIONAL = [
    ("ezdxf", "ezdxf", "解析 DXF；缺失时自动改用内置 dxf_lite，清单结果不变"),
    ("matplotlib", "matplotlib", "渲染 DXF 为 PNG 看图读尺寸；不渲染就不用装"),
    ("docx", "python-docx", "解析施工方案 DOCX；缺失时用 extract_docx.py 零依赖替代"),
]


def module_version(name):
    try:
        mod = importlib.import_module(name)
    except Exception:
        return None
    return getattr(mod, "__version__", "已安装")


def find_oda():
    patterns = [
        r"C:\Program Files\ODA\*\ODAFileConverter.exe",
        r"C:\Program Files (x86)\ODA\*\ODAFileConverter.exe",
        os.path.expanduser("~/ODA/*/ODAFileConverter.exe"),
        "/Applications/ODAFileConverter*.app/Contents/MacOS/ODAFileConverter",
        "/usr/bin/ODAFileConverter",
        "/opt/oda/*/ODAFileConverter",
    ]
    for pattern in patterns:
        hits = glob.glob(pattern)
        if hits:
            return sorted(hits)[-1]
    return None


def pad(text, width):
    # 中文按两个字符宽度对齐
    width_actual = sum(2 if ord(ch) > 127 else 1 for ch in text)
    return text + " " * max(0, width - width_actual)


def main():
    print("环境自检")
    print("-" * 62)
    print(pad("Python", 16) + pad(platform.python_version(), 14) + "OK")

    missing_required = []
    missing_optional = []
    hints = []

    for mod, package, note in REQUIRED:
        ver = module_version(mod)
        if ver:
            print(pad(mod, 16) + pad(str(ver), 14) + "必需 · " + note)
        else:
            print(pad(mod, 16) + pad("缺失", 14) + "必需 · " + note)
            missing_required.append(package)

    for mod, package, note in OPTIONAL:
        ver = module_version(mod)
        if ver:
            print(pad(mod, 16) + pad(str(ver), 14) + "可选 · " + note)
        else:
            print(pad(mod, 16) + pad("缺失", 14) + "可选 · " + note)
            missing_optional.append(package)

    oda = find_oda()
    if oda:
        print(pad("ODA Converter", 16) + pad("已安装", 14) + "仅 DWG→DXF 时需要")
        print(" " * 16 + oda)
    else:
        print(pad("ODA Converter", 16) + pad("未找到", 14) + "仅 DWG→DXF 时需要")
        hints.append("要转 DWG，先装 ODA File Converter（免费，需注册）："
                     "https://www.opendesign.com/guestfiles/oda_file_converter")

    print("-" * 62)
    if missing_required:
        print("结论：暂时出不了清单，缺以下必需库：", ", ".join(missing_required))
        hints.insert(0, "pip install %s -i %s" % (" ".join(missing_required), MIRROR))
    else:
        print("结论：可以直接出清单。")

    if missing_optional:
        need = [p for p in missing_optional if p in ("ezdxf", "matplotlib")]
        if need:
            hints.append("如需渲染图纸 PNG：pip install %s -i %s" % (" ".join(need), MIRROR))
        print("可选库缺失：%s —— 不影响清单生成。" % ", ".join(missing_optional))

    if hints:
        print("\n建议命令：")
        for h in hints:
            print("  " + h)

    return 1 if missing_required else 0


if __name__ == "__main__":
    sys.exit(main())
