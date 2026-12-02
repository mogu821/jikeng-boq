#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""DWG -> DXF：自动探测本机可用的转换引擎，按可靠性依次尝试。

探测顺序：
  1. ODA File Converter（安装版，最可靠）
  2. LibreDWG 的 dwg2dxf（开源，可放在技能 bin/ 目录里随身带）
  3. AutoCAD 的 accoreconsole（只要装了 CAD 就能用）
  4. 技能目录 bin/ 下自带的 ODAFileConverter.exe

用法：
  python dwg_to_dxf.py <input.dwg|目录> <输出目录>
  python dwg_to_dxf.py --list-engines      # 只探测，不转换
"""
import argparse
import glob
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

PROXY_KEYS = ("http_proxy", "https_proxy", "all_proxy", "no_proxy",
              "HTTP_PROXY", "HTTPS_PROXY", "ALL_PROXY", "NO_PROXY")
BIN_DIR = Path(__file__).resolve().parent.parent / "bin"


def clean_env():
    env = dict(os.environ)
    for key in PROXY_KEYS:
        env.pop(key, None)
    return env


def _exists(paths):
    return [p for p in paths if p and Path(p).is_file()]


def find_engines():
    """返回 [(kind, path), ...]，按优先级排序。"""
    engines = []

    # 1. ODA 安装版
    oda = []
    if os.name == "nt":
        oda += glob.glob(r"C:\Program Files\ODA\ODAFileConverter*\ODAFileConverter.exe")
        oda += glob.glob(r"C:\Program Files (x86)\ODA\ODAFileConverter*\ODAFileConverter.exe")
    which_oda = shutil.which("ODAFileConverter")
    if which_oda:
        oda.append(which_oda)
    for p in _exists(oda):
        engines.append(("oda", p))

    # 2. LibreDWG dwg2dxf（PATH 或技能自带 bin/）
    dwg2dxf = []
    w = shutil.which("dwg2dxf")
    if w:
        dwg2dxf.append(w)
    dwg2dxf += glob.glob(str(BIN_DIR / "dwg2dxf.exe"))
    dwg2dxf += glob.glob(str(BIN_DIR / "dwg2dxf"))
    dwg2dxf += glob.glob(str(BIN_DIR / "*" / "dwg2dxf.exe"))
    for p in _exists(dwg2dxf):
        engines.append(("dwg2dxf", p))

    # 3. AutoCAD accoreconsole
    acc = glob.glob(r"C:\Program Files\Autodesk\AutoCAD*\accoreconsole.exe")
    acc += glob.glob(r"C:\Program Files (x86)\Autodesk\AutoCAD*\accoreconsole.exe")
    for p in _exists(acc):
        engines.append(("accoreconsole", p))

    # 4. 技能 bin/ 里自带的 ODA
    for p in _exists(glob.glob(str(BIN_DIR / "ODAFileConverter.exe"))):
        if not any(p == e[1] for e in engines):
            engines.append(("oda", p))

    return engines


def _stage_input(src):
    """中文路径可能让转换器出错，先落到纯 ASCII 临时路径。"""
    if src.parent.as_posix().isascii() and src.name.isascii():
        return src.parent, src.name, None
    tmp = Path(tempfile.mkdtemp(prefix="dwg2dxf_"))
    staged = tmp / "input.dwg"
    shutil.copy2(src, staged)
    return tmp, "input.dwg", tmp


def _convert_oda(exe, src, dst):
    input_dir, name, _ = _stage_input(src)
    cmd = [exe, str(input_dir), str(dst), "ACAD2018", "DXF", "0", "1", name]
    print("  [oda] " + " ".join(cmd))
    r = subprocess.run(cmd, capture_output=True, text=True, errors="replace", timeout=300, env=clean_env())
    print("  [oda] exit=%s" % r.returncode)
    if r.stdout.strip():
        print("  [oda] out: " + r.stdout.strip()[:400])
    if r.stderr.strip():
        print("  [oda] err: " + r.stderr.strip()[:400])
    return sorted(dst.glob("*.dxf"))


def _convert_dwg2dxf(exe, src, dst):
    out = dst / (src.stem + ".dxf")
    cmd = [exe, "-y", "-o", str(out), str(src)]
    print("  [dwg2dxf] " + " ".join(cmd))
    r = subprocess.run(cmd, capture_output=True, text=True, errors="replace", timeout=300, env=clean_env())
    print("  [dwg2dxf] exit=%s" % r.returncode)
    if r.stderr.strip():
        print("  [dwg2dxf] err: " + r.stderr.strip()[:300])
    return [out] if out.exists() else []


def _convert_accoreconsole(exe, src, dst):
    out = dst / (src.stem + ".dxf")
    scr = dst / "_conv.scr"
    with open(scr, "w", encoding="gbk", errors="ignore") as fh:
        fh.write("_.SAVEAS\nDXF\n{}\n_.QUIT\n".format(out))
    cmd = [exe, "/i", str(src), "/s", str(scr)]
    print("  [accoreconsole] " + " ".join(cmd))
    r = subprocess.run(cmd, capture_output=True, text=True, errors="replace", timeout=300, env=clean_env())
    print("  [accoreconsole] exit=%s" % r.returncode)
    if r.stdout.strip():
        print("  [accoreconsole] out: " + r.stdout.strip()[:300])
    return [out] if out.exists() else []


RUNNERS = {"oda": _convert_oda, "dwg2dxf": _convert_dwg2dxf, "accoreconsole": _convert_accoreconsole}


def convert(src, dst):
    src = Path(src).resolve()
    dst = Path(dst).resolve()
    dst.mkdir(parents=True, exist_ok=True)

    engines = find_engines()
    if not engines:
        raise RuntimeError("NO_ENGINE")

    for kind, exe in engines:
        print("尝试引擎：%s -> %s" % (kind, exe))
        try:
            found = RUNNERS[kind](exe, src, dst)
        except Exception as exc:
            print("  失败：%s" % exc)
            continue
        if found:
            for f in found:
                print("  产出：%s (%s bytes)" % (f, f"{f.stat().st_size:,}"))
            return found
        print("  没有产出，换下一个引擎")

    raise RuntimeError("ALL_FAILED")


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input", nargs="?")
    ap.add_argument("output", nargs="?")
    ap.add_argument("--list-engines", action="store_true")
    args = ap.parse_args()

    if args.list_engines:
        engines = find_engines()
        if not engines:
            print("NONE")
            sys.exit(1)
        for kind, exe in engines:
            print("%s\t%s" % (kind, exe))
        sys.exit(0)

    if not args.input or not args.output:
        ap.error("需要 <input.dwg> <输出目录>，或用 --list-engines 只探测")

    try:
        convert(args.input, args.output)
    except RuntimeError as exc:
        if str(exc) == "NO_ENGINE":
            print("本机没有任何 DWG 转换引擎。按下面任一方式补上：")
            print("  1. 装 ODA File Converter（免费，opendesign.com/guestfiles/oda_file_converter）")
            print("  2. 把 dwg2dxf.exe 放进技能目录的 bin\\ 文件夹")
            print("  3. 用 CAD 打开图纸，另存为 DXF 再处理")
            sys.exit(2)
        print("所有引擎都试过了，仍然没转出 DXF。把上面的日志贴出来。")
        sys.exit(1)


if __name__ == "__main__":
    main()
