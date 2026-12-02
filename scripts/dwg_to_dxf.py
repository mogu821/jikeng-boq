#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Convert DWG to DXF with ODA File Converter, clearing proxy env vars.

ODA File Converter silently exits (no output file, no error) when http_proxy/
https_proxy are set. This wrapper removes all proxy variables from the child
process environment before invoking the converter.

Usage:
    python dwg_to_dxf.py <input.dwg|directory> <output_directory> [--version ACAD2018]
                         [--exe "C:\\Program Files\\ODA\\ODAFileConverter 27.1.0\\ODAFileConverter.exe"]
"""
import argparse
import glob
import os
import shutil
import subprocess
import sys
from pathlib import Path


PROXY_KEYS = ("http_proxy", "https_proxy", "all_proxy", "no_proxy",
              "HTTP_PROXY", "HTTPS_PROXY", "ALL_PROXY", "NO_PROXY")


def find_converter(explicit=None):
    if explicit:
        p = Path(explicit)
        if not p.exists():
            raise FileNotFoundError(f"ODA converter not found: {p}")
        return str(p)
    candidates = []
    if os.name == "nt":
        candidates = glob.glob(r"C:\Program Files\ODA\ODAFileConverter*\ODAFileConverter.exe")
        candidates += glob.glob(r"C:\Program Files (x86)\ODA\ODAFileConverter*\ODAFileConverter.exe")
    found = shutil.which("ODAFileConverter") or shutil.which("dwg2dxf")
    if found:
        candidates.append(found)
    if not candidates:
        raise FileNotFoundError(
            "ODA File Converter not found. Install it or pass --exe <path>. "
            "Alternatively use an existing DXF directly."
        )
    return candidates[0]


def clean_env():
    env = dict(os.environ)
    for key in PROXY_KEYS:
        env.pop(key, None)
    return env


def convert(src, dst, version="ACAD2018", exe=None, filename_filter="*.dwg"):
    src = Path(src).resolve()
    dst = Path(dst).resolve()
    dst.mkdir(parents=True, exist_ok=True)
    converter = find_converter(exe)

    # ODA's CLI requires an input directory + filename filter, not a single file path.
    if src.is_file():
        input_dir = str(src.parent)
        name = src.name
        staged = False
        # Non-ASCII paths can trip up the converter; stage to a temp ASCII path if needed.
        if not src.parent.as_posix().isascii() or not name.isascii():
            import tempfile
            tmp = Path(tempfile.mkdtemp(prefix="dwg2dxf_"))
            staged_copy = tmp / "input.dwg"
            shutil.copy2(src, staged_copy)
            input_dir = str(tmp)
            name = "input.dwg"
            staged = True
    else:
        input_dir = str(src)
        name = filename_filter
        staged = False

    # ODA CLI tokens: <input_dir> <output_dir> <version> <format> <audit> <recursive> <filter>
    # Do NOT add an extra "1" before the filter: ODA then treats "1" as the filter,
    # matches no DWG and exits silently with code 0 and no output.
    cmd = [converter, input_dir, str(dst), version, "DXF", "0", "1", name]
    print("Running:", " ".join(cmd))
    result = subprocess.run(cmd, capture_output=True, text=True, timeout=300, env=clean_env())
    print("Exit code:", result.returncode)
    if result.stdout.strip():
        print("stdout:", result.stdout.strip()[:800])
    if result.stderr.strip():
        print("stderr:", result.stderr.strip()[:800])

    outputs = sorted(dst.glob("*.dxf"))
    if not outputs:
        raise RuntimeError(
            "No DXF produced. Check: (1) proxy vars cleared, (2) ODA version, "
            "(3) input path/filter, (4) DWG not corrupt."
        )
    for f in outputs:
        print(f"  {f}  ({f.stat().st_size:,} bytes)")
    return outputs


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("input", help="DWG file or directory containing DWGs")
    ap.add_argument("output", help="output directory for DXF files")
    ap.add_argument("--version", default="ACAD2018",
                    help="ODA output version, default ACAD2018")
    ap.add_argument("--exe", help="explicit path to ODAFileConverter.exe")
    ap.add_argument("--filter", default="*.dwg", help="filename filter for directory input")
    args = ap.parse_args()
    try:
        convert(args.input, args.output, args.version, args.exe, args.filter)
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
