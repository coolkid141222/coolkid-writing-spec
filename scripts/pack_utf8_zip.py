#!/usr/bin/env python3
"""Cross-platform UTF-8 (bit 11 / 0x0800) submission ZIP packager.

Prevents macOS BSD zip Chinese filename mojibake in Windows / QQ / mobile apps,
and excludes noisy artifacts (.DS_Store, __pycache__, .md by default).
"""

from __future__ import annotations

import argparse
import os
import shutil
import sys
import tempfile
import zipfile


def should_skip(path: str, exclude_exts: set[str]) -> bool:
    base = os.path.basename(path)
    if base in (".DS_Store", "Thumbs.db") or base.startswith("._"):
        return True
    if "__pycache__" in path.split(os.sep):
        return True
    _, ext = os.path.splitext(base)
    return ext.lower() in exclude_exts


def pack_zip(out_zip: str, inputs: list[str], exclude_exts: set[str]) -> list[str]:
    added: list[str] = []
    with zipfile.ZipFile(out_zip, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for item in inputs:
            item = os.path.abspath(item)
            if os.path.isfile(item):
                if should_skip(item, exclude_exts):
                    continue
                arcname = os.path.basename(item)
                zf.write(item, arcname=arcname)
                added.append(arcname)
            elif os.path.isdir(item):
                parent = os.path.dirname(item)
                for root, dirs, files in os.walk(item):
                    dirs[:] = sorted(d for d in dirs if d != "__pycache__" and not d.startswith("."))
                    for f in sorted(files):
                        full = os.path.join(root, f)
                        if should_skip(full, exclude_exts):
                            continue
                        arcname = os.path.relpath(full, parent).replace(os.sep, "/")
                        zf.write(full, arcname=arcname)
                        added.append(arcname)
    return added


def verify_zip(zip_path: str, exclude_exts: set[str]) -> tuple[bool, list[str]]:
    errs: list[str] = []
    with zipfile.ZipFile(zip_path, "r") as zf:
        for info in zf.infolist():
            if info.filename.endswith("/"):
                errs.append(f"Directory entry found: {info.filename}")
            _, ext = os.path.splitext(info.filename)
            if ext.lower() in exclude_exts:
                errs.append(f"Excluded extension present: {info.filename}")
            if any(ord(ch) > 127 for ch in info.filename) and (info.flag_bits & 0x800) == 0:
                errs.append(f"Missing UTF-8 bit 11 (0x0800): {info.filename}")
        tmp = tempfile.mkdtemp(prefix="zip_verify_")
        try:
            zf.extractall(tmp)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    return len(errs) == 0, errs


def main() -> int:
    ap = argparse.ArgumentParser(description="Create a clean, UTF-8-safe submission .zip.")
    ap.add_argument("output_zip", help="Output .zip path")
    ap.add_argument("inputs", nargs="+", help="Files or directories to include")
    ap.add_argument("--exclude-ext", default=".md,.pyc,.tmp,.log", help="Comma-separated extensions to exclude")
    ap.add_argument("--verify", action="store_true", help="Verify UTF-8 flags and test-extract")
    args = ap.parse_args()

    exclude_exts = {e.strip().lower() for e in args.exclude_ext.split(",") if e.strip()}
    added = pack_zip(args.output_zip, args.inputs, exclude_exts)
    size_mb = os.path.getsize(args.output_zip) / (1024 * 1024)
    print(f"Packed {len(added)} files into {args.output_zip} ({size_mb:.2f} MB)")

    if args.verify:
        ok, errs = verify_zip(args.output_zip, exclude_exts)
        if not ok:
            for e in errs:
                print(f"  [FAIL] {e}", file=sys.stderr)
            return 1
        print("  [PASS] UTF-8 bit 11 (0x0800), exclusion rules, and test-extract verified.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
