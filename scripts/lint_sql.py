#!/usr/bin/env python3
"""Comment-free and formatting linter for SQL deliverable scripts.

Checks:
  S01_NO_COMMENTS        Zero --, /* */, #, or COMMENT '...' outside string literals
  S02_UPPERCASE_KEYWORDS Core SQL keywords are uppercase
  S03_WHITESPACE         LF endings (no CRLF), no tabs, no trailing whitespace
"""

from __future__ import annotations

import argparse
import glob
import json
import os
import re
import sys

CORE_KEYWORDS = (
    "select", "from", "where", "insert", "into", "values", "update", "delete",
    "create", "table", "database", "view", "trigger", "procedure", "function",
    "primary", "foreign", "references", "constraint", "unique", "check", "default",
    "inner", "left", "right", "join", "group", "order", "having", "delimiter",
    "begin", "declare", "transaction", "commit", "rollback", "grant",
)


def strip_single_quoted_strings(line: str) -> str:
    return re.sub(r"'(?:''|\\'|[^'])*'", "''", line)


def lint_sql_file(path: str) -> dict:
    raw = open(path, "rb").read()
    errors: list[str] = []

    if b"\r\n" in raw:
        errors.append("S03_WHITESPACE: file contains CRLF line endings")

    text = raw.decode("utf-8")
    lines = text.splitlines()
    for idx, line in enumerate(lines, 1):
        if "\t" in line:
            errors.append(f"L{idx} S03_WHITESPACE: tab character found (use 4 spaces)")
        if line.rstrip(" ") != line:
            errors.append(f"L{idx} S03_WHITESPACE: trailing whitespace")

        cleaned = strip_single_quoted_strings(line)
        if "--" in cleaned or "/*" in cleaned or "*/" in cleaned or re.search(r"(^|\s)#", cleaned):
            errors.append(f"L{idx} S01_NO_COMMENTS: comment syntax found: {line.strip()[:60]}")
        if re.search(r"\bCOMMENT\s+''", cleaned, flags=re.IGNORECASE):
            errors.append(f"L{idx} S01_NO_COMMENTS: inline COMMENT clause found")

        for kw in CORE_KEYWORDS:
            if re.search(rf"\b{kw}\b", cleaned):
                errors.append(f"L{idx} S02_UPPERCASE_KEYWORDS: lowercase keyword '{kw}'")

    return {"file": path, "ok": len(errors) == 0, "lines": len(lines), "errors": errors[:30]}


def collect_sql_files(targets: list[str]) -> list[str]:
    files: list[str] = []
    for t in targets:
        if os.path.isdir(t):
            files.extend(sorted(glob.glob(os.path.join(t, "*.sql"))))
        elif os.path.isfile(t):
            files.append(t)
    return files


def main() -> int:
    ap = argparse.ArgumentParser(description="Lint SQL scripts for zero comments and clean formatting.")
    ap.add_argument("targets", nargs="+", help="SQL file(s) or directory")
    ap.add_argument("--json", action="store_true", help="Output JSON")
    args = ap.parse_args()

    files = collect_sql_files(args.targets)
    if not files:
        print("No .sql files found.", file=sys.stderr)
        return 2

    reports = [lint_sql_file(f) for f in files]
    ok = all(r["ok"] for r in reports)
    if args.json:
        print(json.dumps({"ok": ok, "files": reports}, ensure_ascii=False, indent=2))
    else:
        for r in reports:
            tag = "PASS" if r["ok"] else "FAIL"
            print(f"[{tag}] {r['file']} ({r['lines']} lines)")
            for e in r["errors"]:
                print(f"       - {e}")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
