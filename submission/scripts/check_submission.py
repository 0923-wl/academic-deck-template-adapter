#!/usr/bin/env python3
"""Local compliance preflight for the submitted Skill package."""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
from pathlib import Path
from typing import Any, Dict, List

BINARY_SUFFIXES = {
    ".pdf", ".docx", ".doc", ".pptx", ".ppt", ".xlsx", ".xls", ".png", ".jpg",
    ".jpeg", ".gif", ".webp", ".zip", ".tar", ".gz", ".7z", ".pyc", ".so", ".dll",
}
SECRET_RE = re.compile(r"(api[_-]?key|secret|token|password|authorization|bearer)\s*[:=]\s*['\"][^'\"]{8,}", re.I)


def check(root: Path) -> Dict[str, Any]:
    issues: List[Dict[str, str]] = []
    files = [p for p in root.rglob("*") if p.is_file() and ".git" not in p.parts]
    text_files = []
    total = 0
    for p in files:
        rel = p.relative_to(root).as_posix()
        if p.suffix.lower() in BINARY_SUFFIXES:
            issues.append({"severity": "fail", "path": rel, "message": "binary file in submission"})
            continue
        if p.is_symlink():
            issues.append({"severity": "fail", "path": rel, "message": "symlink in submission"})
            continue
        size = p.stat().st_size
        total += size
        if size > 500 * 1024:
            issues.append({"severity": "fail", "path": rel, "message": "file over 500KB"})
        text_files.append(p)
        try:
            text = p.read_text(encoding="utf-8")
        except UnicodeDecodeError:
            issues.append({"severity": "fail", "path": rel, "message": "not valid UTF-8"})
            continue
        m = SECRET_RE.search(text)
        if m:
            issues.append({"severity": "fail", "path": rel, "message": "possible credential assignment"})
    if len(text_files) > 50:
        issues.append({"severity": "fail", "path": "", "message": "more than 50 text files"})
    if total > 2 * 1024 * 1024:
        issues.append({"severity": "fail", "path": "", "message": "total over 2MB"})
    skill = root / "SKILL.md"
    if not skill.exists():
        issues.append({"severity": "fail", "path": "SKILL.md", "message": "missing"})
    else:
        text = skill.read_text(encoding="utf-8")
        if not text.startswith("---"):
            issues.append({"severity": "fail", "path": "SKILL.md", "message": "missing YAML frontmatter"})
        else:
            head = text.split("---", 2)
            if len(head) < 3 or "name:" not in head[1] or "description:" not in head[1]:
                issues.append({"severity": "fail", "path": "SKILL.md", "message": "frontmatter needs name and description"})
    for name in ("SUBMISSION.md", "GITHUB_URL.txt"):
        if not (root / name).exists():
            issues.append({"severity": "warn", "path": name, "message": "missing"})
    gh = root / "GITHUB_URL.txt"
    if gh.exists():
        first = gh.read_text(encoding="utf-8").splitlines()[0].strip() if gh.read_text(encoding="utf-8").strip() else ""
        if not first.startswith("https://github.com/"):
            issues.append({"severity": "warn", "path": "GITHUB_URL.txt", "message": "first line is not a GitHub URL"})
    for py in root.rglob("*.py"):
        try:
            compile(py.read_text(encoding="utf-8"), str(py), "exec")
        except Exception as exc:
            issues.append({"severity": "fail", "path": py.relative_to(root).as_posix(), "message": "python syntax error: %s" % exc})
    return {
        "root": str(root), "text_files": len(text_files), "total_bytes": total,
        "fail": sum(1 for x in issues if x["severity"] == "fail"),
        "warn": sum(1 for x in issues if x["severity"] == "warn"),
        "issues": issues,
    }


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("root", nargs="?", default=".")
    args = ap.parse_args()
    report = check(Path(args.root).resolve())
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report["fail"] == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
