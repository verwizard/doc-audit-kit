#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tools/sync_plugin.py
将唯一开发源（Git 仓库）的运行态插件文件单向镜像同步至 Antigravity 全局插件目录，
并强制执行逐文件 SHA-256 哈希比对与 ZERO_LEAKS 纯净度门禁。

用法：
  python tools/sync_plugin.py [--target <dir>] [--dry-run] [--clean]
"""

import argparse
import hashlib
import os
import re
import shutil
import sys

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")


REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_TARGET = os.path.join(os.path.expanduser("~"), ".gemini", "config", "plugins", "doc-audit-kit")

EXCLUDED_DIRS = {".git", "__pycache__", "scratch", "previews", ".pytest_cache", "node_modules"}
EXCLUDED_FILES = {".gitignore", ".DS_Store", "Thumbs.db"}
EXCLUDED_EXTS = {".pyc", ".pyo", ".tmp", ".log"}

# 通用隐私与本地路径守卫：防止本机绝对路径、完整身份证号或外部自定义敏感词渗入插件目录
# 可通过环境变量 DOC_AUDIT_FORBIDDEN_REGEX 附加自定义拦截正则（不落盘至源码）
DEFAULT_LEAK_PATTERNS = [
    r"[A-Za-z]:\\Users\\[^\\\s\"'`]+\\(?!\.gemini)",
    r"[A-Za-z]:\\Master\\",
    r"(?<!\d)[1-9]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx](?!\d)",
]
_extra_env = os.environ.get("DOC_AUDIT_FORBIDDEN_REGEX", "").strip()
if _extra_env:
    DEFAULT_LEAK_PATTERNS.append(_extra_env)
LEAK_RE = re.compile("|".join(DEFAULT_LEAK_PATTERNS))
TEXT_EXTS = {".md", ".json", ".py", ".mjs", ".js", ".txt", ".svg", ".yml", ".yaml"}


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def collect_repo_files(root):
    rel_files = []
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = sorted(d for d in dirnames if d not in EXCLUDED_DIRS)
        for fn in sorted(filenames):
            if fn in EXCLUDED_FILES:
                continue
            ext = os.path.splitext(fn)[1].lower()
            if ext in EXCLUDED_EXTS:
                continue
            full = os.path.join(dirpath, fn)
            rel = os.path.relpath(full, root)
            rel_files.append(rel)
    return rel_files


def check_zero_leaks(root, rel_files):
    leaks = []
    for rel in rel_files:
        ext = os.path.splitext(rel)[1].lower()
        if ext not in TEXT_EXTS:
            continue
        full = os.path.join(root, rel)
        # 排除本同步脚本自身中的正则定义行
        if rel.replace("\\", "/") in ("tools/sync_plugin.py", "tests/run_tests.py"):
            continue
        with open(full, "r", encoding="utf-8", errors="ignore") as f:
            for lno, line in enumerate(f, start=1):
                m = LEAK_RE.search(line)
                if m:
                    leaks.append(f"{rel}:{lno}: 命中敏感词 '{m.group(0)}'")
    return leaks


def main():
    parser = argparse.ArgumentParser(description="同步 doc-audit-kit 开发源至 Antigravity 全局插件目录")
    parser.add_argument("--target", default=DEFAULT_TARGET, help=f"目标全局插件目录（默认: {DEFAULT_TARGET}）")
    parser.add_argument("--dry-run", action="store_true", help="仅预演变更，不写入目标目录")
    parser.add_argument("--clean", action="store_true", help="删除目标目录中开发源已不存在的陈旧文件")
    args = parser.parse_args()

    src = os.path.abspath(REPO_ROOT)
    dst = os.path.abspath(args.target)

    if src.lower() == dst.lower():
        sys.stderr.write("错误：开发源目录与目标目录不能相同。\n")
        sys.exit(2)

    rel_files = collect_repo_files(src)
    leaks = check_zero_leaks(src, rel_files)
    if leaks:
        sys.stderr.write("ZERO_LEAKS 拦截失败，禁止同步：\n  - " + "\n  - ".join(leaks) + "\n")
        sys.exit(1)

    print(f"[ZERO_LEAKS] PASS ({len(rel_files)} files clean)")
    print(f"[SYNC] {src} -> {dst}")

    copied = 0
    unchanged = 0
    for rel in rel_files:
        s_path = os.path.join(src, rel)
        d_path = os.path.join(dst, rel)
        s_hash = sha256_file(s_path)
        if os.path.isfile(d_path) and sha256_file(d_path) == s_hash:
            unchanged += 1
            continue
        if args.dry_run:
            print(f"  [DRY-RUN COPY] {rel}")
            copied += 1
        else:
            os.makedirs(os.path.dirname(d_path), exist_ok=True)
            shutil.copy2(s_path, d_path)
            copied += 1
            print(f"  [COPIED] {rel}")

    removed = 0
    if args.clean and os.path.isdir(dst):
        expected = {r.replace("\\", "/").lower() for r in rel_files}
        for dirpath, dirnames, filenames in os.walk(dst, topdown=False):
            for fn in filenames:
                full = os.path.join(dirpath, fn)
                rel = os.path.relpath(full, dst).replace("\\", "/")
                if rel.lower() not in expected:
                    if args.dry_run:
                        print(f"  [DRY-RUN REMOVE] {rel}")
                    else:
                        os.remove(full)
                        print(f"  [REMOVED] {rel}")
                    removed += 1
            if not args.dry_run and dirpath != dst:
                try:
                    if not os.listdir(dirpath):
                        os.rmdir(dirpath)
                except OSError:
                    pass

    if not args.dry_run:
        mismatches = 0
        for rel in rel_files:
            if sha256_file(os.path.join(src, rel)) != sha256_file(os.path.join(dst, rel)):
                sys.stderr.write(f"SHA-256 校验不一致: {rel}\n")
                mismatches += 1
        if mismatches > 0:
            sys.exit(1)
        print(f"[VERIFY] SHA-256 parity PASS ({len(rel_files)}/{len(rel_files)} files identical)")

    print(f"[DONE] copied={copied} unchanged={unchanged} removed={removed}")


if __name__ == "__main__":
    main()
