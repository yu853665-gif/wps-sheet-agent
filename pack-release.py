# -*- coding: utf-8 -*-
"""
打发布/换机包。

默认打面向普通用户的精简交付包（排除 tests/、bench/ 与根目录开发测试脚本）；
传入 --full 时打包完整源码（不含 node_modules、backup、release、.git）。

用法：
  python pack-release.py          # 精简交付包 -> release/wps-sheet-agent-<日期>.zip
  python pack-release.py --full   # 完整开发包 -> release/wps-sheet-agent-<日期>-full.zip
"""
import argparse
import json
import os
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
NAME = "wps-sheet-agent"

BASE_EXCLUDE_DIRS = {"node_modules", ".pre-slim", "backup", ".git", "release", "__pycache__", "sessions", "checkpoints"}
DEV_EXCLUDE_DIRS = {"tests", "bench", "types", ".vscode", ".idea"}
DEV_ROOT_FILES = {"pack-release.py"}
DEV_REL_FILES = {
    "server/selftest.js", "server/verify.js", "server/fakewps.js",
    "scripts/lint.mjs", "scripts/typecheck.mjs"
}
EXCLUDE_GLOBS = ("*.pyc", ".DS_Store", "Thumbs.db")
EXCLUDE_PATHS = {"tests/runs/raw"}


def skip(rel: Path, full: bool) -> bool:
    parts = rel.parts
    ex_dirs = BASE_EXCLUDE_DIRS if full else (BASE_EXCLUDE_DIRS | DEV_EXCLUDE_DIRS)
    if any(p in ex_dirs for p in parts):
        return True
    if not full and len(parts) == 1 and parts[0] in DEV_ROOT_FILES:
        return True
    posix = "/".join(parts)
    if not full and posix in DEV_REL_FILES:
        return True
    if posix.startswith(tuple(EXCLUDE_PATHS)):
        return True
    if rel.name in EXCLUDE_GLOBS or rel.suffix in (".pyc", ".log"):
        return True
    return False


def main():
    parser = argparse.ArgumentParser(description="Pack WPS Sheet Agent release archive")
    parser.add_argument("--full", action="store_true", help="Include dev tests and benchmarks")
    args = parser.parse_args()

    pkg = json.loads((ROOT / "package.json").read_text(encoding="utf-8"))
    version = pkg.get("version", "0.0.0")
    out_dir = ROOT / "release"
    out_dir.mkdir(exist_ok=True)
    suffix = "-full" if args.full else ""
    out = out_dir / f"{NAME}-v{version}{suffix}.zip"

    files = []
    ex_dirs = BASE_EXCLUDE_DIRS if args.full else (BASE_EXCLUDE_DIRS | DEV_EXCLUDE_DIRS)
    for dirpath, dirnames, filenames in os.walk(ROOT):
        dirnames[:] = [d for d in dirnames if d not in ex_dirs]
        for fn in filenames:
            p = Path(dirpath) / fn
            rel = p.relative_to(ROOT)
            if skip(rel, args.full):
                continue
            files.append((p, rel))

    files.sort(key=lambda x: str(x[1]))

    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for p, rel in files:
            z.write(p, f"{NAME}/{rel.as_posix()}")

    total = sum(p.stat().st_size for p, _ in files)
    print(f"打包完成：{out}")
    print(f"  {len(files)} 个文件，原始 {total / 1024 / 1024:.1f} MB → 压缩后 {out.stat().st_size / 1024 / 1024:.1f} MB")

    # 目录分布，方便核对有没有漏
    from collections import Counter
    c = Counter(rel.parts[0] if len(rel.parts) > 1 else "(根目录)" for _, rel in files)
    for k, v in c.most_common():
        print(f"    {k:18} {v:4} 个")


if __name__ == "__main__":
    main()
