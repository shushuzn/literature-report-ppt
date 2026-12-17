#!/usr/bin/env python
"""检查一遍配图来源，逐张打印出处。

用法：
    python tools/figure_check.py projects/<项目>/content.yaml

退出码：0 通过（可有告警）／1 有告警／2 有错，必须修。

单独成一道的理由：build.py 也会拦，但拦下来只给一句「未登记来源」，
看不出**哪些图用了、哪张是去哪抽的、哪张还是占位**。讲之前对着这张
清单核一遍，比在成片里翻九页找图片强。
"""
import argparse
import os
import sys

import yaml

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from pptkit import figures as figcheck          # noqa: E402
from pptkit import resolve_pages                # noqa: E402

from _console import setup_console              # noqa: E402


def main():
    setup_console()
    ap = argparse.ArgumentParser(description="检查配图是否都来自论文原文")
    ap.add_argument("config", help="content.yaml 路径")
    args = ap.parse_args()

    with open(os.path.abspath(args.config), encoding="utf-8") as f:
        cfg = yaml.safe_load(f)
    base = os.path.join(ROOT, cfg.get("base_dir", "."))
    pages = resolve_pages(cfg)

    uses = figcheck.collect_images(pages)
    if not uses:
        print("本稿没有配图。")
        return 0

    manifest, mpath = figcheck.load_manifest(base)
    shown = os.path.relpath(mpath, ROOT).replace("\\", "/") if mpath.startswith(ROOT) else mpath
    print(f"配图 {len(uses)} 处，登记表 "
          f"{shown if os.path.exists(mpath) else '（缺，全部未登记）'}")
    if cfg.get("demo"):
        print("demo: true —— 允许占位素材，仅供看版式，不得交付")
    print()

    for page_no, field, rel in uses:
        entry = manifest.get(os.path.basename(rel), {})
        src = str(entry.get("source") or "?").strip()
        ref = str(entry.get("ref") or "—")
        size = figcheck.image_size(os.path.join(base, rel))
        px = f"{size[0]}×{size[1]}px" if size else "读不到尺寸"
        print(f"  P{page_no:<2} {field:<9} {rel:<34} {src:<11} {ref:<16} {px}")

    errors, warns, infos = figcheck.check(cfg, base, pages)
    ref_errors = figcheck.check_refs(cfg, base, pages)
    for page_no, rel, msg in infos:
        if page_no:
            print(f"  说明 P{page_no} {rel}：{msg}")

    if warns:
        print("\n告警：")
        for page_no, rel, msg in warns:
            print(f"  P{page_no:<2} {rel}  {msg}")
    if errors or ref_errors:
        if errors:
            print("\n错误：")
            for page_no, rel, msg in errors:
                print(f"  P{page_no:<2} {rel}  {msg}")
            print("\n每张图都要能从原文回到出处：在 figs/sources.yaml 写明 source/paper/ref，"
                  "图从 paper.pdf 抽，别从图库找。")
        if ref_errors:
            print("\n图号引用对不上：")
            for page_no, snippet, msg in ref_errors:
                print(f"  P{page_no:<2} …{snippet}…\n       {msg}")
            print("\n文字里点到的图号必须是本页真放出来的那张图；"
                  "要引用别的页，写明「第 N 页图 X」或「前页图 X」。")
        return 2
    if warns:
        return 1
    placeholders = [i for i in infos if "占位" in i[2]]
    if placeholders:
        print(f"\n{len(placeholders)} 处是占位素材（demo 示例），交付前必须换成原文图。")
        return 0
    print("\n全部图都指向原文。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
