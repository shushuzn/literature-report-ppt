#!/usr/bin/env python
"""按内容配置生成汇报 PPT。

用法：
    python tools/build.py projects/<项目>/content.yaml
    python tools/build.py projects/<项目>/content.yaml -o 输出.pptx
    python tools/build.py projects/<项目>/content.yaml --pages    # 只看页面清单
"""
import argparse
import os
import sys

import yaml

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from pptkit import build_deck, resolve_pages, Style   # noqa: E402
from pptkit import figures as figcheck                # noqa: E402

from _console import setup_console  # noqa: E402

setup_console()


def main():
    ap = argparse.ArgumentParser(description="按内容配置生成汇报 PPT")
    ap.add_argument("config", help="content.yaml 路径")
    ap.add_argument("-o", "--out", help="覆盖输出路径")
    ap.add_argument("--pages", action="store_true", help="只打印页面清单，不生成")
    args = ap.parse_args()

    cfg_path = os.path.abspath(args.config)
    with open(cfg_path, encoding="utf-8") as f:
        cfg = yaml.safe_load(f)

    base = os.path.join(ROOT, cfg.get("base_dir", "."))
    out = os.path.join(ROOT, args.out or cfg["out"])
    pages = resolve_pages(cfg)

    if args.pages:
        print(f"{os.path.basename(cfg_path)}：{len(pages)} 页")
        for i, p in enumerate(pages, 1):
            print(f"  P{i:<2} {p.get('type', '?'):<16} "
                  f"{p.get('title') or p.get('title_cn') or ''}")
        return 0

    # 配图溯源：占位素材、无出处、来源不是原文，一律不给生成。
    # 放在 build_deck 之前——版面能修，用错图是原则问题。
    errors, warns, infos = figcheck.check(cfg, base, pages)
    ref_errors = figcheck.check_refs(cfg, base, pages)
    if errors or ref_errors:
        print("配图未通过，未生成：")
        for page_no, rel, msg in errors:
            print(f"    P{page_no:<2} {rel}  {msg}")
        for page_no, snippet, msg in ref_errors:
            print(f"    P{page_no:<2} 文字「{snippet}」  {msg}")
        if errors:
            print("\n规则：幻灯片里的图必须从原文抽出，并在 figs/sources.yaml 登记图号与页码；"
                  "占位素材只能出现在 demo: true 的示例项目里。")
        if ref_errors:
            print("\n规则：文字里点到的图号必须真摆在这一页；引用别的页写明「第 N 页图 X」"
                  "或「前页图 X」。")
        return 2
    demo_ph = [i for i in infos if "占位" in i[2]]
    if demo_ph:
        print(f"注意：本稿使用 {len(demo_ph)} 张占位素材（demo 示例），不得交付。")

    deck = build_deck(cfg, base)
    deck.save(out)

    print(f"已生成 {out}")
    print(f"页数 {deck.page_count}")
    print("页面顺序：" + " / ".join(
        f"P{i}{p.get('type', '?')}" for i, p in enumerate(pages, 1)))
    st = deck.style
    # deck.audit 只在字号低于「该页下限」时才记，页级覆盖已在内。
    bad = deck.audit
    print(f"画布 {st.slide_w:g}×{st.slide_h:g}in，"
          f"正文 {st.body_pt:g}pt，标题 {st.title_pt:g}pt")
    per = {i: p.get("body_pt") for i, p in enumerate(pages, 1) if p.get("body_pt")}
    if per:
        print("单页字号  " + "  ".join(f"P{k}:{v:g}pt" for k, v in per.items()))
    if deck.auto_pt_log:
        print("自适应字号  " + "  ".join(
            f"P{pg}:{pt:g}pt（区间 {lo:g}–{hi:g}）"
            for pg, pt, lo, hi in deck.auto_pt_log))
    print(f"低于该页字号下限：{len(bad) if bad else '无'}")
    for pg, pt, txt in bad[:8]:
        print(f"    P{pg} {pt:g}pt {txt!r}")

    if deck.warnings:
        print()
        print("版面告警：")
        for w in deck.warnings:
            print("   ", w)

    # 清晰度：按实际摆放尺寸折算 ppi，低清图在投影上会糊成一片
    blur = [f for f in figcheck.ppi_findings(deck.images) if f["warn"] or f["error"]]
    if blur:
        print()
        print("配图清晰度：")
        for f in blur:
            lvl = "不够" if f["error"] else "偏低"
            print(f"    P{f['page']} {os.path.basename(f['path'])} "
                  f"按当前尺寸只有 {f['ppi']:.0f} ppi（{lvl}，建议 ≥ {figcheck.PPI_WARN:.0f}）")

    return 1 if (bad or deck.warnings) else 0


if __name__ == "__main__":
    sys.exit(main())
