#!/usr/bin/env python
"""从论文 PDF 里把图裁出来，顺手写进配图登记表。

用法：
    # 1) 先看这篇 PDF 有几页、每页有什么，定好裁哪一块
    python tools/extract_figures.py projects/<项目>/content.yaml --inspect

    # 2) 裁图：--page 页码，--box PDF 坐标（左上右下，单位 pt，原点在页面左上角）
    python tools/extract_figures.py projects/<项目>/content.yaml \\
        --page 4 --box 305,120,585,330 --ref "Fig. 3b" --name fig3b.png

    # 不知道坐标时，先整页导出来对着量
    python tools/extract_figures.py projects/<项目>/content.yaml --page 4 --whole

裁出来的图写进 `<base>/figs/<name>`，并在 `figs/sources.yaml` 登记
source: paper、paper、ref、page、sha256。之后 build.py 才认这张图。

300 dpi 是有意的：投影稿按 10in 宽摆放，300dpi 的裁片折下来约 200 ppi，
桌上看得清，投到幕布上不糊。
"""
import argparse
import os
import re
import sys

import yaml

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from _console import setup_console  # noqa: E402


def _show(path):
    """仓库内的路径按相对显示，仓库外的给绝对路径（别吐一串 ../../..）。"""
    ap = os.path.abspath(path)
    if ap.startswith(ROOT + os.sep):
        return os.path.relpath(ap, ROOT).replace("\\", "/")
    return ap


def _pdf_path(base):
    for name in ("paper.pdf", "main.pdf", "article.pdf"):
        p = os.path.join(base, "_src", name)
        if os.path.exists(p):
            return p
    src = os.path.join(base, "_src")
    if os.path.isdir(src):
        for fn in sorted(os.listdir(src)):
            if fn.lower().endswith(".pdf"):
                return os.path.join(src, fn)
    return None


def _paper_id(base, pdf):
    txt = os.path.join(base, "_src", "paper.txt")
    if os.path.exists(txt):
        with open(txt, encoding="utf-8", errors="ignore") as f:
            for line in f:
                line = line.strip()
                if line:
                    return line[:120]
    return os.path.basename(pdf)


def _parse_box(s):
    try:
        vals = [float(v) for v in re.split(r"[,\s]+", s.strip()) if v]
    except ValueError:
        raise SystemExit("--box 要四个数：左上右下，例如 305,120,585,330")
    if len(vals) != 4 or vals[2] <= vals[0] or vals[3] <= vals[1]:
        raise SystemExit("--box 要满足 x0<x1、y0<y1，例如 305,120,585,330")
    return vals


def _norm_name(name):
    if not re.search(r"\.(png|jpg|jpeg|webp|bmp)$", name, re.I):
        name += ".png"
    if os.path.basename(name) != name:
        raise SystemExit("--name 只写文件名，不要带路径（图统一放在 figs/）")
    return name


def _register(base, name, entry):
    path = os.path.join(base, "figs", "sources.yaml")
    data = {}
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            data = yaml.safe_load(f) or {}
    figs = data.setdefault("figures", {})
    figs[name] = entry
    data["figures"] = dict(sorted(figs.items()))
    with open(path, "w", encoding="utf-8") as f:
        f.write("# 配图登记表：每张进入幻灯片的图都要在这里写清出处。\n"
                "# source: paper（从原文裁出）/ placeholder（占位，仅 demo 可用）\n"
                "# ref: 原文图号；page: PDF 页码（从 1 起）；sha256: 内容指纹，防替换\n")
        yaml.safe_dump(data, f, allow_unicode=True, sort_keys=False, width=100)
    return path


def main():
    setup_console()
    ap = argparse.ArgumentParser(description="从论文 PDF 裁图并登记来源")
    ap.add_argument("config", help="content.yaml 路径（用它的 base_dir 找 _src/paper.pdf）")
    ap.add_argument("--page", type=int, help="页码，从 1 起")
    ap.add_argument("--box", help="裁切框：x0,y0,x1,y1（PDF pt，左上原点）")
    ap.add_argument("--whole", action="store_true", help="不裁，整页导出，用来量坐标")
    ap.add_argument("--ref", help="原文图号，如 \"Fig. 3b\"")
    ap.add_argument("--name", help="输出文件名，如 fig3b.png")
    ap.add_argument("--dpi", type=int, default=300, help="导出分辨率，默认 300")
    ap.add_argument("--inspect", action="store_true", help="只看 PDF 结构，不导出")
    ap.add_argument("--paper", help="论文标识（DOI 或标题），默认取 _src/paper.txt 首行")
    ap.add_argument("--force", action="store_true", help="覆盖已存在的同名图")
    args = ap.parse_args()

    with open(os.path.abspath(args.config), encoding="utf-8") as f:
        cfg = yaml.safe_load(f)
    base = os.path.join(ROOT, cfg.get("base_dir", "."))

    pdf = _pdf_path(base)
    if not pdf:
        raise SystemExit(f"{_show(base)}/_src/ 下没找到论文 PDF。"
                         f"先把原文放进 _src/paper.pdf。")

    try:
        import pymupdf as fitz          # PyMuPDF ≥ 1.24 的新名字
    except ImportError:
        try:
            import fitz
        except ImportError:
            raise SystemExit("需要 PyMuPDF：pip install pymupdf")

    doc = fitz.open(pdf)
    paper = args.paper or _paper_id(base, pdf)

    if args.inspect:
        print(f"{_show(pdf)}：{doc.page_count} 页，论文 {paper}")
        print("页码  尺寸(pt)      文字块  内嵌图")
        for i, page in enumerate(doc, 1):
            r = page.rect
            n_img = len(page.get_images(full=True))
            print(f"  {i:<3} {r.width:>5.0f}×{r.height:<5.0f}  "
                  f"{len(page.get_text('blocks')):>6}  {n_img:>6}")
        print("\n选好页码后加 --box x0,y0,x1,y1 裁图；量不准就先 --whole 整页导出对着看。")
        return 0

    if not args.page:
        raise SystemExit("要指定 --page（可先 --inspect 看结构）")
    if args.page < 1 or args.page > doc.page_count:
        raise SystemExit(f"--page {args.page} 超出范围（共 {doc.page_count} 页）")

    page = doc[args.page - 1]
    if args.whole:
        clip = page.rect
        # 整页渲染只用来量坐标，单独放 _pages/，免得和正式图混在一个目录里
        out_dir = os.path.join(base, "figs", "_pages")
        name = _norm_name(args.name or f"page{args.page}.png")
    else:
        out_dir = os.path.join(base, "figs")
        if not args.box:
            raise SystemExit("要裁图请给 --box，或加 --whole 整页导出")
        if not args.ref:
            raise SystemExit("裁图必须给 --ref（原文图号），否则登记表没有出处")
        if not args.name:
            raise SystemExit("裁图必须给 --name（如 fig3b.png）")
        x0, y0, x1, y1 = _parse_box(args.box)
        r = page.rect
        if x0 < 0 or y0 < 0 or x1 > r.width + 1 or y1 > r.height + 1:
            print(f"提示：box 超出页面范围（{r.width:.0f}×{r.height:.0f}），已按页边裁齐")
        clip = fitz.Rect(max(0, x0), max(0, y0), min(r.width, x1), min(r.height, y1))
        name = _norm_name(args.name)

    out = os.path.join(out_dir, name)
    os.makedirs(os.path.dirname(out), exist_ok=True)
    if os.path.exists(out) and not args.force:
        raise SystemExit(f"{_show(out)} 已存在，确认要换就加 --force")

    pix = page.get_pixmap(clip=clip, dpi=args.dpi)
    pix.save(out)
    print(f"已导出 {_show(out)}  {pix.width}×{pix.height}px  {args.dpi}dpi")

    if args.whole:
        print("整页导出只用来量坐标，不要直接放进幻灯片；量好 box 再裁一次。")
        return 0

    from pptkit.figures import sha256
    mpath = _register(base, name, {
        "source": "paper",
        "paper": paper,
        "ref": args.ref.strip(),
        "page": args.page,
        "sha256": sha256(out),
    })
    print(f"已登记到 {_show(mpath)}：{args.ref.strip()} · 第 {args.page} 页")
    print(f"在 content.yaml 里引用：figs/{name}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
