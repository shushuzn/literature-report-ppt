"""配图溯源：幻灯片里的每一张图都必须能回到论文原文。

为什么单开一道：排版能验收「图片不拉伸、不变形、不留死区」，但验收不了
「这张图是不是这篇论文的」。一张图库照片放进文献汇报，版式审计全部通过，
答辩时被问「这是原文哪张图」就答不上来。

规则只有一条：**进入幻灯片的图必须是从原文抽出的**，并在 `figs/sources.yaml`
登记它的出处（哪篇论文、第几页、哪个图号）。占位素材（图库照片、示意图、
旧版残留）在正式稿里一律禁止；只有声明 `demo: true` 的示例项目可以例外，
且例外只用于看版式，不得交付。

占位判定走三条路，任一条命中都算占位：

1. `figs/_placeholder/` 目录下的文件；
2. 文件名像占位素材（`sample_*`、`*placeholder*`、`cover_art`、`占位*`）；
3. 内容指纹与某张占位素材相同——换个文件名复制一份，也认得出。

第 3 条是关键：起个 `fig3b.png` 的名字瞒不过去，因为比的是字节。
"""
import hashlib
import os
import re

from PIL import Image

PAPER = "paper"
PLACEHOLDER = "placeholder"
SOURCE_ALIASES = {
    "paper": PAPER, "原文": PAPER, "论文": PAPER, "pdf": PAPER,
    "placeholder": PLACEHOLDER, "占位": PLACEHOLDER, "示意": PLACEHOLDER,
}

MANIFEST_NAME = "sources.yaml"
PLACEHOLDER_DIR = "_placeholder"
REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# 图号：Fig. 3b / Figure 3 / 图 3 / Scheme 2 / Extended Data Fig. 5。
# 原文首页截图是另一种合法来源（汇报要求里常直接要求「截图论文首页」），
# 登记时 ref 写「首页」或「原文首页」，仍然要登记 paper 与 sha256。
REF_RE = re.compile(
    r"^\s*(?:(fig(?:ure)?\.?|图|scheme|table|extended\s+data\s+fig\.?|附图)\s*"
    r"[0-9０-９]+|(?:原文)?首页(?:截图)?\s*$)", re.I)

# 文件名里的占位痕迹。只放不会出现在正式图号命名里的词——
# 论文图应当按 `fig3b.png` 这类图号命名，`sample_*` 一律视为占位。
NAME_HINTS = re.compile(
    r"(^|[_\-.])(sample|placeholder|dummy|stock|cover_art|hero|banner)([_\-.]|$)"
    r"|占位", re.I)

# 清晰度：按实际摆放尺寸折算每英寸像素。投影稿 150 dpi 起步，
# 100 dpi 以下在 1600×900 的放映分辨率下能看出锯齿。
PPI_WARN = 150.0
PPI_ERROR = 100.0


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def collect_images(pages):
    """(页号, 字段名, 相对路径)。覆盖 image / art / images[].path。"""
    out = []
    for i, page in enumerate(pages, 1):
        if page.get("image"):
            out.append((i, "image", str(page["image"])))
        if page.get("art"):
            out.append((i, "art", str(page["art"])))
        for item in page.get("images") or []:
            p = item.get("path") if isinstance(item, dict) else item
            if p:
                out.append((i, "images[]", str(p)))
    return out


def load_manifest(base):
    """读 figs/sources.yaml；没有就返回空登记表（等于全部未登记）。"""
    import yaml
    path = os.path.join(base, "figs", MANIFEST_NAME)
    if not os.path.exists(path):
        return {}, path
    with open(path, encoding="utf-8") as f:
        data = yaml.safe_load(f) or {}
    figs = data.get("figures") or {}
    if not isinstance(figs, dict):
        raise ValueError(f"{path}：figures 应为「文件名 → 出处」的映射")
    # 既接受 `fig3b.png`，也接受 `figs/fig3b.png`
    return {os.path.basename(str(k)): (v or {}) for k, v in figs.items()}, path


def placeholder_hashes(base):
    """占位素材的内容指纹，用于识别「改名后混进来」的图。

    同时扫项目自己的 `_placeholder/` 和仓库模板的 `_placeholder/`：模板那 4 张
    图库照片是最容易被复制出来改名的源头，只扫项目目录等于漏掉主要入口。
    """
    out = set()
    for root_dir in {os.path.abspath(base), REPO_ROOT}:
        for root, dirs, files in os.walk(root_dir):
            if ".git" in dirs:
                dirs.remove(".git")
            if PLACEHOLDER_DIR not in os.path.basename(root):
                continue
            for fn in files:
                if fn.lower().rsplit(".", 1)[-1] in ("png", "jpg", "jpeg", "webp", "bmp"):
                    try:
                        out.add(sha256(os.path.join(root, fn)))
                    except OSError:
                        pass
    return out


def image_size(path):
    try:
        with Image.open(path) as im:
            return im.size
    except Exception:
        return None


def check(cfg, base, pages=None):
    """检查一遍配图。返回 (errors, warns, infos)，每项是 (页号, 路径, 说明)。"""
    from .template import resolve_pages

    pages = pages if pages is not None else resolve_pages(cfg)
    demo = bool(cfg.get("demo"))
    manifest, manifest_path = load_manifest(base)
    ph_hashes = placeholder_hashes(base)
    rel_manifest = os.path.relpath(manifest_path, os.path.dirname(base) or ".")

    errors, warns, infos = [], [], []
    for page_no, field, rel in collect_images(pages):
        path = rel if os.path.isabs(rel) else os.path.join(base, rel)
        name = os.path.basename(rel)
        tag = f"P{page_no} {field}"

        if not os.path.exists(path):
            errors.append((page_no, rel, "文件不存在"))
            continue

        entry = manifest.get(name)
        if entry is None:
            errors.append((page_no, rel,
                           f"未登记来源：在 {rel_manifest} 补一条 {name} 的出处"
                           f"（哪篇论文、第几页、哪个图号）"))
            continue

        source = SOURCE_ALIASES.get(str(entry.get("source", "")).strip().lower())
        if source is None:
            errors.append((page_no, rel,
                           f"来源写成了 {entry.get('source')!r}，只能是 paper（原文）"
                           f"或 placeholder（占位）"))
            continue

        # 1) 占位判定：目录 / 文件名 / 内容指纹
        is_ph = PLACEHOLDER_DIR in rel.replace("\\", "/").split("/")
        if not is_ph and NAME_HINTS.search(name):
            is_ph = True
        digest = sha256(path)
        if not is_ph and ph_hashes and digest in ph_hashes:
            is_ph = True
            infos.append((page_no, rel, "内容与占位素材相同（疑似改名混入）"))

        if source == PLACEHOLDER or is_ph:
            if demo:
                infos.append((page_no, rel, "占位素材（仅示例，不得交付）"))
            else:
                errors.append((page_no, rel,
                               "占位素材，禁止直接使用：换成从原文抽出的图，"
                               "并登记图号"))
            continue

        # 2) 原文图必须写清出处
        ref = str(entry.get("ref") or "").strip()
        if not ref:
            errors.append((page_no, rel, "缺图号（ref），如 Fig. 3b"))
        elif not REF_RE.match(ref):
            errors.append((page_no, rel,
                           f"图号 {ref!r} 不像原文图号，写成 Fig. 3b / 图 3 / Scheme 2；"
                           f"原文首页截图写「首页」"))
        if not str(entry.get("paper") or "").strip():
            warns.append((page_no, rel, "未写论文标识（paper，建议写 DOI 或论文文件名）"))
        want = str(entry.get("sha256") or "").strip().lower()
        if want and want != digest:
            errors.append((page_no, rel, "文件内容与登记的 sha256 不符（图被替换过）"))

        size = image_size(path)
        if size:
            infos.append((page_no, rel, f"{ref} {size[0]}×{size[1]}px"))

    # 登记了但没用到：提示清理，不算错
    used = {os.path.basename(p) for _, _, p in collect_images(pages)}
    for name in manifest:
        if name not in used:
            infos.append((0, name, "登记了但本稿未使用"))

    return errors, warns, infos


def ppi_findings(uses):
    """按实际摆放尺寸算清晰度。uses 来自 Deck.images：{path,w,h,page}。"""
    out = []
    seen = set()
    for u in uses:
        key = (u["path"], round(u["w"], 2), round(u["h"], 2))
        if key in seen:
            continue
        seen.add(key)
        size = image_size(u["path"])
        if not size or u["w"] <= 0 or u["h"] <= 0:
            continue
        ppi = min(size[0] / u["w"], size[1] / u["h"])
        out.append({
            "page": u.get("page"),
            "path": u["path"],
            "ppi": ppi,
            "error": ppi < PPI_ERROR,
            "warn": PPI_ERROR <= ppi < PPI_WARN,
        })
    return out


# ---------------------------------------------------------------------------
# 图号引用一致：幻灯片文字里点到的图号，必须是这一页真的摆出来的那张图
# ---------------------------------------------------------------------------
# 版式与溯源只管「图填得对不对」，管不了「字里写的图号有没有那张图」。
# 最常见的事故是文案写「演示堵住泄漏的有机溶剂（Fig. 3d）」，可那一页只有
# Fig. 3c——听众抬头找不到 3d。规则：文字里出现「图 N」或「Fig. N」时，
# 本页必须有对应的图；要提前后页的图，写明「前页图 4e」或「第 3 页图 1」。

_MENTION_CN = re.compile(r"图\s*([0-9０-９]+)\s*([A-Za-z](?:\s*[,，、\-–~]\s*[A-Za-z])*)?")
_MENTION_EN = re.compile(r"fig(?:ure)?\.?\s*([0-9０-９]+)\s*([a-z](?:\s*[,，、\-–~]\s*[a-z])*)?", re.I)
_QUAL_PAGE = re.compile(r"第\s*([0-9０-９]+)\s*页\s*$")
_QUAL_PREV = re.compile(r"(?:上一?|前一?|上|前)\s*(?:页|张)\s*$")
_QUAL_NEXT = re.compile(r"(?:下一?|后一?|下|后)\s*(?:页|张)\s*$")
_SPAN_SPLIT = re.compile(r"\s*[,，、\-–~]\s*")
_SKIP_KEYS = ("notes", "image", "art", "path", "type")


def _to_int(s):
    return int(s.translate(str.maketrans("０１２３４５６７８９", "0123456789")))


def parse_ref(ref):
    """把 'Fig. 3e,f' / '图 4' / 'Fig. 1' 解析成 (图号, 子图字母集合|None)。"""
    ref = str(ref or "").strip()
    m = _MENTION_CN.match(ref) or _MENTION_EN.match(ref)
    if not m:
        return None
    num = _to_int(m.group(1))
    raw = (m.group(2) or "").strip()
    letters = frozenset(x.lower() for x in _SPAN_SPLIT.split(raw) if x) if raw else None
    return num, letters


def _page_strings(node, out):
    """收集一页里会显示给听众的文字，跳过备注与图片路径。"""
    if isinstance(node, str):
        out.append(node)
    elif isinstance(node, dict):
        for k, v in node.items():
            if k in _SKIP_KEYS:
                continue
            _page_strings(v, out)
    elif isinstance(node, list):
        for v in node:
            _page_strings(v, out)


def _mention_of(text, base_no):
    out = []
    for rx in (_MENTION_CN, _MENTION_EN):
        for m in rx.finditer(text):
            prefix = text[max(0, m.start() - 14):m.start()]
            target = base_no
            q = _QUAL_PAGE.search(prefix)
            if q:
                target = _to_int(q.group(1))
            elif _QUAL_PREV.search(prefix):
                target = base_no - 1
            elif _QUAL_NEXT.search(prefix):
                target = base_no + 1
            num = _to_int(m.group(1))
            raw = (m.group(2) or "").strip()
            letters = frozenset(x.lower() for x in _SPAN_SPLIT.split(raw) if x) if raw else None
            out.append((target, num, letters, m.group(0).strip(), m.start(), m.end()))
    return out


def check_refs(cfg, base=None, pages=None):
    """文字里点到的图号，必须对得上本页（或指明页）实际摆放的图。

    返回 [(页号, 片段, 说明)]，空列表为通过。
    """
    from .template import resolve_pages

    pages = pages if pages is not None else resolve_pages(cfg)
    manifest, _ = load_manifest(base) if base else ({}, "")

    placed = {}
    for page_no, _field, rel in collect_images(pages):
        ent = manifest.get(os.path.basename(str(rel)), {})
        parsed = parse_ref(ent.get("ref"))
        if parsed:
            placed.setdefault(page_no, []).append(parsed)

    errors = []
    for page_no, page in enumerate(pages, 1):
        texts = []
        _page_strings(page, texts)
        for t in texts:
            for target, num, letters, raw, st, en in _mention_of(t, page_no):
                here = placed.get(target, [])
                ok = False
                for pnum, pletters in here:
                    if pnum != num:
                        continue
                    if letters is None or pletters is None or letters <= pletters:
                        ok = True
                        break
                if ok:
                    continue
                if here:
                    have = "、".join(
                        f"Fig. {n}" + ("" if ls is None else "".join(sorted(ls)))
                        for n, ls in here)
                    hint = f"该页放的是 {have}"
                else:
                    hint = "该页没有配图"
                snippet = t[max(0, st - 8):min(len(t), en + 8)].replace("\n", " ")
                errors.append((page_no, snippet,
                               f"文字提到「{raw}」，但第 {target} 页没有这张图（{hint}）"))
    return errors
