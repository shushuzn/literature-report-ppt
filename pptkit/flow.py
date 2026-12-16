"""文字流检查：每页的文本块各占多宽、换几行、末行剩几个字。

单独成模块，是因为同一套判断要服务两处，而两处必须说同一句话：

1. `tools/check_text.py` 孤行预检——生成前拦下会断出「孤行」的文案；
2. `pages.choose_body_pt` 字号自适应——往上试探字号时不能把好好的
   三行文字撑成「四行、末行两个字」。

此前两处各算各的：预检按配置里的 `body_pt` 算，排版却按自适应后的
字号排。字号一涨，预检报通过，成品里照样掉单字。宽度算错只是差一点，
字号取错则是整页判错，所以宽度与字号都必须同源。

可用宽度按版式规则推：栅格页取单元格内宽，左图右文页取右栏内宽
（由图片比例决定），满页文字取版心宽。换页数、换图都不必改这里。
"""
from .metrics import est_lines, last_line_ratio

# 末行占比低于此值视为孤行。0.18 对应「一行按 20 个字算，末行不足
# 四个字」——三个字以下在投影上看就是吊着的一个点。
ORPHAN_RATIO = 0.18


def _cells(page, n_col, st):
    """栅格单元格内宽（去掉左右内边距）"""
    cw = (st.slide_w - 2 * st.margin_x - st.grid_gap * (n_col - 1)) / n_col
    return cw - 2 * st.pad_x


def _right_col(base, page, st):
    """左图右文页的右栏内宽；无图返回 None"""
    if not page.get("image"):
        return None
    # 延迟导入：pages 反过来要用本模块判孤行，放在文件头会成环。
    from .pages import column_split
    _, _, rw = column_split(base, page["image"], style=st)
    return rw - 2 * st.pad_x


def page_texts(base, page, st):
    """产出 (标签, 文本, 可用宽度英寸)。

    只收会换行的正文块：标题、眉标、年代这些短标签不可能断出孤行，
    收进来只会让报告变长。
    """
    out = []

    def add(tag, text, width):
        if text is None:
            return
        if isinstance(text, list):
            for t in text:
                add(tag, t, width)
            return
        out.append((tag, str(text), width))

    t = page.get("type")
    if t == "cover":
        add("封面 主标题", page.get("title_cn"), st.slide_w * 0.88)
        add("封面 副标题", page.get("title_en"), st.slide_w * 0.88)
    elif t == "section":
        add("章节 导语", page.get("lead"), st.slide_w * 0.88)
    elif t == "compare":
        # 与 pages.compare 的版式常量保持一致：两条栏、中缝 0.72in、栏内边距 0.26in。
        cw = (st.slide_w - 2 * st.margin_x - 0.72) / 2
        w = cw - 2 * 0.26
        for side in ("left", "right"):
            col = page.get(side)
            if not isinstance(col, dict):
                continue
            label = col.get("label") or ""
            add(f"对照栏「{label}」标签", col.get("tag"), w)
            add(f"对照栏「{label}」栏目名", label, w)
            for p in col.get("points") or []:
                if isinstance(p, str):
                    add("对照要点", "· " + p, w)
                else:
                    text = ("· " + (p.get("name") + "　" if p.get("name") else "")
                            + (p.get("desc") or p.get("body") or ""))
                    add("对照要点", text, w)
    elif t == "fields_image":
        w = _right_col(base, page, st) or st.inner_w
        for f in page.get("fields") or []:
            add(f"字段 {f['label']}", f.get("value"), w)
    elif t == "image_cards":
        w = _right_col(base, page, st) or st.inner_w
        for it in page.get("cards") or page.get("items") or []:
            if isinstance(it, str):
                add("卡片", it, w)
            else:
                add(f"卡片 {(it.get('name') or '')[:10]}",
                    it.get("desc") or it.get("body"), w)
    elif t == "image_grid_cards":
        w = _cells(page, int(page.get("n_col", 2)), st)
        for it in page.get("items") or []:
            name = it.get("name") or ""
            if it.get("data"):
                add(f"{name} 数据", f"{name}　{it['data']}", w)
            if it.get("cause"):
                add(f"{name} 成因", "成因：" + it["cause"], w)
            if it.get("body"):
                add(f"{name} 正文", it["body"], w)
    elif t in ("cards_grid", "cards"):
        w = _cells(page, int(page.get("columns", page.get("n_col", 1))), st)
        for it in page.get("cards") or page.get("items") or []:
            if isinstance(it, str):
                add("卡片", it, w)
            else:
                add(f"卡片 {(it.get('name') or '')[:10]}",
                    it.get("desc") or it.get("body"), w)
    elif t == "bullets":
        # 与 pages.bullets 同源：名称列（悬挂缩进）宽度由 bullets_hang 给出，
        # 续行可用宽度是 inner_w - hang，而不是拍脑袋减 0.3。
        from .pages import bullets_hang
        inner = st.inner_w
        prefix = page.get("marker", "· ")
        hang = bullets_hang(page.get("items") or [], prefix, st, inner, page)
        w = inner - hang
        add("导语", page.get("lead"), inner)
        for it in page.get("items") or []:
            if isinstance(it, str):
                add("要点", prefix + it, w)
            else:
                tag = f"要点 {(it.get('name') or '')[:10]}"
                add(tag, (it.get("name") + "　" if it.get("name") else "")
                    + (it.get("desc") or it.get("body") or ""), w)
    elif t == "timeline":
        # 节点列宽由节点个数与轨名宽度决定：与 pages.timeline_metrics 同源。
        from .pages import timeline_metrics
        tracks, _, _, _, _, w = timeline_metrics(page, st)
        for tr in tracks:
            for nd in tr.get("nodes") or []:
                add(f"{nd.get('year') or ''} 事件", nd.get("head"), w)
                add(f"{nd.get('year') or ''} 说明", nd.get("desc"), w)
    elif t == "stages":
        cx = st.margin_x + st.stage_year_w + st.stage_pad
        w = st.slide_w - st.margin_x - cx
        for r in page.get("stages") or []:
            add(f"{(r.get('year') or '')[:10]} 阶段", r.get("name"), w)
            add(f"{(r.get('year') or '')[:10]} 说明", r.get("desc"), w)
            add(f"{(r.get('year') or '')[:10]} 代价", r.get("cost"), w)
    return out


def orphan_rows(base, page, st, pt=None):
    """该页所有会换行的文本块及其末行占比，按占比升序。

    pt 为该页最终字号；不给则取 style.body_pt。
    """
    size = float(pt or st.body_pt)
    rows = []
    for tag, text, width in page_texts(base, page, st):
        if not text:
            continue
        n = est_lines(text, size, width, st.line_safety)
        if n < 2:
            continue
        rows.append((tag, n, last_line_ratio(text, size, width,
                                            st.line_safety), text))
    return sorted(rows, key=lambda r: r[2])


def orphan_limit(st):
    """孤行阈值：`style.orphan_ratio`，0 表示回落到模块默认值。

    生成、预检、导出说明都从这里取同一个数，避免一处 0.18、一处用配置值。
    """
    return ORPHAN_RATIO if st.orphan_ratio <= 0 else st.orphan_ratio


def has_orphan(base, page, st, pt=None):
    """该字号下是否存在孤行。字号自适应用它否掉「排得下但难看」的一档。"""
    limit = orphan_limit(st)
    return any(r[2] < limit for r in orphan_rows(base, page, st, pt))
