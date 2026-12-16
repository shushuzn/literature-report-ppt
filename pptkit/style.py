"""样式：一个汇报长什么样，全在这个对象里。

此前这些参数是 `theme.py` 里的模块级常量，被 30 多处 `from .theme import X`
按值绑定，运行时改不动——换个字号要改代码，换所学校要改代码。现在改成
一个可构造的对象：引擎、版式、合规检查都从 `deck.style` 取，`content.yaml`
的 `style:` 段覆盖哪一项，就只变那一项。

三层归属，别混：

| 层 | 例子 | 谁定 |
|---|---|---|
| 这一次的硬约束 | 字号下限、指定字体、画布比例 | 当次要求，写 `content.yaml` 的 `style:` |
| 这一次的版面选择 | 标题 28 还是 32、卡片几条 | 做的人 |
| 引擎内部实现 | 卡片间距上下限、图片外框留白 | 这里给默认值，少数情况才调 |

美术主题（`preset` / `accent`）不是换一套模板，而是给同一套版式一个主色：
眉标条、卡片标题、章节序号、时间轴节点、要点标记都取这个色（以及它按算法
派生的深色、浅底、细线）。不写就是 mono，仍是纯黑白。

配色派生全部由 `mix / contrast / readable` 现算：给定一个 `accent`，自动
得到在白底上对比度达标的强调文字色（`accent_ink`）、极浅卡片底
（`accent_wash`）与细线色（`accent_line`），不用把十几个色号逐个写死。
"""
import colorsys
from dataclasses import dataclass, fields, replace
from typing import Optional

from pptx.dml.color import RGBColor

# 主题预设：只给主色，深浅色阶由算法派生。mono 保持纯黑白（默认）。
PRESETS = {
    "mono": {},
    "ocean": {"accent": "1F5D99"},
    "teal": {"accent": "0E7C7B"},
    "forest": {"accent": "2E6B4F"},
    "burgundy": {"accent": "8C2F39"},
    "indigo": {"accent": "44408F"},
}

COLOR_FIELDS = ("ink", "ink_2", "rule", "edge", "fill", "paper", "accent")
BOOL_FIELDS = ("cards_fit", "auto_pt", "auto_pt_orphan", "bullets_align",
               "card_tint", "header_bar", "field_rules")


def _rgb(v):
    """'000000' / '#000000' / RGBColor → RGBColor"""
    if isinstance(v, RGBColor):
        return v
    s = str(v).lstrip("#").strip()
    if len(s) != 6:
        raise ValueError(f"颜色要写成 6 位十六进制，收到 {v!r}")
    return RGBColor.from_string(s.upper())


def _bool(v, key):
    """严格解析布尔值。

    之前用 `bool(v)`：YAML 里写成字符串 `"false"` 时会得到 True，
    配置看着是关、实际是开，而且没有任何报错。现在只认 true/false
    （以及 YAML 已解析出的 bool / 0 / 1），其余一律报错。
    """
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)) and v in (0, 1):
        return bool(v)
    if isinstance(v, str):
        s = v.strip().lower()
        if s in ("true", "yes", "on", "1"):
            return True
        if s in ("false", "no", "off", "0"):
            return False
    raise ValueError(f"style.{key} 要写 true 或 false，收到 {v!r}")


# ------------------------------------------------------------
# 配色算法
# ------------------------------------------------------------
def mix(a: RGBColor, b: RGBColor, t: float) -> RGBColor:
    """线性混色：t=0 取 a，t=1 取 b。"""
    t = max(0.0, min(1.0, float(t)))
    return RGBColor(*(int(round(a[i] + (b[i] - a[i]) * t)) for i in range(3)))


def tint(c: RGBColor, t: float) -> RGBColor:
    """向白色稀释：t=0 原色，t=1 纯白。"""
    return mix(c, RGBColor(0xFF, 0xFF, 0xFF), t)


def shade(c: RGBColor, t: float) -> RGBColor:
    """向黑色压暗：t=0 原色，t=1 纯黑。"""
    return mix(c, RGBColor(0x00, 0x00, 0x00), t)


def _linear(v: int) -> float:
    x = v / 255.0
    return x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4


def luminance(c: RGBColor) -> float:
    """WCAG 相对亮度。"""
    return 0.2126 * _linear(c[0]) + 0.7152 * _linear(c[1]) + 0.0722 * _linear(c[2])


def contrast(a: RGBColor, b: RGBColor) -> float:
    """WCAG 对比度（1–21）。正文与背景应 ≥ 4.5。"""
    la, lb = luminance(a), luminance(b)
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def saturate(c: RGBColor, delta: float) -> RGBColor:
    """在 HLS 空间微调饱和度（delta 可正可负），用于给派生色保一点色相。"""
    r, g, b = (v / 255.0 for v in c)
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    s = max(0.0, min(1.0, s + delta))
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    return RGBColor(int(round(r * 255)), int(round(g * 255)), int(round(b * 255)))


def readable(c: RGBColor, bg: RGBColor, min_ratio: float = 4.5) -> RGBColor:
    """把 c 朝黑或白调到在 bg 上至少达到 min_ratio 的对比度。

    二分找最小的调整量：颜色尽量不改，只改到读得清为止。
    """
    if contrast(c, bg) >= min_ratio:
        return c
    target = RGBColor(0x00, 0x00, 0x00) if luminance(bg) > 0.4 else RGBColor(0xFF, 0xFF, 0xFF)
    lo, hi = 0.0, 1.0
    for _ in range(18):
        mid = (lo + hi) / 2
        if contrast(mix(c, target, mid), bg) >= min_ratio:
            hi = mid
        else:
            lo = mid
    return mix(c, target, hi)


@dataclass(frozen=True)
class Style:
    # ---- 字体 ----
    cn_font: str = "微软雅黑"
    en_font: str = "Times New Roman"

    # ---- 字号（pt）----
    body_pt: float = 20.0        # 正文、卡片、字段、图注
    min_pt: float = 20.0         # 硬性下限，低于此值为违规
    title_pt: float = 30.0       # 页标题
    cover_title_pt: float = 38.0  # 封面主标题
    cover_pt: float = 20.0       # 封面其余文字
    section_no_pt: float = 84.0  # 章节页序号
    section_title_pt: float = 40.0  # 章节页标题
    compare_label_pt: float = 24.0  # 对照页栏目标签
    bullets_lead_pt: float = 24.0   # 要点页导语
    bullets_align: bool = True      # 要点页「名称列」对齐：说明文字从同一列起排
    bullets_hang_max: float = 0.42  # 名称列最多占版心宽度的比例，超出则退回自然排
    notes_pt: float = 14.0       # 演讲者备注（不投影，不受下限约束）

    # ---- 字号自适应（按页开关）----
    # 打开后，每一页在 [auto_pt_min, auto_pt_max] 里挑「内容刚好放得下」的
    # 最大字号：字少的页自动排大一点，撑满版心；字多的页退回小一档，不溢出。
    # 全局默认写在 style 段，单页写 `auto_pt: false` 可以关掉这一页。
    # 0 表示沿用默认：min 取 min_pt，max 取 body_pt + 4。
    auto_pt: bool = False
    auto_pt_min: float = 0.0
    auto_pt_max: float = 0.0
    auto_pt_step: float = 1.0    # 试探步长（pt）
    # 试探时不许把文字撑出孤行（末行只剩一两个字）。放得下不等于排得好：
    # 加一个字号常常刚好让末行掉两个字，此时退一档更好看。写 false 只求
    # 放得下、不管末行，留给人工判断。
    auto_pt_orphan: bool = True
    orphan_ratio: float = 0.18   # 末行占比低于此值算孤行

    # ---- 行高 ----
    line_h: float = 1.24          # 行高 / 字号
    # 行数估算的宽度折减系数：1.0 按理论宽度算，越小越保守（估得行数越多）。
    # 0.97 适合字号大、西文多的稿子；中文密排、字号较小时 0.94 更稳，
    # 否则会出现「估算一行、渲染两行」，文字顶到卡片框线。
    line_safety: float = 0.97

    # ---- 画布（英寸）----
    slide_w: float = 13.333
    slide_h: float = 7.5

    # ---- 版心 ----
    margin_x: float = 0.42
    header_y: float = 0.26
    rule_y: float = 0.88
    body_top: float = 1.10
    body_bottom: float = 7.08

    # ---- 卡片与栅格 ----
    pad_x: float = 0.22
    pad_v: float = 0.18
    card_gap_pt: float = 10.0    # 卡内标题与正文的段前距
    card_line_w: float = 0.75    # 卡片边框线宽
    grid_gap: float = 0.20       # 栅格列间距
    card_min_gap: float = 0.14   # 卡片竖排的最小间隔
    card_max_gap: float = 0.42   # 卡片竖排的最大间隔
    # 内容放不下时，是否自动收紧卡内留白与卡间距（收到下限仍放不下才告警）。
    # 默认开：留白是弹性量，内容多一页能多容纳两三行，不让字数为留白让路。
    # 关掉则放不下只告警、照 pad_v 原样画，用于要复刻旧版版面的场合。
    cards_fit: bool = True
    # 内容偏少时，把剩余栏高摊给卡片，每张最多加这么高（英寸）。
    # 卡片是为内容服务的框，不是填满栏高的容器：一行正文的卡被抻到 1.3in，
    # 框里就是大片空白。字号调小、行数变少时，这条决定卡会不会被吹起来。
    card_grow_max: float = 0.30
    # 栅格版式里每行卡片最多能长多高。行数少（2×2）时余量全落在这里：
    # 上限低于余量，页面底部就空一条；高到把三行字的卡抻成两倍高，框里
    # 又只剩留白。0.6 是「框内留白翻一倍」的量级。
    grid_grow_max: float = 0.60

    # ---- 左图右文 ----
    col_r_min: float = 6.00      # 右栏最小宽度
    col_gap: float = 0.21        # 左右栏间距
    cap_h: float = 0.32          # 图注行高
    cap_top_gap: float = 0.04    # 图注与图框的间距
    img_pad: float = 0.06        # 图片外框留白
    # 字段之间的段前距（pt）。下限是「读得清是两组」，上限是「别散成两页」：
    # 字段少时若按剩余高度均摊，间隔能涨到 32pt 以上，比行高（约 20pt）还
    # 大一倍，看着像每行各占一段。到了上限就把整栏居中，不再拉间距。
    field_gap: float = 14.0
    # 字段优先铺满整栏（与左侧图连图注的底端对齐），最松到 46pt：6 个字段
    # 的右栏约 45pt 一行间隔，配细分隔线像一张信息台账，不显散。
    field_gap_max: float = 46.0
    field_rules: bool = True    # 字段之间画主色浅细线（铺满模式时）

    # ---- 时间轴（综述的「发展过程」页）----
    tl_label_w: float = 1.30     # 每轨左侧的行名宽度（轨名坐在这里，像行标题）
    tl_tick: float = 0.075       # 节点方块边长，压在轴线上
    tl_rail_w: float = 0.012     # 轴线粗细
    tl_head_gap: float = 0.14    # 轴线到节点文字的距离
    tl_track_gap: float = 0.42   # 两条轨之间的最小间距
    # 两条轨之间的最大间距。内容少时余量会落进这个间隔：封顶太低，余量
    # 全挤到页底（两轨的时间轴下面空三分之一页）；封顶太高，两条线离得
    # 远，像两张图。这个值决定「整块撑多开」。
    tl_track_gap_max: float = 1.10

    # ---- 阶段带（同一条线的逐级演进）----
    stage_year_w: float = 1.62   # 年代列宽（「1990–2010」22pt 约 1.38in，留余量）
    stage_year_pt: float = 22.0  # 年代字号（比正文大一档，做左侧锚点）
    stage_pad: float = 0.26      # 年代列与竖线、竖线与正文的间距
    stage_spine_w: float = 0.012  # 竖线粗细
    stage_gap: float = 0.24      # 阶段之间的最小间距
    stage_gap_max: float = 0.75  # 阶段之间的最大间距（余量落在这里）

    # ---- 配色（默认黑白，不含色相；可换 preset 或改 accent）----
    ink: RGBColor = RGBColor(0x14, 0x18, 0x1F)
    ink_2: RGBColor = RGBColor(0x4A, 0x52, 0x5E)
    rule: RGBColor = RGBColor(0xC9, 0xCF, 0xD8)
    edge: RGBColor = RGBColor(0xD6, 0xDB, 0xE2)
    fill: RGBColor = RGBColor(0xF3, 0xF5, 0xF8)
    paper: RGBColor = RGBColor(0xFF, 0xFF, 0xFF)

    # ---- 美术主题 ----
    preset: str = "mono"
    accent: Optional[RGBColor] = None   # None 表示随 ink（纯黑白）；preset 会给主色
    header_bar: bool = True             # 页眉标题左侧的主色竖条 + 分隔线主色起笔
    card_radius: float = 0.07           # 卡片圆角半径（英寸）；0 = 直角
    card_tint: bool = True              # 卡片用主色极浅底；false 用白底

    # ---- 派生量 ----

    @property
    def lh(self) -> float:
        """正文单行高（英寸）。改 body_pt 时行高跟着变，不能另设一个常量。"""
        return self.body_pt * self.line_h / 72.0

    @property
    def lh_cover(self) -> float:
        """封面信息行高（英寸）。

        封面除主标题外都用 `cover_pt`，它和 `body_pt` 不是一个数：正文降到
        16pt 时封面仍按 20pt 排。行高若跟着 `lh`（按 body_pt 算），文本框
        就比字矮一截，字溢出到框外，分隔线上下的留白一边厚一边薄。
        """
        return self.cover_pt * self.line_h / 72.0

    @property
    def content_bottom(self) -> float:
        """带图注的栏可用到的底端"""
        return self.body_bottom - self.cap_h - 0.10

    @property
    def inner_w(self) -> float:
        """整页版心内宽（去掉左右页边距与卡片内边距）"""
        return self.slide_w - 2 * self.margin_x - 2 * self.pad_x

    # ---- 主色派生（全部由算法现算）----

    @property
    def accent_color(self) -> RGBColor:
        """主色：配置了 accent 用它，否则取 ink。"""
        return self.accent if self.accent is not None else self.ink

    @property
    def accent_ink(self) -> RGBColor:
        """用在浅底上的强调文字色（标签、卡片标题、年份）。"""
        return readable(self.accent_color, self.paper, 4.5)

    @property
    def accent_soft(self) -> RGBColor:
        """浅一档的主色块：装饰条、节点外圈。"""
        return mix(self.accent_color, self.paper, 0.80)

    @property
    def accent_wash(self) -> RGBColor:
        """极浅底色：卡片底、装饰底。"""
        return mix(self.accent_color, self.paper, 0.94)

    @property
    def accent_line(self) -> RGBColor:
        """主色细线：卡片描边、轴线、分隔线。"""
        return mix(self.accent_color, self.paper, 0.62)

    @property
    def card_fill(self) -> RGBColor:
        return self.accent_wash if self.card_tint else self.paper

    @property
    def card_border(self) -> RGBColor:
        # 黑白主题没有主色可用，退回中性浅灰边框，避免黑框压住版面
        return self.accent_line if self.accent is not None else self.edge

    # ---- 构造 ----

    @classmethod
    def from_preset(cls, name: str) -> "Style":
        key = str(name or "mono").strip().lower()
        if key not in PRESETS:
            raise ValueError(
                f"style.preset 没有 {name!r}，可用：{'、'.join(PRESETS)}")
        kw = {k: (_rgb(v) if k in COLOR_FIELDS else v)
              for k, v in PRESETS[key].items()}
        kw["preset"] = key
        return cls(**kw)

    @classmethod
    def from_config(cls, cfg: Optional[dict] = None) -> "Style":
        """从 content.yaml 的 style 段构造；只覆盖写了的项。"""
        raw = dict(cfg or {})
        preset = raw.pop("preset", None)
        known = {f.name for f in fields(cls)} - {"preset"}
        bad = set(raw) - known
        if bad:
            raise ValueError(
                f"style 段有未知字段：{'、'.join(sorted(bad))}。"
                f"可用字段见 docs/使用说明.md「样式怎么改」")
        base = cls.from_preset(preset) if preset is not None else cls()
        kw = {}
        for k, v in raw.items():
            if k in COLOR_FIELDS:
                if k == "accent" and v is None:
                    kw[k] = None
                else:
                    kw[k] = _rgb(v)
            elif k in ("cn_font", "en_font"):
                kw[k] = str(v)
            elif k in BOOL_FIELDS:
                kw[k] = _bool(v, k)
            else:
                kw[k] = float(v)
        return replace(base, **kw)

    def scaled(self, **kw) -> "Style":
        """派生一份改了几个字段的样式，原对象不动。"""
        return replace(self, **kw)