"""核心函数的回归测试。

运行： python -m unittest discover -s tests
"""
import os
import subprocess
import sys
import tempfile
import unittest

import yaml

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.join(ROOT, "tools"))

from fact_check import _number, numbers_in  # noqa: E402
from pptkit.compliance import check  # noqa: E402
from pptkit.engine import Deck  # noqa: E402
from pptkit import figures  # noqa: E402
from pptkit.flow import page_texts  # noqa: E402
from pptkit.metrics import block_h, wrap_lines, last_line_ratio  # noqa: E402
from pptkit.pages import page_min_pt, page_style, PAGES  # noqa: E402
from pptkit.style import Style, contrast, readable, RGBColor  # noqa: E402
from pptkit.template import resolve_pages  # noqa: E402


class TestFactNumbers(unittest.TestCase):
    def test_no_substring_match(self):
        nums = numbers_in("比电容 10.7 F/g，循环 300 次")
        self.assertIn(_number("10.7"), nums)
        self.assertNotIn(_number("0.7"), nums)
        self.assertNotIn(_number("30"), nums)

    def test_equivalent_spellings(self):
        nums = numbers_in("孔径 0.70 nm，比表面积 1,700 m²/g")
        self.assertIn(_number("0.7"), nums)
        self.assertIn(_number("1700"), nums)


class TestMetrics(unittest.TestCase):
    def test_block_h_has_line_height(self):
        # 以前这里引用了不存在的 LINE_H，调用即 NameError。
        h = block_h("中文" * 10, 20, 3.0)
        self.assertGreater(h, 0.3)

    def test_latin_breaks_at_word_boundary(self):
        # 1.5in 宽时一行放得下 alpha beta，放不下再加 gamma；gamma 不能被拆开
        lines = wrap_lines("alpha beta gamma", 20, 1.5)
        self.assertEqual([ln.strip() for ln in lines], ["alpha beta", "gamma"])

    def test_kinsoku_no_closing_punct_at_line_start(self):
        lines = wrap_lines("一二三四五，六", 20, 1.15)
        self.assertGreater(len(lines), 1)
        for ln in lines:
            self.assertFalse(ln.lstrip().startswith("，"), lines)

    def test_last_line_ratio(self):
        # 单行 1.0；末行只剩一个字时占比明显小于 1
        self.assertEqual(last_line_ratio("短句", 20, 3.0), 1.0)
        long_text = "一二三四五六七八九十" * 2 + "一"   # 21 字，一行 10 字 → 末行 1 字
        self.assertLess(last_line_ratio(long_text, 20, 2.9), 0.2)


class TestTheme(unittest.TestCase):
    def test_preset_gives_readable_accent(self):
        for name in ("ocean", "teal", "forest", "burgundy", "indigo"):
            st = Style.from_preset(name)
            self.assertGreaterEqual(contrast(st.accent_ink, st.paper), 4.5, name)
            self.assertIsNotNone(st.accent)
            # 卡片底必须足够浅，不干扰正文对比
            self.assertGreater(contrast(st.ink, st.card_fill), 7.0, name)

    def test_mono_default_stays_monochrome(self):
        st = Style()
        self.assertIsNone(st.accent)
        self.assertEqual(st.accent_color, st.ink)

    def test_config_accent_overrides_preset(self):
        st = Style.from_config({"preset": "ocean", "accent": "#112233"})
        self.assertEqual(str(st.accent), "112233")

    def test_unknown_preset_raises(self):
        with self.assertRaises(ValueError):
            Style.from_config({"preset": "no-such-theme"})

    def test_readable_adjusts_low_contrast(self):
        light = RGBColor(0xBB, 0xDD, 0xDD)
        fixed = readable(light, RGBColor(0xFF, 0xFF, 0xFF), 4.5)
        self.assertGreaterEqual(contrast(fixed, RGBColor(0xFF, 0xFF, 0xFF)), 4.5)


class TestPageOverrides(unittest.TestCase):
    def test_page_floor_follows_page_body(self):
        self.assertEqual(page_min_pt({"body_pt": 22}, 16), 22)
        # 页级覆盖允许低于全篇下限（文档承诺的行为）。
        self.assertEqual(page_min_pt({"body_pt": 16}, 20), 16)

    def test_explicit_page_min_wins(self):
        self.assertEqual(page_min_pt({"body_pt": 16, "min_pt": 18}, 20), 18)

    def test_page_style_applies_both(self):
        st = page_style(Style(body_pt=20, min_pt=20), {"body_pt": 22})
        self.assertEqual((st.body_pt, st.min_pt), (22, 22))


class TestStyleBooleans(unittest.TestCase):
    def test_string_false_is_false(self):
        self.assertFalse(Style.from_config({"auto_pt": "false"}).auto_pt)

    def test_invalid_bool_raises(self):
        with self.assertRaises(ValueError):
            Style.from_config({"auto_pt": "maybe"})


class TestSaveAndCompliance(unittest.TestCase):
    def test_save_bare_filename(self):
        with tempfile.TemporaryDirectory() as d:
            old = os.getcwd()
            os.chdir(d)
            try:
                Deck().save("out.pptx")
                self.assertTrue(os.path.exists("out.pptx"))
            finally:
                os.chdir(old)

    def test_latin_only_run_needs_no_ea_font(self):
        st = Style()
        deck = Deck(style=st)
        deck.new_slide()
        deck.text(1.0, 1.0, 5.0, 1.0, [("Hello 2026", 20, False, st.ink)])
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "one.pptx")
            deck.save(path)
            findings, _ = check(path, style=st)
        self.assertFalse([f for f in findings if "中文字体" in f["item"]])


class TestTextFlowAndTemplate(unittest.TestCase):
    def test_compare_page_is_scanned(self):
        page = {"type": "compare",
                "left": {"label": "旧范式", "points": ["一条足够长的对照要点" * 3]},
                "right": {"label": "新范式", "points": ["另一条对照要点" * 3]}}
        rows = page_texts("", page, Style())
        self.assertTrue(any(tag.startswith("对照") for tag, _, _ in rows))

    def test_legacy_config_resolves(self):
        pages = resolve_pages({"cover": {"title_cn": "旧版封面"}})
        self.assertEqual(pages[0]["type"], "cover")

    def test_all_registered_pages_have_functions(self):
        self.assertEqual(len(PAGES), 10)
        for name, fn in PAGES.items():
            self.assertTrue(callable(fn), name)


class TestExportNotes(unittest.TestCase):
    def test_default_is_txt_and_uses_configured_speed(self):
        with tempfile.TemporaryDirectory() as d:
            cfg = {
                "out": os.path.join(d, "deck.pptx"),
                "compliance": {"limit_min": 5, "time_buffer": 0.4,
                               "chars_per_min": 200},
                "deck": [{"type": "cover", "title_cn": "封面",
                          "notes": "讲" * 100}],
            }
            cfg_path = os.path.join(d, "content.yaml")
            with open(cfg_path, "w", encoding="utf-8") as f:
                yaml.safe_dump(cfg, f, allow_unicode=True)
            r = subprocess.run(
                [sys.executable, os.path.join(ROOT, "tools", "export_notes.py"),
                 cfg_path],
                capture_output=True, text=True, encoding="utf-8")
            self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
            out = os.path.join(d, "讲稿.txt")
            self.assertTrue(os.path.exists(out))
            with open(out, encoding="utf-8") as f:
                text = f.read()
            self.assertIn("约 100 字 / 30 秒", text)


class TestFigureProvenance(unittest.TestCase):
    """配图必须来自原文：占位被拦、改名也拦、原文图放行。"""

    def _proj(self, d, pages, manifest=None, demo=False):
        os.makedirs(os.path.join(d, "figs"), exist_ok=True)
        cfg = {"base_dir": d, "deck": pages}
        if demo:
            cfg["demo"] = True
        if manifest is not None:
            with open(os.path.join(d, "figs", "sources.yaml"), "w",
                      encoding="utf-8") as f:
                yaml.safe_dump({"figures": manifest}, f, allow_unicode=True)
        return cfg

    def _img(self, d, name, seed=0):
        from PIL import Image
        path = os.path.join(d, "figs", name)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        Image.new("RGB", (400, 300), (seed, 100, 150)).save(path)
        return path

    def test_paper_figure_passes(self):
        with tempfile.TemporaryDirectory() as d:
            self._img(d, "fig3b.png", 1)
            cfg = self._proj(d, [{"type": "image_cards", "image": "figs/fig3b.png"}],
                             {"fig3b.png": {"source": "paper", "paper": "10.1/x",
                                            "ref": "Fig. 3b", "page": 4}})
            errors, warns, _ = figures.check(cfg, d)
            self.assertEqual(errors, [])
            self.assertEqual(warns, [])

    def test_unregistered_is_blocked(self):
        with tempfile.TemporaryDirectory() as d:
            self._img(d, "fig3b.png", 2)
            cfg = self._proj(d, [{"type": "image_cards", "image": "figs/fig3b.png"}])
            errors, _, _ = figures.check(cfg, d)
            self.assertTrue(any("未登记来源" in m for _, _, m in errors))

    def test_placeholder_dir_is_blocked(self):
        with tempfile.TemporaryDirectory() as d:
            os.makedirs(os.path.join(d, "figs", "_placeholder"))
            self._img(d, "_placeholder/fake.png", 3)
            cfg = self._proj(
                d, [{"type": "image_grid_cards",
                     "images": [{"path": "figs/_placeholder/fake.png"}]}],
                {"fake.png": {"source": "placeholder"}})
            errors, _, _ = figures.check(cfg, d)
            self.assertTrue(any("占位素材" in m for _, _, m in errors))

    def test_renamed_placeholder_caught_by_hash(self):
        """把模板里的图库照片改名成 fig9.png，也要拦。"""
        src = os.path.join(ROOT, "projects", "_template", "figs",
                           "_placeholder", "sample_wide.jpg")
        if not os.path.exists(src):
            self.skipTest("模板占位素材不在")
        with tempfile.TemporaryDirectory() as d:
            os.makedirs(os.path.join(d, "figs"))
            import shutil
            shutil.copyfile(src, os.path.join(d, "figs", "fig9.png"))
            cfg = self._proj(d, [{"type": "image_cards", "image": "figs/fig9.png"}],
                             {"fig9.png": {"source": "paper", "paper": "10.1/x",
                                           "ref": "Fig. 9", "page": 6}})
            errors, _, _ = figures.check(cfg, d)
            self.assertTrue(any("占位素材" in m for _, _, m in errors))

    def test_demo_allows_placeholder(self):
        with tempfile.TemporaryDirectory() as d:
            os.makedirs(os.path.join(d, "figs", "_placeholder"))
            self._img(d, "_placeholder/sample_a.png", 4)
            cfg = self._proj(
                d, [{"type": "image_cards", "image": "figs/_placeholder/sample_a.png"}],
                {"sample_a.png": {"source": "placeholder"}}, demo=True)
            errors, _, infos = figures.check(cfg, d)
            self.assertEqual(errors, [])
            self.assertTrue(any("不得交付" in m for _, _, m in infos))

    def test_bad_ref_and_sha_mismatch(self):
        with tempfile.TemporaryDirectory() as d:
            self._img(d, "fig3b.png", 5)
            cfg = self._proj(d, [{"type": "image_cards", "image": "figs/fig3b.png"}],
                             {"fig3b.png": {"source": "paper", "paper": "10.1/x",
                                            "ref": "第三张图", "page": 4,
                                            "sha256": "0" * 64}})
            errors, _, _ = figures.check(cfg, d)
            msgs = " ".join(m for _, _, m in errors)
            self.assertIn("图号", msgs)
            self.assertIn("sha256", msgs)

    def test_missing_paper_is_warn_only(self):
        with tempfile.TemporaryDirectory() as d:
            self._img(d, "fig2a.png", 6)
            cfg = self._proj(d, [{"type": "image_cards", "image": "figs/fig2a.png"}],
                             {"fig2a.png": {"source": "paper", "ref": "Figure 2a"}})
            errors, warns, _ = figures.check(cfg, d)
            self.assertEqual(errors, [])
            self.assertTrue(any("paper" in m for _, _, m in warns))

    def test_first_page_screenshot_ref_accepted(self):
        """汇报要求常让「截图论文首页」：ref 写 首页 应放行。"""
        with tempfile.TemporaryDirectory() as d:
            self._img(d, "first_page.png", 8)
            cfg = self._proj(d, [{"type": "fields_image",
                                  "image": "figs/first_page.png"}],
                             {"first_page.png": {"source": "paper",
                                                 "paper": "10.1038/x",
                                                 "ref": "首页", "page": 1}})
            errors, warns, _ = figures.check(cfg, d)
            self.assertEqual(errors, [])
            self.assertEqual(warns, [])

    def test_missing_file_is_error(self):
        with tempfile.TemporaryDirectory() as d:
            cfg = self._proj(d, [{"type": "image_cards", "image": "figs/none.png"}],
                             {"none.png": {"source": "paper", "ref": "Fig. 1"}})
            errors, _, _ = figures.check(cfg, d)
            self.assertTrue(any("不存在" in m for _, _, m in errors))

    def test_low_ppi_flagged(self):
        with tempfile.TemporaryDirectory() as d:
            path = self._img(d, "small.png", 7)          # 400×300
            out = figures.ppi_findings([{"path": path, "w": 8.0, "h": 6.0, "page": 3}])
            self.assertTrue(out[0]["error"])             # 400/8 = 50 ppi
            out = figures.ppi_findings([{"path": path, "w": 2.0, "h": 1.5, "page": 3}])
            self.assertFalse(out[0]["error"])            # 200 ppi 合格


class TestFigureRefs(unittest.TestCase):
    """文字里点到的图号，必须是本页（或指明页）真摆出来的图。"""

    def _proj(self, d, pages, manifest):
        os.makedirs(os.path.join(d, "figs"), exist_ok=True)
        with open(os.path.join(d, "figs", "sources.yaml"), "w",
                  encoding="utf-8") as f:
            yaml.safe_dump({"figures": manifest}, f, allow_unicode=True)
        return {"base_dir": d, "deck": pages}

    def test_same_page_ref_passes(self):
        with tempfile.TemporaryDirectory() as d:
            cfg = self._proj(
                d,
                [{"type": "image_cards", "image": "figs/fig3c.png",
                  "caption": "Fig. 3c | 承重",
                  "cards": [{"name": "承重", "desc": "如图 3c，可承重 51.60 kg"}]}],
                {"fig3c.png": {"source": "paper", "paper": "10.1/x",
                               "ref": "Fig. 3c", "page": 4}})
            self.assertEqual(figures.check_refs(cfg, d), [])

    def test_ref_to_unplaced_panel_is_caught(self):
        with tempfile.TemporaryDirectory() as d:
            cfg = self._proj(
                d,
                [{"type": "image_cards", "image": "figs/fig3c.png",
                  "caption": "Fig. 3c | 承重",
                  "cards": [{"name": "堵漏", "desc": "演示堵住泄漏（Fig. 3d），可应急使用"}]}],
                {"fig3c.png": {"source": "paper", "paper": "10.1/x",
                               "ref": "Fig. 3c", "page": 4}})
            errs = figures.check_refs(cfg, d)
            self.assertEqual(len(errs), 1)
            self.assertIn("Fig. 3d", errs[0][2])

    def test_panel_subset_of_placed_ref_passes(self):
        with tempfile.TemporaryDirectory() as d:
            cfg = self._proj(
                d,
                [{"type": "image_grid_cards",
                  "images": [{"path": "figs/fig4de.png", "caption": "Fig. 4d,e | 温度依赖"}],
                  "items": [{"name": "x", "body": "如图 4e，储能模量平稳"}]}],
                {"fig4de.png": {"source": "paper", "paper": "10.1/x",
                                "ref": "Fig. 4d,e", "page": 5}})
            self.assertEqual(figures.check_refs(cfg, d), [])

    def test_cross_page_qualifier(self):
        with tempfile.TemporaryDirectory() as d:
            cfg = self._proj(
                d,
                [{"type": "image_cards", "image": "figs/fig4de.png",
                  "caption": "Fig. 4d,e | 温度依赖", "cards": []},
                 {"type": "image_cards", "image": "figs/fig4c.png",
                  "caption": "Fig. 4c | 液氮承重",
                  "cards": [{"name": "a", "desc": "前页图 4e 的流变也显示模量平稳"},
                            {"name": "b", "desc": "回到图 4c 本体"}]}],
                {"fig4de.png": {"source": "paper", "paper": "10.1/x",
                                "ref": "Fig. 4d,e", "page": 5},
                 "fig4c.png": {"source": "paper", "paper": "10.1/x",
                               "ref": "Fig. 4c", "page": 5}})
            self.assertEqual(figures.check_refs(cfg, d), [])

    def test_unqualified_ref_to_other_page_is_caught(self):
        with tempfile.TemporaryDirectory() as d:
            cfg = self._proj(
                d,
                [{"type": "image_cards", "image": "figs/fig3c.png",
                  "caption": "Fig. 3c | 承重",
                  "cards": [{"name": "a", "desc": "正对应图 1 里的行星探测场景"}]}],
                {"fig3c.png": {"source": "paper", "paper": "10.1/x",
                               "ref": "Fig. 3c", "page": 4}})
            errs = figures.check_refs(cfg, d)
            self.assertEqual(len(errs), 1)
            self.assertIn("图 1", errs[0][2])

    def test_notes_are_not_scanned(self):
        with tempfile.TemporaryDirectory() as d:
            cfg = self._proj(
                d,
                [{"type": "image_cards", "image": "figs/fig3c.png",
                  "caption": "Fig. 3c | 承重",
                  "notes": "这里引用 Fig. 9 属于讲稿，不算版面文字"}],
                {"fig3c.png": {"source": "paper", "paper": "10.1/x",
                               "ref": "Fig. 3c", "page": 4}})
            self.assertEqual(figures.check_refs(cfg, d), [])


if __name__ == "__main__":
    unittest.main()


class TestAuditGrouping(unittest.TestCase):
    """版式审计的分栏口径：同一列里图片框按宽高比居中，宽度比卡片窄，
    只有水平中线相同；按左边界分组会把右列拆成两栏，误报大片空白。"""

    def _png(self, blocks):
        from PIL import Image, ImageDraw
        im = Image.new("L", (1600, 900), 255)
        d = ImageDraw.Draw(im)
        s = 1600 / 13.333
        for x0, y0, x1, y1 in blocks:
            d.rectangle([x0 * s, y0 * s, x1 * s, y1 * s], fill=30)
        f = tempfile.NamedTemporaryFile(suffix=".png", delete=False)
        f.close()
        im.save(f.name)
        self.addCleanup(os.unlink, f.name)
        return f.name

    def test_column_fill_groups_by_center_not_left_edge(self):
        from audit_all import check_column_fill
        png = self._png([(0.5, 1.2, 6.3, 6.8), (7.0, 1.2, 12.5, 6.8)])
        items = [
            ("panel", 0.42, 1.10, 6.15, 2.20, None),   # 左图框
            ("panel", 0.42, 4.02, 6.15, 3.00, None),   # 左卡片
            ("panel", 6.93, 1.10, 5.83, 2.30, None),   # 右图框（更窄，居中）
            ("panel", 6.77, 4.02, 6.15, 3.00, None),   # 右卡片
        ]
        self.assertEqual(check_column_fill(png, items), [])

    def test_card_gaps_skips_picture_frame(self):
        from audit_all import check_card_gaps
        items = [
            ("panel", 0.42, 1.10, 6.15, 2.20, None),   # 图片外框，不是卡片
            ("picture", 0.48, 1.16, 6.03, 2.08, None),
            ("panel", 0.42, 4.02, 6.15, 1.43, None),
            ("panel", 0.42, 5.65, 6.15, 1.43, None),
        ]
        self.assertEqual(check_card_gaps(items), [])
