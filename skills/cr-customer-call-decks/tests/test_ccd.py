"""Unit tests for ccd.py on a synthetic deck shaped like the 7S_CS template (no client data).

Run: ~/.cache/cr-customer-call-decks/venv/bin/python -m unittest discover -s tests -v
"""
import json
import sys
import tempfile
import unittest
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Emu

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
import ccd  # noqa: E402


def _box(slide, l, t, w, h, fill=None, line=38100):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(l), Emu(t), Emu(w), Emu(h))
    if fill:
        sh.fill.solid()
        sh.fill.fore_color.rgb = RGBColor.from_string(fill)
    else:
        sh.fill.background()
    if line:
        sh.line.width = Emu(line)
        sh.line.color.rgb = RGBColor(0, 0x50, 0x6E)
    else:
        sh.line.fill.background()
    return sh


def _text(slide, l, t, w, h, text):
    tb = slide.shapes.add_textbox(Emu(l), Emu(t), Emu(w), Emu(h))
    tb.text_frame.text = text
    return tb


def make_fixture(d: Path, old="Oldshop") -> Path:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(9144000), Emu(6858000)
    blank = prs.slide_layouts[6]
    # 1 title, with the old name split over two runs
    s = prs.slides.add_slide(blank)
    tb = _text(s, 500000, 2500000, 5000000, 1200000, "Shipping with")
    p = tb.text_frame.add_paragraph()
    r1 = p.add_run(); r1.text = "Bpost for Old"
    r2 = p.add_run(); r2.text = "shop"
    # 2 bundles (visible) and 3 bundles (hidden duplicate)
    for hidden in (False, True):
        s = prs.slides.add_slide(blank)
        _text(s, 468313, 657225, 7000000, 600000, "Seven Senders Service - Bundles Overview")
        cols = [("PREMIUM", 1807492, 2547458), ("PROFESSIONAL", 4424009, 2238373), ("STARTER", 6731440, 1721643)]
        for name, l, w in cols:
            _box(s, l, 1600000, w, 600000, fill="DDF4FA", line=0)
            _text(s, l + 100000, 1750000, w - 200000, 400000, name)
        _box(s, 1823844, 1553383, 2480428, 4578639)  # the black outline, on PREMIUM
        if hidden:
            s._element.set("show", "0")
    # 4 layers of communication
    s = prs.slides.add_slide(blank)
    _text(s, 468313, 657225, 7000000, 600000, "Layers of Communication")
    _box(s, 1015791, 1772871, 6318000, 691575)   # shop box
    _box(s, 3157000, 3300000, 4176929, 998201)   # 7S portal
    _box(s, 1015791, 5215085, 6318000, 745415)   # carrier box
    img = d / "old_logo.png"
    Image.new("RGBA", (300, 150), (0, 0, 0, 255)).save(img)
    s.shapes.add_picture(str(img), Emu(6117202), Emu(1821493), Emu(1188661), Emu(594331))
    _text(s, 1798377, 5423350, 3097524, 307777, "carrier.desk@example.com")
    # 5 returns
    s = prs.slides.add_slide(blank)
    _text(s, 468313, 657225, 7000000, 600000, "Returns and Undeliverables")
    out = d / f"7S_CS_{old}_BPost_v9.pptx"
    prs.save(out)
    return out


class CcdTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)
        self.src = make_fixture(self.d)
        self.logo = self.d / "logo.png"
        Image.new("RGBA", (400, 100), (128, 128, 128, 255)).save(self.logo)

    def tearDown(self):
        self.tmp.cleanup()

    def build(self, bundle="professional", email="TBA"):
        spec = {"shop": "Newshop", "bundle": bundle, "email": email, "logo": str(self.logo),
                "logo_transparency": 60, "keep_returns": False}
        prs = Presentation(str(self.src))
        meta = {"source_slides": len(prs.slides), "old_names": ccd.old_names(prs, "Oldshop")}
        meta["renamed"] = ccd.replace_shop_name(prs, meta["old_names"], "Newshop")
        meta["bundle"] = ccd.set_bundle(prs, bundle)
        meta["layers"] = ccd.set_logo_and_email(prs, str(self.logo), email, 60, self.d)
        meta["returns_hidden"] = ccd.hide_returns(prs)
        out = self.d / "out.pptx"
        prs.save(out)
        return out, meta, spec

    def test_all_checks_pass(self):
        out, meta, spec = self.build()
        failed = [c for c in ccd.run_checks(out, meta, spec) if not c["ok"]]
        self.assertEqual(failed, [])

    def test_split_run_name_replaced(self):
        out, meta, _ = self.build()
        text = " ".join(tf.text for tf in ccd.iter_text_frames(Presentation(str(out)).slides[0].shapes))
        self.assertIn("Bpost for Newshop", text)
        self.assertNotIn("Oldshop", text)

    def test_outline_moves_to_each_bundle(self):
        for bundle in ("starter", "professional", "premium"):
            out, meta, spec = self.build(bundle=bundle)
            failed = [c["check"] for c in ccd.run_checks(out, meta, spec) if not c["ok"]]
            self.assertEqual(failed, [], bundle)

    def test_logo_fits_and_is_transparent(self):
        out, meta, _ = self.build()
        s = Presentation(str(out)).slides[3]
        logos = [sh for sh in s.shapes if sh.name == "Shop logo"]
        self.assertEqual(len(logos), 1)
        pics = [sh for sh in s.shapes if sh.shape_type == 13]
        self.assertEqual(len(pics), 1, "old logo removed")
        self.assertIn('alphaModFix amt="40000"', ccd.etree.tostring(logos[0]._element).decode())
        bl, bt, bw, bh = meta["layers"]["logo"]["bbox"]
        lg = logos[0]
        self.assertTrue(bl <= lg.left and lg.left + lg.width <= bl + bw + 1)
        self.assertTrue(bt <= lg.top and lg.top + lg.height <= bt + bh + 1)

    def test_email_tba_and_real(self):
        out, meta, _ = self.build(email="TBA")
        s = Presentation(str(out)).slides[3]
        tba = [sh for sh in s.shapes if sh.has_text_frame and sh.text_frame.text == "TBA"]
        self.assertEqual(len(tba), 1)
        self.assertIsNone(tba[0].text_frame.paragraphs[0].runs[0].hyperlink.address)
        out, meta, _ = self.build(email="cs@newshop.com")
        s = Presentation(str(out)).slides[3]
        m = [sh for sh in s.shapes if sh.has_text_frame and sh.text_frame.text == "cs@newshop.com"]
        self.assertEqual(m[0].text_frame.paragraphs[0].runs[0].hyperlink.address, "mailto:cs@newshop.com")

    def test_returns_hidden_and_one_bundles_slide(self):
        out, meta, _ = self.build()
        prs = Presentation(str(out))
        self.assertTrue(ccd.is_hidden(prs.slides[4]))
        visible = [i for i, s in ccd.find_slides(prs, "Bundles Overview") if not ccd.is_hidden(s)]
        self.assertEqual(len(visible), 1)

    def test_word_boundary(self):
        prs = Presentation(str(self.src))
        prs.slides[4].shapes[0].text_frame.text = "Oldshopping is not the shop name"
        log = ccd.replace_shop_name(prs, ["Oldshop"], "Newshop")
        self.assertFalse(any("Oldshopping" in x["before"] for x in log))

    def test_carrier_resolution(self):
        root = self.d / "phd"
        for f in ("BE-BPost", "DK FI NO SE-PostNord", "IE-An Post Air Business", "FR-Colissimo"):
            (root / f).mkdir(parents=True)
        self.assertEqual(ccd.resolve_folder(root, "bpost", "BE")[0], "BE-BPost")
        self.assertEqual(ccd.resolve_folder(root, "PostNord", "SE")[0], "DK FI NO SE-PostNord")
        self.assertEqual(ccd.resolve_folder(root, "An Post (anpost)", "IE")[0], "IE-An Post Air Business")
        self.assertIsNone(ccd.resolve_folder(root, "CTT Express", "ES")[0])

    def test_source_skips_target_shop_and_takes_newest(self):
        import os, time
        folder = self.d / "BE-BPost"
        (folder / "A").mkdir(parents=True)
        (folder / "Newshop").mkdir()
        old = folder / "A" / "7S_CS_A_BPost_v9.pptx"; old.write_bytes(b"x")
        os.utime(old, (time.time() - 1000, time.time() - 1000))
        new = folder / "A" / "7S_CS_B_BPost_v9.pptx"; new.write_bytes(b"x")
        (folder / "Newshop" / "7S_CS_Newshop_BPost_v9.pptx").write_bytes(b"x")
        (folder / "A" / "7S_CS_C_BPost_v8.pptx").write_bytes(b"x")
        src, _ = ccd.find_source(folder, "Newshop", None)
        self.assertEqual(src.name, "7S_CS_B_BPost_v9.pptx")


class EdgeCaseTest(CcdTest):
    def spec_file(self, **kw):
        base = {"shop": "Newshop", "bundle": "Premium ", "carriers": [{"carrier": "bpost"}]}
        base.update(kw)
        f = self.d / "spec.json"
        f.write_text(json.dumps(base))
        return str(f)

    def test_spec_email_normalised(self):
        self.assertEqual(ccd.load_spec(self.spec_file(email=" mailto:CS@shop.de "))["email"], "CS@shop.de")
        self.assertEqual(ccd.load_spec(self.spec_file(email="pending"))["email"], "TBA")
        self.assertEqual(ccd.load_spec(self.spec_file())["email"], "TBA")
        self.assertEqual(ccd.load_spec(self.spec_file())["bundle"], "premium")
        self.assertTrue(ccd.load_spec(self.spec_file())["logo_greyscale"])
        with self.assertRaises(SystemExit):
            ccd.load_spec(self.spec_file(email="a@b.de, c@d.de"))

    def test_spec_rejects_unsafe_folder_name(self):
        with self.assertRaises(SystemExit):
            ccd.load_spec(self.spec_file(shop="AC/DC Shop"))
        self.assertEqual(ccd.load_spec(self.spec_file(shop="AC/DC Shop", file_shop="ACDC Shop"))["shop_folder"],
                         "ACDC Shop")

    def test_name_with_regex_characters(self):
        prs = Presentation(str(self.src))
        ccd.replace_shop_name(prs, ["Oldshop"], r"Kraft\1 & Co. (DE)")
        text = " ".join(tf.text for tf in ccd.iter_text_frames(prs.slides[0].shapes))
        self.assertIn(r"for Kraft\1 & Co. (DE)", text)

    def test_new_name_containing_old_name_passes(self):
        spec = {"shop": "Oldshop Kids", "bundle": "starter", "email": "TBA", "logo": str(self.logo),
                "keep_returns": False}
        prs = Presentation(str(self.src))
        meta = {"source_slides": len(prs.slides), "old_names": ccd.old_names(prs, "Oldshop")}
        ccd.replace_shop_name(prs, meta["old_names"], "Oldshop Kids")
        meta["bundle"] = ccd.set_bundle(prs, "starter")
        meta["layers"] = ccd.set_logo_and_email(prs, str(self.logo), "TBA", 60, self.d)
        ccd.hide_returns(prs)
        out = self.d / "kids.pptx"
        prs.save(out)
        failed = [c["check"] for c in ccd.run_checks(out, meta, spec) if not c["ok"]]
        self.assertEqual(failed, [])

    def test_logo_white_background_jpg(self):
        im = Image.new("RGB", (600, 300), (255, 255, 255))
        im.paste((20, 60, 120), (100, 100, 500, 200))
        f = self.d / "logo.jpg"
        im.save(f)
        out, warn = ccd.prepare_logo(str(f), self.d)
        self.assertIn("white background made transparent", warn)
        self.assertTrue(abs(out.size[0] - 400) <= 4 and abs(out.size[1] - 100) <= 4, out.size)  # trimmed (JPEG fuzz)

    def test_logo_solid_background_warns(self):
        f = self.d / "solid.png"
        Image.new("RGB", (400, 200), (200, 0, 0)).save(f)
        _, warn = ccd.prepare_logo(str(f), self.d)
        self.assertTrue(any("solid" in w for w in warn))

    def test_logo_greyscale_and_small_warning(self):
        f = self.d / "small.png"
        Image.new("RGBA", (120, 40), (255, 0, 0, 255)).save(f)
        im, warn = ccd.prepare_logo(str(f), self.d, greyscale=True)
        r, g, b, _ = im.getpixel((5, 5))
        self.assertTrue(r == g == b)
        self.assertTrue(any("blurry" in w for w in warn))

    def test_logo_missing_or_broken(self):
        with self.assertRaises(RuntimeError):
            ccd.prepare_logo(str(self.d / "nope.png"), self.d)
        bad = self.d / "bad.png"
        bad.write_bytes(b"not an image")
        with self.assertRaises(RuntimeError):
            ccd.prepare_logo(str(bad), self.d)

    def test_tall_logo_fits(self):
        f = self.d / "tall.png"
        Image.new("RGBA", (100, 400), (0, 0, 0, 255)).save(f)
        prs = Presentation(str(self.src))
        info = ccd.set_logo_and_email(prs, str(f), "TBA", 60, self.d)
        bl, bt, bw, bh = info["logo"]["bbox"]
        nl, nt, nw, nh = info["logo"]["placed"]
        self.assertTrue(nh <= bh and nw <= bw and nt >= bt)

    def test_keep_returns(self):
        prs = Presentation(str(self.src))
        spec = {"shop": "Oldshop", "bundle": "premium", "email": "TBA", "keep_returns": True}
        meta = {"source_slides": len(prs.slides), "old_names": [], "bundle": ccd.set_bundle(prs, "premium")}
        out = self.d / "keep.pptx"
        prs.save(out)
        self.assertFalse(ccd.is_hidden(Presentation(str(out)).slides[4]))
        self.assertNotIn("returns slides hidden", [c["check"] for c in ccd.run_checks(out, meta, spec)])


class ExportTest(CcdTest):
    def test_strip_hidden(self):
        out = self.d / "clean.pptx"
        left = ccd.strip_hidden(self.src, out)
        prs = Presentation(str(out))
        self.assertEqual(left, 4)  # 5 slides, one hidden bundles duplicate
        self.assertEqual(len(prs.slides), 4)
        self.assertFalse(any(ccd.is_hidden(s) for s in prs.slides))
        import zipfile
        names = zipfile.ZipFile(out).namelist()
        self.assertEqual(len([n for n in names if n.startswith("ppt/slides/slide")]), 4)


class ManualPdfTest(CcdTest):
    def _pdf(self, path, pages):
        from pypdf import PdfWriter
        w = PdfWriter()
        for _ in range(pages):
            w.add_blank_page(width=720, height=540)
        with open(path, "wb") as fh:
            w.write(fh)

    def deck_dir(self):
        d = self.d / "7S_CS_Newshop_BPost_v9"
        d.mkdir()
        pptx = d / f"{d.name}.pptx"
        pptx.write_bytes(self.src.read_bytes())
        return d, pptx

    def test_pptx_pdf_name_is_tidied_and_checked(self):
        d, pptx = self.deck_dir()
        self._pdf(d / f"{d.name}.pptx.pdf", 4)  # 4 visible slides in the fixture
        r = ccd.check_pdf(d, pptx)
        self.assertTrue(r["ok"], r)
        self.assertTrue((d / f"{d.name}.pdf").exists())
        self.assertFalse((d / f"{d.name}.pptx.pdf").exists())

    def test_hidden_slides_in_pdf_are_caught(self):
        d, pptx = self.deck_dir()
        self._pdf(d / f"{d.name}.pdf", 5)
        r = ccd.check_pdf(d, pptx)
        self.assertFalse(r["ok"])
        self.assertIn("hidden slides", r["problem"])

    def test_no_pdf_and_two_pdfs(self):
        d, pptx = self.deck_dir()
        self.assertEqual(ccd.check_pdf(d, pptx)["problem"], "no PDF yet")
        self._pdf(d / "a.pdf", 4)
        self._pdf(d / "b.pdf", 4)
        self.assertIn("several PDFs", ccd.check_pdf(d, pptx)["problem"])


class LinksTest(unittest.TestCase):
    def test_render_links(self):
        spec = {"shop": "Newshop", "bundle": "starter", "email": "TBA"}
        rows = [
            {"carrier": "bpost", "country": "BE", "problem": None,
             "folder": {"name": "BE-BPost/Newshop", "url": ccd.folder_link("F" * 33)},
             "files": [{"name": "7S_CS_Newshop_BPost_v9.pptx", "kind": "PPT", "url": ccd.file_link("A" * 33)},
                       {"name": "7S_CS_Newshop_BPost_v9.pdf", "kind": "PDF", "url": None}]},
            {"carrier": "CTT Express", "country": "ES", "problem": "no folder", "folder": None, "files": []},
        ]
        md, page, pending = ccd.render_links(spec, rows)
        self.assertEqual(pending, 1)
        self.assertIn("[7S_CS_Newshop_BPost_v9.pptx](https://drive.google.com/file/d/" + "A" * 33 + "/view)", md)
        self.assertIn("7S_CS_Newshop_BPost_v9.pdf (uploading)", md)
        self.assertIn("| CTT Express (ES) | not built: no folder |", md)
        self.assertIn('<a href="https://drive.google.com/drive/folders/' + "F" * 33 + '"', page)
        self.assertLess(md.index("bpost"), md.index("CTT"))

    def test_drive_id_rejects_non_drive(self):
        self.assertIsNone(ccd.drive_id(Path(__file__)))


class WindowsTest(CcdTest):
    """The Windows code paths, run on any system with the platform switched and PowerShell mocked."""

    def setUp(self):
        super().setUp()
        from unittest import mock
        self.mock = mock
        for name, val in (("IS_WIN", True), ("IS_MAC", False)):
            p = mock.patch.object(ccd, name, val)
            p.start()
            self.addCleanup(p.stop)

    def test_drive_root_on_drive_letter(self):
        phd = self.d / "My Drive" / "Parcel Help Desk"
        phd.mkdir(parents=True)
        with self.mock.patch.object(ccd, "drive_bases", return_value=[str(self.d / "nope"), str(self.d)]), \
                self.mock.patch.dict("os.environ", {}, clear=False):
            import os
            os.environ.pop("CCD_PARCEL_HELP_DESK", None)
            self.assertEqual(ccd.drive_root(), phd)

    def test_drive_bases_lists_g_first(self):
        self.assertEqual(ccd.drive_bases()[0], "G:\\")

    def test_powerpoint_ps_passes_paths_in_env(self):
        with self.mock.patch.object(ccd.subprocess, "run") as run:
            ccd.powerpoint_ps("pdf", Path("C:/a b/ä.pptx"), Path("C:/a b/ä.pdf"), timeout=5)
        cmd, kw = run.call_args.args[0], run.call_args.kwargs
        self.assertEqual(cmd[0], "powershell")
        self.assertIn("SaveAs($env:CCD_OUT, 32)", cmd[-1])
        self.assertIn("if (-not $running) { $app.Quit() }", cmd[-1])
        self.assertTrue(kw["env"]["CCD_IN"].endswith("ä.pptx"))
        self.assertNotIn("ä", cmd[-1])  # no path inside the script text

    def test_preview_uses_powerpoint_with_slide_aspect(self):
        out = self.d / "preview_slide1.png"

        def fake(kind, src, made, w, h, timeout):
            self.assertEqual(kind, "slide")
            self.assertEqual((w, h), (900, 675))  # 4:3 fixture
            Image.new("RGB", (w, h)).save(made, format="PNG")

        with self.mock.patch.object(ccd, "powerpoint_ps", side_effect=fake):
            self.assertEqual(ccd.preview(self.src, 1, out), out)
        self.assertTrue(out.exists())

    def test_svg_logo_goes_through_powerpoint(self):
        svg = self.d / "logo.svg"
        svg.write_text('<svg xmlns="http://www.w3.org/2000/svg"/>', encoding="utf-8")

        def fake(kind, src, png, w, timeout):
            self.assertEqual(kind, "logo")
            Image.new("RGB", (w, 400), "white").save(png)

        with self.mock.patch.object(ccd, "powerpoint_ps", side_effect=fake):
            self.assertTrue(ccd.render_vector_logo(svg, self.d).exists())

    def test_pdf_logo_and_pages_without_powerpoint(self):
        from pypdf import PdfWriter
        pdf = self.d / "logo.pdf"
        w = PdfWriter()
        w.add_blank_page(width=200, height=50)
        with open(pdf, "wb") as fh:
            w.write(fh)
        with self.mock.patch.object(ccd, "powerpoint_ps", side_effect=AssertionError("not needed")):
            png = ccd.render_vector_logo(pdf, self.d)
        with Image.open(png) as im:
            self.assertEqual(im.width, 1600)
        self.assertEqual(ccd.pdf_pages(pdf), 1)

    def test_links_need_ids_then_use_them(self):
        rows = [{"carrier": "bpost", "country": "BE", "problem": None,
                 "folder": {"name": "BE-BPost/Newshop", "url": None},
                 "files": [{"name": "x.pptx", "kind": "PPT", "key": "BE-BPost/Newshop/x.pptx", "url": None}]}]
        self.assertEqual(ccd.missing_ids(rows), ["BE-BPost/Newshop", "BE-BPost/Newshop/x.pptx"])
        self.assertIsNone(ccd.valid_id("not an id"))
        self.assertEqual(ccd.valid_id(" " + "A" * 33 + " "), "A" * 33)

    def test_collect_links_with_connector_ids(self):
        tdir = self.d / "BE-BPost" / "Newshop"
        tdir.mkdir(parents=True)
        (tdir / "7S_CS_Newshop_BPost_v9.pptx").write_bytes(b"x")
        plan = ccd.Plan(carrier="bpost", country="BE", folder="BE-BPost", target_dir=str(tdir))
        ids = {"BE-BPost/Newshop": "F" * 33, "BE-BPost/Newshop/7S_CS_Newshop_BPost_v9.pptx": "A" * 33}
        with self.mock.patch.object(ccd, "make_plan", return_value=[plan]):
            rows = ccd.collect_links({"shop": "Newshop"}, ids)
        self.assertEqual(rows[0]["folder"]["url"], ccd.folder_link("F" * 33))
        self.assertEqual(rows[0]["files"][0]["url"], ccd.file_link("A" * 33))
        self.assertEqual(ccd.missing_ids(rows), [])

    def test_spec_with_umlauts_is_utf8(self):
        f = self.d / "spec.json"
        f.write_bytes(json.dumps({"shop": "Süßwaren", "bundle": "starter", "carriers": [{"carrier": "bpost"}]},
                                 ensure_ascii=False).encode("utf-8"))
        self.assertEqual(ccd.load_spec(str(f))["shop"], "Süßwaren")


if __name__ == "__main__":
    unittest.main()
