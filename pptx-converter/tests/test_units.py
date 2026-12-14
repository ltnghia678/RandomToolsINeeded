import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

import numpy as np
import pymupdf

from pptxconv import pdfops
from pptxconv.engine import collect_files
from pptxconv.fontinv import norm
from pptxconv.ranges import RangeError, parse_range
from pptxconv.verify import diff_words, ssim, words_of


class Ranges(unittest.TestCase):
    def test_basic(self):
        self.assertEqual(parse_range("1-5, 8, 10", 12), [1, 2, 3, 4, 5, 8, 10])
        self.assertEqual(parse_range("", 3), [1, 2, 3])
        self.assertEqual(parse_range("all", 3), [1, 2, 3])
        self.assertEqual(parse_range("7-", 9), [7, 8, 9])
        self.assertEqual(parse_range("-2", 9), [1, 2])
        self.assertEqual(parse_range("2-4, 3, 99", 5), [2, 3, 4])

    def test_errors(self):
        for bad in ("abc", "5-2", "50-60"):
            with self.assertRaises(RangeError):
                parse_range(bad, 10)


class Fonts(unittest.TestCase):
    def test_norm(self):
        for a, b in (("Arial-BoldMT", "Arial"), ("ArialMT", "Arial"), ("TimesNewRomanPS-BoldMT", "Times New Roman"),
                     ("ABCDEF+Calibri-Bold", "Calibri"), ("NotoSans-Regular", "Noto Sans"),
                     ("Calibri-Light", "Calibri Light")):
            self.assertEqual(norm(a), norm(b), (a, b))
        self.assertNotEqual(norm("Calibri"), norm("Calibri Light"))


class TextDiff(unittest.TestCase):
    def test_diacritics_detected(self):
        exp = words_of("Cộng hòa xã hội chủ nghĩa Việt Nam")
        got = words_of("Cong hòa xã hội chủ nghĩa Viet Nam")
        missing, changed, _ = diff_words(exp, got)
        self.assertEqual(missing, [])
        self.assertEqual({a for a, _ in changed}, {"cộng", "việt"})

    def test_nfd_equals_nfc(self):
        import unicodedata
        s = "Đặng Thị Ngọc Ánh"
        self.assertEqual(words_of(s), words_of(unicodedata.normalize("NFD", s)))

    def test_missing(self):
        missing, changed, _ = diff_words(words_of("một hai ba"), words_of("một ba"))
        self.assertEqual(missing, ["hai"])
        self.assertEqual(changed, [])


class Ssim(unittest.TestCase):
    def test_identity_and_difference(self):
        rng = np.random.default_rng(1)
        a = rng.integers(0, 255, (120, 200)).astype(np.uint8)
        self.assertAlmostEqual(ssim(a, a), 1.0, places=6)
        self.assertLess(ssim(a, 255 - a), 0.3)


def _make_master(n=7, path=None):
    d = pymupdf.open()
    for i in range(n):
        p = d.new_page(width=960, height=540)
        p.insert_text((50, 100), f"Slide {i + 1}", fontsize=40)
    d.save(str(path))
    d.close()


class Layouts(unittest.TestCase):
    def test_layouts(self):
        with tempfile.TemporaryDirectory() as t:
            t = Path(t)
            m = t / "m.pdf"
            _make_master(7, m)
            cases = [("slides", "native", 7, (960, 540)), ("slides", "A4", 7, (842, 595)),
                     ("handout2", "A4", 4, (595, 842)), ("handout3", "Letter", 3, (612, 792)),
                     ("handout4", "A4", 2, (595, 842)), ("handout6", "A4", 2, (595, 842)),
                     ("handout9", "A4", 1, (595, 842))]
            for layout, paper, pages, size in cases:
                out = t / f"{layout}-{paper}.pdf"
                n = pdfops.build_pdf(m, None, list(range(1, 8)), layout, "auto", paper, True, out)
                d = pymupdf.open(out)
                self.assertEqual(n, pages, layout)
                self.assertEqual((round(d[0].rect.width), round(d[0].rect.height)), size, layout)
                d.close()
            # page selection
            out = t / "sel.pdf"
            pdfops.build_pdf(m, None, [2, 5], "slides", "auto", "native", False, out)
            d = pymupdf.open(out)
            self.assertEqual(d.page_count, 2)
            self.assertIn("Slide 5", d[1].get_text())
            d.close()

    def test_images(self):
        with tempfile.TemporaryDirectory() as t:
            t = Path(t)
            m = t / "m.pdf"
            _make_master(12, m)
            files = pdfops.export_images(m, [1, 3, 12], t / "o", "jpeg", 640, 80, 12)
            self.assertEqual([f.name for f in files], ["Slide01.jpg", "Slide03.jpg", "Slide12.jpg"])
            from PIL import Image
            self.assertEqual(Image.open(files[0]).size, (640, 360))


class Collect(unittest.TestCase):
    def test_collect_skips_lock_files_and_recurses(self):
        with tempfile.TemporaryDirectory() as t:
            t = Path(t)
            (t / "sub").mkdir()
            for n in ("a.pptx", "~$a.pptx", "sub/Bài giảng.PPTX", "x.txt"):
                (t / n).write_bytes(b"x")
            self.assertEqual(len(collect_files([t], True)), 2)
            self.assertEqual(len(collect_files([t], False)), 1)


if __name__ == "__main__":
    unittest.main()
