"""Local regression checks on the two private DOC samples. No uploads."""
import hashlib
import sys
import tempfile
import unittest
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile

import olefile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from doc_layout import prepare, valid_preview
from docx_layout import optimize, grayscale_png, valid_wmf


class LayoutTests(unittest.TestCase):
    def check_sample(self, name, expected, *changed_streams):
        source = ROOT / "Тест" / name
        digest = hashlib.sha256(source.read_bytes()).digest()
        with tempfile.TemporaryDirectory() as work:
            copy = Path(work) / "layout.doc"
            self.assertEqual(prepare(str(source), str(copy)), expected)
            with olefile.OleFileIO(str(source)) as before, olefile.OleFileIO(str(copy)) as after:
                self.assertEqual(before.listdir(), after.listdir())
                changed = []
                for entry in before.listdir():
                    old = before.openstream(entry).read()
                    new = after.openstream(entry).read()
                    if new != old:
                        self.assertEqual(len(new), len(old))
                        changed.append(entry)
                        if entry == ["WordDocument"]:
                            changes = [(a, b) for a, b in zip(old, new) if a != b]
                            self.assertEqual(changes, [(1, 0)] * (2 * expected[1]))
                self.assertCountEqual(changed, [[stream] for stream in changed_streams])
            with self.assertRaises(ValueError):
                prepare(str(source), str(source))
        self.assertEqual(hashlib.sha256(source.read_bytes()).digest(), digest)

    def test_grouped_lecture_drawings(self):
        self.check_sample("1-2 лекция.doc", (2, 0, False, 0), "0Table")

    def test_equation_book(self):
        self.check_sample("Казакша электр аппараттары КІТАП 27.10.doc", (0, 309, True, 6), "WordDocument", "Data")

    def test_xml_book(self):
        source = ROOT / "Тест" / "Казакша электр аппараттары КІТАП 27.10.docx"
        digest = hashlib.sha256(source.read_bytes()).digest()
        with tempfile.TemporaryDirectory() as work:
            target = Path(work) / "layout.docx"
            self.assertEqual(optimize(source, target), (309, 6))
            with ZipFile(source) as original, ZipFile(target) as result:
                xml = result.read("word/document.xml")
                ElementTree.fromstring(xml)
                self.assertNotIn(b'ProgID="Equation.3"', xml)
                for tag in [b"<w:tbl>", b"<v:imagedata ", b"<w:drawing>", b"<w:t>"]:
                    self.assertEqual(xml.count(tag), original.read("word/document.xml").count(tag))
                for name in original.namelist():
                    if name.endswith(".wmf"):
                        self.assertEqual(original.read(name), result.read(name))
                        self.assertFalse(valid_wmf(original.read(name)[:-1]))
                    if name + ".png" in result.namelist():
                        raw = bytearray(original.read(name))
                        self.assertEqual(grayscale_png(raw), result.read(name + ".png"))
                        raw[228] = 127
                        self.assertIsNone(grayscale_png(raw))
                for rel in ElementTree.fromstring(result.read("word/_rels/document.xml.rels")):
                    if rel.get("Type").endswith("/image"):
                        self.assertIn("word/" + rel.get("Target"), result.namelist())
        self.assertEqual(hashlib.sha256(source.read_bytes()).digest(), digest)

    def test_ordinary_docx_untouched(self):
        with tempfile.TemporaryDirectory() as work:
            target = Path(work) / "layout.docx"
            self.assertEqual(optimize(ROOT / "fixtures" / "hosted-formula.docx", target), (0, 0))
            self.assertFalse(target.exists())

    def test_damaged_preview_keeps_object(self):
        with olefile.OleFileIO(str(ROOT / "Тест" / "Казакша электр аппараттары КІТАП 27.10.doc")) as doc:
            data = bytearray(doc.openstream("Data").read())
        pic = 0x1d44  # First Equation.3 picture in this fixture.
        self.assertTrue(valid_preview(data, pic))
        self.assertFalse(valid_preview(data[:pic + 100], pic))
        data[data.index(b"\x60\x21\x1b\xf0", pic) + 58] ^= 1
        self.assertFalse(valid_preview(data, pic))


if __name__ == "__main__":
    unittest.main()
