"""Local regression checks on the two private DOC samples. No uploads."""
import hashlib
import sys
import tempfile
import unittest
from pathlib import Path

import olefile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from doc_layout import prepare, valid_preview


class LayoutTests(unittest.TestCase):
    def check_sample(self, name, expected, changed_stream):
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
                self.assertEqual(changed, [[changed_stream]])
            with self.assertRaises(ValueError):
                prepare(str(source), str(source))
        self.assertEqual(hashlib.sha256(source.read_bytes()).digest(), digest)

    def test_grouped_lecture_drawings(self):
        self.check_sample("1-2 лекция.doc", (2, 0, False), "0Table")

    def test_equation_book(self):
        self.check_sample("Казакша электр аппараттары КІТАП 27.10.doc", (0, 309, True), "WordDocument")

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
