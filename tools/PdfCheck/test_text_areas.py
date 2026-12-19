"""Physical selection for PDF 2.0 Annex O searches and ordinary page text."""
import json
import subprocess
import unittest

import test_pdf as core
from test_associated import version2
from test_document import page


def words(body=b"(word alpha) Tj", extra=b"", modern=True, cmap=None):
    cmd = b"BT /F 10 Tf 10 50 Td " + body + b" ET"
    obj = {3: page(b"/Resources << /Font << /F 5 0 R >> >> " + extra),
           5: b"<< /Type /Font /Subtype /Type1 /BaseFont /Courier" +
              (b" /ToUnicode 6 0 R" if cmap else b"") + b" >>"}
    if cmap:
        obj[6] = core.stream(b"begincmap 1 begincodespacerange <00> <ff> endcodespacerange 1 beginbfchar "
                             + cmap + b" endbfchar endcmap")
    return version2(obj, cmd) if modern else core.pdf(cmd, obj)


class TestTextAreas(unittest.TestCase):
    setUp = core.TestImport.setUp

    def areas(self, data, start, length, bad=False):
        self.source.write_bytes(data)
        run = subprocess.run([*core.CHECK, "text-areas", self.source, "1", str(start), str(length)],
                             capture_output=True, text=True, timeout=30)
        self.assertEqual(run.returncode, 2 if bad else 0, run.stderr)
        if not bad:
            return [(c["Left"], c["Top"], c["Width"], c["Height"]) for c in json.loads(run.stdout)]

    def test_cells_match_rise_horizontal_scale_and_rotated_crop(self):
        for modern in (False, True):
            plain = words(b"5 Ts 150 Tz (ABC) Tj", modern=modern)
            self.assertEqual(self.areas(plain, 1, 1), [(19, 27, 9, 10)])
            turned = words(b"(ABC) Tj", b"/Rotate 90 /UserUnit 2 /CropBox [5 5 110 75]", modern)
            self.assertEqual(self.areas(turned, 1, 1), [(86, 22, 20, 12)])

    def test_reversed_codes_keep_the_physical_cells_and_multi_unit_mapping(self):
        data = words(b"/ReversedChars BMC (ABC) Tj EMC", cmap=b"<42> <D83DDE000061>")
        self.assertEqual(self.areas(data, 0, 1), [(22, 32, 6, 10)])
        self.assertEqual(self.areas(data, 1, 3), [(16, 32, 6, 10)])
        self.assertEqual(self.areas(data, 3, 1), [(16, 32, 6, 10)])
        self.assertEqual(self.areas(data, 4, 1), [(10, 32, 6, 10)])

    def test_actual_text_substitution_tracks_physical_extent_and_empty_spans(self):
        data = words(b"/Span << /ActualText (Word) >> BDC (A) Tj "
                     b"/Span << /ActualText (inner) >> BDC (B) Tj EMC EMC "
                     b"/Span << /ActualText (noink) >> BDC EMC (Z) Tj")
        self.assertEqual(self.areas(data, 2, 1), [(10, 32, 6, 10), (16, 32, 6, 10)])
        self.assertEqual(self.areas(data, 4, 5), [])
        self.assertEqual(self.areas(data, 9, 1), [(22, 32, 6, 10)])

    def test_cell_selection_bounds_and_line_separators(self):
        data = words(b"(a) Tj 0 -18 Td (b) Tj")
        import os
        size = len(os.linesep)
        self.assertEqual(self.areas(data, 1, size), [])
        self.assertEqual(self.areas(data, 1+size, 1), [(10, 50, 6, 10)])
        self.assertEqual(self.areas(data, 2+size, 0), [])
        for start, length in ((-1, 1), (0, -1), (3+size, 0), (1, 2147483647)):
            self.areas(data, start, length, bad=True)
