"""Shaped ruby runs, comment styles and metric-driven glyph placement."""
import unittest

import test_pdf as core
from test_structure_layout import attrs, box, layout, run, structure


def compose(case, mode=b"LrTb", base=(30,), note=(4, 4), base_style=b"", note_style=b"",
            modern=True, punct=False, **options):
    source = structure({
        6: (5, b"Document", attrs(b"/WritingMode /" + mode)),
        7: (6, b"P", b""),
        8: (7, b"Ruby", b""),
        9: (8, b"RB", attrs(base_style)),
        **({10: (8, b"RP", b"")} if punct else {}),
        11 if punct else 10: (8, b"RT", attrs(note_style)),
        **({12: (8, b"RP", b"")} if punct else {}),
    }, modern=modern)
    runs = [run(9, i, 12, Baseline=9) for i in base]
    if punct:
        runs.append(run(10, 2, 10, Baseline=8))
    runs.extend(run(11 if punct else 10, i, 5, Baseline=4) for i in note)
    if punct:
        runs.append(run(12, 3, 10, Baseline=8))
    args = dict(Parent=8, Runs=runs, Ruby=True, First=False, Last=False, Area=box(0, 0, 100, 50))
    return layout(case, source, **(args | options))


class TestStructureRuby(unittest.TestCase):
    setUp = core.TestImport.setUp

    def test_shorter_ruby_line_alignment_and_edges(self):
        for style, first, last, expected in [
            (b"/RubyAlign /Start", False, False, [0, 4]),
            (b"/RubyAlign /End", False, False, [22, 26]),
            (b"/RubyAlign /Center", False, False, [11, 15]),
            (b"/RubyAlign /Justify", False, False, [0, 26]),
            (b"", False, False, [5.5, 20.5]),
            (b"", True, False, [0, 15]),
            (b"", False, True, [11, 26]),
        ]:
            with self.subTest(style=style, first=first, last=last):
                data = compose(self, note_style=style, First=first, Last=last, punct=True, Reflow=True)
                ruby = data["Ruby"]
                self.assertEqual((ruby["Position"], ruby["Baseline"], ruby["Overset"]), ("Before", 14, False))
                self.assertEqual([x["Index"] for x in ruby["Fragments"]], [0, 2, 3])
                self.assertEqual([x["Bounds"] for x in ruby["Fragments"]],
                                 [box(0, 5, 30, 12)] + [box(i, 0, 4, 5) for i in expected])
                self.assertEqual(data["Line"]["Boxes"][0]["Content"], box(0, 0, 30, 17))
                self.assertEqual(len(data["Flow"]["Items"]), 1)

    def test_shorter_base_vertical_and_reverse_progression(self):
        for mode, modern, expected in [
            (b"TbRl", False, [box(88, 14, 12, 6), box(83, 0, 5, 20)]),
            (b"RlTb", True, [box(80, 0, 6, 12), box(80, 12, 20, 5)]),
            (b"BtLr", True, [box(0, 30, 12, 6), box(12, 30, 5, 20)]),
        ]:
            with self.subTest(mode=mode):
                ruby = compose(self, mode=mode, base=(6,), note=(20,), modern=modern,
                               base_style=b"/RubyAlign /End", note_style=b"/RubyAlign /Start /RubyPosition /After")["Ruby"]
                self.assertEqual(ruby["Baseline"], 9)
                self.assertEqual([x["Bounds"] for x in ruby["Fragments"]], expected)

    def test_inline_ruby_retains_punctuation_and_baseline(self):
        ruby = compose(self, punct=True, note_style=b"/RubyPosition /Inline", Area=box(0, 0, 40, 30))["Ruby"]
        self.assertEqual([x["Role"] for x in ruby["Fragments"]], ["RB", "RP", "RT", "RT", "RP"])
        self.assertEqual([x["Bounds"] for x in ruby["Fragments"]],
                         [box(0, 0, 30, 12), box(30, 1, 2, 10), box(32, 5, 4, 5),
                          box(36, 5, 4, 5), box(40, 1, 3, 10)])
        self.assertEqual(ruby["Size"], dict(Inline=43, Block=12))
        self.assertTrue(ruby["Overset"])

    def test_warichu_balanced_or_selected_split(self):
        for split, expected, width in [(None, [0, 0, 1, 1], 43), (1, [0, 1, 1, 1], 47)]:
            with self.subTest(split=split):
                item = compose(self, punct=True, note=(4,) * 4, modern=False,
                               note_style=b"/RubyPosition /Warichu", WarichuBreakAfter=split)["Ruby"]
                self.assertEqual(item["Size"], dict(Inline=width, Block=12))
                rt = [x for x in item["Fragments"] if x["Role"] == "RT"]
                self.assertEqual([x["Line"] for x in rt], expected)
                self.assertEqual([x["Bounds"]["Top"] for x in rt], [1 + i * 5 for i in expected])
                self.assertEqual(item["Fragments"][-1]["Bounds"], box(width - 3, 1, 3, 10))

    def test_glyph_orientation_selects_metrics_and_script_baseline(self):
        data = structure({6: (5, b"Document", b""), 7: (6, b"P", attrs(b"/WritingMode /TbRl")),
                          8: (7, b"Span", attrs(b"/GlyphOrientationVertical -90")),
                          9: (7, b"Span", attrs(b"/GlyphOrientationVertical 180")),
                          10: (6, b"P", attrs(b"/WritingMode /TbLr"))})
        for full, alt in ((False, False), (True, False), (True, True)):
            glyph = dict(HorizontalAdvance=6, VerticalAdvance=10, HorizontalAlignment=7,
                         VerticalAlignment=2, FullWidth=full, VerticalAlternate=alt)
            result = layout(self, data, Area=box(0, 0, 40, 30), Glyph=glyph, GlyphBaseline=11)
            rows = {r["ObjectNumber"]: r["Glyph"] for r in result["Elements"]}
            self.assertEqual(rows[6]["Bounds"], box(0, 4, 6, 10))
            self.assertEqual(rows[7]["Angle"], 0 if full else 90)
            self.assertEqual(rows[7]["UseVerticalForm"], alt)
            self.assertEqual(rows[7]["Advance"], 10 if full else 6)
            self.assertEqual(rows[7]["Bounds"], box(25, 0, 6, 10) if full else box(26, 0, 10, 6))
            self.assertEqual(rows[8]["Bounds"], box(22, 0, 10, 6))
            self.assertEqual(rows[9]["Bounds"], box(27, 0, 6, 10))
            self.assertEqual(rows[10]["Bounds"], box(7, 0, 6, 10) if full else box(8, 0, 10, 6))


if __name__ == "__main__":
    unittest.main()
