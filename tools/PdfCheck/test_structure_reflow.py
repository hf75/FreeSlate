"""ISO 32000 chapter 14.8.3, packing shaped content in logical axes."""
import json
import unittest

import test_pdf as core
from test_structure_layout import attrs, box, layout, run, structure


def sample(settings=b"", modern=True):
    return structure({
        6: (5, b"Document", b""),
        7: (6, b"P", attrs(settings)),
        8: (7, b"Span", b""),
        9: (7, b"P", attrs(b"/SpaceBefore 4 /SpaceAfter 6")),
        10: (7, b"Figure", attrs(b"/Placement /Before /Height 5")),
        11: (7, b"Figure", attrs(b"/Placement /Start /Width 14 /Height 15")),
    }, modern)


def contents(flow):
    return [entry["Box"]["Content"] for entry in flow["Items"]]


class TestStructureReflow(unittest.TestCase):
    setUp = core.TestImport.setUp

    def flow(self, data, runs, **options):
        return layout(self, data, Parent=7, Runs=runs, Reflow=True, **options)["Flow"]

    def test_packed_fragments_direct_text_and_forced_breaks(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                data = sample(b"/TextIndent 2 /LineHeight 10 /TextAlign /Justify /ColumnCount 2 /ColumnGap 3", modern)
                metric = {"FontSize": 8, "Baseline": 7}
                result = self.flow(data, [
                    run(7, 6, **metric),
                    run(8, 43, BreakOffsets=[8, 17, 29], **metric),
                    run(8, 9, EndLine=True, **metric),
                    run(8, 5, **metric),
                ], Area=box(0, 0, 63, 20))
                self.assertEqual(result["BlockSizes"], [20, 20])
                self.assertFalse(result["Overset"])
                fields = ("Run", "Area", "Line", "Offset", "Baseline")
                self.assertEqual([tuple(item[k] for k in fields) for item in result["Items"]], [
                    (0, 0, 0, 0, 7), (1, 0, 0, 0, 7), (1, 0, 1, 17, 17),
                    (2, 1, 2, 0, 7), (3, 1, 3, 0, 17),
                ])
                self.assertEqual(contents(result), [
                    box(2, 0, 6, 10), box(13, 0, 17, 10), box(0, 10, 26, 10),
                    box(33, 0, 9, 10), box(33, 10, 5, 10),
                ])

    def test_mixed_blocks_repack_in_next_reference_area(self):
        result = self.flow(sample(), [run(8, 17), run(9, b=9), run(8, 33, BreakOffsets=[15, 20])],
                           Areas=[box(0, 0, 40, 30), box(50, 20, 19, 20)])
        self.assertEqual(result["BlockSizes"], [23, 20])
        self.assertFalse(result["Overset"])
        self.assertEqual([item["Line"] for item in result["Items"]], [0, None, 1, 2])
        self.assertEqual(contents(result), [
            box(0, 0, 17, 10), box(0, 14, 40, 9), box(50, 20, 15, 10), box(50, 30, 18, 10),
        ])
        self.assertEqual(result["Items"][1]["Box"]["Allocation"], box(0, 10, 40, 13))
        result = self.flow(sample(), [run(9, b=12), run(9, b=11)],
                           Areas=[box(0, 0, 20, 20), box(30, 10, 30, 20)])
        self.assertEqual(contents(result), [box(0, 0, 20, 12), box(30, 10, 30, 11)])
        for item in result["Items"]:
            self.assertEqual(item["Box"]["Content"], item["Box"]["Allocation"])

    def test_axes_are_relative_to_containing_block(self):
        for mode in ("LrTb", "RlTb", "LrBt", "RlBt", "TbLr", "TbRl", "BtLr", "BtRl"):
            with self.subTest(mode=mode):
                data = sample(b"/WritingMode /" + mode.encode())
                result = self.flow(data, [run(8, 12, 4), run(8, 11, 6)], Area=box(7, 9, 20, 20))
                expected = []
                for width, height, before in [(12, 4, 0), (11, 6, 4)]:
                    a = 0 if mode[0] in "LT" else 20 - width
                    b = before if mode[2] in "LT" else 20 - before - height
                    expected.append(box(7+a, 9+b, width, height) if mode[0] in "LR"
                                    else box(7+b, 9+a, height, width))
                self.assertEqual(contents(result), expected)
                self.assertEqual(result["BlockSizes"], [10])

    def test_side_float_clearance_and_before_placement(self):
        data = sample()
        result = self.flow(data, [run(11), run(8, 24), run(10), run(8, 32)], Area=box(0, 0, 40, 40))
        self.assertFalse(result["Overset"])
        self.assertEqual(contents(result), [
            box(0, 5, 14, 15), box(14, 5, 24, 10), box(0, 0, 40, 5), box(0, 20, 32, 10),
        ])
        self.assertEqual(result["BlockSizes"], [30])

    def test_overset_and_invalid_breaks(self):
        data = sample()
        result = self.flow(data, [run(8, 50, BreakOffsets=[25, 30, 45])], Area=box(2, 3, 15, 10))
        self.assertTrue(result["Overset"])
        self.assertEqual([item["Offset"] for item in result["Items"]], [0, 25, 30, 45])
        self.assertEqual([rect["Width"] for rect in contents(result)], [25, 5, 15, 5])
        self.assertEqual(result["BlockSizes"], [40])
        path = self.out / "invalid-breaks.json"
        for obj, points in ((8, [0]), (8, [50]), (8, [13, 12]), (8, [12, 12]), (9, [12])):
            with self.subTest(obj=obj, points=points):
                options = dict(Parent=7, Runs=[run(obj, 50, BreakOffsets=points)], Reflow=True)
                path.write_text(json.dumps(options), encoding="utf-8")
                bad = core.probe("structure-layout", self.source, path, timeout=60)
                self.assertNotEqual(bad.returncode, 0)
                self.assertFalse(bad.stdout)
