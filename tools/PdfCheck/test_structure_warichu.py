"""Standalone Warichu and transparent interlinear wrappers, Tables 339 and 369."""
import json
import unittest

import test_pdf as core
import test_tagged as tags
import test_validation as diag
from test_structure_layout import attrs, box, layout, run, structure


def inline(modern=True, ruby=False, wrapped=False, mode="LrTb"):
    ns = b" /NS 20 0 R" if modern else b""
    nodes = {
        6: (5, b"Document", attrs(b"/WritingMode /" + mode.encode()) + ns),
        7: (6, b"P", ns),
        8: (7, b"Ruby" if ruby else b"Warichu", ns),
    }
    parent = 8
    if wrapped:
        nodes[12] = (8, b"NonStruct", ns)
        parent = 12
    nodes[9] = (parent, b"RB" if ruby else b"WP", ns)
    if wrapped:
        nodes[13] = (parent, b"NonStruct", ns)
        nodes[14] = (13, b"NonStruct", ns)
    nodes[10] = (14 if wrapped else parent, b"RT" if ruby else b"WT", ns)
    if not ruby:
        nodes[11] = (parent, b"WP", ns)
    extra = {n: b"null" for n in range(9, 20 if modern else max(nodes)) if n not in nodes}
    if modern:
        extra[20] = b"<< /Type /Namespace /NS (http://iso.org/pdf2/ssn) >>"
    return structure(nodes, modern, root=b"/Namespaces [20 0 R]" if modern else b"", extra=extra)


def phrase():
    return ([run(9, 3, 12, Baseline=9)] + [run(10, width, 5, Baseline=4) for width in (2, 3, 7, 4)]
            + [run(11, 4, 10, Baseline=8)])


def mapped(mode, start, before, advance, height):
    positions = {}
    for axis, offset, length in ((mode[0], start, advance), (mode[2], before, height)):
        if axis in "LR":
            positions["Left"] = 10 + offset if axis == "L" else 70 - offset - length
            positions["Width"] = length
        else:
            positions["Top"] = 20 + offset if axis == "T" else 100 - offset - length
            positions["Height"] = length
    return positions


class TestStructureWarichu(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate
    diagnostics = tags.TestTagged.diagnostics
    tree = tags.TestTagged.tree

    def test_warichu_balances_two_lines_between_real_punctuation(self):
        for modern in (False, True):
            raw = inline(modern, wrapped=True)
            self.validate(raw)
            result = layout(self, raw, Parent=8, Runs=phrase(), Warichu=True, Area=box(0, 0, 18, 12))
            item = result["Warichu"]
            self.assertEqual(item["Size"], dict(Inline=18, Block=12))
            self.assertEqual((item["Baseline"], item["BreakAfter"], item["Overset"]), (9, 2, False))
            fragments = item["Fragments"]
            self.assertEqual([x["Index"] for x in fragments], list(range(6)))
            self.assertEqual([x["Role"] for x in fragments], ["WP", "WT", "WT", "WT", "WT", "WP"])
            self.assertEqual([x["Line"] for x in fragments], [None, 0, 0, 1, 1, None])
            self.assertEqual([x["Bounds"] for x in fragments], [
                box(0, 0, 3, 12), box(6, 1, 2, 5), box(8, 1, 3, 5),
                box(3, 6, 7, 5), box(10, 6, 4, 5), box(14, 1, 4, 10)])
            self.assertEqual(result["Line"]["Boxes"][0]["Content"], box(0, 0, 18, 12))

    def test_author_break_and_warichu_overset(self):
        chosen = layout(self, inline(), Parent=8, Runs=phrase(), Warichu=True,
                        WarichuBreakAfter=1, Area=box(1, 3, 19, 18))["Warichu"]
        self.assertEqual(chosen["BreakAfter"], 1)
        self.assertEqual(chosen["Size"], dict(Inline=21, Block=12))
        self.assertTrue(chosen["Overset"])
        self.assertEqual([x["Line"] for x in chosen["Fragments"]], [None, 0, 1, 1, 1, None])
        self.assertEqual(chosen["Fragments"][1]["Bounds"], box(10, 4, 2, 5))
        self.assertEqual(chosen["Fragments"][5]["Bounds"], box(18, 4, 4, 10))

    def test_warichu_logical_edges_in_all_eight_directions(self):
        for mode in ("LrTb", "RlTb", "LrBt", "RlBt", "TbLr", "TbRl", "BtLr", "BtRl"):
            with self.subTest(direction=mode):
                output = layout(self, inline(mode=mode), Parent=8, Runs=phrase(), Warichu=True,
                                Area=box(10, 20, 60, 80))["Warichu"]
                self.assertEqual([p["Bounds"] for p in output["Fragments"]], [
                    mapped(mode, *values) for values in ((0, 0, 3, 12), (6, 1, 2, 5), (8, 1, 3, 5),
                                                         (3, 6, 7, 5), (10, 6, 4, 5), (14, 1, 4, 10))])

    def test_wrappers_preserve_interlinear_order_and_direct_containment_rules(self):
        for modern in (False, True):
            data = inline(modern, ruby=True, wrapped=True)
            self.validate(data)
            ruby = layout(self, data, Parent=8, Ruby=True, Runs=[run(9, 12, 12), run(10, 4, 5)])["Ruby"]
            self.assertEqual([row["Role"] for row in ruby["Fragments"]], ["RB", "RT"])
            for role, valid, code in (("Ruby", ("RB", "RT"), "structure.rubySequence"),
                                      ("Warichu", ("WP", "WT", "WP"), "structure.warichuSequence")):
                nested = ("NonStruct", valid[0], ("NonStruct", *valid[1:]))
                self.assertEqual(self.tree(("P", (role, nested)), pdf2=modern), set())
                malformed = ("NonStruct", valid[1], ("NonStruct", valid[0], *valid[2:]))
                self.assertIn(code, self.tree(("P", (role, malformed)), pdf2=modern))
        self.assertEqual(self.tree(("P", ("Warichu", ("WP", "Figure"), "WT", "WP"))), set())
        self.assertIn("structure.relationship", self.tree(("P", ("Warichu", "WP", ("WT", "Figure"), "WP"))))

    def test_refuse_missing_components_and_nonexistent_breaks(self):
        self.source.write_bytes(inline())
        path = self.out / "warichu.json"
        units = phrase()
        for runs, after in ((units[1:], None), (units[:-1], None), (units, 0), (units, 4),
                            (units[:2] + units[-1:], None), (units[::-1], None),
                            ([dict(units[0], BreakOffsets=[1])] + units[1:], None)):
            path.write_text(json.dumps(dict(Parent=8, Runs=runs, Warichu=True, WarichuBreakAfter=after)))
            result = core.probe("structure-layout", self.source, path, timeout=30)
            self.assertEqual(result.returncode, 2, result.stderr)
