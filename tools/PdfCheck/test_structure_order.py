"""ISO 32000-2, 14.8.2.5.1 preserves paint order and semantic order."""
import unittest

import test_pdf as core
import test_document as doc
import test_validation as diag
from test_tagged_reading import simple


def linked(page_order, logical_order, modern):
    def item(num):
        return b"/P << /MCID %d >> BDC /Span << /ActualText (%d) >> BDC EMC EMC" % (num, num)
    return simple(
        b" ".join(map(item, page_order)),
        modern=modern,
        more={
            5: b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [0 [7 0 R 7 0 R]] >> >>",
            7: b"<< /S /P /Pg 3 0 R /P 6 0 R /K [%d %d] >>" % logical_order,
        },
    )


class TestStructureOrder(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate

    def test_compare_sequences_independent_of_mcid_numbering(self):
        for modern in (False, True):
            for page in ((1, 0), (0, 1)):
                for logical in ((0, 1), (1, 0)):
                    with self.subTest(modern=modern, page=page, logical=logical):
                        data = linked(page, logical, modern)
                        self.validate(data)
                        warnings = {row["Code"] for row in self.report["PortabilityAdvice"]}
                        self.assertEqual("TaggedOrder" in warnings, modern and page != logical)
                        result = self.inspect(data, "--assistive")
                        self.assertEqual(result["Text"], "%d%d" % page)
                        self.assertEqual(result["LogicalText"], "%d%d" % logical)
                        self.assertEqual(result["AssistiveContent"]["Text"], "%d%d" % logical)

    def test_empty_mark_and_annotation_follow_tree_order(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                data = simple(
                    b"/P << /MCID 0 >> BDC EMC /Span << /MCID 1 /ActualText (end) >> BDC EMC",
                    modern=modern, properties=b"/Annots [10 0 R]",
                    more={
                        5: b"<< /Type /StructTreeRoot /K 6 0 R /ParentTree << /Nums [0 [7 0 R 9 0 R] 1 8 0 R] >> >>",
                        6: b"<< /P 5 0 R /S /Document /K [7 0 R 8 0 R 9 0 R] >>",
                        8: b"<< /S /Annot /P 6 0 R /K << /Type /OBJR /Pg 3 0 R /Obj 10 0 R >> >>",
                        9: b"<< /S /P /Pg 3 0 R /P 6 0 R /K 1 >>",
                        10: b"<< /Type /Annot /Subtype /Text /Rect [2 2 3 3] /StructParent 1 /Contents (note) /P 3 0 R /AP << /N 11 0 R >> >>",
                        11: core.stream(b"0 0 1 1 re f", b"/Type /XObject /Subtype /Form /BBox [0 0 1 1] /Resources << >>"),
                    },
                )
                self.validate(data)
                result = self.inspect(data, "--assistive")
                order = result["Structure"][0]["Children"]
                self.assertEqual([x["Role"] for x in order], ["P", "Annot", "P"])
                self.assertEqual(result["Text"], "end")
                self.assertEqual("".join(result["LogicalText"].splitlines()), "noteend")
