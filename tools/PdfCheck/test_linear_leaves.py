"""Annex F page groups must work without inheriting entries from the page tree."""
import re
import unittest

import test_pdf as core
from test_linear_layout import layout
import test_validation as diag


def inherited(key, value, leaf=None):
    data = layout()
    if leaf is not None:
        start = data.index(b"\n%d 0 obj\n"%leaf)
        end = data.index(b"\nendobj",start)
        blank = b"/"+key+b" "+value
        assert blank in data[start:end]
        data = data[:start]+data[start:end].replace(blank,b" "*len(blank))+data[end:]
    insertion = b"/"+key+b" "+value+b" "
    # The tree is the very last indirect object. Extending it moves only
    # the main index, not any of the object offsets or hint fields.
    data = data.replace(b"/Type /Pages ",b"/Type /Pages "+insertion)
    def adjust(m):
        return m[1]+b"%010d"%(int(m[2])+len(insertion))
    return re.sub(rb"(/(?:Prev|T|L) )(\d{10})",adjust,data)


class TestLinearLeaves(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate

    def test_linearized_page_inheritance(self):
        for leaf,key,value,clause in [(9,b"MediaBox",b"[0 0 120 90]","F.3.7"),
                                      (9,b"Resources",b"<< >>","F.3.7"),
                                      (1,b"MediaBox",b"[0 0 120 90]","F.3.10")]:
            with self.subTest(leaf=leaf,key=key):
                issues = self.validate(inherited(key,value,leaf),"LinearPageAttribute")
                self.assertEqual(issues["LinearPageAttribute"]["Clause"],clause)
                self.assertFalse(any(c in issues for c in ("LinearMainPosition","LinearHintOrder","LinearDependency")))

    def test_linearized_optional_inheritance(self):
        for key,value in ((b"CropBox",b"[0 0 60 60]"),(b"Rotate",b"90")):
            self.validate(inherited(key,value),"LinearPageAttribute")
            issues = [i for i in self.report["Issues"] if i["Code"]=="LinearPageAttribute"]
            self.assertCountEqual([i["Clause"] for i in issues],["F.3.7","F.3.10","F.3.10"])
