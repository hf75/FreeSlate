"""Annex L corrected structure examples, including role-mapped elements."""
import unittest

import test_pdf as core
import test_document as doc
import test_tagged as tagged
from test_validation import base


def mapped(parent,child,repeat=False,second_root=False):
    root = b"[6 0 R 11 0 R]" if second_root else b"6 0 R"
    bottom = b"[10 0 R 11 0 R]" if repeat else b"10 0 R"
    tail = b"<< /S /Entry /P 9 0 R /NS 8 0 R >>"
    objects = {
        1:doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >>"),
        5:b"<< /Type /StructTreeRoot /K "+root+b" /Namespaces [7 0 R 8 0 R] >>",
        6:b"<< /S /Top /P 5 0 R /NS 8 0 R /K 9 0 R >>",
        7:b"<< /Type /Namespace /NS (http://iso.org/pdf2/ssn) >>",
        8:(b"<< /Type /Namespace /NS (urn:example:annex-l) /RoleMapNS "
           b"<< /Top [/Document 7 0 R] /Container [/"+parent+b" 7 0 R] /Entry [/"+child+b" 7 0 R] >> >>"),
        9:b"<< /S /Container /P 6 0 R /NS 8 0 R /K "+bottom+b" >>",
        10:tail}
    if repeat or second_root:
        objects[11] = b"<< /S /Top /P 5 0 R /NS 8 0 R >>" if second_root else tail
    return base(b"",objects,True)


class TestAnnexInclusion(unittest.TestCase):
    setUp = core.TestImport.setUp
    tree = tagged.TestTagged.tree
    diagnostics = tagged.TestTagged.diagnostics

    def test_inclusion_applies_to_mapped_parent_and_child(self):
        for parent,child in [(b"P",b"Table"),(b"Table",b"THead")]:
            self.assertEqual(self.diagnostics(mapped(parent,child)),set())
        self.assertIn("structure.relationship",self.diagnostics(mapped(b"Table",b"TD")))
        self.assertIn("structure.multiplicity",self.diagnostics(mapped(b"Table",b"THead",repeat=True)))
        self.assertIn("structure.documentRoot",self.diagnostics(mapped(b"P",b"Span",second_root=True)))

    def test_inclusion_corrected_warichu_punctuation(self):
        valid = ("P",("Warichu",("WP","Figure"),"WT",("WP","Figure")))
        self.assertEqual(self.tree(valid),set())
        invalid = ("P",("Warichu","WP",("WT","Figure"),"WP"))
        self.assertIn("structure.relationship",self.tree(invalid))
