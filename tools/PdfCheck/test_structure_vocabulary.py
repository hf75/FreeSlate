"""Annex M and 14.8.6. Standard vocabularies, independent of file version."""
import json
import unittest

import test_pdf as core
import test_document as doc
from test_validation import base

OLD = "http://iso.org/pdf/ssn"
NEW = "http://iso.org/pdf2/ssn"
COMMON = ("Document Part Sect Div NonStruct H H1 H2 H3 H4 H5 H6 P L LI Lbl LBody Table TR TH TD "
          "THead TBody TFoot Caption Span Link Annot Ruby RB RT RP Warichu WT WP Figure Formula Form").split()
LEGACY = "Art BlockQuote TOC TOCI Index Private Quote Note Reference BibEntry Code".split()
MODERN = "DocumentFragment Aside Title FENote Sub Em Strong Artifact H7 H99 H2147483648".split()
INVALID = "H0 H00 H01 Hn H-1 H9x H+8 h1 INDEX Emphasis Paragraph ArtI".split()


def vocabulary(tests, modern=True, namespaces=True, mappings=None, default=None):
    """Individually identifiable children. Inclusion diagnostics are orthogonal to vocabulary."""
    names = [OLD,NEW,"urn:custom"]
    items = {
        1:doc.catalog(b"/StructTreeRoot 5 0 R /MarkInfo << /Marked true >> /Lang (en)"),
        5:b"<< /Type /StructTreeRoot /K 6 0 R " + (b"/Namespaces [7 0 R 8 0 R 9 0 R] " if namespaces else b"")
          + (b"/RoleMap << "+default+b" >> " if default else b"") + b">>"}
    if namespaces:
        for i,ns in enumerate(names,7):
            roles = (mappings or {}).get(ns, b"")
            items[i] = b"<< /Type /Namespace /NS ("+ns.encode()+b") "+(
                b"/RoleMapNS << "+roles+b" >> " if roles else b"")+b">>"
    start = 10 if namespaces else 7
    items[6] = (b"<< /Type /StructElem /P 5 0 R /S /Document /K [" +
                b" ".join(b"%d 0 R" % n for n in range(start,start+len(tests))) + b"] >>")
    for n,(role,ns) in enumerate(tests,start):
        space = b" /NS %d 0 R" % (7+names.index(ns)) if ns else b""
        items[n] = b"<< /Type /StructElem /P 6 0 R /S /"+role.encode()+space+b" >>"
    return base(b"",items,modern),start


class TestStructureVocabulary(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect

    def types(self, data, start):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertTrue(proc.stdout,proc.stderr)
        report = json.loads(proc.stdout)
        self.assertEqual(report["OmittedIssues"],0)
        return {issue["ObjectNumber"]-start for issue in report["Issues"] if issue["Code"]=="structure.type"}

    def test_explicit_and_default_vocabulary_differences(self):
        names = COMMON+LEGACY+MODERN+INVALID
        for ns,modern in ((None,False),(None,True),(OLD,True),(NEW,True)):
            with self.subTest(ns=ns,version=modern):
                data,start = vocabulary([(role,ns) for role in names],modern,ns is not None)
                valid = set(COMMON+(MODERN if ns==NEW else LEGACY))
                failures = self.types(data,start)
                self.assertEqual({names[i] for i in failures},set(names)-valid)
                rows = self.inspect(data)["Structure"][0]["Children"]
                self.assertEqual([(r["Role"],r["Namespace"]) for r in rows],[(s,ns or OLD) for s in names])

    def test_mapped_vocabulary_and_source_namespace_survive(self):
        # Exercise every name in the symmetric difference in one mixed hierarchy.
        names = [(n,OLD) for n in LEGACY]+[(n,NEW) for n in MODERN]
        mappings = b" ".join(b"/Role%d [/%s %d 0 R]" % (i,n.encode(),7 if ns==OLD else 8)
                             for i,(n,ns) in enumerate(names))
        labels = [("Role%d"%i,"urn:custom") for i in range(len(names))]
        data,start = vocabulary(labels,mappings={"urn:custom":mappings})
        self.assertFalse(self.types(data,start))
        rows = self.inspect(data)["Structure"][0]["Children"]
        self.assertEqual([(r["SourceRole"],r["SourceNamespace"]) for r in rows],labels)
        self.assertEqual([(r["Role"],r["Namespace"]) for r in rows],names)

    def test_global_mapping_is_not_an_explicit_namespace_map(self):
        tests = [("Entry",None),("Entry",OLD),("Entry",NEW),("Entry","urn:custom")]
        data,start = vocabulary(tests,mappings={NEW:b"/Entry [/Strong 8 0 R]",
                                               "urn:custom":b"/Entry /Entry"},default=b"/Entry /Code")
        self.assertEqual(self.types(data,start),{1})
        rows = self.inspect(data)["Structure"][0]["Children"]
        self.assertEqual([(r["Role"],r["Namespace"]) for r in rows],
                         [("Code",OLD),("Entry",OLD),("Strong",NEW),("Code",OLD)])


if __name__ == "__main__":
    unittest.main()
