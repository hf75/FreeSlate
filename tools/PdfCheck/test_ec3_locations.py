"""Trace EC3 insertions without dropping or silently reusing printed numbers."""
import unittest
from iso_evidence import corrections, rows


class TestEffectiveLocators(unittest.TestCase):
    def setUp(self):
        self.changes = rows("ec3-locations")
        self.sections = rows("sections")
        self.tables = rows("tables")
        self.entries = rows("ec3")

    def test_corrected_annex_numbers_and_supplemental_tables(self):
        self.assertEqual(corrections(self.changes,self.sections,self.tables,self.entries),[])
        owners = {r["table"]:r["clause"] for r in self.tables if r["edition"]=="2.0"}
        for k,v in {"24":"7.6.5.3","125a":"9.10.3","160":"12.3.5.3","323a":"13.6.4.7",
                    "352a":"14.6.1","357":"14.7.5.3","358":"14.7.5.4","359":"14.7.5.5",
                    "369":"14.8.4.7.4","409a":"14.13.5","L.1":"L","L.2":"L",
                    "O.1":"O.2.1","O.2":"O.2.2"}.items():
            self.assertEqual(owners[k],v)
        self.assertFalse({"O.3","O.4"} & owners.keys())
        self.assertEqual(len(owners),444)
        self.assertEqual(sum(r["edition"]=="1.7" for r in self.tables),392)

    def test_numbering_follows_the_original_editions_and_specific_ec3_changes(self):
        before = {r["clause"] for r in self.sections if r["edition"]=="1.7"}
        after = {r["clause"] for r in self.sections if r["edition"]=="2.0"}
        self.assertTrue({"7.6.4.3","14.7.4.2","14.7.4.4"} <= before)
        self.assertTrue({"7.6.5.3","7.6.5.4","12.3.5.3","14.7.5.5","14.8.4.7.3","14.8.4.7.4",
                         "3.xxx","3.yyy"} <= after)
        self.assertFalse({"12.3.6","14.7.5.1.1"} & after)
        self.assertEqual(sum(row["kind"]=="section" for row in self.changes),11)
        print_numbers = {(row["kind"],row["base"]):row["effective"] for row in self.changes if row["base"]!="-"}
        self.assertEqual(print_numbers["section","7.6.5.3"],"7.6.5.4")
        self.assertEqual(print_numbers["table","O.3"],"O.1")

    def test_dangling_and_ambiguous_corrections_are_rejected(self):
        change = next(x for x in self.changes if x["effective"]=="409a")
        for broken in ([], [change]*2, [dict(change,effective="500a")], [dict(change,supplement="1004")],
                       [dict(change,pdfPage="8550")], [dict(change,kind="section")], [dict(change,issue="")]):
            self.assertTrue(corrections(broken,self.sections,self.tables,self.entries))
