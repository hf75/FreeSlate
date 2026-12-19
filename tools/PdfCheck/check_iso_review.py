"""Independent integrity checks for the manual crosswalk. No source PDFs required."""
import unittest

import iso_review as review


class TestCrosswalk(unittest.TestCase):
    def setUp(self):
        self.items = [dict(edition="2.0",clause="7",item=str(i),source=src)
                      for i,src in enumerate(["print","struck","deletion","insertion","caption"],1)]
        self.rules = [{"id":"abc","pdf17":"-","pdf20":"7"},{"id":"old","pdf17":"7","pdf20":"-"}]
        self.record = dict(edition="2.0",clause="7",items="1,4-5",disposition="example",rules="abc",
                           observation="A linked case")

    def test_select_individual_ranges_and_keep_unreviewed(self):
        items,claims = review.audit(self.items,[self.record],self.rules)
        summary = review.chapter_data(items,claims)
        self.assertEqual(summary["2.0","7"],{"total":5,"example":3,"unreviewed":2})
        retired = dict(self.record,items="2-3",disposition="replaced",rules="-")
        items,claims = review.audit(self.items,[retired,self.record],self.rules)
        self.assertEqual(review.chapter_data(items,claims)["2.0","7"]["replaced"],2)

    def test_ranges_are_strict_and_disjoint(self):
        for run in ("0","-1","1-0","3-1","1-2,2","4,1","1,,3","1,02","1,","1-100002",""):
            with self.subTest(run=run), self.assertRaises(ValueError):
                list(review.indices(run))
        with self.assertRaisesRegex(ValueError,"repeated assignment"):
            review.audit(self.items,[self.record,dict(self.record,items="4")],self.rules)

    def test_wrong_edition_missing_locations_and_deleted_markers(self):
        for patch in (dict(items="0"),dict(items="2"),dict(items="3"),dict(items="9"),dict(items="1-9"),
                      dict(edition="1.7"),dict(clause="8"),dict(rules="old"),dict(rules="abc,abc"),
                      dict(rules="-"),dict(rules="absent"),dict(disposition="replaced"),
                      dict(disposition="passed"),dict(observation=" ")):
            with self.subTest(patch=patch), self.assertRaises(ValueError):
                review.audit(self.items,[dict(self.record,**patch)],self.rules)

    def test_reject_shifted_and_duplicated_positions(self):
        for items in ([],self.items[1:],self.items[:2]+self.items):
            with self.assertRaises(ValueError):
                review.audit(items,[],self.rules)


if __name__=="__main__":
    unittest.main()
