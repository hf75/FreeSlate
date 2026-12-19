"""A test link records examples, never a conformance claim."""
import unittest
from iso_evidence import chapters, trace


class TestTrace(unittest.TestCase):
    sections = [dict(edition="1.7", clause="7.2.3", printedPage="13", kind="body"),
                dict(edition="2.0", clause="7.2.4", printedPage="23", kind="body")]
    row = dict(id="comment", pdf17="7.2.3", pdf20="7.2.4", role="reader", feature="syntax.objects",
               source="FreeSlate/Pdf/Syntax.cs", test="test_sample", obligation="Recognize a comment.")
    name = "test_one.Case.test_sample"

    def run_trace(self, *rules, ids=None, passed=()):
        return trace(rules, self.sections, {"syntax.objects"}, [self.name] if ids is None else ids, set(passed))

    def test_trace_distinguishes_open_and_executed_examples(self):
        other = dict(self.row, id="open", feature="-", source="-", test="-")
        result, errors = self.run_trace(self.row, other, passed=[self.name])
        self.assertFalse(errors)
        self.assertEqual(result["evidenceCounts"], {"open": 1, "examplePassed": 1})
        self.assertEqual(result["obligations"]["comment"]["locations"]["2.0"]["printedPage"], 23)
        result, errors = self.run_trace(dict(self.row, pdf17="-"))
        self.assertFalse(errors)
        self.assertEqual(result["evidenceCounts"], {"exampleDidNotPass": 1})
        self.assertEqual(result["sectionsWithoutDirectMapping"], {"1.7": ["7.2.3"], "2.0": []})

    def test_trace_rejects_broken_references(self):
        for change in (dict(pdf17="7.2.4"), dict(pdf20="-", pdf17="-"), dict(role="x"),
                       dict(feature="missing"), dict(source="../Missing.cs"), dict(test=""), dict(test="-")):
            with self.subTest(change=change):
                self.assertTrue(self.run_trace(dict(self.row, **change))[1])
        self.assertTrue(self.run_trace(self.row, self.row)[1])
        self.assertTrue(self.run_trace(self.row, ids=[])[1])
        self.assertTrue(self.run_trace(self.row, ids=[self.name, "test_two.Case.test_sample"])[1])

    def test_chapter_register_preserves_unmapped_siblings_and_open_rules(self):
        sections = [dict(edition="1.7", clause="7", printedPage="12", kind="body"),
                    *self.sections, dict(edition="1.7", clause="7.2.4", printedPage="13", kind="body"),
                    dict(edition="1.7", clause="B", printedPage="647", kind="normative")]
        rules = [self.row, dict(self.row, id="open", feature="-", source="-", test="-", pdf20="-"),
                 dict(self.row, id="annex", pdf17="B", pdf20="-", feature="-", source="-", test="-")]
        result, errors = trace(rules, sections, {"syntax.objects"}, [self.name], {self.name})
        self.assertFalse(errors)
        tables = [dict(edition="1.7", clause="7.2.3", table="1"),
                  dict(edition="2.0", clause="7.2.4", table="2")]
        older = chapters("1.7", sections, tables, result["obligations"])
        self.assertEqual(older["7"]["withoutMapping"], 2)
        self.assertEqual(older["7"]["withoutPassingExample"], 2)
        self.assertEqual(older["7"]["sections"]["7.2.3"]["tables"], ["1"])
        self.assertEqual(older["7"]["evidenceCounts"], {"examplePassed": 1, "open": 1})
        self.assertEqual(older["B"]["withoutMapping"], 0)
        self.assertEqual(older["B"]["withoutPassingExample"], 1)
        newer = chapters("2.0", sections, tables, result["obligations"])
        self.assertEqual(list(newer), ["7"])
        self.assertEqual(newer["7"]["sections"]["7.2.4"]["obligations"], ["comment"])
        self.assertEqual(newer["7"]["tables"], 1)
