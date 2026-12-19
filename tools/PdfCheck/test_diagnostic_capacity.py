"""Diagnostic capacity for large indexed files and incremental histories."""
import unittest
import test_pdf as core
import test_validation as checks
from test_revisions import update


def broken_streams(count,modern=False):
    damaged=core.stream(b"",b"/DL -1")
    return checks.base(extra={i+5:damaged for i in range(count)},v20=modern)


class TestDiagnosticCapacity(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=checks.TestValidation.validate

    def test_large_inspection_retains_each_distinct_object(self):
        for modern in (False,True):
            self.validate(broken_streams(2300,modern),"StreamDecodedLength")
            self.assertTrue(self.report["Completed"])
            self.assertEqual(self.report["OmittedIssues"],0)
            seen={i["ObjectNumber"] for i in self.report["Issues"] if i["Code"]=="StreamDecodedLength"}
            self.assertEqual(seen,set(range(5,2305)))

    def test_limits_keep_an_explicit_truncation_count(self):
        self.validate(broken_streams(8195),"StreamDecodedLength")
        self.assertEqual(len(self.report["Issues"]),8192)
        self.assertEqual(self.report["OmittedIssues"],3)
        self.assertFalse(self.report["Completed"])
        self.assertEqual(self.report["PagesExamined"],1)

    def test_history_has_a_separate_bounded_diagnostic_budget(self):
        original=broken_streams(2200)
        self.validate(update(original,size=2205),"StreamDecodedLength","PriorFileSyntax")
        self.assertTrue(self.report["Completed"])
        earlier,=self.report["HistoricalFiles"]
        self.assertTrue(earlier["Completed"])
        self.assertEqual(earlier["OmittedIssues"],0)
        self.assertEqual(len(earlier["Issues"]),2200)
