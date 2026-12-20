"""Paired controls for merging ordinary PDF reports and explicit local rechecks."""
from collections import Counter
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

import quality_resources as audit


class ReplayTests(unittest.TestCase):
    def setUp(self):
        self.errors = Counter({("Error", "9.6.2.1", "font.requiredMetrics"): 2})
        self.rows = {
            "A": ("ViolationsFound", False, 2, 1, 8, 1, (), self.errors),
            "B": ("NoViolationsDetected", True, 3, 3, 12, 0, (), Counter()),
        }
        self.recheck = dict(hash="A", completed=True, pages=2, objects=8, omitted=0,
                            after="ViolationsFound", errors=2, limitations={})

    def test_denominator_includes_failures_and_unresolved_inputs(self):
        ordinary = audit.combined(self.rows, [])
        self.assertEqual((ordinary["completed"], ordinary["incomplete"], ordinary["pagesExamined"]), (1, 1, 4))
        merged = audit.combined(self.rows, [self.recheck])
        self.assertEqual(merged, dict(uniqueFiles=2, completed=2, incomplete=0, pagesExamined=5,
                                       objectsExamined=20, outcomes={"ViolationsFound": 1, "NoViolationsDetected": 1}))

    def test_no_missing_inputs_double_count_or_lowered_counts(self):
        with self.assertRaises(ValueError):
            audit.combined({}, [])
        with self.assertRaises(ValueError):
            audit.combined(self.rows, [self.recheck] * 2)
        for change in (dict(hash="C"), dict(pages=1), dict(objects=7), dict(after="NoViolationsDetected"),
                       dict(errors=1), dict(omitted=1), dict(limitations={"a": 1}),
                       dict(hash="B", pages=3, objects=12, completed=False)):
            with self.subTest(change=change), self.assertRaises(ValueError):
                audit.combined(self.rows, [dict(self.recheck, **change)])

    def test_completed_ordinary_is_crosschecked(self):
        for changed in (dict(pages=4), dict(omitted=1), dict(outcome="Incomplete"),
                        dict(codes={("Limitation", "7.4", "x"): 1}), dict(codes=self.errors)):
            values = dict(outcome="NoViolationsDetected", done=True, pages=3, examined=3,
                          objects=12, omitted=0, tips=(), codes={})
            values.update(changed)
            with self.subTest(changed=changed), self.assertRaises(ValueError):
                audit.combined({"B": tuple(values.values())}, [])

    def test_same_code_at_another_page_or_object_cannot_mask_loss(self):
        with tempfile.TemporaryDirectory() as working:
            root = Path(working).resolve()
            source = root / "fixture.pdf"
            source.write_bytes(b"fixture")
            issue = dict(Severity="Error", Clause="7.7.4", Code="tree", Page=1, ObjectNumber=7)
            report = dict(Outcome="ViolationsFound", Completed=True, PageCount=2, PagesExamined=2,
                          ObjectsExamined=8, OmittedIssues=0, NameRegistrationChecks=[], LocalFonts=[], Issues=[issue])
            original = dict(hash=audit.digest(source), relative=source.name, report=report)
            path = root / "reports.jsonl"
            path.write_text(json.dumps(original) + "\n", encoding="utf-8")
            evidence = audit.current_evidence([path], {original["hash"]})
            with self.assertRaises(ValueError):
                audit.current_evidence([path], {original["hash"], "unknown"})
            for change in (dict(Page=2), dict(ObjectNumber=8), dict(Clause="7.7.5")):
                changed = dict(issue, **change)
                with self.subTest(change=change), patch.object(audit.subprocess, "run") as run:
                    run.return_value.returncode = 1
                    run.return_value.stdout = json.dumps(dict(report, Issues=[changed, changed]))
                    with self.assertRaisesRegex(RuntimeError, "Lost"):
                        audit.check(original, root, None, "system", 8)
                    with self.assertRaisesRegex(RuntimeError, "Lost"):
                        audit.check(dict(original, report=dict(report, Issues=[])), root, None, "system", 8,
                                    evidence[original["hash"]])


if __name__ == "__main__":
    unittest.main()
