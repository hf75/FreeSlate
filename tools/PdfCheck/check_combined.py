"""Self-tests for the cross-cutting register. Run separately from the PDF regression."""
import unittest

import iso_combined as combined


class Crosschecks(unittest.TestCase):
    def setUp(self):
        self.rules = combined.rows("requirements")
        _,self.claims = combined.audit(combined.rows("locations"),combined.rows("review"),self.rules)
        self.baseline = combined.rows("crosschecks")
        self.results = {r["id"]: dict(r, evidence="examplePassed",test="fake.Case."+r["test"],
                                       locations={v:dict(clause=r[col]) for v,col in combined.EDITIONS.items()
                                                  if r[col] != "-"})
                        for r in self.rules}
        self.index = combined.evidence_index(self.rules,self.results)

    def verify(self, baseline):
        return combined.crosscheck(baseline,self.claims,self.index,self.results)

    def test_scopes_and_explicit_examples(self):
        links = self.verify(self.baseline)
        self.assertEqual(len(links),221)
        self.assertEqual(links["1.7","2.4",1],self.index["1.7","all"])
        self.assertEqual(links["2.0","6.3.2.1",7],self.index["2.0","all"])
        self.assertFalse(links["1.7","12.3.5",6])
        self.assertIn("filters-render",links["2.0","7.4.1",2])
        self.assertTrue(self.index["2.0","7.4"] <= links["2.0","7.4.1",2])
        self.assertNotIn(("2.0","7.40"),self.index)

    def test_incomplete_or_repeated_baseline_and_unknown_scope(self):
        for rows in (self.baseline[:-1],self.baseline*2,[dict(self.baseline[0],scope="all,7.40")]):
            with self.assertRaises(ValueError):
                self.verify(rows)
        self.claims["1.7","2.4",1]["rules"] = "tree-evidence"
        with self.assertRaises(ValueError):
            self.verify(self.baseline)

    def test_missing_results_wrong_edition_and_skips(self):
        key="tree-evidence"
        prior = self.results.pop(key)
        with self.assertRaises(ValueError):
            combined.evidence_index(self.rules,self.results)
        for override in (dict(locations={"1.7":{"clause":"7.7.4"}}),dict(evidence="exampleDidNotPass"),
                         dict(test="fake.Case.test_other"),dict(role="writer")):
            self.results[key] = dict(prior,**override)
            with self.assertRaises(ValueError):
                combined.evidence_index(self.rules,self.results)

    def test_incomplete_run(self):
        run = dict(oraclesRequested=True,passed=1,testsRun=1,invalidReferences=[],failures=[],
                   expectedFailures=[],unexpectedSuccesses=[],skipped=[])
        combined.require_passes(run)
        for change in (dict(passed=0),dict(skipped=["a"]),dict(oraclesRequested=False),dict(failures=["b"])):
            with self.assertRaises(ValueError):
                combined.require_passes(dict(run,**change))


if __name__ == "__main__":
    unittest.main()
