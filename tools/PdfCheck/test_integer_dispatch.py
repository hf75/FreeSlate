"""Integral-valued real tokens must keep their lexical type across dispatch."""
import re
import unittest

import test_pdf as core
import test_linear_session as linear
import test_part_actions as actions
import test_revisions as revisions
import test_validation as checks


class TestIntegerDispatch(unittest.TestCase):
    setUp=core.TestImport.setUp
    history=revisions.TestRevisions.history
    validate=checks.TestValidation.validate
    session=linear.TestLinearSession.session

    def test_numeric_thread_and_bead_index_types(self):
        for modern in (False,True):
            self.validate(actions.article([(1,b"/D (A) /B 1",b"/D +0 /B 01")],modern))
            for operand,code in [(b"/D 0.0 /B 1","ThreadTarget"),(b"/D 0 /B 1.","ThreadBead")]:
                self.validate(actions.article([(1,b"/D (A) /B 1",operand)],modern),code)

    def test_history_does_not_promote_real_directory_values(self):
        full=revisions.update(checks.base(),hybrid=True)
        a,b=full.rsplit(b"trailer",1)
        def last(tail):
            return self.history(a+b"trailer"+tail)["Revisions"][-1]
        control=last(b)
        self.assertEqual(control["Size"],6)
        self.assertGreater(control["SupplementalOffset"],0)
        self.assertIsNone(last(b.replace(b"/Size 6",b"/Size 6.0")).get("Size"))
        other=last(re.sub(rb"(/XRefStm \d+)",rb"\g<1>.0",b))
        self.assertIsNone(other.get("SupplementalOffset"))
        self.assertNotEqual(other["CrossReferenceKind"],"Hybrid")

    def test_sparse_preview_requires_integer_main_address(self):
        for modern in (False,True):
            good=linear.article(modern)
            bad=re.sub(rb"/Prev 00(\d{8})",rb"/Prev \g<1>.0",good,count=1)
            self.assertNotEqual(good,bad)
            self.assertEqual(len(good),len(bad))
            self.session(good,"3")
            self.session(bad,"3",status=3)
