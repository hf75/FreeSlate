"""Annex G.7. A real incremental revision invalidates the initial transport layout."""
import subprocess
import unittest

import pymupdf

import test_pdf as core
import test_validation as diag
import test_linear_writing as writing
import test_linear_layout as layout


class TestLinearRevision(unittest.TestCase):
    setUp = core.TestImport.setUp
    write = writing.TestLinearWriting.write
    positions = writing.TestLinearWriting.positions
    validate = diag.TestValidation.validate
    preview = layout.TestLinearLayout.preview

    def test_linearized_static_rebuild_after_incremental_rotation(self):
        for modern in (False,True):
            flags = ["--pdf20"] if modern else []
            original = self.write(core.pdf(),*flags)
            target = self.out / f"rotated-{modern}.pdf"
            result = subprocess.run([*core.CHECK,"rotate",self.target,target,"1","90"],
                                    capture_output=True,timeout=45)
            self.assertEqual(result.returncode,0,result.stderr)
            changed = target.read_bytes()
            self.assertGreater(len(changed),len(original))
            self.assertEqual(changed[:len(original)],original)
            self.assertIsNone(self.preview(changed))
            self.validate(changed)
            self.assertEqual(self.report["RevisionCount"],2)
            fresh = self.write(changed,*flags)
            self.positions(fresh,1,1)
            self.validate(fresh)
            self.assertEqual(self.report["RevisionCount"],1)
            self.assertEqual(self.preview(fresh)["Number"],1)
            for data in (changed,fresh):
                with pymupdf.open(stream=data,filetype="pdf") as control:
                    self.assertFalse(control.is_repaired)
                    page = control[0].get_pixmap()
                    self.assertEqual((page.width,page.height),(90,120))
                    self.assertEqual(self.samples,page.samples)
