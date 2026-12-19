"""PDF 2.0 §3.15. Compare compatibility presentation and explicit deprecation policies."""
import json
import os
import subprocess
import unittest

import pymupdf as mu
import test_pdf as core
from test_access_rights import encrypted
from test_artwork_streams import resources
from test_document import page
from test_editions import example
from test_media import poster
from test_media_resources import rich
from test_media_validation import movie, presentation
from test_slide_host import widget
from test_xfa import form, compressed
from test_xfa_layout import xdp
from test_xfa_regeneration import opening

TEMPLATE = b'<subform name="form" layout="tb"><field name="name" h="18pt"/></subform>'
SOUND = core.stream(b"\x00\x01", b"/Type /Sound /R 11025")
AP = core.stream(b"1 0 0 rg 0 0 1 1 re f", b"/Type /XObject /Subtype /Form /BBox [0 0 1 1] /Resources << >>")


def legacy(version=b"2.0", kind=b"Movie", visible=True, catalog=b""):
    body = (b"/Movie << /F (opaque) /Poster 7 0 R >>" if kind == b"Movie" else
            b"/Sound 6 0 R /Contents (Voice)")
    item = (b"<< /Type /Annot /Subtype /" + kind + b" /F 4 /Rect [20 10 100 80] " +
            body + (b" /AP << /N 8 0 R >>" if visible else b"") + b" >>")
    return example(version, catalog, b"/Resources << >> /Annots [5 0 R]",
                   {5: item, 6: SOUND, 7: poster(), 8: AP}, content=b"")


def bound(version=b"2.0"):
    xfa = compressed(xdp(TEMPLATE, b"<form><name>Paris</name></form>"))
    return example(version, extra={
        1: form(b"5 0 R", b"6 0 R"),
        3: page(b"/Resources << >> /Annots [6 0 R]"), 5: xfa,
        6: b"<< /Subtype /Widget /Rect [0 0 60 20] /FT /Tx /T (name) /P 3 0 R >>"}, content=b"")


class TestDeprecationPolicy(unittest.TestCase):
    setUp = core.TestImport.setUp

    def compare(self, raw, mode=-1, password=None):
        self.source.write_bytes(raw)
        env = os.environ.copy()
        if password is not None:
            env["FREESLATE_PDF_PASSWORD"] = password
        process = subprocess.run([*core.CHECK, "deprecations", self.source, str(mode)],
                                 env=env, timeout=30, capture_output=True)
        self.assertEqual(self.source.read_bytes(), raw)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertNotIn(b"never_execute", process.stdout + process.stderr)
        result = json.loads(process.stdout)
        self.original_writer = result.get("originalWriter")
        return result["ordinary"], result["strict"]

    def test_deprecation_policy_xfa_layout_and_lazy_field_data(self):
        for modern in (False, True):
            raw = opening(modern, template=TEMPLATE, original=b"")
            normal, strict = self.compare(raw)
            self.assertTrue(normal["UsesXfaLayout"])
            self.assertEqual((normal["packets"], normal["values"]), (1, 1))
            self.assertTrue(strict["HasXfa"])
            if not modern:
                self.assertEqual(normal, strict)
            else:
                self.assertFalse(strict["UsesXfaLayout"])
                self.assertEqual((strict["packets"], strict["values"], strict["size"]), (0, 0, 0))
        normal, strict = self.compare(bound())
        self.assertEqual(normal["fields"], [1])
        self.assertEqual(strict["fields"], [0])

    def test_deprecation_policy_movie_sound_display_print_and_activation(self):
        for kind in (b"Movie", b"Sound"):
            for appearance in (False, True):
                normal, strict = self.compare(legacy(kind=kind, visible=appearance), 0)
                self.assertGreater(normal["view"]["ink"], 0)
                self.assertEqual(normal["print"]["ink"] > 0, appearance)
                self.assertEqual(normal["areas"], [kind.decode()])
                self.assertEqual(normal["direct"], 0)
                self.assertEqual(strict["annotations"], normal["annotations"])
                self.assertEqual((strict["view"]["ink"], strict["print"]["ink"]), (0, 0))
                self.assertEqual((strict["areas"], strict["media"], strict["Offered"]), ([], [], []))
                self.assertFalse(strict["activated"])
                self.assertIsNone(strict["direct"])
                self.assertEqual(strict["Blocked"], [kind.decode()])

    def test_deprecation_policy_effective_version_and_current_multimedia(self):
        old = legacy(b"1.7")
        normal, strict = self.compare(old, 0)
        self.assertEqual(normal, strict)
        self.assertEqual(normal["media"], ["Movie"])
        _, strict = self.compare(legacy(b"1.7", catalog=b"/Version /2.0"), 0)
        self.assertEqual((strict["Version"], strict["media"]), ("2.0", []))
        normal, strict = self.compare(rich())
        self.assertEqual(normal["media"], ["RichMedia"])
        self.assertEqual(normal, strict)
        for modern in (False, True):
            normal, strict = self.compare(widget(modern, grant=False), -2)
            self.assertEqual(normal["Offered"], ["JavaScript"])
            self.assertEqual(strict["Offered"], [] if modern else ["JavaScript"])
            self.assertEqual(strict["Blocked"], ["SlideShow"] if modern else ["JavaScript"])
            self.assertEqual(normal["slides"], 1)
            self.assertEqual(strict["slides"], 0 if modern else 1)

    def test_deprecation_policy_3d_resource_tree_and_stored_widget_appearance(self):
        for modern in (False, True):
            normal, strict = self.compare(resources(modern))
            self.assertEqual(normal["media"], ["3D"])
            self.assertEqual(strict["media"], ["3D"])
            self.assertEqual(normal["resources"], [4])
            self.assertEqual(strict["resources"], [0 if modern else 4])
        raw = example(b"2.0", b"/AcroForm << /Fields [5 0 R] /NeedAppearances true /DA (/F 10 Tf) >>",
                      b"/Resources << >> /Annots [5 0 R]", {
                         5: b"<< /Subtype /Widget /Rect [20 10 100 80] /FT /Tx /T (name) /V (A) /AP << /N 6 0 R >> >>",
                         6: AP}, content=b"")
        ordinary, strict = self.compare(raw)
        self.assertEqual(ordinary["view"]["red"], 0)
        self.assertGreater(strict["view"]["red"], 4000)

    def test_deprecation_policy_catalog_and_annotation_host_dispatch(self):
        for kind, body in [(b"Sound", b"/Sound 6 0 R"), (b"Movie", b"/T (Movie)")]:
            action = b"<< /S /" + kind + b" " + body + b" >>"
            for index in (-1, 0):
                raw = example(b"2.0", b"/OpenAction " + action if index < 0 else b"",
                              b"/Resources << >> /Annots [5 0 R]",
                              {5: b"<< /Subtype /Link /Rect [0 0 30 30] /A " +
                               (action if index == 0 else b"<< /S /Named /N /LastPage >>") + b" >>", 6: SOUND})
                ordinary, strict = self.compare(raw, index)
                self.assertEqual(ordinary["Offered"], [kind.decode()])
                self.assertEqual((strict["Offered"], strict["Blocked"], strict["media"]),
                                 ([], [kind.decode()], []))

    def refused(self, raw, mode, expected):
        ordinary, strict = self.compare(raw, mode)
        self.assertEqual(ordinary["status"], "written", ordinary)
        self.assertIn(expected, ordinary["deprecated"])
        self.assertEqual((strict["status"], strict["Length"]), ("InvalidDataException", 0), strict)
        self.assertIn("deprecated feature", strict["Message"])
        return ordinary

    def test_deprecation_policy_checked_writes_and_version_upgrades(self):
        for mode, version, data in [
            ("upgrade", b"1.7", b"/NeedsRendering false"), ("copy", b"2.0", b"/NeedsRendering false")
        ]:
            result = self.refused(example(version, data), mode, "Catalog/NeedsRendering")
            self.assertEqual(result["Version"], "2.0")
        self.refused(example(b"2.0", page=b"/Resources << /ProcSet [/PDF] >>"), "rotate", "Resource/ProcSet")
        self.refused(movie(), "copy", "AnnotMovie/Subtype")
        self.refused(legacy(kind=b"Sound"), "copy", "AnnotSound/Subtype")
        self.refused(example(b"2.0", content=b"0 0 1 1 re F"), "copy", "ContentOperator/F")
        self.refused(presentation(), "copy", "Name/AlternatePresentations")

    def test_deprecation_policy_xfa_checked_revision_rejects_before_output(self):
        ordinary, strict = self.compare(opening(template=TEMPLATE, original=b""), "field")
        # The checked compatibility path already declines an incomplete XFA
        # validation. Exercise the original unchecked writer independently.
        self.assertEqual((ordinary["status"], ordinary["Length"]), ("InvalidDataException", 0))
        self.assertIn("ReaderWarning", ordinary["Message"])
        self.assertEqual((strict["status"], strict["Length"]), ("InvalidDataException", 0))
        self.assertIn("deprecated feature", strict["Message"])
        self.assertEqual(self.original_writer["status"], "written")
        self.assertTrue(self.original_writer["changed"])
        self.assertIn("InteractiveForm/XFA", self.original_writer["deprecated"])
        self.assertEqual(self.original_writer["RevisionCount"], 2)

    def test_deprecation_policy_retains_clean_and_earlier_revisions(self):
        for raw, mode in [(example(b"2.0"), "rotate"),
                          (example(b"1.7"), "upgrade"),
                          (example(b"1.7", b"/NeedsRendering false"), "copy"),
                          (example(b"2.0", b"/Private << /XFA (data) /NeedsRendering true >>"), "copy")]:
            ordinary, strict = self.compare(raw, mode)
            self.assertEqual((ordinary["status"], strict["status"]), ("written", "written"), strict)
            self.assertEqual(strict["deprecated"], [])
            self.assertEqual(ordinary["RevisionCount"], strict["RevisionCount"])

    def test_deprecation_policy_checked_writes_detect_new_capture_entries(self):
        clean = example(b"2.0")
        _, control = self.compare(clean, "copy")
        self.assertEqual(control["deprecated"], [])
        revised = self.refused(clean, "capture", "PageObject/ID")
        self.assertEqual(revised["RevisionCount"], 2)
        ordinary, strict = self.compare(example(b"1.7"), "capture")
        self.assertEqual((ordinary["status"], strict["status"]), ("written", "written"))

    def test_deprecation_policy_writer_preserves_permission_checks(self):
        locked = encrypted(mu.PDF_ENCRYPT_AES_256, mu.PDF_PERM_PRINT, example(b"2.0"))
        ordinary, strict = self.compare(locked, "rotate", "reader")
        self.assertEqual(ordinary["status"], "UnauthorizedAccessException")
        self.assertEqual((strict["status"], strict["Length"]), (ordinary["status"], 0))
