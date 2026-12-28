"""Editing sessions: steps that can be undone, files that are written completely or continued, protected and damaged ones."""
import json
import os
import subprocess
import unittest

import pymupdf as mu
from cryptography.hazmat.primitives import serialization

import test_document as doc
import test_pdf as core
from atlas import Facts, atlas
from page_compare import differences
from test_access_rights import encrypted
from test_form_save import FONT
from test_full_copy import certificate_pair, written
from test_page_editing import KNOWN, Editing
from test_pdf_mac import case as sealed
from test_recipient import encrypted as for_recipient, identity
from test_signature_changes import initial

DELETE, TURN, BLANK = dict(Do="delete", Pages=[2]), dict(Do="rotate", Pages=[1], By=90), dict(Do="blank", At=1)
UNDO, REDO = dict(Do="undo"), dict(Do="redo")
# What is found in a file with an earlier save concerns the save.
HISTORY = [("PriorFileSyntax", "Error"), ("HistoricalCatalog", "Error"), ("MetadataMismatch", "Warning")]


class TestEditSession(Editing):
    def copied(self, data):
        """The same document written anew without a change."""
        target = self.out / "copied.pdf"
        self.source.write_bytes(data)
        subprocess.run([*core.CHECK, "full-copy", self.source, target], check=True, timeout=60)
        return target.read_bytes()

    def test_steps_are_undone_and_done_again(self):
        data = atlas()
        saved = self.edit(data, DELETE, dict(Do="move", Pages=[3], At=1), TURN, UNDO, UNDO, REDO, order=[4, 1, 3])
        steps = [(r["PageCount"], r["Changed"], r["Steps"], r["UndoneSteps"]) for r in self.report]
        first, second, third = "Delete page 2", "Move page 3", "Rotate page 1"
        self.assertEqual(steps, [
            (3, True, [first], []), (3, True, [second, first], []), (3, True, [third, second, first], []), (3, True, [second, first], [third]),
            (3, True, [first], [second, third]), (3, True, [second, first], [third])])
        self.assertEqual(Facts(saved).links()[1], [[1, "http://example.org/"], [3]])
        # Undone steps leave no trace.
        self.assertEqual(self.edit(data, DELETE, TURN, UNDO, UNDO, order=[1, 2, 3, 4]), self.copied(data))
        self.assertEqual([r["Changed"] for r in self.report], [True, True, True, False])
        self.assertEqual(self.edit(data, DELETE, UNDO, Revision=True), data)
        # Another step takes the place of the undone ones.
        self.edit(data, DELETE, UNDO, TURN, dict(Do="redo", Fails="InvalidOperationException"), order=None)
        self.assertEqual((self.report[2]["Steps"], self.report[2]["UndoneSteps"]), ([third], []))

    def test_a_step_that_fails_changes_nothing(self):
        data = atlas()
        # The tool compares the session before and after the failure.
        saved = self.edit(data, TURN, dict(Do="delete", Pages=[1, 2, 3, 4], Fails="InvalidOperationException"), dict(Do="delete", Pages=[5], Fails="ArgumentOutOfRangeException"),
                          dict(Do="move", Pages=[1], At=5, Fails="ArgumentOutOfRangeException"))
        self.assertEqual(Facts(saved).views()[0][0], 180)

    def test_several_changes_are_one_step(self):
        group = dict(Do="group", Name="Tidy up", Steps=[DELETE, TURN, dict(Do="unlabel")])
        saved = self.edit(atlas(), BLANK, group, expected=[("structure.page", "Error")])
        self.assertEqual(self.report[1]["Steps"], ["Tidy up", "Insert page"])
        self.assertNotIn("/PageLabels", Facts(saved).root)
        self.edit(atlas(), group, UNDO, order=[1, 2, 3, 4])
        self.assertEqual(self.report[1]["UndoneSteps"], ["Tidy up"])

    def test_old_steps_are_forgotten(self):
        self.edit(core.pdf(), *[TURN | dict(Times=5)], *[UNDO] * 2, dict(Do="undo", Fails="InvalidOperationException"), Limit=2)
        self.assertEqual([len(r["Steps"]) for r in self.report], [1, 2, 2, 2, 2, 1, 0, 0])
        # Very many steps begin the file anew in between. Nobody notices.
        saved = self.edit(atlas(), TURN | dict(Times=130), UNDO | dict(Times=100), dict(Do="undo", Fails="InvalidOperationException"))
        self.assertEqual(Facts(saved).views()[0][0], (90 + 30 * 90) % 360)
        self.assertEqual(self.report[129]["Steps"], ["Rotate page 1"] * 100)

    def test_all_steps_are_one_revision(self):
        for modern in (False, True):
            data = atlas(modern)
            saved = self.edit(data, BLANK, DELETE, TURN, dict(Do="delete", Pages=[1]), dict(Do="move", Pages=[3], At=1), order=[4, 2, 3],
                              expected=[*HISTORY, ("form.radioRequired", "Error")], Revision=True)
            self.assertTrue(saved.startswith(data))
            self.assertEqual(saved.count(b"startxref"), data.count(b"startxref") + 1)
            with mu.open(stream=saved, filetype="pdf") as document:
                self.assertEqual((document.version_count, document.is_repaired), (2, False))
            self.assertEqual(Facts(saved).outline(), [["One", 2, ["Two", 2], ["Three", 3]], ["Four", 1], ["Web", "http://example.org/"]])
            self.assertIn(b"first page", saved)

    def test_a_word_directly_behind_a_dictionary(self):
        # 7.2.3. A delimiter ends a token, whatever follows it.
        data = core.pdf(extra={3: core.PAGE.replace(b" >>", b" /Resources << >> >>")}).replace(b">>\nstream", b">>stream")
        at = data.index(b"xref\n0")
        data = data[:at] + data[at:].replace(b"startxref\n%d" % (at + 1), b"startxref\n%d" % at)
        saved = self.edit(data, TURN, Revision=True, expected=HISTORY)
        self.assertTrue(saved.startswith(data))
        self.assertEqual(Facts(saved).views()[0][0], 90)

    def test_a_damaged_file_is_put_in_order(self):
        data = atlas()
        broken = data[:data.rindex(b"xref\n0")]
        self.edit(broken, DELETE, Revision=True, fail="complete")
        saved = self.edit(data, DELETE)
        self.source.write_bytes(broken)
        repaired = self.edit(broken, DELETE)
        self.assertEqual(differences(saved, repaired, dpi=72), [])
        self.assertEqual(self.findings(repaired), set())

    def test_annotations_that_are_no_objects_of_their_own(self):
        data = core.pdf(extra={3: doc.page(b"/Resources << >> /Annots [<< /Type /Annot /Subtype /Link /Rect [0 0 9 9] /Dest [3 0 R /Fit] >>]")})
        saved = self.edit(data, dict(Do="blank", At=1), order=[0, 1])
        self.assertEqual(Facts(saved).links(), [[], [[2]]])
        # That they get some is no change of the document.
        self.assertEqual(self.edit(data, TURN, UNDO, Revision=True), data)
        self.assertEqual([r["Changed"] for r in self.report], [True, False])
        saved = self.edit(data, dict(Do="blank", At=1), Revision=True, order=[0, 1], expected=HISTORY)
        self.assertTrue(saved.startswith(data))
        self.assertEqual((saved.count(b"startxref"), Facts(saved).links()), (data.count(b"startxref") + 1, [[], [[2]]]))

    def test_rights_decide_what_can_be_done(self):
        source = atlas()
        for method in (mu.PDF_ENCRYPT_RC4_128, mu.PDF_ENCRYPT_AES_128, mu.PDF_ENCRYPT_AES_256):
            with self.subTest(method=method):
                data = encrypted(method, mu.PDF_PERM_ASSEMBLE | mu.PDF_PERM_ACCESSIBILITY, source)
                known = dict(expected=[("structure.page", "Error"), *HISTORY])
                for role in ("owner", "reader"):
                    saved = self.edit(data, DELETE, password=role, order=[1, 3, 4], **known)
                    # Who may only arrange the pages cannot write everything anew.
                    self.assertEqual(saved.startswith(data), role == "reader")
                    self.assertIn(b"/Encrypt", saved)
                    self.assertNotIn(b"first page", saved)
                    self.assertEqual(differences(source, saved, [(0, 0), (2, 1), (3, 2)], passwords=("", "reader"), dpi=72), [])
                closed = encrypted(method, mu.PDF_PERM_PRINT, source)
                self.edit(closed, dict(DELETE, Fails="UnauthorizedAccessException"), password="reader", Revision=True)

    def test_a_document_for_a_certificate(self):
        cert, key = identity(204)
        public, secret = self.out / "cert.pem", self.out / "key.pem"
        public.write_bytes(cert.public_bytes(serialization.Encoding.PEM))
        secret.write_bytes(key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8, serialization.NoEncryption()))
        env = dict(os.environ, FREESLATE_PDF_CERT_PEM=str(public), FREESLATE_PDF_KEY_PEM=str(secret))
        request = self.out / "steps.json"
        for version in (4, 5):
            for revision in (False, True):
                data = for_recipient(cert, version, True)
                if revision:
                    # 7.5.5. Without an identifier only a complete file can follow.
                    data = data.replace(b"/Encrypt 5 0 R", b"/Encrypt 5 0 R /ID [(0123456789abcdef) (0123456789abcdef)]")
                self.source.write_bytes(data)
                request.write_text(json.dumps(dict(Steps=[TURN, BLANK, UNDO], Revision=revision)))
                target = self.out / f"kept-{version}-{revision}.pdf"
                p = subprocess.run([*core.CHECK, "edit", self.source, target, request], capture_output=True, timeout=60, env=env)
                self.assertEqual(p.returncode, 0, p.stderr)
                self.assertEqual(target.read_bytes().startswith(data), revision)
                self.assertNotIn(core.RED, target.read_bytes())
                self.source.write_bytes(target.read_bytes())
                p = subprocess.run([*core.CHECK, "render", self.source, self.out, "72", "1", "--check-view"], capture_output=True, timeout=30, env=env)
                self.assertEqual(p.returncode, 0, p.stderr)

    def test_integrity_codes(self):
        data, key, salt = sealed()
        for revision in (False, True):
            saved = self.edit(data, TURN, BLANK, UNDO, password="reader", Revision=revision, expected=HISTORY)
            self.assertIn(b"/AuthCode", saved)
            self.assertEqual(saved.startswith(data), revision)

    def test_signed_documents_and_dynamic_forms_keep_their_pages(self):
        signed = initial(certificate_pair())
        for step in (DELETE | dict(Pages=[1]), BLANK, TURN, dict(Do="duplicate", Pages=[1], At=1)):
            refusal = "NotSupportedException" if step is TURN else "UnauthorizedAccessException"
            self.assertEqual(self.edit(signed, step | dict(Fails=refusal)), signed)
        dynamic = core.pdf(extra={1: doc.catalog(b"/NeedsRendering true /AcroForm << /Fields [] /XFA 5 0 R >>"),
                                  5: core.stream(b"<xdp:xdp xmlns:xdp='http://ns.adobe.com/xdp/'></xdp:xdp>")})
        self.edit(dynamic, BLANK | dict(Fails="NotSupportedException"), Revision=True)

    def test_output_contract(self):
        self.source.write_bytes(written())
        p = subprocess.run([*core.CHECK, "edit-contract", self.source], capture_output=True, timeout=60)
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertEqual({k for k, v in json.loads(p.stdout).items() if not v}, set())


if __name__ == "__main__":
    unittest.main()
