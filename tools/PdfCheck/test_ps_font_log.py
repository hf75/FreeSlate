"""Observed PostScript font use. No PostScript interpreter or device is invoked."""
import hashlib
from io import BytesIO
import json
import os
import subprocess
import unittest

import pypdf
import pymupdf as mu

import test_pdf as core
import test_ps_closure as ps
import test_ps_resources as support
from test_access_rights import encrypted

DYNAMIC = b"/Helvetica findfont setfont (i) stringwidth pop 3 gt { /Fixture } { /Helvetica } ifelse findfont pop"


def digest(data):
    return hashlib.sha256(data).hexdigest()


def log(pdf, body, *uses, **fields):
    report = dict(DocumentSha256=digest(pdf), ProgramSha256=digest(body), Page=1,
                  ResourcePath=["Direct"], LanguageLevel=2, ProgramObjectNumber=11,
                  Complete=True, Uses=[dict(ResourceKey=k, FontObjectNumber=obj, BaseFont=name)
                                      for k, obj, name in uses])
    report.update(fields)
    return report


class TestPostScriptFontLog(unittest.TestCase):
    setUp = core.TestImport.setUp
    validation = ps.TestPostScriptClosure.validation
    checked = ps.TestPostScriptClosure.checked

    def audit(self, data, record, status, *args, password=""):
        self.source.write_bytes(data)
        raw = record if isinstance(record, bytes) else json.dumps(record).encode()
        proc = subprocess.run([*core.CHECK, "ps-font-log", self.source, *args],
                              capture_output=True, input=raw, timeout=40,
                              env=dict(os.environ, FREESLATE_PDF_PASSWORD=password))
        self.assertEqual(self.source.read_bytes(), data)
        self.assertEqual(proc.returncode, status, proc.stderr or proc.stdout[:300])
        for token in (b"Secret", b"Helvetica", b"Fixture", digest(data).encode(), b"findfont"):
            self.assertNotIn(token, proc.stdout + proc.stderr)
        if status == 2:
            self.assertEqual(proc.stdout, b"")
            return
        return json.loads(proc.stdout)

    def test_ps_log_distinct_device_branches_preserve_file_status(self):
        data = ps.mixed(DYNAMIC)
        # Independent producer model. Read the actual indirect resource IDs
        # and names with another library, and derive both logs from the
        # fixture's known width threshold. Never evaluate arbitrary source.
        resources = pypdf.PdfReader(BytesIO(data)).pages[0]["/Resources"]
        body = resources["/XObject"]["/Direct"].get_data()
        self.assertEqual(body, DYNAMIC)

        def observed(key):
            face = resources["/Font"]["/" + key]
            return key, face.indirect_reference.idnum, str(face["/BaseFont"])[1:]

        for width, status in ((2, 0), (3, 0), (4, 1)):
            uses = [observed("Allowed"), observed("Type0" if width > 3 else "Alias")]
            result = self.audit(data, log(data, body, *uses), status)
            self.assertEqual(result["StaticStatus"], "Unresolved")
            self.assertTrue(result["Completed"])
            self.assertEqual((result["Eligible"], result["Prohibited"], result["Unresolved"]),
                             (2-status, status, 0))
            self.assertEqual(result["Outcome"], "ViolationsFound" if status else "NoProhibitedUseRecorded")
        self.checked(data, False)
        self.assertEqual(self.validation(data), [("postscript.fontUseUnresolved", "Limitation", 11)])

    def test_ps_log_lookup_identity_and_exposure(self):
        program = b"currentpagedevice /FixtureFontName get findfont pop"
        data = support.sample(program)
        one = ("A", 7, "SecretOne")
        # A local form replaces the page bindings. Names duplicated on the
        # page resolve only when a specific key and object are witnessed.
        for use, path, status in (
                (one, ["Direct"], 0), (one, ["Outer", "Inner"], 3),
                (("A", 8, "SecretTrue"), ["Outer", "Inner"], 0),
                (("D", 10, "SecretConflict"), ["Direct"], 0),
                (("E", 11, "SecretConflict"), ["Direct"], 1),
                (("E", 10, "SecretConflict"), ["Direct"], 3),
                (("A", 7, "SecretTrue"), ["Direct"], 3),
                (("A", 7, None), ["Direct"], 3)):
            info = log(data, program, use, ResourcePath=path, ProgramObjectNumber=5)
            audit = self.audit(data, info, status)
            self.assertEqual(audit["Completed"], status != 3)
        custom = ps.mixed(program, fonts=b"/Unnamed " + ps.type3(), extra={13:core.stream(b"500 0 d0")})
        result = self.audit(custom, log(custom, program, ("Unnamed", None, None)), 1)
        self.assertEqual(result["Prohibited"], 1)

    def test_ps_log_missing_data_and_conflicting_reports(self):
        data = ps.mixed(DYNAMIC)
        incomplete = self.audit(data, log(data, DYNAMIC, Complete=False), 3)
        self.assertFalse(incomplete["Completed"])
        self.assertEqual(incomplete["Outcome"], "Incomplete")
        forbidden = ("Type0", 5, "Fixture")
        partial = self.audit(data, log(data, DYNAMIC, forbidden, Complete=False), 1)
        self.assertEqual((partial["Completed"], partial["Prohibited"]), (False, 1))
        for body, uses in ((ps.FORBIDDEN, []), (ps.CLEAN, [forbidden])):
            data = ps.mixed(body)
            conflict = self.audit(data, log(data, body, *uses), 1)
            self.assertTrue(conflict["ConflictingEvidence"])
            self.assertFalse(conflict["Completed"])

    def test_ps_log_binds_document_program_version_and_rights(self):
        data = ps.mixed(DYNAMIC, ps.CLEAN)
        use = ("Allowed", 10, "Helvetica")
        valid = log(data, ps.CLEAN, use, LanguageLevel=1, ProgramObjectNumber=12)
        self.assertTrue(self.audit(data, valid, 0)["Completed"])
        for changed in (dict(DocumentSha256=digest(data+b" ")), dict(ProgramSha256=digest(DYNAMIC)),
                        dict(LanguageLevel=2), dict(ProgramObjectNumber=11), dict(Extra="ignored"),
                        dict(Uses=[None]), dict(Uses=[dict(ResourceKey="\x00", FontObjectNumber=10, BaseFont=None)])):
            self.audit(data, dict(valid, **changed), 2)
        self.audit(data, json.dumps(valid).encode().replace(b"{", b'{"Complete":false,', 1), 2)
        self.audit(data, b" " * (4 << 20) + b"{}", 2)
        modern = ps.mixed(DYNAMIC, modern=True)
        self.audit(modern, log(modern, DYNAMIC, use), 2)
        secured = encrypted(mu.PDF_ENCRYPT_AES_128, mu.PDF_PERM_PRINT, data)
        self.audit(secured, log(secured, DYNAMIC, use), 2, password="reader")
        self.audit(secured, log(secured, DYNAMIC, use), 0, password="owner")

    def test_ps_log_external_program_must_match(self):
        data = ps.mixed(ps.CLEAN, attributes=b"/F (https://example.invalid/unopened)")
        info = log(data, DYNAMIC, ("Allowed", 10, "Helvetica"))
        self.audit(data, info, 2)
        path = self.out / "fragment.bin"
        path.write_bytes(DYNAMIC)
        self.audit(data, info, 0, "--external", "11", "0", path)
        path.write_bytes(ps.CLEAN)
        self.audit(data, info, 2, "--external", "11", "0", path)
