"""Local embedded-PDF checks, permission separation and shared admission limits."""
import json
import os
import subprocess
import unittest
import zlib

import pymupdf as mu

import test_pdf as core
from test_access_rights import encrypted
from test_associated import attachment, spec, version2
from test_attachment_validation import member
from test_document import catalog
from test_validation import base


def envelope(*payloads):
    pairs, extra = [], {}
    for i, data in enumerate(payloads):
        key = 5 + 2*i
        pairs.append(b"(item%03d) %d 0 R" % (i, key))
        extra[key] = spec(b"private-member-%d.pdf" % i, key+1)
        extra[key+1] = attachment(data)
    extra[1] = catalog(b"/Names << /EmbeddedFiles << /Names [" + b" ".join(pairs) + b"] >> >>")
    return version2(extra)


def wrapper(data, handler=b"Standard"):
    return member(b"/EP << /Subtype /" + handler + b" >> /AFRelationship /EncryptedPayload",
                  core.stream(data, b"/Type /EmbeddedFile /Subtype /application#2Fpdf "
                              b"/Params << /ModDate (D:20250101) >>"),
                  config=b"/AF [5 0 R] /Collection << /D (key) /View /H >>")


class TestEmbeddedDocuments(unittest.TestCase):
    setUp = core.TestImport.setUp

    def audit(self, source, *options, status=0, outer="", inner=""):
        self.source.write_bytes(source)
        env = dict(os.environ, FREESLATE_PDF_PASSWORD=outer, FREESLATE_PDF_EMBEDDED_PASSWORD=inner)
        proc = subprocess.run([*core.CHECK, "embedded-check", self.source, *map(str, options)],
                              env=env, capture_output=True, timeout=30)
        self.assertEqual(self.source.read_bytes(), source)
        self.assertEqual(proc.returncode, status, (proc.stdout[:1200], proc.stderr[:350]))
        self.assertNotIn(b"private-member", proc.stdout)
        self.assertNotIn(b"private-property", proc.stdout)
        if inner:
            self.assertNotIn(inner.encode(), proc.stdout)
        return json.loads(proc.stdout) if proc.stdout else None

    def test_depth_and_per_document_indices(self):
        leaf = version2({})
        child = envelope(leaf, leaf)
        source = envelope(child, leaf)
        one = self.audit(source, status=3)
        self.assertEqual(one["BeyondDepth"], 2)
        self.assertEqual([x["Path"] for x in one["Documents"]], [[0], [1]])
        both = self.audit(source, "--depth", 2)
        self.assertEqual(both["AdmittedBytes"], len(child)+3*len(leaf))
        self.assertTrue(both["Completed"])
        self.assertEqual([x["Path"] for x in both["Documents"]], [[0], [1], [0, 0], [0, 1]])
        for item in both["Documents"]:
            self.assertEqual(item["PagesExamined"], 1)
            self.assertEqual(item["Version"], "2.0")
        selected = self.audit(source, "--index", 1)
        self.assertEqual([x["Path"] for x in selected["Documents"]], [[1]])

    def test_shared_stream_charged_once_for_all_specifications(self):
        leaf = base()
        source = member(stream=attachment(leaf), extra={7: spec(b"private-member.pdf", 6)},
                        tree=b"(A) 5 0 R (B) 7 0 R (C) 7 0 R")
        for options, path in [((), 0), (("--index", 1), 1)]:
            check = self.audit(source, "--files", 1, "--bytes", len(leaf), *options)
            self.assertEqual(check["AdmittedBytes"], len(leaf))
            self.assertEqual(len(check["Documents"]), 1)
            item = check["Documents"][0]
            self.assertEqual((item["Aliases"], item["Path"], item["ObjectNumber"]), (1, [path], 6))
            self.assertTrue(item["DeclaredPdf"])

    def test_limits_apply_to_decoded_streams_across_siblings(self):
        data = version2({})
        source = envelope(data, data, data)
        check = self.audit(source, "--files", 1, status=3)
        self.assertEqual((check["BeyondFileLimit"], check["AdmittedBytes"]), (2, len(data)))
        check = self.audit(source, "--bytes", len(data)*2-1, status=3)
        self.assertEqual((check["BeyondByteLimit"], check["AdmittedBytes"]), (2, len(data)))
        self.assertEqual(check["Documents"][1]["Codes"], ["ByteLimit"])
        self.assertFalse(check["Completed"])
        ok = self.audit(source, "--bytes", len(data)*3, "--files", 3)
        self.assertEqual(ok["BeyondByteLimit"], 0)

    def test_invalid_budget_or_selection_is_rejected(self):
        source = envelope(base())
        for option, value in (("depth", 0), ("depth", 9), ("files", 0), ("files", 129),
                              ("bytes", 0), ("bytes", 134217729), ("index", -1), ("index", 1),
                              ("password-for", "0..1")):
            with self.subTest(option=option, value=value):
                self.assertIsNone(self.audit(source, "--"+option, value, status=2))

    def test_untyped_probes_declared_header_and_media(self):
        probe = self.audit(member(stream=attachment(b"private-property")))
        self.assertEqual(probe["Documents"][0]["Outcome"], "NotPdf")
        for mime in (b"text#2Fplain", b"video#2Fmp4"):
            other = self.audit(member(stream=core.stream(b"%PDF-ignored", b"/Subtype /" + mime)))
            self.assertEqual((other["SkippedMedia"], other["AdmittedBytes"], other["Documents"]), (1, 0, []))
        for data in (envelope(b"private-property"),
                     member(stream=core.stream(b"oops", b"/Subtype /Application#2FPDF"))):
            item = self.audit(data, status=1)["Documents"][0]
            self.assertEqual(item["Codes"], ["MissingPdfHeader"])
        check = self.audit(member(stream=core.stream(zlib.compress(base()), b"/Filter /FlateDecode")))
        self.assertEqual(check["Documents"][0]["Version"], "1.7")

    def test_corrupt_member_does_not_change_parent_or_sibling(self):
        source = envelope(version2({}, b"Q"), version2({}), core.pdf())
        self.source.write_bytes(source)
        parent = subprocess.run([*core.CHECK, "validate", self.source], capture_output=True, timeout=30)
        self.assertEqual(parent.returncode, 0, json.loads(parent.stdout)["Issues"][:3])
        check = self.audit(source, status=1)
        self.assertEqual([x["Outcome"] for x in check["Documents"]], ["ViolationsFound", "NoViolationsDetected", "ViolationsFound"])
        self.assertIn("MissingResources", check["Documents"][2]["Codes"])
        self.assertTrue(check["Documents"][0]["Codes"])

    def test_password_is_supplied_for_one_exact_path_only(self):
        leaf = encrypted(mu.PDF_ENCRYPT_AES_256, mu.PDF_PERM_COPY, base())
        data = envelope(leaf, leaf)
        locked = self.audit(data, inner="reader", outer="reader", status=3)
        self.assertTrue(all("CredentialsRequired" in d["Codes"] for d in locked["Documents"]))
        check = self.audit(data, "--password-for", 1, inner="reader", status=3)
        self.assertFalse(check["Documents"][0]["Completed"])
        self.assertIsNone(check["Documents"][0]["Encrypted"])
        self.assertTrue(check["Documents"][1]["Encrypted"])
        self.assertEqual(check["Documents"][1]["PagesExamined"], 1)
        nested = self.audit(envelope(envelope(leaf)), "--password-for", "0.0", "--depth", 2, inner="reader")
        self.assertTrue(nested["Documents"][1]["Encrypted"])

    def test_security_handler_checked_only_after_open(self):
        data = encrypted(mu.PDF_ENCRYPT_AES_256, mu.PDF_PERM_COPY, base())
        denied = self.audit(wrapper(data), "--password-for", 0, inner="bad-credential", status=3)
        self.assertIn("CredentialsRequired", denied["Documents"][0]["Codes"])
        self.assertNotIn("UnencryptedPayload", denied["Documents"][0]["Codes"])
        ok = self.audit(wrapper(data), "--password-for", 0, inner="reader")
        self.assertTrue(ok["Documents"][0]["Payload"])
        wrong = self.audit(wrapper(data, b"private-property"), "--password-for", 0, inner="reader", status=1)
        self.assertIn("PayloadHandlerMismatch", wrong["Documents"][0]["Codes"])
        clear = self.audit(wrapper(base()), status=1)
        self.assertIn("UnencryptedPayload", clear["Documents"][0]["Codes"])

    def test_copy_permission_applies_at_each_level(self):
        protected = encrypted(mu.PDF_ENCRYPT_AES_256, mu.PDF_PERM_PRINT | mu.PDF_PERM_ACCESSIBILITY, envelope(base()))
        self.assertIsNone(self.audit(protected, outer="reader", status=3))
        self.assertTrue(self.audit(protected, outer="owner")["Completed"])
        nested = self.audit(envelope(protected), "--depth", 2, "--password-for", 0, inner="reader", status=3)
        self.assertEqual((nested["Restricted"], len(nested["Documents"])), (1, 1))
        ok = self.audit(envelope(protected), "--depth", 2, "--password-for", 0, inner="owner")
        self.assertEqual(len(ok["Documents"]), 2)

    def test_unavailable_external_data_is_never_followed(self):
        source = member(stream=core.stream(b"ignored", b"/Type /EmbeddedFile /F (private-property.pdf)"))
        result = self.audit(source, status=3)
        self.assertEqual((result["Unavailable"], result["AdmittedBytes"], result["Documents"]), (1, 0, []))
