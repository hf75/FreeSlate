"""Local, disposable signing services check both sides of the byte-range contract."""
import base64
import json
import os
import re
import struct
import subprocess
import threading
import unittest

import pymupdf as mu

import test_pdf as core
import test_pdf_trust as pki
from test_timestamp import der, oid, seq
import test_signature_changes as change
import test_validation as checks
from test_access_rights import encrypted
from test_signature_algorithms import wrapper, DETACHED, CADES, TSA
from test_timestamp_policy import OfflineTrust, ON_TIME, timestamp_attribute


def blank(modern=True, *, first=b"", second=b"", third=b"", objects=None):
    items = {
        1: change.catalog(fields=b"5 0 R 6 0 R 7 0 R 8 0 R", permission=b""),
        5: b"<< /FT /Sig /T (approval) " + first + b" >>",
        6: b"<< /FT /Sig /T (second) " + second + b" >>",
        7: b"<< /FT /Sig /T (clock) " + third + b" >>",
        8: change.OTHER,
    }
    items.update(objects or {})
    return checks.base(extra=items, v20=modern)


def packed_blank(modern):
    # Put the empty signing field in an object stream. Give object zero its
    # full two-byte free generation and include the directory's own row.
    original = blank(modern)
    body, table = original.split(b"\nxref\n", 1)
    body += b"\n"
    prefix, fields = body.split(b"5 0 obj\n")
    field, remainder = fields.split(b"\nendobj\n", 1)
    body = prefix + remainder
    packet = b"5 0 " + field
    body += b"9 0 obj\n" + core.stream(packet, b"/Type /ObjStm /N 1 /First 4") + b"\nendobj\n"
    directory = len(body)
    rows = [(0, 0, 65535)]
    for number in range(1, 10):
        rows.append((2, 9, 0) if number == 5 else (1, body.index(b"%d 0 obj\n" % number), 0))
    rows.append((1, directory, 0))
    raw = b"".join(struct.pack(">BIH", *row) for row in rows)
    suffix = table.split(b"/Root 1 0 R", 1)[1].split(b">>\n", 1)[0]
    entries = b"/Type /XRef /Size 11 /Root 1 0 R /W [1 4 2]" + suffix
    return body + b"10 0 obj\n" + core.stream(raw, entries) + b"\nendobj\nstartxref\n%d\n%%%%EOF\n" % directory


class ProviderFixtures(OfflineTrust):
    validate = checks.TestValidation.validate
    changes = change.TestSignedChanges.changes
    count = 0

    def sign(self, data, field="approval", kind=DETACHED, *, reject=None, response=None,
             password=None, digest="sha256", embedded_time=False, preflight=None, lists=None, embedded_lists=None,
             policies=(), signed_attributes=(), assertion_profile=None, **options):
        request = {"Field": field, "SubFilter": kind.decode(), "Handler": "Adobe.PPKLite",
                   "Capacity": 4096, **options}
        signer = self.tsa if kind == TSA else self.author
        message = {"Request": request, "Policies": [str(path) for path in policies],
                   "Assertions": str(assertion_profile) if assertion_profile else None}
        if preflight is True or preflight is None and b"%PDF-1.7" in data[:128]:
            def certificate(pair):
                return base64.b64encode(pair[0].public_bytes(pki.DER)).decode()
            message["Identity"] = {
                "Signer": certificate(signer), "Issuer": certificate(self.issuer), "Root": certificate(self.root),
                "At": pki.AT.isoformat(),
                "Lists": [base64.b64encode(item).decode() for item in (self.lists if lists is None else lists)]}
        self.count += 1
        self.source.write_bytes(data)
        out = self.out / f"signed-{self.count}.pdf"
        env = os.environ.copy()
        if password is not None:
            env["FREESLATE_PDF_PASSWORD"] = password
        command = [*core.CHECK, "--test-signature-write", self.source, out]
        with subprocess.Popen(command, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                              stderr=subprocess.PIPE, env=env) as process:
            timer = threading.Timer(45, process.kill)
            timer.start()
            try:
                process.stdin.write(json.dumps(message).encode() + b"\n")
                process.stdin.flush()
                line = process.stdout.readline()
                self.called = bool(line)
                if line:
                    ranges = json.loads(line)
                    before, after = [base64.b64decode(ranges[k]) for k in ("Before", "After")]
                    if response == "other":
                        signer = pki.issue("Alternate signer", 21, self.issuer, eku=pki.DOC)
                    attributes = list(signed_attributes)
                    if embedded_lists is not None:
                        revocation = seq(der(0xa0, seq(*embedded_lists)))
                        attributes.append(seq(oid("2a864886f72f010108"), der(0x31, revocation)))
                    source = before + after
                    if response == "different":
                        source += b"\n"
                    cms = wrapper(signer[1], signer[0], source, digest, kind, time=ON_TIME, signed_extra=attributes,
                                  unsigned=timestamp_attribute(self.tsa) if embedded_time else b"")
                    answer = (response.encode() if response in ("cancel", "fail") else
                              base64.b64encode(b"invalid" if response == "malformed" else cms))
                    process.stdin.write(answer + b"\n")
                    process.stdin.flush()
                stdout, stderr = process.communicate(timeout=40)
            finally:
                timer.cancel()
        self.assertEqual(self.source.read_bytes(), data)
        if reject:
            self.assertEqual(process.returncode, 1, (stdout, stderr))
            failure = json.loads(stderr)
            self.assertEqual(failure["Error"], reject, failure)
            self.assertEqual(failure["Bytes"], 0)
            self.assertFalse(out.exists())
            return failure["Message"]
        self.assertEqual(process.returncode, 0, (stdout, stderr))
        record = json.loads(stdout)
        output = out.read_bytes()
        self.assertTrue(output.startswith(data))
        relative = output[output.index(b"%PDF-"):]
        start, end = len(before), len(relative) - len(after)
        self.assertEqual(relative[:start], before)
        self.assertEqual(relative[end:], after)
        self.assertEqual(relative[start:end], b"<" + cms.hex().upper().encode().ljust(2*request["Capacity"], b"0") + b">")
        values = re.findall(rb"/ByteRange \[0 (\d+) (\d+) (\d+)\]", before)[-1]
        self.assertEqual(tuple(map(int, values)), (start, end, len(after)))
        self.assertEqual((record["Field"], record["SubFilter"], record["Integrity"], record["CoversCurrentFile"]),
                         (field, kind.decode(), "Match", True))
        return output


class TestSignatureWriting(ProviderFixtures, unittest.TestCase):
    def test_write_signed_copy_ranges(self):
        for modern in (False, True):
            data = blank(modern)
            signed = self.sign(data, Reason="Confirmed", Location="On site", ContactInfo="Offline",
                               SigningTime="2026-12-17T06:10:00+00:00")
            self.validate(signed)
            record, = self.inspect(signed)["Signatures"]
            self.assertEqual((record["Reason"], record["CoveredRevision"], record["Date"]),
                             ("Confirmed", 2, "D:20261217061000Z"))
            self.assertIn(b"/SigFlags 3", signed[len(data):])
            self.sign(signed, reject="InvalidOperationException")
            self.assertFalse(self.called)
            self.sign(data, field="cost", reject="InvalidOperationException")
            self.assertFalse(self.called)
            self.validate(self.sign(packed_blank(modern)))
        self.sign(b"enclosing-bytes\n" + blank())

    def test_write_signed_copy_provider_rejection(self):
        for response, error in (("different", "InvalidDataException"), ("malformed", "InvalidDataException"),
                                ("cancel", "OperationCanceledException"), ("fail", "InvalidOperationException")):
            self.sign(blank(), response=response, reject=error)
            self.assertTrue(self.called)
        self.sign(blank(), Capacity=8, reject="InvalidDataException")
        self.assertTrue(self.called)
        self.sign(blank(), kind=b"adbe.pkcs7.sha1", reject="NotSupportedException")
        self.assertFalse(self.called)
        self.sign(blank(False), kind=CADES, reject="NotSupportedException")
        self.assertFalse(self.called)

    def test_write_signed_copy_multisignature(self):
        for modern in (False, True):
            certified = self.sign(blank(modern), CertificationLevel=2)
            approved = self.sign(certified, "second", kind=CADES if modern else DETACHED)
            self.validate(approved)
            self.changes(approved, "Permitted", "Signature.Modify")
            records = self.inspect(approved)["Signatures"]
            self.assertEqual([r["CoveredRevision"] for r in records], [2, 3])
            self.assertEqual([r["Integrity"] for r in records], ["Match"] * 2)
            self.sign(certified, "second", CertificationLevel=1, reject="InvalidOperationException")
            self.assertFalse(self.called)

    def test_write_signed_copy_timestamp_and_restrictions(self):
        certified = self.sign(blank(), CertificationLevel=1)
        self.sign(certified, "second", reject="UnauthorizedAccessException")
        self.assertFalse(self.called)
        stamped = self.sign(certified, "clock", TSA)
        self.validate(stamped)
        self.changes(stamped, "Permitted", "DocumentTimestamp")
        self.assertTrue(self.inspect(stamped)["Signatures"][-1]["ImprintMatches"])
        self.sign(blank(), "clock", TSA, Reason="Overt", reject="ArgumentException")
        self.assertFalse(self.called)
        self.sign(blank(third=b"/Rect [0 0 42 21]"), "clock", TSA, reject="InvalidOperationException")
        self.assertFalse(self.called)

    def test_write_signed_copy_field_locks(self):
        for modern in (False, True):
            settings = (b"<< /Type /SigFieldLock /Action /Include /Fields [10 0 R]" +
                        (b" /P 2" if modern else b"") + b" >>")
            data = blank(modern, first=b"/Lock 9 0 R", objects={9: settings, 10: b"(second)"})
            signed = self.sign(data)
            self.validate(signed)
            record, = self.inspect(signed)["SignatureRestrictions"]["Transforms"]
            self.assertEqual((record["Method"], record["Fields"], record["PermissionLevel"]),
                             ("FieldMDP", ["second"], 2 if modern else None))
            self.sign(signed, "second", reject="UnauthorizedAccessException")
            self.assertFalse(self.called)
            self.assertNotIn(b"/Fields [10 0 R]", signed[len(data):])
        data = blank(second=b"/Lock 9 0 R", objects={9: b"<< /Action /All /P 3 >>"})
        certified = self.sign(data, CertificationLevel=2)
        self.sign(certified, "second", reject="UnauthorizedAccessException")
        self.assertFalse(self.called)

    def test_write_signed_copy_seed_constraints(self):
        def seed(entries, modern=True):
            return blank(modern, first=b"/SV 9 0 R", objects={9: b"<< /Type /SV " + entries + b" >>"})
        required = (b"/Ff 79 /Filter /Adobe.PPKLite /SubFilter [/adbe.pkcs7.detached]"
                    b" /Reasons [(Approved)] /DigestMethod [/SHA256] /AddRevInfo false ")
        for modern in (False, True):
            data = seed(required + (b"/V 3" if modern else b"/V 2.0"), modern)
            self.sign(data, Reason="Approved")
            self.sign(data, Reason="Other", reject="InvalidOperationException")
            self.assertFalse(self.called)
            self.sign(data, Reason="Approved", Handler="Other.Handler", reject="InvalidOperationException")
            self.assertFalse(self.called)
        self.sign(data, kind=CADES, Reason="Approved", reject="InvalidOperationException")
        self.assertFalse(self.called)
        message = self.sign(data, Reason="Approved", digest="sha384", reject="InvalidDataException")
        self.assertIn("seedDigestMismatch", message)
        self.assertTrue(self.called)
        self.sign(seed(b"/Ff 8 /Reasons [(.)]"), Reason="Omitted", reject="InvalidOperationException")
        self.sign(seed(b"/MDP << /P 2 >>"), reject="InvalidOperationException")
        self.sign(seed(b"/Ff 128 /LockDocument /true"), CertificationLevel=1)
        self.sign(seed(b"/Ff 128 /LockDocument /true"), reject="InvalidOperationException")
        self.sign(seed(b"/Ff 32 /AddRevInfo true"), reject="NotSupportedException")
        self.assertFalse(self.called)
        self.sign(seed(b"/Ff 256 /AppearanceFilter (Stamp)"), reject="NotSupportedException")
        self.assertFalse(self.called)

    def test_write_signed_copy_required_signature_timestamp(self):
        data = blank(first=b"/SV 9 0 R", objects={
            9: b"<< /TimeStamp << /Ff 1 /URL (https://example.invalid/never) >> >>"})
        message = self.sign(data, reject="InvalidDataException")
        self.assertIn("seedTimestampMissing", message)
        stamped = self.sign(data, embedded_time=True)
        self.validate(stamped)
        linked, = self.inspect(stamped)["Signatures"][0]["SignatureTimestamps"]
        self.assertTrue(linked["ImprintMatches"])

    def test_write_signed_copy_identity_and_embedded_revocation(self):
        def seed(modern):
            return blank(modern, first=b"/SV 9 0 R", objects={
                9: b"<< /Ff 32 /SubFilter [/adbe.pkcs7.detached] /AddRevInfo true >>"})
        for modern in (False, True):
            data = seed(modern)
            signed = self.sign(data, preflight=True, embedded_lists=self.lists)
            self.assertTrue(self.called)
            self.assertEqual(self.trust(signed, "--embedded-evidence", "true")["Revocation"], "NotListed")
            self.sign(data, preflight=True, reject="InvalidDataException")
            self.assertTrue(self.called)
            self.sign(data, preflight=True, embedded_lists=self.lists[:1], reject="InvalidDataException")
            self.assertTrue(self.called)
        self.sign(blank(False), preflight=False, reject="ArgumentException")
        self.assertFalse(self.called)
        self.sign(blank(False), preflight=True, response="other", reject="InvalidDataException")
        self.assertTrue(self.called)
        for incomplete in ([], self.lists[:1], [self.lists[0], pki.crl(self.issuer, 3)]):
            self.sign(blank(False), preflight=True, lists=incomplete, reject="InvalidDataException")
            self.assertFalse(self.called)

    def test_write_signed_copy_encrypted_contents(self):
        for cipher in (mu.PDF_ENCRYPT_AES_128, mu.PDF_ENCRYPT_AES_256):
            data = encrypted(cipher, mu.PDF_PERM_PRINT | mu.PDF_PERM_ACCESSIBILITY,
                             blank(cipher == mu.PDF_ENCRYPT_AES_256))
            self.sign(data, password="reader", reject="UnauthorizedAccessException")
            self.assertFalse(self.called)
            signed = self.sign(data, password="owner", Reason="Offline claim")
            self.assertNotIn(b"Offline claim".hex().upper().encode(), signed[len(data):])
            with mu.open(stream=signed, filetype="pdf") as opened:
                self.assertGreater(opened.authenticate("owner"), 0)
                self.assertEqual(opened.page_count, 1)


if __name__ == "__main__":
    unittest.main()
