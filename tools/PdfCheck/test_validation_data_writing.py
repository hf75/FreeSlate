"""Synthetic, offline evidence updates and timestamped long-term validation."""
import base64
import hashlib
import json
import os
import subprocess
import threading
import unittest

import pymupdf as mu
from cryptography import x509
import test_crl_scope as scope

import test_pdf as core
import test_document as doc
import test_pdf_trust as pki
import test_signature_history as history
from test_timestamp import der, oid, seq
from test_timestamp_policy import ON_TIME, timestamp_attribute
from test_signature_algorithms import CADES, TSA, wrapper
from test_signature_writing import ProviderFixtures, blank, packed_blank
from test_access_rights import encrypted
from test_dss import EMBEDDED, reference_key, append
from test_ocsp import status, responder, REVOKED


def fingerprint(data):
    return hashlib.sha256(data).hexdigest().upper()


def b64(data):
    return base64.b64encode(data).decode()


def public(pair):
    return b64(pair[0].public_bytes(pki.DER))


class StoreFixtures(ProviderFixtures):
    archive = history.TestArchive.archive

    def update(self, data, *, vri=True, created=None, stamp=None, instant=ON_TIME, response=None,
               issuers=None, lists=None, ocsp=(), reject=None, password=None, cancel=False,
               policies=(), tsa_identity=False, assertion_profile=None):
        self.count += 1
        self.source.write_bytes(data)
        out = self.out / f"validation-data-{self.count}.pdf"
        message = {"Root":public(self.root), "At":pki.AT.isoformat(), "Vri":vri,
                   "Issuers":[public(pair) for pair in ([self.issuer] if issuers is None else issuers)],
                   "Crls":[b64(item) for item in (self.lists if lists is None else lists)],
                   "Ocsp":[b64(item) for item in ocsp], "Stamp":stamp, "Cancel":cancel,
                   "Policies":[str(p) for p in policies], "Created":created,
                   "Assertions":str(assertion_profile) if assertion_profile else None,
                   "Tsa":public(self.tsa) if tsa_identity else None}
        env = os.environ.copy()
        if password is not None:
            env["FREESLATE_PDF_PASSWORD"] = password
        command = [*core.CHECK, "--test-validation-data-write", self.source, out]
        self.called = False
        with subprocess.Popen(command, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                              stderr=subprocess.PIPE, env=env) as process:
            timer = threading.Timer(60, process.kill)
            timer.start()
            try:
                process.stdin.write(json.dumps(message).encode() + b"\n")
                process.stdin.flush()
                line = process.stdout.readline()
                info = json.loads(line) if line else {}
                if "Before" in info:
                    self.called = True
                    source = base64.b64decode(info["Before"]) + base64.b64decode(info["After"])
                    if response == "different":
                        source += b"\n"
                    tsa = self.tsa
                    if response == "foreign":
                        other = pki.issue("Untrusted root", 43, ca=True)
                        tsa = pki.issue("External TSA", 44, other, eku=pki.TSA)
                    value = wrapper(tsa[1], tsa[0], source, "sha256", TSA, time=instant)
                    answer = "cancel" if response == "cancel" else b64(value)
                    process.stdin.write(answer.encode() + b"\n")
                    process.stdin.flush()
                    line = process.stdout.readline()
                    info = json.loads(line) if line else {}
                stdout, stderr = process.communicate(timeout=50)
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
        output = out.read_bytes()
        self.assertTrue(output.startswith(data))
        self.assertEqual(info["Findings"], [])
        self.store_info = info
        return output


class TestValidationDataWriting(StoreFixtures, unittest.TestCase):
    def test_write_dss_per_signature_selection_and_idempotence(self):
        other = pki.issue("Unrelated issuer", 81, self.root, ca=True)
        for classic in [True, False]:
            source = blank() if classic else packed_blank(True)
            first = self.sign(source, kind=CADES)
            signed = self.sign(first, "second")
            saved = self.update(signed, created=pki.AT.isoformat(), issuers=[other, self.issuer],
                                lists=[pki.crl(other), *self.lists], ocsp=[status(self.tsa, self.issuer)])
            rows = self.store_info["Items"]
            expected = {fingerprint(pair[0].public_bytes(pki.DER)) for pair in (self.author, self.issuer)}
            expected.update(map(fingerprint, self.lists))
            self.assertEqual({row["Sha256"] for row in rows}, expected)
            self.assertEqual(len(rows), 4)
            self.assertTrue(all(row["Revision"] == 4 for row in rows))
            selected = self.store_info["References"]
            self.assertEqual({item["Key"] for item in selected},
                             {reference_key(value).decode() for value in (first, signed)})
            self.assertEqual({item["SignatureField"] for item in selected}, {"approval", "second"})
            for item in selected:
                self.assertEqual(set(item["Certificates"] + item["Crls"]), {r["ObjectNumber"] for r in rows})
                self.assertEqual(item["OcspResponses"], [])
                self.assertEqual(item["Created"], "D:20261217070000Z")
            self.assertNotIn(b"/OCSP ", saved[len(signed):])
            self.validate(saved)
            same = self.update(saved, issuers=[], lists=[])
            self.assertEqual(same, saved)
            self.assertEqual(self.store_info["References"], selected)

    def test_write_dss_renewal_under_certification(self):
        certified = self.sign(blank(), CertificationLevel=1)
        once = self.update(certified, stamp="clock")
        self.changes(once, "Permitted", "DSS", "DocumentTimestamp")
        self.assertEqual([row["Revision"] for row in self.archive(once)["Signatures"]], [2, 4])
        twice = self.update(once, stamp="second", instant=b"20261217064000Z", issuers=[], lists=[])
        report = self.archive(twice)
        self.assertEqual(report["Status"], "Verified")
        self.assertEqual([row["Revision"] for row in report["Signatures"]], [2, 4, 6])
        self.assertEqual([row["TimestampRevision"] for row in report["Signatures"]], [4, 6, None])
        selected = self.store_info["References"]
        self.assertEqual({row["SignatureField"] for row in selected}, {"approval", "clock"})
        self.assertEqual({item["Revision"] for item in self.store_info["Items"]}, {3, 5})
        self.assertEqual(len(self.store_info["Items"]), 5)
        self.update(once, stamp="second", instant=b"20261217060000Z", reject="InvalidDataException")
        self.assertTrue(self.called)

    def test_write_dss_signature_time_and_omitted_vri(self):
        original = self.document(kind=CADES, unsigned=timestamp_attribute(self.tsa))
        saved = self.update(original, vri=False)
        self.assertEqual(self.store_info["References"], [])
        self.assertEqual(len(self.store_info["Items"]), 5)
        row = self.trust(saved, *EMBEDDED, intermediates=[])
        self.assertEqual(row["VerificationTimeUtc"], "2026-12-17T06:10:00+00:00")
        self.assertEqual(row["SigningTimestampProof"]["Chain"], "Valid")
        self.assertNotIn(b"/VRI", saved[len(original):])
        indexed = self.update(saved, issuers=[], lists=[])
        self.assertEqual(len(self.store_info["Items"]), 5)
        self.assertEqual(self.store_info["References"][0]["Revision"], 3)
        self.assertTrue(indexed.startswith(saved))

    def test_write_dss_status_choice_and_delegated_certificates(self):
        original = self.document()
        delegate = responder(self.issuer)
        response = status(self.author, self.issuer, responder=delegate)
        saved = self.update(original, lists=self.lists[:1], ocsp=[response])
        items = self.store_info["Items"]
        self.assertIn(fingerprint(delegate[0].public_bytes(pki.DER)), {r["Sha256"] for r in items})
        self.assertEqual([r["Sha256"] for r in items if r["Kind"] == "OCSPs"], [fingerprint(response)])
        row = self.trust(saved, *EMBEDDED, intermediates=[])
        self.assertEqual(row["Revocation"], "Good")
        first, = self.store_info["References"]
        self.assertEqual(len(first["Certificates"]), 3)
        self.assertEqual(len(first["OcspResponses"]), 1)
        self.assertEqual(len(first["Crls"]), 1)
        basic = status(self.author, self.issuer, bare=True)
        def unsigned(signature):
            values = seq(der(0xa0, seq(self.lists[0])), der(0xa1, seq(basic)))
            return der(0xa1, seq(oid("2a864886f70d0109100218"), der(0x31, values)))
        converted = self.update(self.document(unsigned=unsigned), lists=[])
        self.assertEqual(self.trust(converted, *EMBEDDED, intermediates=[])["Revocation"], "Good")
        self.assertEqual([r["Kind"] for r in self.store_info["Items"]].count("OCSPs"), 1)

    def test_write_dss_complete_delta_and_indirect_material(self):
        original = self.document()
        key = scope.crl(self.issuer, 1, reasons=frozenset({scope.KEY}))
        rest = scope.crl(self.issuer, 1, reasons=scope.REASONS - {scope.KEY})
        delta = scope.crl(self.issuer, 4, base=2, reason=scope.REMOVE)
        held = scope.crl(self.issuer, 2, reason=scope.HOLD)
        for chosen in [[key, rest], [held, delta]]:
            items = [self.lists[0], *chosen]
            output = self.update(original, lists=items)
            saved = self.store_info["Items"]
            self.assertEqual({r["Sha256"] for r in saved if r["Kind"] == "CRLs"}, set(map(fingerprint, items)))
            self.assertEqual(len(self.store_info["References"][0]["Crls"]), 3)
            self.assertEqual(self.trust(output, *EMBEDDED, intermediates=[])["Revocation"], "NotListed")
        subordinate = pki.issue("Separate CRL signer", 9, self.issuer)
        delegate = scope.certificate(subordinate, self.issuer, delegate=True)
        distribution = x509.DistributionPoint(scope.NAME, None, None, [x509.DirectoryName(delegate[0].subject)])
        self.author = scope.certificate(self.author, self.issuer, point=distribution)
        indirect = scope.crl(delegate, 1, indirect=True, names=scope.NAME, reason=scope.KEY)
        output = self.update(self.document(), lists=[indirect, *self.lists], issuers=[self.issuer, delegate])
        self.assertEqual(self.trust(output, *EMBEDDED, intermediates=[])["Revocation"], "NotListed")
        selected, = self.store_info["References"]
        self.assertEqual(len(selected["Certificates"]), 3)
        self.assertEqual(len(selected["Crls"]), 3)

    def test_write_dss_no_invalid_record_or_partial_output(self):
        data = self.sign(blank())
        self.update(data, cancel=True, reject="OperationCanceledException")
        self.update(blank(), reject="InvalidOperationException")
        self.update(self.document(modern=False), reject="NotSupportedException")
        self.update(data, vri=False, created=pki.AT.isoformat(), reject="ArgumentException")
        for options in [dict(lists=[]), dict(issuers=[]), dict(lists=[self.lists[0], pki.crl(self.issuer, 3)]),
                        dict(ocsp=[status(self.author, self.issuer, REVOKED)])]:
            self.update(data, stamp="clock", **options, reject="InvalidDataException")
            self.assertFalse(self.called)
        changed = data.replace(core.RED, core.RED.replace(b"1 0 0", b"0 1 0"))
        self.assertNotEqual(data, changed)
        self.update(changed, reject="InvalidDataException")
        for mode, error in [("cancel", "OperationCanceledException"), ("different", "InvalidDataException"),
                            ("foreign", "InvalidDataException")]:
            self.update(data, stamp="clock", response=mode, reject=error)
            self.assertTrue(self.called)

    def test_write_dss_preserves_encryption_and_permissions(self):
        source = encrypted(mu.PDF_ENCRYPT_AES_256, mu.PDF_PERM_PRINT | mu.PDF_PERM_ACCESSIBILITY, blank())
        signed = self.sign(source, password="owner")
        self.update(signed, password="reader", reject="UnauthorizedAccessException")
        saved = self.update(signed, password="owner", created=pki.AT.isoformat())
        self.assertNotIn(b"D:20261217".hex().upper().encode(), saved[len(signed):])
        with mu.open(stream=saved, filetype="pdf") as opened:
            self.assertTrue(opened.needs_pass)
            self.assertTrue(opened.authenticate("owner"))
            self.assertEqual(opened.page_count, 1)

    def test_vri_prefers_matching_response_and_keeps_revocation(self):
        original = self.document()
        other = status(self.author, self.issuer, by_name=True)
        selected = status(self.author, self.issuer)
        def sample(first):
            return append(original, {
                1:doc.catalog(b"/AcroForm << /Fields [5 0 R] >> /DSS 7 0 R"),
                7:(b"<< /Certs [8 0 R] /CRLs [9 0 R] /OCSPs [10 0 R 11 0 R] /VRI << /" +
                   reference_key(original) + b" << /Cert [8 0 R] /CRL [9 0 R] /OCSP [11 0 R] >> >> >>"),
                8:core.stream(self.issuer[0].public_bytes(pki.DER)), 9:core.stream(self.lists[0]),
                10:core.stream(first), 11:core.stream(selected)})
        row = self.trust(sample(other), *EMBEDDED, intermediates=[])
        self.assertEqual(row["Path"][0]["OcspSha256"], fingerprint(selected))
        bad = sample(status(self.author, self.issuer, REVOKED))
        row = self.trust(bad, *EMBEDDED, intermediates=[], code=1)
        self.assertEqual(row["Revocation"], "Revoked")
