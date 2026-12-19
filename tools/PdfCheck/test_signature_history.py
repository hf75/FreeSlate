"""Chronological document timestamps and independent DSS snapshots."""
import json
import re
import subprocess
import unittest

import test_pdf as core
import test_document as doc
import test_pdf_trust as pki
from test_timestamp_policy import OfflineTrust
from test_signature_algorithms import wrapper, TSA
from test_dss import append


def evidence(data, issuer, crls):
    contents = {
        1: doc.catalog(b"/AcroForm << /Fields [5 0 R] >> /DSS 7 0 R"),
        7: b"<< /Type /DSS /Certs [8 0 R] /CRLs [9 0 R 10 0 R] >>",
        8: core.stream(issuer[0].public_bytes(pki.DER)),
        9: core.stream(crls[0]),
        10: core.stream(crls[1])}
    return append(data, contents)


def stamp_save(data, tsa, instant, fields, *, altered=False):
    first = int(re.findall(rb"/Size (\d+)", data)[-1])
    refs = b" ".join(b"%d 0 R" % n for n in [*fields, first])
    slots = b"0 0000000000 0000000000 0000000000"
    gap = b"<" + b"0"*8192 + b">"
    catalog = b"/AcroForm << /Fields [" + refs + b"] >>" + (b" /DSS 7 0 R" if b"/DSS 7 0 R" in data else b"")
    unsigned = append(data, {
        1: doc.catalog(catalog),
        first: b"<< /FT /Sig /T (renewal%d) /V %d 0 R >>" % (first, first+1),
        first+1: (b"<< /Type /DocTimeStamp /Filter /Adobe.PPKLite /SubFilter /ETSI.RFC3161 "
                  b"/ByteRange [" + slots + b"] /Contents " + gap + b" >>")})
    before, after = unsigned.rsplit(gap, 1)
    before = before.replace(slots, b"0 %010d %010d %010d" % (len(before), len(before)+len(gap), len(after)))
    cms = wrapper(tsa[1], tsa[0], before+after+(b"x" if altered else b""), "sha256", TSA, time=instant)
    assert 2*len(cms) <= 8192
    return before + b"<" + cms.hex().encode().ljust(8192, b"0") + b">" + after


class TestArchive(OfflineTrust, unittest.TestCase):
    def archive(self, data, code=0, *args):
        self.source.write_bytes(data)
        path = self.out / "root.cer"
        path.write_bytes(self.root[0].public_bytes(pki.DER))
        result = subprocess.run([*core.CHECK, "trust", self.source, "--root", path, "--at", pki.AT.isoformat(),
                                 "--archive", "true", *args], capture_output=True, timeout=30)
        self.assertEqual(result.returncode, code, result.stderr or result.stdout)
        return json.loads(result.stdout)

    def test_archive_uses_only_verified_document_timestamps(self):
        data = evidence(self.document(), self.issuer, self.lists)
        once = stamp_save(data, self.tsa, b"20261217061000Z", [5])
        twice = stamp_save(once, self.tsa, b"20261217064000Z", [5, 11])
        report = self.archive(twice)
        self.assertEqual((report["Status"], report["LastTimestampRevision"]), ("Verified", 4))
        rows = report["Signatures"]
        self.assertEqual([x["Revision"] for x in rows], [1, 3, 4])
        self.assertEqual([x["TimestampRevision"] for x in rows], [3, 4, None])
        self.assertEqual([x["Verification"]["VerificationTimeUtc"][11:16] for x in rows], ["06:10", "06:40", "07:00"])
        self.assertTrue(all(x["Status"] == "Verified" for x in rows))
        self.assertEqual(self.archive(twice, 1, "--tsa-policy", "1.2.3.15")["Status"], "Invalid")

    def test_archive_reports_removed_signatures_and_unsigned_tail(self):
        data = evidence(self.document(), self.issuer, self.lists)
        once = stamp_save(data, self.tsa, b"20261217061000Z", [5])
        changed = append(once, {4: core.stream(b"0 1 0 rg 0 0 120 90 re f")})
        self.assertIn("UnsealedCurrentFile", self.archive(changed, 3)["Findings"])
        removed = stamp_save(once, self.tsa, b"20261217064000Z", [11])
        row = self.archive(removed, 1)["Signatures"][0]
        self.assertFalse(row["PresentInCurrentFile"])
        self.assertIn("SignatureRemoved", row["Findings"])
        self.assertEqual(self.archive(core.pdf(), 3)["Status"], "NoSignatures")

    def test_archive_broken_renewal_and_temporal_inversion(self):
        data = evidence(self.document(), self.issuer, self.lists)
        once = stamp_save(data, self.tsa, b"20261217061000Z", [5])
        inverted = stamp_save(once, self.tsa, b"20261217060000Z", [5, 11])
        self.assertIn("TimestampOrder", self.archive(inverted, 1)["Signatures"][1]["Findings"])
        damaged = stamp_save(once, self.tsa, b"20261217064000Z", [5, 11], altered=True)
        row = self.archive(damaged, 1)
        self.assertEqual(row["LastTimestampRevision"], 3)
        self.assertIn("IntegrityMismatch", row["Signatures"][-1]["Findings"])
        # A broken outer stamp cannot advance the time for the previous one.
        self.assertEqual(row["Signatures"][1]["Verification"]["VerificationTimeUtc"][11:16], "07:00")
        broken = once.replace(core.RED, core.RED.replace(b"1 0 0", b"0 1 0"))
        self.assertIsNone(self.archive(broken, 1)["LastTimestampRevision"])
