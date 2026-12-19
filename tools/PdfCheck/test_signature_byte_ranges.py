"""Synthetic adjacent and partial PDF byte ranges, including explicit trust boundaries."""
import json
import unittest

import test_pdf as core
import test_signature_changes as change
import test_validation as checks
from test_signature_algorithms import DETACHED, CADES, TSA, SHA1, wrapper
from test_timestamp_policy import OfflineTrust, ON_TIME


def ranges(signer, modern, *, skip=0, kind=DETACHED, stale=False, legacy=b"1.7"):
    # Split the prefix at the header's binary comment. A positive skip
    # excludes one or more extra bytes. A negative one overlaps the ranges.
    gap = change.GAP
    role = b"DocTimeStamp" if kind == TSA else b"Sig"
    items = {
        1: change.catalog(fields=b"5 0 R", permission=b""),
        5: b"<< /T (approval) /FT /Sig /V 6 0 R >>",
        6: (b"<< /Type /" + role + b" /Filter /Adobe.PPKLite /SubFilter /" + kind +
            b" /ByteRange [0 10 0000000000 0000000000 0000000000 0000000000] /Contents " + gap + b" >>")}
    before, after = checks.base(extra=items, v20=modern).replace(b"%PDF-1.7", b"%PDF-" + legacy).split(gap)
    next_byte = 10 + skip
    pairs = (next_byte, len(before) - next_byte, len(before) + len(gap), len(after))
    before = before.replace(b"0000000000 0000000000 0000000000 0000000000",
                            b"%010d %010d %010d %010d" % pairs)
    covered = before[:10] + before[next_byte:] + after
    cms = wrapper(signer[1], signer[0], covered + (b"!" if stale else b""), "sha256", kind, time=ON_TIME)
    assert 2*len(cms) < len(gap)-2
    return before + b"<" + cms.hex().encode().ljust(len(gap)-2, b"0") + b">" + after


class TestSignatureByteRanges(OfflineTrust, unittest.TestCase):
    validate = checks.TestValidation.validate

    def test_signature_origin_versions(self):
        self.validate(ranges(self.author, False, legacy=b"1.3"))
        self.validate(ranges(self.author, False, legacy=b"1.3", kind=SHA1), "FeatureVersion")
        self.validate(ranges(self.author, False, legacy=b"1.4", kind=SHA1))
        items = {1: change.catalog(fields=b"5 0 R"), 5: b"<< /FT /Sig /T (approval) /V 6 0 R >>",
                 6: change.signature(change.ref(b"DocMDP", b"/P 2", digest=b""))}
        source = checks.base(extra=items)
        self.validate(change.seal(source.replace(b"%PDF-1.7", b"%PDF-1.5"), self.author), "TransformDigest")
        self.validate(change.seal(source.replace(b"%PDF-1.7", b"%PDF-1.6"), self.author))

    def test_adjacent_ranges_cover_a_revision(self):
        for modern in (False, True):
            data = ranges(self.author, modern)
            self.validate(data)
            record, = self.inspect(data)["Signatures"]
            self.assertEqual((record["Integrity"], record["Coverage"], record["CoveredRevision"]),
                             ("Match", "CurrentRevision", 1))
            self.assertEqual(record["PartialByteCount"], 0)
            self.assertEqual(record["SignedLength"], len(data))
            self.validate(ranges(self.author, modern, skip=-1), "SignatureInvalidByteRange")
            self.validate(ranges(self.author, modern, stale=True), "SignatureMismatch")
        self.validate(ranges(self.tsa, True, kind=TSA))
        self.validate(ranges(self.author, True, kind=CADES))

    def test_partial_range_match_does_not_authorize_a_revision(self):
        for modern in (False, True):
            data = ranges(self.author, modern, skip=1)
            record, = self.inspect(data)["Signatures"]
            self.assertEqual(record["Integrity"], "PartialMatch")
            self.assertEqual(record["Coverage"], "PartialRanges")
            self.assertEqual(record["PartialByteCount"], len(data) - len(change.GAP) - 1)
            self.assertFalse(record["CoversCurrentFile"])
            self.assertIsNone(record["CoveredRevision"])
            self.assertEqual(record["SignedLength"], 0)
            self.source.write_bytes(data)
            proc = core.probe("validate", self.source, timeout=20)
            self.assertEqual(proc.returncode, 3, proc.stdout)
            self.assertIn("SignaturePartialCoverage", {i["Code"] for i in json.loads(proc.stdout)["Issues"]})
            self.assertEqual(self.trust(data, code=3, crls=self.lists)["Chain"], "NotChecked")
            self.validate(ranges(self.author, modern, skip=1, stale=True), "SignatureMismatch")

    def test_whole_revision_required_for_timestamp_cades_and_multiple_signatures(self):
        for kind, signer in ((TSA, self.tsa), (CADES, self.author)):
            self.validate(ranges(signer, True, kind=kind, skip=1), "SignatureInvalidByteRange")
        update = {1: change.catalog(fields=b"5 0 R 7 0 R", permission=b""),
                  7: b"<< /T (next) /FT /Sig /V 8 0 R >>", 8: change.signature()}
        first = ranges(self.author, True, skip=1)
        second = change.seal(change.append(first, update), self.author)
        self.validate(second, "SignatureInvalidByteRange")
        self.assertEqual([x["Integrity"] for x in self.inspect(second)["Signatures"]],
                         ["InvalidByteRange", "Match"])


if __name__ == "__main__":
    unittest.main()
