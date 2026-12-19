"""Signed controls for ISO 32000 tables 252 / 255 and 253 / 256, including EC3."""
import unittest

import test_signature_changes as change
import test_validation as checks
from test_timestamp_policy import OfflineTrust

CLAIMS = (b" /Name (Unverified) /M (D:20261217061000Z) /Reason (Testing)"
          b" /ContactInfo (Offline) /Location (Room 1)")


class TestSignatureDictionary(OfflineTrust, unittest.TestCase):
    validate = checks.TestValidation.validate

    def advice(self, code):
        self.assertIn(code, {i["Code"] for i in self.report["PortabilityAdvice"]})

    def test_signature_claims_and_counts(self):
        for modern in (False, True):
            extra = CLAIMS + (b" /Changes [1 2 3] /Prop_AuthTime 0 /Prop_AuthType /PIN"
                              b" /Prop_Build << >> /V 0")
            document = self.document(extra=extra, modern=modern)
            self.validate(document)
            record, = self.inspect(document)["Signatures"]
            self.assertEqual((record["Name"], record["Reason"], record["Date"], record["Integrity"]),
                             ("Unverified", "Testing", "D:20261217061000Z", "Match"))
            self.validate(self.document(modern=modern, extra=b" /Changes [0 -1 0] /Location /X /M (bad) /V 3"),
                          "SignatureChanges", "SignatureText", "SignatureDate", "SignatureFormatVersion")
        for value in (b"[0 1]", b"[0 0 1.0]", b"12"):
            self.validate(self.document(extra=b" /Changes " + value), "SignatureChanges")
        self.validate(self.document(extra=b" /V 1.0 /R 2 /Prop_Build (bad) /Prop_AuthTime 2.0 /Prop_AuthType /Other"),
                      "SignatureFormatVersion", "SignatureHandlerVersion", "SignatureBuild",
                      "SignatureAuthenticationTime", "SignatureAuthenticationType")
        for kind in (b"Password", b"Fingerprint"):
            self.validate(self.document(extra=b" /Prop_AuthType /" + kind))

    def test_timestamp_metadata_is_not_time_evidence(self):
        stamped = self.stamp(extra=CLAIMS + b" /V 0 /Prop_Build << >>")
        self.validate(stamped)
        self.advice("TimestampMetadata")
        record, = self.inspect(stamped)["Signatures"]
        self.assertEqual([record[k] for k in ("Name", "Reason", "Date")], [""] * 3)
        self.assertEqual(record["Integrity"], "Match")
        self.assertTrue(record["TimestampUtc"])
        for entry in (b"/V 1", b"/Changes [0 0 0]", b"/Prop_AuthType /PIN", b"/Prop_AuthTime 1"):
            self.validate(self.stamp(extra=b" " + entry), "TimestampDictionary")

    def test_signature_direct_and_private_keys(self):
        for modern in (False, True):
            self.validate(self.document(extra=b" /Adobe.PPKLite.Claim (private)", modern=modern))
            self.validate(self.document(extra=b" /Claim (private)", modern=modern), "SignaturePrivateName")
            self.validate(self.document(extra=b" /Other.Claim 1", modern=modern), "SignaturePrivateName")
            self.validate(self.document(extra=b" /Prop_Build << >> /Other.Claim 1", modern=modern))
        for entry in (b"/Metadata << >>", b"/AF []", b"/Name 5 0 R"):
            self.validate(self.document(extra=b" " + entry), "SignatureDirect")

    def test_signature_filter_inheritance_and_ec3(self):
        # The handler is inherited from the field's ancestor only under 1.7.
        source = change.signature().replace(b" /Filter /Adobe.PPKLite ", b" ")
        objects = {1: change.catalog(fields=b"10 0 R", permission=b""),
                   5: b"<< /T (child) /Parent 10 0 R /V 6 0 R >>", 6: source,
                   10: b"<< /T (parent) /FT /Sig /Filter /Adobe.PPKLite /Kids [5 0 R] >>"}
        old = change.initial(self.author, p=0, modern=False, objects=objects)
        self.validate(old)
        self.assertEqual(self.inspect(old)["Signatures"][0]["Integrity"], "Match")
        self.validate(change.initial(self.author, p=0, objects=objects), "SignatureFilter")
        self.validate(change.initial(self.author, p=0, modern=False, objects={6: source}), "SignatureFilter")

    def test_signature_deep_field_history(self):
        # The field tree is indirect, with more ancestors than both the old
        # widget walk and the nested-object fingerprint limit.
        depth = 302
        objects = {1: change.catalog(fields=b"10 0 R 7 0 R 8 0 R"),
                   5: b"<< /T (approval) /Parent %d 0 R /V 6 0 R >>" % depth,
                   6: change.signature(change.ref(b"DocMDP", b"/P 2")).replace(b" /Filter /Adobe.PPKLite ", b" "),
                   10: b"<< /FT /Sig /Filter /Adobe.PPKLite /T (parent) /Kids [11 0 R] >>"}
        for n in range(11, depth + 1):
            objects[n] = b"<< /T (x) /Parent %d 0 R /Kids [%d 0 R] >>" % (n - 1, n + 1 if n < depth else 5)
        old = change.initial(self.author, modern=False, objects=objects)
        self.validate(old)
        record, = self.inspect(old)["Signatures"]
        self.assertEqual(record["Field"], "parent." + "x." * (depth - 10) + "approval")
        filled = change.append(old, {9: change.TX.replace(b"one", b"four")})
        change.TestSignedChanges.changes(self, filled, "Permitted", "Form.FillIn")

    def test_signature_reference_digest_ec3(self):
        def doc(digest, modern=True):
            return change.initial(self.author, modern=modern, custom=change.ref(b"DocMDP", b"", digest=digest))
        for modern in (False, True):
            self.validate(doc(b"", modern))
            self.validate(doc(b"/DigestMethod (SHA256)", modern), "SignatureDigestName")
            self.validate(doc(b"/DigestMethod /Other", modern), "SignatureDigestName")
        self.validate(doc(b"/DigestMethod /SHA256"))
        self.advice("SignatureDigestDeprecated")
        self.validate(doc(b"/DigestMethod /MD5", False))
        self.advice("SignatureMD5")

    def test_signature_creation_order_ec3(self):
        # A document timestamp may follow a certification, never precede it.
        self.validate(change.approve(change.initial(self.author), self.tsa, timestamp=True))
        items = {1: change.catalog(fields=b"5 0 R", permission=b""),
                 5: b"<< /FT /Sig /T (clock) /V 6 0 R >>", 6: change.signature(timestamp=True)}
        first = change.seal(checks.base(extra=items, v20=True), self.tsa, timestamp=True)
        self.validate(first)
        later = {1: change.catalog(fields=b"5 0 R 7 0 R", permission=b"/DocMDP 8 0 R"),
                 7: b"<< /FT /Sig /V 8 0 R /T (certify) >>",
                 8: change.signature(change.ref(b"DocMDP", b"/P 2"))}
        reversed_order = change.seal(change.append(first, later), self.author)
        self.validate(reversed_order, "CertificationOrder")
        self.assertEqual([r["Integrity"] for r in self.inspect(reversed_order)["Signatures"]], ["Match", "Match"])

    def test_usage_rights_signature_ownership_and_order(self):
        for modern in (False, True):
            self.validate(change.initial(self.author, usage=b"/Form [/FillIn]", modern=modern))
            items = {1: change.catalog(permission=b"/UR3 6 0 R"),
                     5: b"<< /T (author) /FT /Sig /V 6 0 R >>"}
            shared = change.initial(self.author, usage=b"/Form [/FillIn]", modern=modern, objects=items)
            self.validate(shared, "UsageRightsReference")
        first = change.initial(self.author, p=0)
        later = {1: change.catalog(permission=b"/UR3 10 0 R"),
                 10: change.signature(change.ref(b"UR", b"/Form [/FillIn]", version=b"2.2"))}
        self.validate(change.seal(change.append(first, later), self.author), "UsageRightsOrder")


if __name__ == "__main__":
    unittest.main()
