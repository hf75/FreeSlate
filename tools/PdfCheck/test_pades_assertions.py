"""Local typed claim decisions, attribute certificate binding and fail-closed paths."""
import json
import unittest

from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.asymmetric import ec

import test_pdf_trust as pki
import test_pades as profile
from test_timestamp import der, oid, integer, seq
from test_signature_algorithms import CADES
from test_signature_writing import blank
from test_validation_data_writing import StoreFixtures, b64, fingerprint, public


TYPED = der(12, b"reviewed locally")
CLAIM = der(4, b"private assertion value")
SIGNER_ATTRIBUTES = "04008195320101"


def certified(holder, authority, *, end=b"20261218110000Z", signing_key=None):
    """Build a disposable v2 attribute certificate independently of the reader."""
    algorithm = seq(oid("2a8648ce3d040302"))
    issuer_name = seq(der(0xa4, authority[0].subject.public_bytes()))
    holder_issuer = seq(der(0xa4, holder[0].issuer.public_bytes()))
    holder_id = seq(der(0xa0, holder_issuer, integer(holder[0].serial_number)))
    period = seq(der(24, b"20261216040000Z"), der(24, end))
    attributes = seq(profile.attr("2a0304", TYPED))
    info = seq(integer(1), holder_id, der(0xa0, issuer_name), algorithm, integer(26), period, attributes)
    signature = (signing_key or authority[1]).sign(info, ec.ECDSA(hashes.SHA256()))
    return seq(info, algorithm, der(3, b"\0", signature))


def assertion(*values):
    return profile.attr(SIGNER_ATTRIBUTES, seq(der(0xa2, seq(*values))))


def certificates(*values):
    return profile.attr(SIGNER_ATTRIBUTES, seq(der(0xa1, seq(*values))))


def rule(kind, type_id, value, authority=None):
    result = {"Kind": kind, "TypeId": type_id, "Sha256":fingerprint(value)}
    if authority is not None:
        result["Authority"] = authority
    return result


class TestPadesAssertions(StoreFixtures, unittest.TestCase):
    issues = profile.TestPades.issues

    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.authority = pki.issue("Approved attribute authority", 42, cls.issuer)
        cls.other = pki.issue("Other attribute authority", 43, cls.issuer)

    def form(self, *attrs, **args):
        return self.document(kind=CADES, signed_extra=attrs, **args)

    def approval(self, *rules, signer=None):
        path = self.out / "assertions.json"
        path.write_text(json.dumps({"Signer":fingerprint((signer or self.author)[0].public_bytes(pki.DER)),
                                    "Assertions":rules}))
        return path

    def decide(self, data, *rules, code=0, signer=None, lists=None):
        path = self.approval(*rules, signer=signer)
        return self.trust(data, "--pades-assertions", path, crls=self.lists if lists is None else lists, code=code)

    def test_pades_assertions_separate_structure_and_local_acceptance(self):
        claimed = profile.attr(SIGNER_ATTRIBUTES, seq(der(0xa1, seq(der(0xa1, seq(oid("2a0308"), TYPED)))),
                                                  der(0xa2, seq(seq(oid("2a0309"), CLAIM)))))
        data = self.form(claimed, profile.attr("2a030a", TYPED))
        one = rule("OtherAttributeCertificate", "1.2.3.8", TYPED)
        two = rule("SignedAssertion", "1.2.3.9", CLAIM)
        three = rule("SignedAttribute", "1.2.3.10", TYPED)
        self.assertEqual(self.issues(data)["PadesExternalAssertion"], "Limitation")
        pending = self.trust(data, crls=self.lists, code=3)
        self.assertEqual((pending["PolicyStatus"], pending["ExternalAssertionStatus"]), ("NotChecked", "NotChecked"))
        self.assertIn("PadesExternalAssertion", pending["Findings"])
        row = self.decide(data, one, two, three)
        self.assertEqual((row["PolicyStatus"], row["ExternalAssertionStatus"]), ("Satisfied", "AcceptedByCaller"))
        facts = row["Signature"]["Pades"]["ExternalAssertions"]
        self.assertEqual({(item["Kind"],item["TypeId"],item["Sha256"]) for item in facts},
                         {(item["Kind"],item["TypeId"],item["Sha256"]) for item in (one, two, three)})
        self.assertNotIn(b64(CLAIM), json.dumps(row))
        self.assertNotIn("private assertion", json.dumps(row))
        self.assertNotIn("PadesExternalAssertion", row["Findings"])
        # Unlisted unsigned attributes are outside the signed-claim policy.
        plain = self.form(unsigned=der(0xa1, profile.attr("2a030a", TYPED)))
        self.assertEqual(self.trust(plain, crls=self.lists)["ExternalAssertionStatus"], "NotApplicable")

    def test_pades_assertions_missing_denied_and_unknown_rules(self):
        data = self.form(assertion(seq(oid("2a0309"), CLAIM)))
        expected = rule("SignedAssertion", "1.2.3.9", CLAIM)
        for rules, code, issue in [
            ([rule("SignedAssertion", "1.2.3.8", CLAIM)], 3, "PadesAssertionUndecided"),
            ([rule("SignedAssertion", "1.2.3.9", TYPED)], 1, "PadesAssertionRejected")]:
            row = self.decide(data, *rules, code=code)
            self.assertIn(issue, row["Findings"])
            self.assertNotEqual(row["PolicyStatus"], "Satisfied")
        row = self.decide(data, expected, code=1, signer=self.tsa)
        self.assertEqual(row["ExternalAssertionStatus"], "Rejected")
        row = self.decide(data, expected, code=3, lists=[])
        self.assertIn("PadesAssertionPathIncomplete", row["Findings"])
        self.assertNotEqual(row["ExternalAssertionStatus"], "AcceptedByCaller")
        self.decide(data, expected, expected, code=2)

    def test_pades_attribute_certificate_bound_to_signer_and_authority(self):
        good = certified(self.author, self.authority)
        data = self.form(certificates(der(0xa0, good)))
        accepted = rule("AttributeCertificate", None, good, public(self.authority))
        row = self.decide(data, accepted)
        self.assertEqual(row["ExternalAssertionStatus"], "AcceptedByCaller")
        wrong = self.decide(data, rule("AttributeCertificate", None, good, public(self.other)), code=1)
        self.assertIn("PadesAssertionRejected", wrong["Findings"])
        for value, expected in [
            (certified(self.tsa, self.authority), "PadesAttributeCertificateBinding"),
            (certified(self.author, self.authority, end=b"20261217060000Z"), "PadesAttributeCertificateBinding"),
            (certified(self.author, self.authority, signing_key=self.other[1]), "PadesAssertionRejected")]:
            data = self.form(certificates(der(0xa0, value)))
            row = self.decide(data, rule("AttributeCertificate", None, value, public(self.authority)), code=1)
            self.assertIn(expected, row["Findings"])
            self.assertEqual(row["ExternalAssertionStatus"], "Rejected")
        # A profile with a syntactically valid binary field can still raise a
        # certificate parser exception inside the external decision callback.
        invalid = rule("AttributeCertificate", None, good, b64(b"invalid authority certificate"))
        row = self.decide(self.form(certificates(der(0xa0, good))), invalid, code=3)
        self.assertIn("PadesAssertionEvaluatorFailed", row["Findings"])
        self.assertEqual(row["ExternalAssertionStatus"], "NotChecked")
        self.assertEqual(row["PolicyStatus"], "NotChecked")

    def test_pades_assertions_malformed_and_bounded_before_policy(self):
        nested = CLAIM
        for _ in range(24):
            nested = seq(nested)
        malformed = [assertion(seq(oid("2a0309"))), assertion(seq(oid("2a0309"), CLAIM, TYPED)),
                     assertion(seq(oid("2a0309"), der(1, b"\x01"))),
                     certificates(der(0xa0, seq(integer(1)))), certificates(der(0xa1, seq(oid("2a0304")))),
                     certificates(der(0xa1, seq(oid("2a0304"), TYPED, TYPED))),
                     assertion(seq(oid("2a0309"), nested)),
                     assertion(*(seq(oid("2a0309"), der(4, b"a")) for _ in range(129)))]
        for attribute in malformed:
            data = self.form(attribute)
            self.assertEqual(self.issues(data)["PadesAttributeEncoding"], "Error")
            row = self.decide(data, rule("SignedAssertion", "1.2.3.9", CLAIM), code=1)
            self.assertEqual(row["PolicyStatus"], "Rejected")
            self.assertNotEqual(row["ExternalAssertionStatus"], "AcceptedByCaller")

    def test_pades_assertions_writing_and_renewal_require_policy(self):
        claim = assertion(seq(oid("2a0309"), CLAIM))
        approved = self.approval(rule("SignedAssertion", "1.2.3.9", CLAIM))
        options = dict(kind=CADES, preflight=True, signed_attributes=[claim], CertificationLevel=1)
        self.sign(blank(), **options, reject="InvalidDataException")
        self.assertTrue(self.called)
        data = self.sign(blank(), **options, assertion_profile=approved)
        self.update(data, stamp="clock", tsa_identity=True, reject="InvalidDataException")
        self.assertFalse(self.called)
        renewed = self.update(data, stamp="clock", tsa_identity=True, assertion_profile=approved)
        report = self.archive(renewed, 0, "--pades-assertions", approved)
        self.assertEqual(report["Status"], "Verified")
        original = report["Signatures"][0]["Verification"]
        self.assertEqual(original["ExternalAssertionStatus"], "AcceptedByCaller")
        denied = self.approval(rule("SignedAssertion", "1.2.3.9", TYPED))
        self.sign(blank(), **options, assertion_profile=denied, reject="InvalidDataException")
