"""Independent policy files and ephemeral CAdES responses for signed PDF 2.0 revisions."""
import unittest

import test_pades as profile
from test_signature_algorithms import CADES, TSA
from test_signature_writing import ProviderFixtures, blank


def seeded(entries=b"", *, choices=b"(1.2.3.9)", digest=profile.DIGEST, name=b"1.2.3.4"):
    settings = (b"<< /Type /SV " + entries + b" /Cert << /SignaturePolicyOID (" + name +
                b") /SignaturePolicyHashAlgorithm /SHA256 /SignaturePolicyHashValue <" + digest.hex().encode() +
                b"> /SignaturePolicyCommitmentType [" + choices + b"] >> >>")
    return blank(first=b"/SV 9 0 R", objects={9: settings})


class TestPadesWriting(ProviderFixtures, unittest.TestCase):
    rules = profile.TestPades.rules
    issues = profile.TestPades.issues

    def explicit(self, data, *paths, reject=None, **options):
        options.setdefault("signed_attributes", [profile.policy(), profile.commitment()])
        options.setdefault("PadesPolicyId", "1.2.3.4")
        return self.sign(data, kind=CADES, preflight=True, policies=paths, reject=reject, **options)

    def test_write_pades_pinned_policy_and_selected_commitment(self):
        rules = self.rules()
        for choices in [b"(1.2.3.9)", b"()", b"(1.2.3.7) (1.2.3.9)"]:
            output = self.explicit(seeded(choices=choices), rules[1])
            row = self.trust(output, *rules, crls=self.lists)
            self.assertEqual(row["PolicyStatus"], "Satisfied")
            self.assertEqual(row["Signature"]["Pades"]["Profile"], "PAdES-E-EPES")
            # Structure alone still has no locally approved policy.
            issues = self.issues(output)
            self.assertEqual(issues["PadesPolicyRequired"], "Limitation")
            self.assertNotIn("form.seedPolicyUnknown", issues)
        for data in [seeded(name=b"1.2.3.5"), seeded(digest=b"x"*32)]:
            self.explicit(data, rules[1], reject="InvalidOperationException")
            self.assertFalse(self.called)
        message = self.explicit(seeded(choices=b"(1.2.3.5)"), rules[1], reject="InvalidDataException")
        self.assertIn("seedPolicyMismatch", message)

    def test_write_pades_provider_id_hash_and_evaluator_must_match(self):
        self.explicit(blank(), reject="ArgumentException")
        self.assertFalse(self.called)
        for attrs in [[], [profile.commitment()], [profile.policy()],
                      [profile.policy(b"x"*32), profile.commitment()]]:
            self.explicit(blank(), self.rules()[1], signed_attributes=attrs, reject="InvalidDataException")
            self.assertTrue(self.called)
        self.explicit(blank(), self.rules()[1], PadesPolicyId=None, reject="InvalidDataException")
        self.explicit(blank(), self.rules(RequireSignatureTimestamp=True)[1], reject="InvalidDataException")
        self.explicit(blank(), self.rules(RequireSignatureTimestamp=True)[1], embedded_time=True)
        self.explicit(blank(), self.rules(Digests=["SHA384"])[1], reject="InvalidDataException")

    def test_write_pades_explicit_seed_precedence(self):
        data = seeded(b"/Ff 75 /Filter /Other /SubFilter [/adbe.pkcs7.detached] "
                      b"/Reasons [(Only)] /DigestMethod [/SHA512]")
        self.explicit(data, self.rules()[1], reject="InvalidOperationException")
        self.assertFalse(self.called)
        keys = ["Filter", "SubFilter", "Reasons"]
        message = self.explicit(data, self.rules(SupersededSeedValues=keys)[1], reject="InvalidDataException")
        self.assertTrue(self.called)
        self.assertIn("seedDigestMismatch", message)
        rules = self.rules(SupersededSeedValues=keys + ["DigestMethod"])
        output = self.explicit(data, rules[1])
        for code in ["HandlerMismatch", "EncodingMismatch", "ReasonMismatch", "DigestMismatch"]:
            self.assertEqual(self.issues(output)["form.seed" + code], "Limitation")
        self.assertEqual(self.trust(output, *rules, crls=self.lists)["PolicyStatus"], "Satisfied")
        self.explicit(data, self.rules(SupersededSeedValues=["MDP"])[1], reject="ArgumentException")
        self.assertFalse(self.called)

    def test_write_pades_revalidate_before_timestamp_renewal(self):
        rules = self.rules()
        author = self.explicit(blank(), rules[1])
        self.sign(author, "clock", TSA, reject="InvalidDataException")
        self.assertFalse(self.called)
        renewed = self.sign(author, "clock", TSA, preflight=True, policies=[rules[1]])
        records = self.inspect(renewed)["Signatures"]
        self.assertEqual([r["CoveredRevision"] for r in records], [2, 3])
        self.assertEqual([r["Integrity"] for r in records], ["Match", "Match"])
        other = self.rules(Digests=["SHA384"])
        self.sign(author, "clock", TSA, preflight=True, policies=[other[1]], reject="InvalidDataException")
        self.assertFalse(self.called)
