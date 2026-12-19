"""ISO 32000-2 12.8.3.4. Check profile requirements apart from byte integrity and trust."""
import hashlib
import json
import unittest

import test_pdf as core
import test_pdf_trust as pki
import test_validation as checks
import test_signature_algorithms as cms
from test_timestamp import der, seq, oid, integer
from test_timestamp_policy import OfflineTrust, timestamp_attribute, ON_TIME

AA = "2a864886f70d01091002"
TIME = "2a864886f70d010905"
POLICY = b"Example policy version 3\n"
DIGEST = hashlib.sha256(POLICY).digest()


def attr(tag, *values):
    return seq(oid(AA+f"{tag:02x}" if isinstance(tag,int) else tag),der(0x31,*sorted(values)))


def location():
    return attr(17, seq(der(0xa0,der(19,b"DE")),der(0xa1,der(12,"Köln".encode())),
                         der(0xa2,seq(der(12,b"First line"),der(12,b"Second line")))))


def commitment():
    return attr(16, seq(oid("2a0309")))


def policy(digest=DIGEST, qualifiers=b""):
    return attr(15, seq(oid("2a0304"),seq(seq(oid(cms.HASHES["sha256"][1])),der(4,digest)),qualifiers))


def content_time(tsa, damage=False):
    def create(content):
        token = cms.wrapper(tsa[1],tsa[0],content + (b"!" if damage else b""),"sha256",cms.TSA,time=ON_TIME)
        return attr(20,token)
    return create


def author_form(author, **options):
    return cms.signed(author[1],kind=cms.CADES,cert=author[0],**options)


class TestPades(OfflineTrust, unittest.TestCase):
    validate = checks.TestValidation.validate

    def form(self,*attributes,**options):
        return author_form(self.author,signed_extra=attributes,**options)

    def profile(self,data,integrity="Match"):
        sig, = self.inspect(data)["Signatures"]
        self.assertEqual(sig["Integrity"],integrity,sig)
        return sig["Pades"]

    def issues(self,data):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertIn(proc.returncode,(0,1,3),proc.stderr)
        return {x["Code"]:x["Severity"] for x in json.loads(proc.stdout)["Issues"]}

    def rules(self,**changes):
        rule = {"Id":"1.2.3.4","DigestAlgorithm":"SHA256","DigestHex":DIGEST.hex(),
                "Signers":[hashlib.sha256(self.author[0].public_bytes(pki.DER)).hexdigest()],
                "Digests":["SHA256"],"Commitments":["1.2.3.9"]}
        rule.update(changes)
        path = self.out / "reviewed.json"
        path.write_text(json.dumps(rule))
        return ["--pades-policy",path]

    def test_detached_der_padding_and_mandatory_cms_certificate(self):
        for modern in (False,True):
            data = self.document(modern=modern)
            self.assertIsNone(self.profile(data))
            self.validate(data)
            # Last hex digit inside the allocated gap. All covered bytes are still identical.
            end = data.index(b">",data.index(b"/Contents <"))
            self.validate(data[:end-1]+b"1"+data[end:],"SignatureMalformed")
            for invalid in ("encapsulated","no-cert"):
                self.validate(self.document(modern=modern,invalid=invalid),"SignatureMalformed")

    def test_bes_single_signer_and_signed_certificate_binding(self):
        for binding in ("v1","v2","both"):
            data = self.form(binding=binding)
            profile = self.profile(data)
            self.assertEqual((profile["Profile"],profile["Findings"]),("PAdES-E-BES",[]))
            self.validate(data)
        for opts,code in (({"binding":"none"},"PadesMissingBinding"),({"attributes":False},"PadesSignedAttributes")):
            data = self.form(**opts)
            self.assertIn(code,self.profile(data)["Findings"])
            self.validate(data,code)
            row = self.trust(data,code=1)
            self.assertEqual((row["Chain"],row["PolicyStatus"]),("Valid","Rejected"))
        self.validate(self.form(invalid="two-signers"),"PadesSignerCount")
        self.validate(self.form(invalid="content-type"),"PadesContentType")

    def test_dictionary_alternatives_and_signer_claims(self):
        time = attr(TIME,der(0x17,b"261217061000Z"))
        claimed = attr("04008195320101",seq(der(0xa0,seq(attr("2a0304",der(12,b"author"))))))
        data = self.form(time,location(),commitment(),claimed)
        profile = self.profile(data)
        self.assertTrue(profile["SigningTimeUtc"].startswith("2026-12-17T06:10:00"))
        self.assertEqual((profile["HasSignerLocation"],profile["CommitmentType"]),(True,"1.2.3.9"))
        self.assertEqual(profile["ClaimedAttributes"],1)
        self.validate(data)
        extra = b"/M (D:20261217061000Z) /Location (City) /Reason (Approval)"
        self.validate(self.form(extra=extra))
        clash = self.form(time,location(),commitment(),extra=extra)
        self.assertEqual(set(self.profile(clash)["Findings"]),
                         {"PadesTimeConflict","PadesLocationConflict","PadesReasonConflict"})
        self.validate(clash,"PadesTimeConflict","PadesLocationConflict","PadesReasonConflict")
        self.validate(self.form(extra=b"/Cert <00>"),"SignatureCertificate")
        # These profile rules are specific to ETSI.CAdES.detached.
        self.validate(self.document(extra=extra,signed_extra=[time,location(),commitment()]))

    def test_attribute_placement_cardinality_and_time_encoding(self):
        now = der(0x17,b"261217061000Z")
        self.validate(self.form(attr(TIME,der(0x18,b"20500101000000Z"))))
        for bad in (attr(TIME,now,now),attr(TIME,der(0x18,ON_TIME)),attr(TIME,der(0x17,b"261217061000+0000")),
                    attr(17,seq()),attr(17,seq(der(0xa2,seq(*(der(12,b"x") for _ in range(7)))))),
                    attr(16,seq(integer(2))),attr(16,seq(oid("2a0304"),seq()))):
            self.validate(self.form(bad),"PadesAttributeEncoding")
        self.validate(self.form(location(),location()),"PadesDuplicateAttribute")
        for value in (location(),commitment(),attr(TIME,now),policy()):
            self.validate(self.form(unsigned=der(0xa1,value)),"PadesUnsignedAttribute")
        for key in ("2a864886f70d010906",4,7,10):
            forbidden = attr(key,seq())
            self.validate(self.form(forbidden),"PadesForbiddenAttribute")
            self.validate(self.form(unsigned=der(0xa1,forbidden)),"PadesForbiddenAttribute")

    def test_explicit_policy_oid_hash_and_rule_are_all_enforced(self):
        data = self.form(policy(),commitment())
        info = self.profile(data)
        self.assertEqual((info["Profile"],info["Policy"]["Id"]),("PAdES-E-EPES","1.2.3.4"))
        self.assertEqual(info["Policy"]["DigestHex"],DIGEST.hex().upper())
        self.assertEqual(self.issues(data).get("PadesPolicyRequired"),"Limitation")
        row = self.trust(data,crls=self.lists,code=3)
        self.assertEqual((row["Chain"],row["PolicyStatus"]),("Valid","NotChecked"))
        self.assertIn("PadesPolicyNotEvaluated",row["Findings"])
        row = self.trust(data,*self.rules(),crls=self.lists)
        self.assertEqual(row["PolicyStatus"],"Satisfied")
        for args,code in (({"DigestHex":"fe"*32},"PadesPolicyMismatch"),({"Signers":["ab"*32]},"PadesPolicyRejected"),
                          ({"Digests":["SHA384"]},"PadesPolicyRejected"),({"Commitments":["1.2.3.8"]},"PadesPolicyRejected"),
                          ({"RequireSignatureTimestamp":True},"PadesPolicyRejected")):
            row = self.trust(data,*self.rules(**args),crls=self.lists,code=1)
            self.assertIn(code,row["Findings"])
        self.assertIn("PadesPolicyRejected",self.trust(data,*self.rules(),code=1)["Findings"])
        self.trust(data,*self.rules(Id="1.2.3.5"),crls=self.lists,code=3)

    def test_unknown_policy_hash_qualifiers_and_malformed_references(self):
        for bad in (attr(15,der(5)),policy(b"short"),policy(qualifiers=seq()),policy(qualifiers=seq(seq(oid("2a03"))))):
            self.validate(self.form(bad),"PadesSignaturePolicy")
        data = self.form(policy(b"\0"),commitment())
        self.assertFalse(self.profile(data)["Policy"]["HasKnownHash"])
        self.trust(data,*self.rules(),crls=self.lists,code=3)
        qualified = self.form(policy(qualifiers=seq(seq(oid("2a0309"),der(22,b"https://example.invalid/")))),commitment())
        self.assertEqual(self.profile(qualified)["Policy"]["Qualifiers"],["1.2.3.9"])
        self.trust(qualified,*self.rules(),crls=self.lists,code=1)
        for args in ({"DigestHex":"00"*32},{"DigestHex":"XX"*32},{"Digests":[]},{"Signers":[]},{"Unknown":False}):
            self.trust(data,*self.rules(**args),code=2)

    def test_content_and_signature_timestamps_bind_different_data(self):
        data = self.form(content_time(self.tsa),policy(),commitment(),unsigned=timestamp_attribute(self.tsa))
        self.assertEqual(self.profile(data)["ContentTimestamp"]["Integrity"],"Match")
        row = self.trust(data,*self.rules(RequireContentTimestamp=True,RequireSignatureTimestamp=True),crls=self.lists)
        self.assertEqual(row["PolicyStatus"],"Satisfied")
        self.assertTrue(row["HasVerifiedTimestamp"])
        self.assertEqual(row["ContentTimestamp"]["Chain"],"Valid")
        self.assertEqual(row["ContentTimestamp"]["Revocation"],"NotListed")
        only_content = self.form(content_time(self.tsa))
        self.validate(only_content)
        row = self.trust(only_content,"--require-timestamp","true",crls=self.lists,code=1)
        self.assertFalse(row["HasVerifiedTimestamp"])
        self.assertIn("SignatureTimestampRequired",row["Findings"])
        damaged = self.form(content_time(self.tsa,damage=True))
        self.assertEqual(self.profile(damaged)["ContentTimestamp"]["Integrity"],"Mismatch")
        self.validate(damaged,"PadesContentTimestamp")
        self.trust(damaged,crls=self.lists,code=1)
        self.validate(self.form(attr(20,seq(integer(1)))),"PadesContentTimestamp")
