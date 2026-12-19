"""Signature field constraints in both editions. Local independent CMS signatures."""
import datetime
import json
import unittest

from cryptography import x509
from cryptography.hazmat.primitives import hashes,serialization
from cryptography.hazmat.primitives.asymmetric import ec

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_signature_algorithms as cms
from test_form_validation import form
from test_revisions import update


def certificate(key,person="Synthetic Subject",issuer=None,parent=None,*,usage=None):
    subject=x509.Name([x509.NameAttribute(x509.NameOID.COMMON_NAME,person),
                       x509.NameAttribute(x509.NameOID.ORGANIZATION_NAME,"Tests")])
    at=datetime.datetime(2025,1,1,tzinfo=datetime.timezone.utc)
    ca=issuer is None
    builder=(x509.CertificateBuilder().subject_name(subject).issuer_name(subject if ca else issuer.subject)
             .public_key(key.public_key()).serial_number(1132 if ca else 48)
             .not_valid_before(at).not_valid_after(at+datetime.timedelta(days=3652))
             .add_extension(x509.BasicConstraints(ca=ca,path_length=None),critical=True)
             .add_extension(usage or x509.KeyUsage(True,False,False,False,False,ca,ca,None,None),critical=True)
             .add_extension(x509.CertificatePolicies([x509.PolicyInformation(x509.ObjectIdentifier("1.2.3.4"),None)]),
                            critical=False))
    return builder.sign(parent or key,hashes.SHA256())


def der(cert):
    return b"<"+cert.public_bytes(serialization.Encoding.DER).hex().encode()+b">"


def seeded(key,cert,seed,*,reason=b" /Reason (Approved)",modern=True,more=b"",unsigned=b"",legal=b"",
           digest="sha256",levels=()):
    gap=b"<"+b"0"*16384+b">"
    slots=b"0 0000000000 0000000000 0000000000"
    data=checks.base(extra={
        1:doc.catalog(b"/AcroForm << /Fields [5 0 R] /SigFlags 3 >> "+legal+cms.extensions(levels)),
        5:b"<< /T (approval) /FT /Sig /V 6 0 R /SV 7 0 R >>",
        6:b"<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached "+reason+
          b" /ByteRange ["+slots+b"] /Contents "+gap+b" "+more+b" >>",
        7:b"<< /Type /SV "+seed+b" >>"},v20=modern)
    before,after=data.split(gap)
    before=before.replace(slots,b"0 %010d %010d %010d"%(len(before),len(before)+len(gap),len(after)))
    block=cms.wrapper(key,cert,before+after,digest,cms.DETACHED,unsigned=unsigned)
    assert len(block)<=8192
    return before+b"<"+block.hex().encode().ljust(16384,b"0")+b">"+after


def unsigned(seed,modern=True,more=None):
    return form(b"/FT /Sig /T (approval) /SV 6 0 R",{6:b"<< "+seed+b" >>",**(more or {})},modern=modern)


class TestFieldSeeds(unittest.TestCase):
    setUp=core.TestImport.setUp

    @classmethod
    def setUpClass(cls):
        cls.key=ec.generate_private_key(ec.SECP256R1())
        cls.cert=certificate(cls.key)
        cls.other=certificate(ec.generate_private_key(ec.SECP256R1()),"Other")
        cls.parent=ec.generate_private_key(ec.SECP256R1())
        cls.root=certificate(cls.parent,"Test Issuer")
        cls.child=certificate(cls.key,"Test User",cls.root,cls.parent)

    def verify(self,source,*expect,limits=(),signed=False):
        self.source.write_bytes(source)
        result=core.probe("validate", self.source, timeout=30)
        self.assertIn(result.returncode,(0,1,3),result.stderr)
        self.assertEqual(self.source.read_bytes(),source)
        self.assertNotIn(b"Synthetic Subject",result.stdout)
        self.assertNotIn(b"private-marker",result.stdout)
        report=json.loads(result.stdout)
        self.assertFalse(report["Recovered"])
        self.assertEqual(report["OmittedIssues"],0)
        unexpected={"ProcessingLimit","ProcessingFailed","CredentialsRequired","InvalidData"}
        if signed:unexpected.update(["SignatureMismatch","SignatureMalformed","SignatureInvalidByteRange"])
        self.assertFalse([x for x in report["Issues"] if x["Code"] in unexpected],report["Issues"])
        got={i["Code"][5:]:i for i in report["Issues"] if i["Code"].startswith("form.seed")}
        self.assertEqual({k for k,x in got.items() if x["Severity"]=="Error"},set(expect),got)
        self.assertEqual({k for k,x in got.items() if x["Severity"]=="Limitation"},set(limits),got)
        return got

    def sign(self,seed,*expect,limits=(),**kwargs):
        return self.verify(seeded(self.key,self.cert,seed,**kwargs),*expect,limits=limits,signed=True)

    def test_seed_flags_versions_mdp_and_timestamps(self):
        for modern in (False,True):
            self.verify(unsigned(b"/V 2 /Ff 127 /MDP << /P 0 >> /TimeStamp << /URL (https://example.invalid/tsa) >>",modern))
            self.verify(unsigned(b"/MDP << /P -1 >> /TimeStamp << /Ff 2 /URL /missing >>",modern),
                        "seedPermission","seedTime")
            self.verify(unsigned(b"/MDP << /P 2.0 >> /TimeStamp << /URL (relative) >>",modern),
                        "seedPermission","seedTime")
            self.verify(unsigned(b"/V 4 /Ff 512 /DigestMethod [/MD5]",modern),
                        "seedVersion","seedFlags","seedDigest")
            self.verify(unsigned(b"/SubFilter [/adbe.x509.rsa_sha1] /AddRevInfo true",modern),"seedRevocation")
        self.verify(unsigned(b"/V 2.0 /Ff 64",False))
        self.verify(unsigned(b"/V 2.0",True),"seedVersion")
        self.verify(unsigned(b"/V 3 /Ff 511 /LockDocument /auto /AppearanceFilter (Stamp)"))
        self.verify(unsigned(b"/V 3 /Ff 128",False),"seedVersion","seedFlags")
        self.verify(unsigned(b"/LockDocument true /AppearanceFilter /Stamp"),"seedLock","seedAppearance")

    def test_certificate_der_and_policy_declarations(self):
        for modern in (False,True):
            self.verify(unsigned(b"/Cert << /Type /SVCert /Ff 111 /Subject ["+der(self.cert)+b"] /Issuer ["+
                der(self.other)+b"] /OID [(1.2.3.4)] /SubjectDN [<< /CN (Synthetic Subject) >>] "
                b"/KeyUsage [(1) (1xX000000extra)] /URL (https://example.invalid/new) /URLType /Browser >>",modern))
            bad=b"/Type /Bad /Ff 16 /Subject [<3000>] /OID [(4.3.2)] /URL <FF> /URLType 3 /KeyUsage [<FF>]"
            got=self.verify(unsigned(b"/Cert 7 0 R",modern,{7:b"<< "+bad+b" >>"}),
                "seedCertType","seedCertFlags","seedCertDer","seedPolicyIssuer","seedCertOid","seedUrl","seedKeyUsage")
            self.assertEqual(got["seedCertType"]["ObjectNumber"],7)
            self.verify(unsigned(b"/Cert << /Issuer ["+der(self.cert)[:-1]+b"00>] >>",modern),"seedCertDer")
            self.verify(unsigned(b"/Cert << /SubjectDN [<< /bad-name (x) /CN /bad >>] /Subject /wrong >>",modern),
                        "seedSubjectDN","seedCertArray")
        self.verify(unsigned(b"/Cert << /SignaturePolicyOID (1.2.3.5) /SignaturePolicyHashAlgorithm /SHA256 "
                             b"/SignaturePolicyHashValue <"+b"ab"*32+b"> /SignaturePolicyCommitmentType [()] >>"))
        self.verify(unsigned(b"/Cert << /SignaturePolicyOID (1.500) /SignaturePolicyHashValue <DEAD> "
                             b"/SignaturePolicyHashAlgorithm /SHA256 /SignaturePolicyCommitmentType [/bad] >>"),
                    "seedPolicyOid","seedPolicyHash","seedCommitment")

    def test_applied_constraints_optional_and_mandatory(self):
        bad=b"/Filter /Other /SubFilter [/XX_Missing] /DigestMethod [/SHA512] /Reasons [(Rejected)]"
        for modern in (False,True):
            self.sign(bad,modern=modern)
            got=self.sign(b"/Ff 75 "+bad,"seedHandlerMismatch","seedEncodingMismatch","seedDigestMismatch",
                          "seedReasonMismatch",modern=modern)
            self.assertEqual({x["ObjectNumber"] for x in got.values()},{7})
            self.sign(b"/Ff 75 /Filter /Adobe.PPKLite /SubFilter [/adbe.pkcs7.detached] "
                      b"/DigestMethod [/SHA512 /SHA256] /Reasons [(Rejected) (Approved)]",modern=modern)
            self.sign(b"/Ff 8 /Reasons [(.)]","seedReasonMismatch",modern=modern)
            self.sign(b"/Ff 8",reason=b"",modern=modern)
            self.sign(b"/Ff 8 /Reasons [(.)]",reason=b"",modern=modern)

    def test_key_usage_names_and_signer_certificate(self):
        self.sign(b"/Cert << /Ff 41 /Subject ["+der(self.cert)+b"] /SubjectDN [<< /CN (Synthetic Subject) >> "
                  b"<< /2.5.4.10 (Tests) >>] /KeyUsage [(0) (1X0XXXXXX11111)] >>")
        self.sign(b"/Cert << /Ff 41 /Subject ["+der(self.other)+b"] /SubjectDN [<< /CN (private-marker) >>] "
                  b"/KeyUsage [(01)] >>","seedSubjectMismatch","seedNameMismatch","seedUsageMismatch")
        self.sign(b"/Cert << /Subject ["+der(self.other)+b"] /KeyUsage [(0)] >>")
        self.sign(b"/Cert << /Ff 32 /KeyUsage [(?)] >>")
        self.sign(b"/Cert << /Ff 8 /SubjectDN [<< /Unknown (N) >>] >>",limits={"seedNameUnknown"})

    def test_digest_seed_edition_and_fixed_mechanism(self):
        from cryptography.hazmat.primitives.asymmetric import dsa
        seed=b"/Ff 64 /DigestMethod [/SHA384]"
        for key,digest,levels in ((cms.ED[0].generate(),"sha512",(32002,)),
                                  (cms.ED[1].generate(),"shake_256",(32001,32002))):
            data=seeded(key,cms.certificate(key),seed,digest=digest,levels=levels)
            self.verify(data,signed=True)
            self.assertEqual(doc.TestDocument.inspect(self,data)["Signatures"][0]["Integrity"],"Match")
        key=dsa.generate_private_key(2048)
        cert=cms.certificate(key)
        for modern in (False,True):
            data=seeded(key,cert,seed,modern=modern)
            self.verify(data,*(["seedDigestMismatch"] if modern else []),signed=True)
            self.assertEqual(doc.TestDocument.inspect(self,data)["Signatures"][0]["Integrity"],"Match")

    def test_nine_key_usage_positions_and_unused_tail(self):
        for mask in ("101011110","110111101"):
            usage=x509.KeyUsage(*(flag=="1" for flag in mask))
            cert=certificate(self.key,usage=usage)
            def source(pattern,modern):
                return seeded(self.key,cert,b"/Cert << /Ff 32 /KeyUsage [("+pattern.encode()+b")] >>",
                              modern=modern)
            for modern in (False,True):
                self.verify(source(mask+"extra",modern),signed=True)
                self.verify(source(mask[:3]+"?",modern),signed=True)
                for pos,bit in enumerate(mask):
                    with self.subTest(mask=mask,position=pos,modern=modern):
                        wrong=mask[:pos]+("1" if bit=="0" else "0")+mask[pos+1:]
                        self.verify(source(wrong,modern),"seedUsageMismatch",signed=True)

    def test_offline_issuer_and_policy_match(self):
        seed=b"/Cert << /Ff 6 /Issuer ["+der(self.root)+b"] /OID [(1.2.3.4)] >>"
        self.verify(seeded(self.key,self.child,seed),signed=True)
        self.verify(seeded(self.key,self.child,seed.replace(b"(1.2.3.4)",b"(1.2.3.5)")),
                    "seedCertPolicyMismatch",signed=True)
        self.sign(b"/Cert << /Ff 2 /Issuer ["+der(self.other)+b"] >>","seedIssuerMismatch")

    def test_approval_permissions_timestamp_and_revocation(self):
        self.sign(b"/MDP << /P 0 >> /LockDocument /false /Ff 128")
        self.sign(b"/MDP << /P 2 >> /LockDocument /true /Ff 128","seedMdpMismatch","seedLockMismatch")
        self.sign(b"/Ff 32 /AddRevInfo true /TimeStamp << /URL (https://example.invalid/tsa) /Ff 1 >>",
                  "seedRevocationMissing","seedTimestampMissing")
        self.sign(b"/Ff 256 /AppearanceFilter (private-marker)",limits={"seedAppearanceUnknown"})
        self.sign(b"/Ff 16 /LegalAttestation [(approved)]","seedLegalMismatch")
        self.sign(b"/Ff 16 /LegalAttestation [(approved)]",legal=b"/Legal << /Attestation (approved) >>")

    def test_signature_seed_follows_the_signed_prefix(self):
        for first,second,expected in [(b"Approved",b"Rejected",()),(b"Rejected",b"Approved",("seedReasonMismatch",))]:
            data=seeded(self.key,self.cert,b"/Ff 8 /Reasons [("+first+b")]")
            after=update(data,7,b"<< /Type /SV /Ff 8 /Reasons [("+second+b")] >>",8)
            self.verify(after,*expected,signed=True)

    def test_signed_timestamp_satisfies_only_the_matching_signature(self):
        from test_timestamp_policy import timestamp_attribute, pki
        issuer = pki.issue("Issuer", 351, ca=True)
        tsa = pki.issue("Time stamp service", 352, issuer, eku=pki.TSA)
        seed=b"/TimeStamp << /URL (https://example.invalid/tsa) /Ff 1 >>"
        for modern in (False,True):
            self.sign(seed,modern=modern,unsigned=timestamp_attribute(tsa))
            self.sign(seed,"seedTimestampMissing",modern=modern,unsigned=timestamp_attribute(tsa,damage="imprint"))
