"""Read the same signed objects through the dictionary, authorization and evidence paths."""
import unittest
from unittest.mock import patch

from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.asymmetric import rsa, ed25519, ed448

import test_pdf as core
import test_pdf_trust as pki
import test_signature_algorithms as schemes
import test_signature_changes as signed
import test_validation as diag
from test_timestamp_policy import OfflineTrust
from test_dss import append, reference_key


class Ripemd160(hashes.HashAlgorithm):
    # Request the provider's legacy algorithm by name. No custom primitive.
    name="ripemd160"
    digest_size=20
    block_size=64


class TestSignatureTables(OfflineTrust,unittest.TestCase):
    validate=diag.TestValidation.validate
    changes=signed.TestSignedChanges.changes

    def test_signature_table_joint_permissions_lock_and_legal(self):
        lock=b"/Action /Include /Fields [(order)]"
        legal=b"/Legal << /NonEmbeddedFonts 1 /OptionalContent false /Attestation (Review only) >>"
        for modern in (False,True):
            digest=b"" if modern else b"/DigestMethod /SHA256"
            refs=signed.ref(b"DocMDP",b"/P 2",digest=digest)+signed.ref(b"FieldMDP",lock,digest=digest)
            sig=signed.signature(refs).replace(b"/ByteRange",b"/Name (Declared) /Reason (Review) /ByteRange")
            signer=b"<< /T (author) /FT /Sig /V 6 0 R /Lock 10 0 R >>"
            data=signed.initial(self.author,modern=modern,extra=legal,
                                objects={5:signer,6:sig,10:b"<< /Type /SigFieldLock "+lock+b" >>"})
            self.validate(data)
            info=self.inspect(data)
            record,=info["Signatures"]
            self.assertEqual((record["Name"],record["Reason"],record["Integrity"]),("Declared","Review","Match"))
            self.assertEqual(info["LegalAttestation"]["Text"],"Review only")
            self.assertFalse(info["LegalAttestation"]["Differences"])
            controls=info["SignatureRestrictions"]
            self.assertEqual(controls["EffectivePermission"],2)
            self.assertCountEqual([row["Method"] for row in controls["Transforms"]],["DocMDP","FieldMDP"])
            blocked=append(data,{9:signed.TX.replace(b"one",b"four")})
            change,=self.changes(blocked,"Forbidden","Form.FillIn")["Changes"]
            self.assertEqual([x["Method"] for x in change["Restrictions"]],["FieldMDP"])
            allowed=append(data,{8:signed.OTHER.replace(b"two",b"four")})
            self.changes(allowed,"Permitted","Form.FillIn")
            if modern:
                # The DSS is an independent revision. A selected certificate
                # is evidence associated with this signer, never a trust root.
                key=reference_key(data)
                evidence=append(data,{
                    1:signed.catalog(legal+b" /DSS 11 0 R"),
                    11:b"<< /Type /DSS /Certs [12 0 R] /VRI << /"+key+b" 13 0 R >> >>",
                    12:core.stream(self.issuer[0].public_bytes(pki.DER)),
                    13:b"<< /Type /VRI /Cert [12 0 R] /TU (D:20261217070000Z) >>"})
                self.validate(evidence)
                later=self.inspect(evidence)
                report=later["DocumentSecurityStore"]
                self.assertFalse(report["Findings"])
                ref,=report["References"]
                self.assertEqual((ref["SignatureField"],ref["Key"],ref["Revision"]),("author",key.decode(),2))
                self.assertEqual(later["Signatures"][0]["CoveredRevision"],1)
                self.assertEqual(later["SignatureRestrictions"]["EffectivePermission"],2)

    def test_signature_table_usage_right_groups_and_owner(self):
        rights=(b"/Document [/FullSave] /Annots [/Copy /Create] /Form [/FillIn /Online] "
                b"/Signature [/Modify] /EF [/Import /Create] /P true /Msg (Offline)")
        for modern in (False,True):
            data=signed.initial(self.author,usage=rights,modern=modern)
            self.validate(data)
            control,=self.inspect(data)["SignatureRestrictions"]["Transforms"]
            self.assertFalse(control["Enforced"])
            self.assertEqual(control["Method"],"UR")
            self.assertCountEqual(control["UsageRights"],["Document.FullSave","Annots.Copy","Annots.Create",
                "Form.FillIn","Form.Online","Signature.Modify","EF.Import","EF.Create"])
            bad=rights.replace(b"/EF [/Import",b"/EF [/FillIn")
            self.validate(signed.initial(self.author,usage=bad,modern=modern),"UsageRightsNames")
            bad=rights.replace(b"/Msg (Offline)",b"/Msg /Offline")
            self.validate(signed.initial(self.author,usage=bad,modern=modern),"UsageRightsParameters")

    def test_signature_table_legacy_ripemd_encodings(self):
        key=rsa.generate_private_key(65537,2048)
        with patch.dict(schemes.HASHES,{"ripemd160":(Ripemd160(),"2b24030201","","2b2403030102")}):
            for modern in (False,True):
                for kind in (schemes.PKCS1,schemes.DETACHED):
                    data=schemes.signed(key,"ripemd160",kind,modern=modern)
                    self.validate(data)
                    sig,=self.inspect(data)["Signatures"]
                    self.assertEqual((sig["Integrity"],sig["DigestAlgorithm"],sig["SignatureAlgorithm"]),
                                     ("Match","RIPEMD160","RSA"))
                    self.assertTrue(sig["LegacyDigest"])

    def test_signature_table_subfilter_and_verified_family(self):
        for family,key,digest,levels in (
            ("ECDSA",self.author[1],"sha256",()),
            ("Ed25519",ed25519.Ed25519PrivateKey.generate(),"sha512",(32002,)),
            ("Ed448",ed448.Ed448PrivateKey.generate(),"shake_256",(32001,32002))):
            for kind in (schemes.DETACHED,schemes.SHA1):
                data=schemes.signed(key,digest,kind=kind,levels=levels,modern=True)
                record,=self.inspect(data)["Signatures"]
                self.assertEqual((record["Integrity"],record["SignatureAlgorithm"]),("Match",family))
                if kind==schemes.SHA1:
                    issue=self.validate(data,"SignatureAlgorithmSubFilter")["SignatureAlgorithmSubFilter"]
                    self.assertEqual(issue["Clause"],"12.8.3.1")
                else:
                    self.validate(data)
