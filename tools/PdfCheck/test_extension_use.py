"""Independent declaration, public listing, parameter and operation status."""
import json
import os
import subprocess
import unittest

from cryptography.hazmat.primitives.asymmetric import ec

import test_pdf as core
import test_document as doc
import test_editions as edition
from test_extension_declarations import iso
from test_gcm import protected
from test_pdf_mac import case
from test_signature_algorithms import signed, extensions
from test_validation import base


class TestExtensionUse(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect

    def audit(self, source, status=0):
        self.source.write_bytes(source)
        proc = subprocess.run([*core.CHECK,"validate",self.source],capture_output=True,timeout=30,
                              env=dict(os.environ,FREESLATE_PDF_PASSWORD="reader"))
        self.report=json.loads(proc.stdout)
        self.assertEqual(self.source.read_bytes(),source)
        self.assertEqual(proc.returncode,status,self.report["Issues"][:5])
        self.assertNotIn("host.invalid",str(self.report))
        return {e["ExtensionLevel"]:e for e in self.report["ExtensionChecks"]}

    def test_usage_declarations_only_and_registered_prefixes(self):
        names = b"/ISO_ [" + iso(32001,2022,45874) + b" " + iso(32002,2022,45875) + b"]"
        data = edition.extensions(names,b"2.0")
        rows=self.audit(data,3)
        for level,item in rows.items():
            self.assertEqual(item["Usage"],"NoObservedUse")
            self.assertEqual(item["Registration"],"PublicListing")
            self.assertTrue(item["MatchesKnownDeclaration"])
            self.assertEqual(item["Ordinal"],level-32000)
        for modern in (False,True):
            def declaration(name, index):
                info=b"/URL (https://host.invalid/)" if modern else b""
                return b"/"+name+b" << /BaseVersion /1.7 /ExtensionLevel %d "%index+info+b" >>"
            data = edition.extensions(b" ".join(declaration(name,i) for i,name in enumerate(
                (b"pdfa",b"PDFa",b"pDfA",b"ABC#70",b"Q000"),1)), b"2.0" if modern else b"1.7")
            found=self.audit(data,3)
            entries=self.inspect(data)["DeveloperExtensions"]
            self.assertEqual([x["Registration"] for x in entries],
                             ["PublicListing","PublicListing","Unverified","PublicListing","Unverified"])
            self.assertEqual([x["Registration"] for x in found.values()],[x["Registration"] for x in entries])
            self.assertTrue(all(x["Usage"]=="Unknown" for x in found.values()))

    def test_usage_digest_seed_has_no_verified_signature(self):
        seed=base(extra={1: doc.catalog(b"/AcroForm << /Fields [5 0 R] >> " + extensions((32001,))),
                         5: b"<< /T (approval) /FT /Sig /SV 6 0 R >>",
                         6: b"<< /Type /SV /DigestMethod [/SHA3-384] >>"}, v20=True)
        status=self.audit(seed)[32001]
        self.assertEqual(status["Usage"],"ParametersChecked")
        self.assertEqual(status["VerifiedUses"],0)
        self.assertGreaterEqual(status["ParameterChecks"],1)

    def test_usage_signature_matching_and_missing_declarations(self):
        key=ec.generate_private_key(ec.SECP384R1())
        data=signed(key,"sha3_384",levels=(32001,32002))
        rows=self.audit(data)
        self.assertEqual(set(rows),{32001,32002})
        for item in rows.values():
            self.assertEqual(item["Usage"],"Verified")
            self.assertTrue(item["MatchesKnownDeclaration"])
            self.assertGreater(item["VerifiedUses"],0)
        damaged=data.replace(core.RED, core.RED.replace(b"1 0 0",b"0 1 0"))
        early=self.audit(damaged,1)
        self.assertEqual(early[32001]["Usage"],"Failed")
        # A bad content hash stops CMS validation before curve selection.
        self.assertEqual(early[32002]["Usage"],"NoObservedUse")
        self.assertEqual(early[32002]["VerifiedUses"],0)
        rows=self.audit(signed(key,"sha3_384",levels=(32001,)),1)
        self.assertIsNone(rows[32002]["Ordinal"])
        self.assertFalse(rows[32002]["MatchesKnownDeclaration"])
        self.assertEqual(rows[32002]["Usage"],"Verified")
        item=self.audit(signed(ec.generate_private_key(ec.SECP256R1()),"sha512",levels=(32002,)),1)[32002]
        self.assertEqual(item["Usage"],"Failed")

    def test_usage_aes_gcm_payload_authentication_and_nonce_conflicts(self):
        item=self.audit(protected()[0])[32003]
        self.assertEqual(item["Usage"],"Verified")
        self.assertGreaterEqual(item["VerifiedUses"],6)
        for kws in (dict(reuse=True),dict(bad=1),dict(bad=3)):
            item=self.audit(protected(**kws)[0],1)[32003]
            self.assertEqual(item["Usage"],"Failed")
            self.assertGreater(item["FailedUses"],0)
        item=self.audit(protected(declared=False)[0],1)[32003]
        self.assertIsNone(item["Ordinal"])
        self.assertFalse(item["MatchesKnownDeclaration"])
        self.assertEqual(item["Usage"],"Verified")

    def test_usage_mac_independent_of_declaration(self):
        for params in ({},{"attached":True}):
            item=self.audit(case(**params)[0])[32004]
            self.assertTrue(item["MatchesKnownDeclaration"])
            self.assertEqual(item["Usage"],"Verified")
        for kwargs in (dict(invalid="code"),dict(present=False)):
            item=self.audit(case(**kwargs)[0],1)[32004]
            self.assertEqual(item["Usage"],"Failed")
            self.assertTrue(item["MatchesKnownDeclaration"])
