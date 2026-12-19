"""Crypt filter declarations, embedded file relationships and explicit overrides."""
import hashlib
import os
import unittest

from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.serialization import pkcs7

import test_pdf as core
import test_deferred_crypt as deferred
import test_incremental_copy as copies
from test_recipient import identity
from test_security_iso import aes_stream,secure,string


def related(cert,modern,first,second,private=b""):
    seed=os.urandom(20)
    cms=(pkcs7.PKCS7EnvelopeBuilder().set_data(seed).add_recipient(cert)
           .encrypt(serialization.Encoding.DER,[pkcs7.PKCS7Options.Binary]))
    if modern:
        key=hashlib.sha256(seed+cms).digest()
        method=b"/CFM /AESV3 /Length 256 "
    else:
        key=hashlib.sha1(seed+cms).digest()[:16]
        method=b"/CFM /AESV2 /Length 128 "
    # Two distinct names, deliberately the same method, seed and recipient.
    cf=b"<< /AuthEvent /EFOpen "+method+b"/Recipients "+string(cms)+b" "+private+b" >>"
    settings=(b"<< /Filter /Adobe.PubSec /SubFilter /adbe.pkcs7.s5 "+
              (b"/V 5 " if modern else b"/V 4 /P -2 ")+
              b"/StmF /Identity /StrF /Identity /EFF /DefEmbeddedFile "
              b"/CF << /DefEmbeddedFile "+cf+b" /Second "+cf+b" >> >>")
    def embedded(number,name):
        entries=b"/Type /EmbeddedFile /Subtype /text#2Fplain "
        if name is not None:
            entries+=b"/Filter /Crypt"
            if name!=b"-":
                entries+=b" /DecodeParms << "+(b"/Name /"+name if name else b"")+b" >>"
        data=b"payload %d"%number
        if name not in (b"Identity",b"",b"-"):
            objkey=key if modern else hashlib.md5(key+number.to_bytes(5,"little")+b"sAlT").digest()[:16]
            data=aes_stream(objkey,data)
        return core.stream(data,entries)
    return secure(core.RED,{
        1:core.CATALOG[:-2]+b"/Names << /EmbeddedFiles << /Names [(a) 8 0 R] >> >> >>",
        5:settings,6:embedded(6,first),7:embedded(7,second),
        8:(b"<< /Type /Filespec /F (a.txt) /EF << /F 6 0 R >> "
           b"/RF << /F [(b.txt) 7 0 R] >> >>")
    },rev=6 if modern else 4)


class TestCryptBindings(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    credentials=deferred.TestDeferredCrypt.credentials
    validate=copies.TestIncrementalCopy.validate

    @classmethod
    def setUpClass(cls):
        cls.pair=identity(133)

    def test_related_files_compare_effective_filter_names(self):
        for modern in (False,True):
            for first,second,expect in ((None,None,False),(None,b"DefEmbeddedFile",False),
                                        (b"Second",b"Second",False),(b"",b"Identity",False),
                                        (None,b"Second",True),(b"Second",b"Identity",True),
                                        (b"Identity",None,True)):
                data=related(self.pair[0],modern,first,second)
                for credential in (False,True):
                    if credential:
                        with self.credentials(self.pair):report=self.validate(data)
                    else:
                        report=self.validate(data)
                    issues=[i for i in report["Issues"] if i["Code"]=="attachment.relatedCryptFilter"]
                    self.assertEqual(len(issues),int(expect),(first,second,report["Issues"][:6]))
                    if expect:self.assertEqual(issues[0]["Clause"],"7.6.6" if modern else "7.6.5")
                    if credential:
                        self.assertNotIn("CredentialsRequired",{i["Code"] for i in report["Issues"]})
                    self.assertEqual(report["PagesExamined"],1)

    def test_crypt_dictionary_registered_private_data_and_name_default(self):
        for modern in (False,True):
            for name in (b"XXExample",b"pdfa_Example",b"PrivateUnregistered"):
                data=related(self.pair[0],modern,b"Identity",b"",b"/"+name+b" /Sensitive")
                report=self.validate(data)
                self.assertFalse(any(i["Code"] in ("CryptParameters","CryptFilterName",
                                 "attachment.relatedCryptFilter") for i in report["Issues"]))
                warnings=[i for i in report["PortabilityAdvice"] if i["Code"]=="CryptPrivateNameUnverified"]
                self.assertEqual(bool(warnings),name==b"PrivateUnregistered",warnings)
                self.assertNotIn("Sensitive",str(report))
                self.assertNotIn("PrivateUnregistered",str(report))
            data=related(self.pair[0],modern,b"Identity",b"-")
            report=self.validate(data)
            self.assertIn("CryptParameters",{i["Code"] for i in report["Issues"]})
            self.assertEqual(self.render(data),(255,0,0))
