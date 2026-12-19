"""Public handler compatibility flags and EC3 format thresholds."""
import hashlib
import os
import struct
import unittest

from cryptography.hazmat.decrepit.ciphers.algorithms import ARC4
from cryptography.hazmat.primitives.ciphers import Cipher

import test_pdf as core
import test_crypto_filters as public
import test_incremental_copy as copies
import test_deferred_crypt as deferred
from test_recipient import identity
from test_recipient_output import recipient,word
import test_recipient_output as writer
from test_security_iso import secure,string


def legacy(cert,sub):
    bits=40 if sub==3 else 128
    seed=os.urandom(20)
    grant=word(4)
    cms=public.rc2_envelope(cert,seed+struct.pack("<i",grant),58)
    key=hashlib.sha1(seed+cms).digest()[:bits//8]
    objkey=hashlib.md5(key+(4).to_bytes(5,"little")).digest()[:len(key)+5]
    cipher=Cipher(ARC4(objkey),None).encryptor()
    stream=cipher.update(core.RED)+cipher.finalize()
    handler=(b"<< /Filter /Adobe.PubSec /SubFilter /adbe.pkcs7.s%d /V %d "
             b"/Length %d /P %d /Recipients [%s] >>"%(sub,sub-2,bits,grant,string(cms)))
    return secure(stream,{5:handler},rev=4)


class TestRecipientFormat(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    credentials=deferred.TestDeferredCrypt.credentials
    validate=copies.TestIncrementalCopy.validate
    write=writer.TestRecipientOutput.write

    @classmethod
    def setUpClass(cls):
        cls.pair=identity(153)

    def test_public_permission_entry_is_distinct_from_cms(self):
        data=self.write([recipient(self.pair,4)],modern=False)
        with self.credentials(self.pair):
            for value in (b"",b"/P null",b"/P true",b"/P 0.1",b"/P -1.0",b"/P -2"):
                self.assertEqual(data.count(b"/P -3388"),1)
                saved=data.replace(b"/P -3388",value.ljust(8),1)
                report=self.validate(saved)
                self.assertEqual("RecipientPermissionEntry" in {i["Code"] for i in report["Issues"]},
                                 value!=b"/P -2",(value,report["Issues"]))
                self.assertEqual(self.render(saved),(255,0,0))
                self.assertEqual(self.info["Permissions"],word(4))
                self.assertFalse(self.info["AccessRights"]["CanCopy"])
                self.assertFalse(self.info["AccessRights"]["CanChangeEncryption"])
            modern=self.write([recipient(self.pair,4)])
            self.assertNotIn("/P",writer.settings(modern))
            self.assertEqual(self.validate(modern)["Outcome"],"NoViolationsDetected")

    def test_subfilter_version_by_public_format(self):
        with self.credentials(self.pair):
            for sub in (3,4,5):
                data=(legacy(self.pair[0],sub) if sub<5 else
                      self.write([recipient(self.pair,4)],modern=False))
                declarations=[(i,data.replace(b"%PDF-1.7",b"%%PDF-1.%d"%i,1)) for i in (sub-1,sub)]
                for minor,doc in declarations:
                    report=self.validate(doc)
                    messages=[item["Message"] for item in report["Issues"] if item["Code"]=="FeatureVersion"]
                    self.assertEqual(any("/adbe.pkcs7.s%d"%sub in s for s in messages),minor<sub,
                                     (sub,minor,messages,report["Issues"][:3]))
                    self.assertEqual(self.render(doc),(255,0,0))
