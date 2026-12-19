"""Standard-handler revisions, Table 21 and compatibility of the signed P word."""
import re
import unittest

import pymupdf as mu
import test_crypto_filters as public
import test_incremental_copy as copies
import test_pdf as core
import test_security_iso as std
from test_encryption_dictionary import fixture,modify
from test_access_rights import encrypted


class TestStandardDeclaration(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    recipient=public.TestCryptoFilters.recipient

    @classmethod
    def setUpClass(cls):
        cls.cert,cls.key=public.identity(15)

    def codes(self,data,password="reader"):
        self.report=copies.TestIncrementalCopy.validate(self,data,password)
        return {i["Code"] for i in self.report["Issues"] if i["Clause"].startswith("7.6")}

    def test_handler_revision_code_by_edition(self):
        for modern in (False,True):
            source=fixture(modern)
            version=b"/R 6" if modern else b"/R 4"
            self.assertFalse(self.codes(source))
            integral=modify(source,version,version+b".0")
            self.assertEqual(self.codes(integral),{"EncryptionRevision"} if modern else set())
            self.assertEqual(self.render(integral,password="reader"),(255,0,0))
            for bad in (b"/R 8",b"/R 1",b"/R 0",b"",version+b".5"):
                self.assertIn("EncryptionRevision",self.codes(modify(source,version,bad)))
        raised=fixture(False).replace(b"%PDF-1.7",b"%PDF-2.0")
        self.assertIn("EncryptionRevision",self.codes(modify(raised,b"/R 4",b"/R 4.0")))

    def test_proprietary_revision_five_preserves_read_access(self):
        d,key=std.standard("reader",rev=5)
        older=std.secure(std.aes_stream(key,core.RED),{5:d},rev=5)
        for data,modern in ((older,False),(older.replace(b"%PDF-1.7",b"%PDF-2.0"),True)):
            self.assertEqual(self.render(data,password="reader"),(255,0,0))
            self.assertEqual("ProprietaryEncryptionRevision" in self.codes(data),modern)
            self.render(data,password="incorrect",fail="PdfPasswordException")

    def test_signed_permissions_preserve_role_and_operations(self):
        for modern in (False,True):
            source=fixture(modern)
            unsigned=modify(source,b"/P -4",b"/P 4294967292")
            self.assertIn("EncryptionPermissions",self.codes(unsigned))
            for password in ("reader","owner"):
                self.assertEqual(self.render(source,password=password),(255,0,0))
                before=self.info["AccessRights"]
                self.assertEqual(self.render(unsigned,password=password),(255,0,0))
                self.assertEqual(before,self.info["AccessRights"])
                self.assertEqual(self.info["Permissions"],-4)
        for word in (-3,-2,-68,-132,-8196):
            cfg,key=std.standard("reader",permissions=word)
            self.assertIn("EncryptionPermissions",self.codes(std.secure(std.aes_stream(key,core.RED),{5:cfg})))

    def test_legacy_revision_and_algorithm_pairing(self):
        for method,old,new in ((mu.PDF_ENCRYPT_RC4_40,1,2),(mu.PDF_ENCRYPT_RC4_128,2,1)):
            data=encrypted(method,mu.PDF_PERM_PRINT | (0xF00 if old==1 else 0))
            if old==1:
                incomplete=encrypted(method,mu.PDF_PERM_PRINT)
                self.assertIn("EncryptionRevision",self.codes(incomplete))
                self.assertIn("EncryptionPermissions",self.codes(incomplete))
            raw=re.search(rb"/V\s*%d\b"%old,data)[0]
            self.assertNotIn("EncryptionRevision",self.codes(data))
            # The revision-three check depends on the selective flags. In
            # revision two the reserved high flags alone cannot authorize them.
            swapped=data.replace(raw,raw[:-1]+str(new).encode(),1)
            if old==1:self.assertIn("EncryptionRevision",self.codes(swapped))
            else:
                self.assertNotIn("EncryptionRevision",self.codes(swapped))
                self.assertIn("EncryptionKeyLength",self.codes(swapped))

    def test_unknown_crypt_filter_references_are_reported(self):
        src=fixture(True)
        for lookup in (b"/StmF",b"/StrF",b"/EFF"):
            before=lookup+b" /StdCF" if lookup!=b"/EFF" else b"/Length 256"
            for value in (b"/Undefined",b"123"):
                data=modify(src,before,lookup+b" "+value)
                self.assertIn("CryptFilterName",self.codes(data,"wrong"))
        source=modify(src,b"/CF <<",b"/Other <<")
        self.assertIn("CryptFilterName",self.codes(source))

    def test_public_document_filter_name_in_both_editions(self):
        with self.recipient():
            for edition in ("1.7","2.0"):
                data=public.protected(self.cert,edition,name=b"Other")
                self.assertIn("RecipientCryptFilter",self.codes(data))
                self.assertEqual(self.render(data),(255,0,0))
                self.assertTrue(self.info["AccessRights"]["CanPrint"])
