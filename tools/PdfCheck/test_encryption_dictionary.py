"""Table 20, independently supplied public handlers, protected strings and trailer copies."""
import re
import unittest

import test_pdf as core
import test_crypto_filters as public
import test_security_iso as std
import test_incremental_copy as copies
from test_file_syntax import appendix


def fixture(modern):
    if modern:
        cfg,key=std.standard("reader")
        return std.secure(std.aes_stream(key,core.RED),{5:cfg})
    return std.legacy(b"reader",b"owner")


def setting(data):
    return data.split(b"\n5 0 obj\n",1)[1].split(b"\nendobj",1)[0]


def modify(data,old,new):
    before=setting(data)
    if old not in before:raise ValueError(old)
    after=before.replace(old,new,1)
    head,tail=data.rsplit(b"startxref\n",1)
    fixed=head.replace(before,after,1)
    return fixed+b"startxref\n"+str(int(tail.split()[0])+len(after)-len(before)).encode()+b"\n%%EOF\n"


class TestEncryptionDictionary(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    recipient=public.TestCryptoFilters.recipient

    @classmethod
    def setUpClass(cls):
        cls.cert,cls.key=public.identity(12)

    def report(self,data,secret="reader"):
        return copies.TestIncrementalCopy.validate(self,data,secret)

    def clean(self,data,secret="reader"):
        r=self.report(data,secret)
        self.assertEqual(r["Outcome"],"NoViolationsDetected",r)
        self.assertFalse(r["Recovered"])
        return r

    def test_handler_and_format_names_before_authentication(self):
        for modern in (False,True):
            source=fixture(modern)
            self.clean(source)
            for before,after,code in [(b"/Standard",b"null","EncryptionHandler"),
                    (b"/Standard",b"(Standard)","EncryptionHandler"),
                    (b"/Standard",b"/Standard /SubFilter 4","EncryptionFormat"),
                    (b"/V 5" if modern else b"/V 4",b"/V 3","EncryptionVersion"),
                    (b"/V 5" if modern else b"/V 4",b"/V 0","EncryptionVersion"),
                    (b"/V 5" if modern else b"/V 4",b"","EncryptionVersion")]:
                with self.subTest(modern=modern,replacement=after):
                    bad=modify(source,before,after)
                    report=self.report(bad,"wrong")
                    self.assertIn(code,{i["Code"] for i in report["Issues"]})
                    self.assertEqual(report["PagesExamined"],0)

    def test_number_code_and_integer_code_by_edition(self):
        for modern in (False,True):
            src=fixture(modern)
            version=b"/V 5" if modern else b"/V 4"
            data=modify(src,version,version+b".0")
            if modern:
                self.assertIn("EncryptionVersion",{i["Code"] for i in self.report(data)["Issues"]})
            else:self.clean(data)
            self.assertEqual(self.render(data,password="reader"),(255,0,0))
            changed=modify(src,version,version+b".5")
            self.assertIn("EncryptionVersion",{i["Code"] for i in self.report(changed)["Issues"]})

    def test_standard_identity_ignores_dictionary_redefinitions(self):
        fields=b"/StmF /Identity /StrF /Identity"
        settings,_=std.standard("reader",fields=fields)
        for override in (b"<< /Type /Other /CFM /AESV3 /Length 32 >>",b"/NotAFilter",b"null"):
            d=settings.replace(b"/CF <<",b"/CF << /Identity "+override)
            data=std.secure(core.RED,{5:d})
            self.clean(data)
            self.assertEqual(self.render(data,password="reader"),(255,0,0))
        # An explicit Identity in a protected page has the same meaning.
        d,_=std.standard("reader")
        data=std.secure(core.RED,{5:d.replace(b"/CF <<",b"/CF << /Identity << /CFM /AESV3 >>")},
                        b"/Filter /Crypt /DecodeParms << /Name /Identity >>")
        self.clean(data)
        self.assertEqual(self.render(data,password="reader"),(255,0,0))

    def test_public_format_is_an_explicit_fallback(self):
        with self.recipient():
            for edition in ("1.7","2.0"):
                data=public.protected(self.cert,edition)
                declared=modify(data,b"/Adobe.PubSec",b"/XXPrivate")
                self.assertEqual(self.render(declared),(255,0,0))
                self.assertEqual(self.info["Permissions"],public.PERMISSIONS)
                self.assertFalse(any(i["Clause"].startswith("7.6") for i in self.report(declared)["Issues"]))
                for sub in (b"",b"/SubFilter /XXPrivate"):
                    unsupported=modify(declared,b"/SubFilter /adbe.pkcs7.s5",sub)
                    result=self.report(unsupported)
                    self.assertEqual(result["PagesExamined"],0)
                    self.assertIn("ProcessingLimit",{i["Code"] for i in result["Issues"]})
                absent=modify(data,b"/SubFilter /adbe.pkcs7.s5",b"")
                self.assertIn("RecipientFormat",{i["Code"] for i in self.report(absent)["Issues"]})

    def test_encrypt_entry_stability_across_revisions(self):
        for modern in (False,True):
            data=fixture(modern)
            extra=b"/Encrypt %d 0 R "+re.search(rb"/ID \[[^\]]+\]",data)[0]
            kept=appendix(data,[(6,b"5")],size=7,extra=extra%5)
            changed=appendix(data,[(6,setting(data))],size=7,extra=extra%6)
            for content,warn in [(kept,False),(changed,modern)]:
                report=self.clean(content)
                self.assertEqual(report["RevisionCount"],2)
                self.assertEqual(warn,"ChangedEncryptionEntry" in {i["Code"] for i in report["PortabilityAdvice"]})
                self.assertEqual(self.render(content,password="reader"),(255,0,0))

    def test_handler_byte_strings_must_be_direct(self):
        cfg,key=std.standard("reader")
        for field in ("O","U","OE","UE","Perms"):
            with self.subTest(field=field):
                token=b"/"+field.encode()+b" "
                body=cfg.split(token,1)[1].split(b" ",1)[0]
                data=std.secure(std.aes_stream(key,core.RED),{5:cfg.replace(token+body,token+b"6 0 R"),6:body})
                for password in ("reader","wrong"):
                    result=self.report(data,password)
                    self.assertIn("IndirectEncryptionString",{issue["Code"] for issue in result["Issues"]})

    def test_direct_dictionary_trailers_compare_values_independently_of_order(self):
        cfg,key=std.standard("reader")
        data=std.secure(std.aes_stream(key,core.RED),{}).replace(b"/Encrypt 5 0 R",b"/Encrypt "+cfg)
        ids=re.search(rb"/ID \[[^\]]+\]",data)[0]
        self.clean(data)
        for change,warn in [(cfg.replace(b"/R 6 /V 5",b"/V 5 /R 6"),False),
                            (cfg.replace(b"/Length 256 ",b""),True)]:
            extra=b"/Encrypt "+change+b" "+ids
            updated=appendix(data,[(5,b"1")],size=6,extra=extra)
            r=self.clean(updated)
            self.assertEqual(warn,"ChangedEncryptionEntry" in {i["Code"] for i in r["PortabilityAdvice"]})

    def test_later_reuse_of_an_old_encryption_dictionary_number(self):
        cfg,key=std.standard("reader")
        data=std.secure(std.aes_stream(key,core.RED),{5:cfg})
        ids=re.search(rb"/ID \[[^\]]+\]",data)[0]
        title=b"<< /Filter /Standard /V 5 /Title "+std.string(std.aes_stream(key,b"New title"))+b" >>"
        new=appendix(data,[(5,title),(6,cfg)],size=7,extra=b"/Info 5 0 R /Encrypt 6 0 R "+ids)
        self.assertEqual(self.render(new,password="reader"),(255,0,0))
        self.assertEqual(self.info["Title"],"New title")
