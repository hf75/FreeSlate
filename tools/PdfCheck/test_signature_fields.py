"""Signature field positions, appearance generation and independent verification."""
import json
import unittest

import pymupdf as mu
import test_pdf as core
import test_document as doc
import test_form_validation as forms
from test_appearance_iso import TestStoredAppearance as _Modes, RED, GREEN, paint
from test_signature_writing import ProviderFixtures, blank
from test_signature_algorithms import TSA

mode=_Modes.mode
del _Modes


def location(modern=True,*,rect=b"10 10 110 80",flags=4,extra=b"",kids=0,objects=None):
    normal=b"/AP << /N 9 0 R /D 9 0 R /R 9 0 R >>"
    widget=(b"/Type /Annot /Subtype /Widget /Rect ["+rect+b"] /P 3 0 R /F %d "%flags+normal)
    annotations=b"[5 0 R]"
    items={9:paint(b"0 1 0"),**(objects or {})}
    if kids:
        annotations=b"[" + b" ".join(b"%d 0 R"%(10+i) for i in range(kids)) + b"]"
        for i in range(kids):
            items[10+i]=b"<< "+widget+b" /Parent 5 0 R >>"
        widget=b"/Kids "+annotations
    items[3]=doc.page(b"/Resources << >> /Annots "+annotations)
    return blank(modern,first=widget+b" "+extra,objects=items)


class TestSignatureFields(ProviderFixtures,unittest.TestCase):
    check=forms.TestFormValidation.check
    render=core.TestImport.render
    mode=mode

    def test_signature_rectangle_and_location_count(self):
        for modern in (False,True):
            self.check(location(modern,rect=b"25 12 25 12"))
            self.check(location(modern,kids=1))
            self.check(location(modern,kids=2),*(["signatureWidgets"] if modern else []))
            self.check(location(modern,rect=b"25 12 25 13"),"signatureRectangle")
            self.check(location(modern,rect=b"25 12 30 12",kids=1),"signatureRectangle")
            self.assertEqual(self.render(location(modern,rect=b"25 12 25 12")),RED)
            self.assertEqual(self.render(location(modern,rect=b"110 80 10 10")),GREEN)
        data=location(kids=2)
        self.sign(data,reject="InvalidDataException")
        self.assertFalse(self.called)

    def test_signature_flags_win_over_print_and_rollover(self):
        for modern in (False,True):
            ordinary=location(modern,flags=4,kids=1)
            self.assertEqual(self.mode(ordinary,"Down","--usage","Print"),GREEN)
            self.assertEqual(len(self.inspect(ordinary,"--areas","1")["Areas"]),1)
            for hidden in (2,32,32|256):
                data=location(modern,flags=4|hidden,kids=1)
                self.assertEqual(self.render(data),RED)
                self.assertEqual(self.mode(data,"Rollover"),RED)
                self.assertEqual(self.mode(data,"Down","--usage","Print"),RED)
                self.assertEqual(self.inspect(data,"--areas","1")["Areas"],[])

    def test_signature_lock_numeric_permission(self):
        for spelling in (b"1.0",b"2.",b"3.00",b"2"):
            data=blank(first=b"/Lock 9 0 R",objects={9:b"<< /Action /All /P "+spelling+b" >>"})
            self.check(data)
        for invalid in (b"0",b"2.01",b"4",b"(1)",b"/P"):
            self.check(blank(first=b"/Lock 9 0 R",objects={9:b"<< /Action /All /P "+invalid+b" >>"}),
                       "lockPermission")
        signed=self.sign(blank(first=b"/Lock 9 0 R",objects={9:b"<< /Action /All /P 2.0 >>"}))
        self.assertEqual(self.inspect(signed)["SignatureRestrictions"]["EffectivePermission"],2)

    def test_signature_new_appearance_and_unrelated_status(self):
        for modern in (False,True):
            source=location(modern,kids=int(modern))
            label="Test Author" if modern else "Müller"
            data=self.sign(source,Appearance={"Name":"Identity","Label":label})
            self.validate(data)
            self.assertEqual(self.inspect(data)["Signatures"][0]["Integrity"],"Match")
            with mu.open(stream=data,filetype="pdf") as out:
                obj=10 if modern else 5
                kind,normal=out.xref_get_key(obj,"AP/N")
                self.assertEqual(kind,"xref")
                self.assertNotEqual(normal,"9 0 R")
                self.assertEqual(out.xref_get_key(obj,"AP/R")[0],"null")
                self.assertEqual(out.xref_get_key(obj,"AP/D")[0],"null")
                self.assertIn(label,out[0].get_text())
                self.assertNotIn("Match",out[0].get_text())
                self.assertNotIn("Valid",out[0].get_text())
                # The old AP is still physically covered by the signature.
                self.assertIn(b"0 1 0 rg",out.xref_stream(9))
            normal=self.render(data)
            self.assertIn(label,self.page["Text"])
            self.assertNotEqual(normal,GREEN)
            tampered=data.replace(b"0 1 0 rg",b"0 0 1 rg",1)
            self.assertNotEqual(tampered,data)
            self.assertNotEqual(self.inspect(tampered)["Signatures"][0]["Integrity"],"Match")
            self.render(tampered)
            self.assertIn(label,self.page["Text"])

    def test_signature_named_appearance_requires_local_provider(self):
        source=location(extra=b"/SV 10 0 R",objects={10:b"<< /Type /SV /Ff 256 /AppearanceFilter (Office) >>"})
        for opts in ({},{"Appearance":{"Name":"Other","Label":"Nobody"}}):
            self.sign(source,reject="NotSupportedException",**opts)
            self.assertFalse(self.called)
        stamp={"Name":"Office","Label":"Department A"}
        copy=self.sign(source,Appearance=stamp)
        self.render(copy)
        self.assertIn(stamp["Label"],self.page["Text"])
        self.source.write_bytes(copy)
        report=json.loads(core.probe("validate",self.source,timeout=35).stdout)
        issues=[i for i in report["Issues"] if i["Severity"] in ("Error","Limitation")]
        self.assertEqual([(i["Code"],i["Severity"]) for i in issues],[("form.seedAppearanceUnknown","Limitation")])
        self.sign(location(flags=32),Appearance=stamp,reject="InvalidOperationException")
        self.assertFalse(self.called)
        self.sign(blank(),field="clock",kind=TSA,Appearance=stamp,reject="ArgumentException")
        self.assertFalse(self.called)
        self.sign(location(),Appearance={"Name":"Office","Label":"\n"},reject="ArgumentException")
        self.assertFalse(self.called)

    def test_signature_default_appearance_and_permitted_second_approval(self):
        source=location(kids=1)
        first=self.sign(source,field="second",CertificationLevel=2)
        second=self.sign(first)
        self.validate(second)
        self.render(second)
        self.assertIn("Signature",self.page["Text"])
        self.assertEqual([s["Integrity"] for s in self.inspect(second)["Signatures"]],["Match","Match"])
        self.changes(second,"Permitted","Signature.Modify")

    def test_signature_legacy_multiple_pages_use_distinct_widgets(self):
        def example(*,reuse=False,hidden=False):
            def widget(number,flags):
                return (b"<< /Type /Annot /Subtype /Widget /Parent 5 0 R /Rect [25 12 95 36] "
                        b"/P %d 0 R /F %d /AP << /N 9 0 R >> >>"%(number,flags))
            return blank(False,first=b"/Kids [10 0 R 11 0 R]",objects={
                2:b"<< /Type /Pages /Count 2 /Kids [3 0 R 12 0 R] /MediaBox [0 0 120 90] >>",
                3:doc.page(b"/Resources << >> /Annots [10 0 R]"),
                9:paint(b"0 1 0"),10:widget(3,4),11:widget(12,36 if hidden else 4),
                12:doc.page(b"/Resources << >> /Annots [%d 0 R]"%(10 if reuse else 11))})
        for hidden in (False,True):
            source=example(hidden=hidden)
            data=self.sign(source,Appearance={"Name":"Local","Label":"Twin"})
            self.validate(data)
            self.assertEqual(self.inspect(data)["Signatures"][0]["Integrity"],"Match")
            with mu.open(stream=data,filetype="pdf") as out:
                self.assertIn("Twin",out[0].get_text())
                self.assertNotEqual(out.xref_get_key(10,"AP/N")[1],"9 0 R")
                if hidden:
                    self.assertEqual(out.xref_get_key(11,"AP/N")[1],"9 0 R")
                else:
                    self.assertIn("Twin",out[1].get_text())
                    self.assertNotEqual(out.xref_get_key(11,"AP/N")[1],"9 0 R")
        self.sign(example(reuse=True),reject="InvalidDataException")
        self.assertFalse(self.called)

    def choices(self,seed,modern=True,*,handler="Adobe.PPKLite",
                offers=("adbe.pkcs7.detached","ETSI.CAdES.detached")):
        import subprocess
        from test_field_seeds import unsigned
        data=unsigned(seed,modern)
        self.source.write_bytes(data)
        proc=subprocess.run([*core.CHECK,"signature-choices",self.source,"approval",handler,*offers],
                            capture_output=True,timeout=30)
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.assertEqual(self.source.read_bytes(),data)
        return json.loads(proc.stdout)

    def test_signature_seed_order_and_prompt_preferences(self):
        seed=(b"/Ff 395 /Filter /Adobe.PPKLite /SubFilter [/ETSI.CAdES.detached /adbe.pkcs7.detached] "
              b"/Reasons [(.)] /LockDocument /false /AppearanceFilter (Office)")
        got=self.choices(seed)
        self.assertEqual(got["Encoding"],"ETSI.CAdES.detached")
        opts=got["Options"]
        self.assertEqual(opts["Encodings"],["ETSI.CAdES.detached","adbe.pkcs7.detached"])
        self.assertEqual(opts["Reasons"],["."])
        self.assertTrue(all(opts[k] for k in ("RequireHandler","RequireEncoding","RequireReasonSelection",
                                              "OmitReason","RequireLockChoice","RequireAppearance")))
        self.assertFalse(opts["LockDocument"])
        self.assertEqual(opts["AppearanceName"],"Office")
        self.assertIsNone(self.choices(seed,handler="Other")["Encoding"])
        self.assertIsNone(self.choices(seed,offers=())["Encoding"])
        self.assertEqual(self.choices(seed,offers=("adbe.pkcs7.detached",))["Encoding"],"adbe.pkcs7.detached")
        for modern in (False,True):
            for flags in (0,2):
                got=self.choices(b"/SubFilter [/TEST_Unavailable] /Ff %d /Reasons [(A) (B)]"%flags,modern)
                self.assertEqual(got["Encoding"],None if flags else "adbe.pkcs7.detached")
                self.assertEqual(got["Options"]["Reasons"],["A","B"])
                self.assertFalse(got["Options"]["OmitReason"])
            other=self.choices(b"/Ff 8 /Filter /TEST_Private /TEST_Preferences << /ID 45 >>",modern)
            self.assertTrue(other["Options"]["OmitReason"])
            self.assertEqual(other["Encoding"],"adbe.pkcs7.detached")

    def test_signature_enrollment_default_is_inert(self):
        link=b"https://example.invalid/enrol?q=test"
        for modern in (False,True):
            for mode in (b"",b"/URLType /Browser",b"/URLType /TEST_Other"):
                cert=b"/Cert << /Ff 64 /URL ("+link+b") "+mode+b" >>"
                got=self.choices(cert,modern)
                self.assertEqual(got["Missing"],None if b"Other" in mode else link.decode())
                self.assertIsNone(got["Present"])
                if b"Other" not in mode:
                    data=blank(modern,first=b"/SV 9 0 R",objects={9:b"<< /Type /SV "+cert+b" >>"})
                    self.validate(self.sign(data))
        for value in (b"file:///tmp/test",b"https://user@example.invalid/x",b"//example.invalid",
                      b"https://example.invalid/a b",b"javascript:0",b"https://example.invalid%00"):
            got=self.choices(b"/Cert << /URL ("+value+b") >>")
            self.assertIsNone(got["Missing"],value)
            self.assertIsNone(got["Present"])

    def test_signature_policy_without_identifier_is_ignored(self):
        from test_field_seeds import unsigned
        values=(b"/SignaturePolicyHashValue /bad /SignaturePolicyHashAlgorithm [] "
                b"/SignaturePolicyCommitmentType [false]")
        self.check(unsigned(b"/Cert << "+values+b" >>"))
        self.check(unsigned(b"/Cert << /SignaturePolicyOID (1.2.3) "+values+b" >>"),
                   "seedPolicyHash","seedCommitment")
