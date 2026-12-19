"""Form save, independent appearance streams, crypt filters and DocMDP."""
import json
import os
import subprocess
import unittest

import pymupdf as mu
import test_document as basic
import test_pdf as core
import test_signature_changes as signed
from test_timestamp_policy import OfflineTrust
from test_protected_access import METHODS
from test_access_rights import encrypted
from test_field_events import choice, invoice
from test_more import widgets

FONT = b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>"
DR = b"/DR << /Font << /F 6 0 R >> >> /DA (/F 12 Tf 0 g)"
BG = b"q 0 1 0 rg 0 0 120 90 re f Q\n"


def textbox(old=None,more=b"",extra=b"",modern=False):
    catalog = basic.catalog(b"/AcroForm << /Fields [5 0 R] "+DR+b" "+extra+b" >>")
    widget = b"<< /Type /Annot /Subtype /Widget /Rect [0 0 120 90] /FT /Tx /T (given) /V (OLD) "+more
    raw = core.pdf(b"q Q",{
        1:catalog,3:basic.page(b"/Annots [5 0 R] /Resources << >>"),
        5:widget+(b" /AP << /N 7 0 R >>" if old else b"")+b" >>",6:FONT,
        **({7:core.stream(old,b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] /Resources << >>")} if old else {})})
    return raw.replace(b"%PDF-1.7",b"%PDF-2.0") if modern else raw


def appearance(doc,widget=5):
    raw = doc.xref_get_key(widget,"AP/N")
    assert raw[0] == "xref",raw
    n=int(raw[1].split()[0])
    return n,doc.xref_stream(n)


class TestFormSave(OfflineTrust,unittest.TestCase):
    changes = signed.TestSignedChanges.changes

    def save(self,data,*args,password=None,error=None):
        self.source.write_bytes(data)
        target = self.out / ("revision-%d.pdf" % len(list(self.out.glob("revision-*.pdf"))))
        env = os.environ.copy()
        if password: env["FREESLATE_PDF_PASSWORD"]=password
        result = subprocess.run([*core.CHECK,"inspect",self.source,*args,"--form-copy",target],
                                capture_output=True,env=env,timeout=40)
        self.assertEqual(self.source.read_bytes(),data)
        if error is not None:
            self.assertNotEqual(result.returncode,0)
            self.assertIn(error,result.stderr)
            self.assertFalse(target.exists())
            return
        self.assertEqual(result.returncode,0,result.stderr)
        output=target.read_bytes()
        self.assertEqual(output[:len(data)],data)
        return output

    def test_fill_reopens_and_keeps_stored_text_resources(self):
        for modern in [False,True]:
            data = textbox(modern=modern,extra=b"/NeedAppearances true")
            copy = self.save(data,"--set","given","Renée")
            with mu.open(stream=copy,filetype="pdf") as doc:
                self.assertEqual(doc.version_count,2)
                self.assertFalse(doc.is_repaired)
                self.assertEqual(doc.xref_get_key(5,"V"),("string","Renée"))
                n,body=appearance(doc)
                self.assertEqual(doc.xref_get_key(n,"Resources/Font/F"),("xref","6 0 R"))
                self.assertIn(b"/Tx BMC",body)
                self.assertIn(b"/F 12 Tf",body)
                self.assertIn(b"<E9> Tj",body)
                self.assertFalse(doc.need_appearances())
                self.assertIn("Renée",doc[0].get_text())
            self.assertEqual(self.inspect(copy)["Fields"][0]["Values"],["Renée"])

    def test_replaces_only_marked_run_with_nested_tags(self):
        prefix = BG+b"% /Tx BMC fake\n/Artifact BMC\nq 1 0 0 1 5 0 cm\n"
        tail = b"\nQ\nEMC\n% keep end"
        old = prefix+b"/Tx BMC q /Span BMC BT /F 14 Tf (OLD EMC) Tj ET EMC Q EMC"+tail
        for original in [old,BG]:
            copy = self.save(textbox(original),"--set","given","New")
            with mu.open(stream=copy,filetype="pdf") as doc:
                _,saved=appearance(doc)
                self.assertIn(BG,saved)
                self.assertNotIn(b"OLD EMC",saved)
                if original == old:
                    self.assertTrue(saved.startswith(prefix))
                    self.assertTrue(saved.endswith(tail))
                self.assertIn("New",doc[0].get_text())
                self.assertEqual(doc[0].get_pixmap().pixel(3,3),(0,255,0))
            again = self.save(copy,"--set","given","Later")
            with mu.open(stream=again,filetype="pdf") as doc:
                self.assertEqual(doc.version_count,3)
                self.assertIn("Later",doc[0].get_text())
                self.assertNotIn("New",doc[0].get_text())

    def test_rich_replaces_full_appearance_and_never_uses_active_html(self):
        data = textbox(BG,more=b"/Ff 33558528")
        rich = '<body xmlns="http://www.w3.org/1999/xhtml"><p>Red <b>label</b></p><p>Line 2</p></body>'
        copy = self.save(data,"--rich","given",rich)
        with mu.open(stream=copy,filetype="pdf") as doc:
            self.assertNotIn(BG,appearance(doc)[1])
            self.assertIn("Red label",doc[0].get_text())
            # A 1.7 writer supplies Table 224 metadata on the XHTML body.
            from xml.etree import ElementTree as ET
            body = ET.fromstring(doc.xref_get_key(5,"RV")[1])
            ns = "{http://www.xfa.org/schema/xfa-data/1.0}"
            self.assertEqual(body.attrib.pop(ns + "spec"),"2.4")
            self.assertEqual(body.attrib.pop(ns + "contentType"),"text/html")
            self.assertRegex(body.attrib.pop(ns + "APIVersion"),r"^FreeSlate:[0-9]+(?:\.[0-9]+)*$")
            self.assertEqual(ET.tostring(body),ET.tostring(ET.fromstring(rich)))
            self.assertEqual(doc.xref_get_key(5,"DS"),("string","text-align:left"))
            self.assertEqual(doc.xref_get_key(5,"V")[1].splitlines(),["Red label","Line 2"])
        for bad in ["<body><script>1</script></body>",'<body><span onclick="run()">x</span></body>']:
            self.save(data,"--rich","given",bad,error=b"rich text")

    def test_fallback_outlines_have_unicode_maps(self):
        for word in ["Ωmega","Жук","資料"]:
            copy = self.save(textbox(),"--set","given",word)
            with mu.open(stream=copy,filetype="pdf") as doc:
                self.assertEqual(doc.xref_get_key(5,"V")[1],word)
                self.assertIn(word,doc[0].get_text())
                self.assertNotEqual(min(doc[0].get_pixmap().samples),255)
                n,_=appearance(doc)
                resources=doc.xref_get_key(n,"Resources/Font")[1]
                self.assertIn("/FS1",resources)

    def test_choice_radio_default_and_password_omission(self):
        copy = self.save(choice(modern=True),"--select","area","1")
        with mu.open(stream=copy,filetype="pdf") as doc:
            self.assertEqual(doc.xref_get_key(5,"I"),("array","[1]"))
            self.assertEqual(doc.xref_get_key(5,"V"),("string","East"))
            self.assertIn("East",doc[0].get_text())
        data = widgets()
        self.assertEqual(self.save(data,"--set","pin","SENSITIVE"),data)
        copy = self.save(data,"--set","pin","SENSITIVE","--set","radio","Beta","--set","color","r","--set","color","g")
        self.assertNotIn(b"SENSITIVE",copy)
        self.assertNotIn(b"53454e534954495645",copy.lower())
        with mu.open(stream=copy,filetype="pdf") as doc:
            self.assertEqual(doc.xref_get_key(10,"V"),("name","/Mark"))
            self.assertEqual(doc.xref_get_key(11,"AS"),("name","/Off"))
            self.assertEqual(doc.xref_get_key(12,"AS"),("name","/Mark"))
            self.assertEqual(doc.xref_get_key(7,"I"),("array","[0 2]"))
        fields = {f["Name"]:f for f in self.inspect(copy)["Fields"]}
        self.assertEqual(fields["radio"]["Values"],["Beta"])
        self.assertEqual(fields["color"]["Values"],["g","r"])

    def test_calculated_text_is_visible_but_raw_value_survives(self):
        copy=self.save(invoice(),"--edit","qty","100")
        with mu.open(stream=copy,filetype="pdf") as doc:
            for n,value in [(5,"100"),(7,"2000"),(8,"2003")]:
                self.assertEqual(doc.xref_get_key(n,"V"),("string",value))
            self.assertIn("$2,000.00",doc[0].get_text())
            self.assertIn("2.003,00 EUR",doc[0].get_text())

    def test_crypto_generations_and_compressed_source_widgets(self):
        for method in METHODS:
            data = encrypted(method,mu.PDF_PERM_FORM|mu.PDF_PERM_COPY|mu.PDF_PERM_ANNOTATE,textbox())
            copy = self.save(data,"--set","given","Changed",password="reader")
            self.assertNotIn(b"4368616e676564",copy[len(data):].lower())
            with mu.open(stream=copy,filetype="pdf") as doc:
                self.assertTrue(doc.needs_pass)
                self.assertTrue(doc.authenticate("reader"))
                self.assertEqual(doc.xref_get_key(5,"V")[1],"Changed")
                self.assertIn("Changed",doc[0].get_text())
        with mu.open(stream=textbox(),filetype="pdf") as doc:
            packed=doc.tobytes(use_objstms=1)
        copy=self.save(packed,"--set","given","Check")
        self.assertIn(b"/Type /XRef",copy[len(packed):])
        self.assertEqual(self.inspect(copy)["Fields"][0]["Values"],["Check"])
        self.save(encrypted(mu.PDF_ENCRYPT_AES_256,mu.PDF_PERM_COPY,textbox()),"--set","given","x",
                  password="reader",error=b"permissions")

    def test_signed_docmdp_and_fieldmdp_precede_output(self):
        widget = signed.TX[:-2]+b"/Subtype /Widget /Rect [0 0 120 90] >>"
        options={3:basic.page(b"/Annots [9 0 R] /Resources << >>"),9:widget}
        for modern in (False,True):
            for permission in (1,2,3):
                data = signed.initial(self.author,permission,objects=options,modern=modern)
                if permission == 1:
                    self.save(data,"--set","order.qty","new",error=b"locks")
                else:
                    copy = self.save(data,"--set","order.qty","new")
                    self.assertEqual(self.inspect(copy)["Signatures"][0]["Integrity"],"Match")
                    self.changes(copy,"Permitted","Form.FillIn")
            data=signed.initial(self.author,3,objects=options,modern=modern,params=b"/Action /Include /Fields [(order)]")
            self.save(data,"--set","order.qty","new",error=b"locks")

    def test_invalid_prior_appearance_is_declined_before_writing(self):
        self.save(textbox(b"/Tx BMC q"),"--set","given","new",error=b"Unclosed PDF appearance")

    def test_multiple_field_dictionaries_share_changes_and_keep_each_appearance(self):
        from test_field_events import forms,field
        a = b"/Subtype /Widget /Rect [0 0 120 40] /DV (home)"
        b = b"/Subtype /Widget /Rect [0 50 120 90] /DV (home) /Q 2"
        for modern in [False,True]:
            raw = forms([field("alias","old",a),field("alias","old",b)],widgets=b"5 0 R 6 0 R",modern=modern)
            revised = self.save(raw,"--set","alias","Both")
            view = self.inspect(revised)
            self.assertEqual(len(view["Fields"]),1)
            self.assertEqual(view["Fields"][0]["Values"],["Both"])
            with mu.open(stream=revised,filetype="pdf") as doc:
                for n in (5,6):
                    self.assertEqual(doc.xref_get_key(n,"V"),("string","Both"))
                self.assertNotEqual(appearance(doc,5)[0],appearance(doc,6)[0])
                self.assertEqual(doc[0].get_text().count("Both"),2)
            for second in [field("alias","other",b),field("alias","old",b.replace(b"home",b"away")),
                           field("alias","old",b+b" /Ff 1"),field("alias","old",b+b" /Ff 8192")]:
                conflict = forms([field("alias","old",a),second],widgets=b"5 0 R 6 0 R",modern=modern)
                self.save(conflict,"--set","alias","no",error=b"Ambiguous")

    def test_duplicate_buttons_update_together_with_single_export(self):
        from test_field_events import forms
        btn=b"<< /FT /Btn /T (accept) /Subtype /Widget /V /Off /AS /Off /Rect "
        data=forms([btn+b"[0 0 30 30] >>",btn+b"[40 0 70 30] >>"],widgets=b"5 0 R 6 0 R",modern=True)
        copy=self.save(data,"--set","accept","Yes")
        with mu.open(stream=copy,filetype="pdf") as doc:
            for n in (5,6):
                self.assertEqual(doc.xref_get_key(n,"V"),("name","/Yes"))
                self.assertEqual(doc.xref_get_key(n,"AS"),("name","/Yes"))
                self.assertEqual(doc.xref_get_key(n,"AP/N/Yes")[0],"xref")
        self.assertEqual(self.inspect(copy)["Fields"][0]["SelectedIndices"],[0])

    def test_fill_only_permission_does_not_require_extraction(self):
        env = dict(os.environ,FREESLATE_PDF_PASSWORD="reader")
        for allow in [False,True]:
            data = encrypted(mu.PDF_ENCRYPT_AES_256,mu.PDF_PERM_FORM if allow else mu.PDF_PERM_PRINT,textbox())
            self.source.write_bytes(data)
            target = self.out / "no-copy.pdf"
            command=[*core.CHECK,"save-form",self.source,target,"--set","given","New"]
            process = subprocess.run(command,env=env,capture_output=True,timeout=30)
            self.assertEqual(process.stdout,b"")
            self.assertEqual(self.source.read_bytes(),data)
            self.assertEqual(process.returncode==0,allow,process.stderr)
            self.assertEqual(target.exists(),allow)
            if allow:
                copy = target.read_bytes()
                self.assertTrue(copy.startswith(data))
                with mu.open(target) as doc:
                    self.assertTrue(doc.authenticate("owner"))
                    self.assertEqual(doc.xref_get_key(5,"V"),("string","New"))
                result = subprocess.run(command,env=env,capture_output=True,timeout=30)
                self.assertNotEqual(result.returncode,0)
                self.assertEqual(copy,target.read_bytes())
