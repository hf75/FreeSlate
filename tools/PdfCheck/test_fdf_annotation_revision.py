"""FDF annotation pages, page-local relations and independent painted copies."""
import io
import json
import os
import subprocess
import unittest

import pymupdf as mu
from pypdf import PdfReader

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_fdf as fdf
import test_editions as editions
from test_fdf_catalog import alternate
from test_access_rights import encrypted


def source(modern=False,*,existing=b"",extras=None):
    raw={2:b"<< /Type /Pages /MediaBox [0 0 120 90] /Count 2 /Kids [3 0 R 5 0 R] >>",
         3:doc.page(b"/Resources << >> "+existing),5:doc.page(b"/Resources << >>"),**(extras or {})}
    return checks.base(b"",raw,modern)


def note(name=b"a",page=b"0",kind=b"Text",extra=b"",rect=b"15 10 70 60"):
    return (b"<< /Type /Annot /Subtype /"+kind+b" /Rect ["+rect+b"] /Page "+page+
            b" /NM ("+name+b") /F 4 "+extra+b" >>")


def package(*items,objects=(),modern=True,more=b""):
    return alternate(b"/Annots ["+b" ".join(items)+b"] "+more,objects,modern)


class TestFdfAnnotationRevision(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate
    audit=editions.TestEditions.audit
    send=fdf.TestFdf.send
    read=fdf.TestFdf.read

    def apply(self,data,submission,*options,error=None,password=""):
        self.source.write_bytes(data)
        f=self.out/"markup.fdf"
        f.write_bytes(submission)
        new=self.out/("markup-%d.pdf"%len(list(self.out.iterdir())))
        proc=subprocess.run([*core.CHECK,"fdf-annotations",self.source,f,new,*options],capture_output=True,timeout=60,
                            env={**os.environ,"FREESLATE_PDF_PASSWORD":password})
        self.assertEqual(self.source.read_bytes(),data)
        self.assertEqual(f.read_bytes(),submission)
        if error is not None:
            self.assertEqual(proc.returncode,1,proc.stderr)
            self.assertFalse(new.exists())
            self.assertIn(error,proc.stderr)
            return
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.count=json.loads(proc.stdout)
        result=new.read_bytes()
        self.assertTrue(result.startswith(data))
        self.reader=PdfReader(io.BytesIO(result),strict=True,password=password or None)
        with mu.open(stream=result,filetype="pdf") as out:
            if out.needs_pass: self.assertTrue(out.authenticate(password))
            self.assertFalse(out.is_repaired)
            self.assertEqual(out.version_count,2)
            self.assertEqual(len(out),len(self.reader.pages))
        return result

    def annotations(self,page=0):
        leaf=self.reader.pages[page]
        items=[i.get_object() for i in leaf.get("/Annots",[]).get_object()] if "/Annots" in leaf else []
        for obj in items:
            self.assertNotIn("/Page",obj)
            self.assertEqual(obj.raw_get("/P").idnum,leaf.indirect_reference.idnum)
        return items

    def test_zero_based_annotation_pages_and_local_names(self):
        for modern in False,True:
            request=package(note(page=b"2 0 R",extra=b"/Contents (on second)"),
                            note(extra=b"/Contents (on first)"),objects=[b"1"],modern=modern)
            result=self.apply(source(modern),request)
            self.assertEqual(self.count,2)
            self.validate(result)
            for page,text in enumerate(("on first","on second")):
                obj,=self.annotations(page)
                self.assertEqual(obj["/Contents"],text)
                self.assertEqual(obj["/NM"],"a")
                self.assertEqual(obj["/AP"]["/N"]["/Subtype"],"/Form")
            with mu.open(stream=result,filetype="pdf") as pdf:
                self.assertEqual([p.first_annot.info["content"] for p in pdf],["on first","on second"])

    def test_popup_forward_reply_and_reexported_name(self):
        for modern in False,True:
            child=note(b"reply",extra=b"/Contents (answer) /IRT (first)")
            parent=note(b"first",extra=b"/Contents (source) /Popup 3 0 R")
            popup=note(b"bubble",kind=b"Popup",extra=b"/Parent 2 0 R")
            request=package(child,b"3 0 R",b"2 0 R",objects=[parent,popup],modern=modern)
            result=self.apply(source(modern),request)
            self.validate(result)
            child,popup,parent=self.annotations()
            self.assertEqual(child["/IRT"].indirect_reference,parent.indirect_reference)
            self.assertEqual(popup["/Parent"].indirect_reference,parent.indirect_reference)
            self.assertEqual(parent["/Popup"].indirect_reference,popup.indirect_reference)
            self.assertNotIn("/AP",popup)
            again=self.send(result,128)
            rows=self.read(again)["Annotations"]
            self.assertEqual([(a["Name"],a["ReplyTo"]) for a in rows],[("reply","first"),("first",None)])

    def test_existing_annotation_and_shared_array_remain_in_original_page(self):
        for modern in False,True:
            first=note(extra=b"/Contents (prior)").replace(b"/Page 0",b"")
            src=source(modern,existing=b"/Annots 6 0 R",extras={
                5:doc.page(b"/Resources << >> /Annots 6 0 R"),6:b"[7 0 R]",7:first})
            result=self.apply(src,package(note(b"second",extra=b"/IRT (a) /Contents (follow)"),modern=modern))
            page=self.reader.pages[0]
            original,added=[x.get_object() for x in page["/Annots"]]
            self.assertEqual(added.raw_get("/P").idnum,page.indirect_reference.idnum)
            self.assertEqual(original.indirect_reference.idnum,7)
            self.assertEqual(original["/Contents"],"prior")
            self.assertEqual(added["/IRT"].indirect_reference.idnum,7)
            self.assertNotEqual(self.reader.pages[0].raw_get("/Annots").idnum,6)
            self.assertEqual(self.reader.pages[1].raw_get("/Annots").idnum,6)
            self.assertEqual([x.idnum for x in self.reader.pages[1]["/Annots"]],[7])
            self.assertTrue(result.startswith(src))

    def test_preserve_local_stream_and_generate_missing_geometry(self):
        for modern in False,True:
            stored=core.stream(b"0 1 0 rg 0 0 8 4 re f",b"/Subtype /Form /BBox [0 0 8 4] /Resources << >>")
            supplied=note(kind=b"Square",extra=b"/AP << /N 2 0 R >> /IC [1 0 0]")
            generated=note(b"same",b"1",b"Circle",b"/IC [0 0 1] /C [0 0 0]")
            result=self.apply(source(modern),package(supplied,generated,objects=[stored],modern=modern))
            self.validate(result)
            original=self.annotations()[0]["/AP"]["/N"].get_data()
            self.assertEqual(original,b"0 1 0 rg 0 0 8 4 re f")
            with mu.open(stream=result,filetype="pdf") as pdf:
                for i,color in enumerate(((0,255,0),(0,0,255))):
                    self.render(result,page=i+1)
                    self.assertEqual(self.rgb.getpixel((40,55)),color)
                    self.assertEqual(pdf[i].get_pixmap().pixel(40,55),color)

    def test_imported_free_text_and_markup_keep_alpha_and_marked_underlying_text(self):
        for modern in False,True:
            text=note(kind=b"FreeText",extra=b"/Contents (Blue) /DA (/Helv 12 Tf 0 0 1 rg) /BS << /W 0 >>",
                      rect=b"0 60 120 90")
            square=note(b"half",kind=b"Square",extra=b"/IC [1 0 0] /CA 0.5")
            mark=note(b"pending",page=b"1",kind=b"Redact",extra=b"/Contents (proposed)")
            font=mu.Font("helv")
            widths=b" ".join(str(round(font.glyph_advance(c)*1000)).encode("ascii") for c in range(66,118))
            raw=source(modern,extras={
                1:doc.catalog(b"/AcroForm << /Fields [] /DR << /Font << /Helv 7 0 R >> >> >>"),
                5:doc.page(b"/Resources << >>").replace(b"/Contents 4 0 R",b"/Contents 6 0 R"),
                6:core.stream(b"0 1 0 rg 15 10 55 50 re f"),
                7:b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding "
                  b"/FirstChar 66 /LastChar 117 /Widths ["+widths+b"] /FontDescriptor 8 0 R >>",
                8:b"<< /Type /FontDescriptor /FontName /Helvetica /Flags 32 /FontBBox [-166 -225 1000 931] "
                  b"/ItalicAngle 0 /Ascent 718 /Descent -207 /CapHeight 718 /StemV 88 >>"})
            result=self.apply(raw,package(text,square,mark,modern=modern))
            self.assertEqual(self.audit(result,3),{"ReaderWarning"})
            self.assertTrue(any("Pending redaction" in i["Message"] and i["Page"] == 2
                            for i in self.report["Issues"]),self.report["Issues"])
            first,half=self.annotations()
            self.assertIn(b"BT",first["/AP"]["/N"].get_data())
            self.assertEqual(self.annotations(1)[0]["/Subtype"],"/Redact")
            self.render(result)
            with mu.open(stream=result,filetype="pdf") as pdf:
                pix=pdf[0].get_pixmap()
                for pixel in (pix.pixel(40,55),self.rgb.getpixel((40,55))):
                    self.assertEqual(pixel[0],255)
                    self.assertTrue(all(124<=value<=130 for value in pixel[1:]),pixel)
                self.assertEqual(pdf[1].get_pixmap(annots=False).pixel(40,55),(0,255,0))
                self.assertEqual(pdf[1].get_pixmap().pixel(40,55),(0,255,0))
                self.assertIn("Blue",pdf[0].get_text())
                self.assertGreater(sum(1 for r,g,b in self.rgb.crop((0,0,120,30)).getdata()
                                       if r<120 and g<120 and b>200),4)

    def test_atomic_rejection_of_foreign_or_invalid_annotation_owners(self):
        src=source(True)
        for raw,error in ((package(note(page=b"2")),b"outside"),
                          (package(note(),note()),b"Duplicate"),
                          (package(note(),note(b"reply",page=b"1",extra=b"/IRT (a)")),b"page-local"),
                          (package(note(extra=b"/IRT (b)"),note(b"b",extra=b"/IRT (a)")),b"replyCycle"),
                          (package(note(extra=b"/A << /S /URI /URI (https://example.invalid/) >>")),b"active"),
                          (package(note(kind=b"Popup")),b"popup"),
                          (package(note(kind=b"Sound")),b"passive"),
                          (package(note(rect=b"0 0 2")),b"rectangle"),
                          (package(note(extra=b"/C [2 0 0]")),b"annotation.color"),
                          (package(note(),more=b"/Fields [<< /T (unused) >>]"),b"annotation-only"),
                          (package(note(),more=b"/ID [<01><02>]"),b"different PDF identifier"),
                          (package(note(extra=b"/AP << /N 2 0 R >>"),objects=[core.stream(b"")]),b"appearanceForm")):
            with self.subTest(expected=error):
                self.apply(src,raw,error=error)
        self.apply(src,package(note()),"--cancel",error=b"canceled")

    def test_reopened_encrypted_markup_and_annotation_permission(self):
        for rights in (mu.PDF_PERM_PRINT,mu.PDF_PERM_ANNOTATE):
            src=encrypted(mu.PDF_ENCRYPT_AES_128,rights,source())
            data=package(note(extra=b"/Contents (NewCommentText)"))
            if rights==mu.PDF_PERM_PRINT:
                self.apply(src,data,error=b"permissions",password="reader")
            else:
                result=self.apply(src,data,password="reader")
                self.assertTrue(self.reader.is_encrypted)
                self.assertNotIn(b"NewCommentText",result)
                self.assertEqual(self.annotations()[0]["/Contents"],"NewCommentText")
