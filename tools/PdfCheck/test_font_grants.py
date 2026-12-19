"""New versus existing text, font embedding and OS/2 fsType indications."""
import json
import struct
import unittest

import pymupdf as mu
import test_pdf as core
import test_validation as diag
import test_document as doc
import test_programs as face
import test_text_dictionaries as descriptions
import test_form_save as forms


def program(flags,version=4):
    tables=face.tables(face.drawn_tt(variant=bytes(2)))
    if flags is not None:
        tables[b"OS/2"]=struct.pack(">H4xHH",version,5,flags)+bytes(90)
    return face.pack(tables)


def field(flags,modern=True,version=4,rich=False):
    data=program(flags,version)
    desc=descriptions.details(b"Shapes")[:-2]+b"/FontFile2 8 0 R >>"
    font=(b"<< /Type /Font /Subtype /TrueType /BaseFont /Shapes /Encoding /WinAnsiEncoding "
          b"/FirstChar 65 /LastChar 65 /Widths 9 0 R /FontDescriptor 7 0 R >>")
    widget=b"<< /Type /Annot /Subtype /Widget /Rect [0 0 120 90] /FT /Tx /T (given) /V (A) "
    if rich:
        widget+=b"/Ff 33554432 /DS (font-family:Shapes;font-size:12pt) "
    return diag.base(b"q Q",{1:doc.catalog(b"/AcroForm << /Fields [5 0 R] "+forms.DR+b" >>"),
                3:doc.page(b"/Annots [5 0 R] /Resources << >>"),5:widget+b">>",6:font,7:desc,
                8:core.stream(data,b"/Length1 %d"%len(data)),9:b"[800]"},modern)


class TestFontGrants(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    save=forms.TestFormSave.save
    validate=diag.TestValidation.validate

    def advice(self,source):
        self.validate(source)
        return {r["Code"] for r in self.report["PortabilityAdvice"]}

    def test_existing_text_and_saved_form_edits(self):
        for modern in False,True:
            for flags in None,2,4,0,8,0x208:
                source=field(flags,modern)
                self.render(source)
                self.assertEqual([(g["Id"],g["Text"]) for g in self.page["Glyphs"]],[(1,"A")])
                self.saved(source,flags in (0,8))

    def saved(self,data,reuses):
        saved=self.save(data,"--set","given","AA")
        with mu.open(stream=saved,filetype="pdf") as out:
            n,content=forms.appearance(out)
            self.assertEqual(out.xref_get_key(5,"V"),("string","AA"))
            self.assertEqual(out.xref_get_key(n,"Resources/Font/F"),("xref","6 0 R"))
            if reuses:
                self.assertEqual(content.count(b"/F 12 Tf"),2,content)
                self.assertNotIn(b"/FS",content)
                self.assertEqual(content.count(b"<41> Tj"),2)
            else:
                self.assertNotIn(b"/F 12 Tf",content)
                self.assertIn(b"/FS",content)
                self.assertEqual(out.xref_get_key(n,"Resources/Font/FS1/Subtype"),("name","/Type3"))
                self.assertIn("AA",out[0].get_text())
        self.render(saved)
        self.assertEqual(self.page["Text"],"AA")
        self.assertEqual(all(g["Id"]==1 for g in self.page["Glyphs"]),reuses)

    def test_permission_flags_by_version_and_rich_style(self):
        for version,flags,reuses in ((0,0x208,True),(1,0x208,True),(2,0x208,False),(2,10,True),
                                     (3,10,False),(4,12,False),(5,0x108,True)):
            self.saved(field(flags,version=version),reuses)
        self.saved(field(4,rich=True),False)

    def test_advice_for_restricted_outline_or_subset(self):
        for modern in False,True:
            for version,flags,warn in ((1,0x200,False),(2,0x200,True),(4,2,True),(4,4,False),(4,8,False)):
                codes=self.advice(face.simple(program(flags,version),modern=modern))
                self.assertEqual("FontEmbeddingRights" in codes,warn)
            for name in (b"Shapes",b"ABCDEF+Shapes"):
                codes=self.advice(face.simple(program(0x100),name=name,modern=modern))
                self.assertEqual("FontSubsettingRights" in codes,b"+" in name)
            codes=self.advice(face.simple(program(0),b"FontFile3",b"/Subtype /OpenType",modern=modern))
            self.assertIn("OpenTypeIdentity",codes)

    def test_embedding_advice_follows_shown_text_rendering_mode(self):
        font=(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /FirstChar 65 /LastChar 65 "
              b"/Widths 7 0 R /FontDescriptor 6 0 R >>")
        page=doc.page(b"/Resources << /Font << /F 5 0 R >> >>")
        for modern in False,True:
            for mode in range(8):
                data=diag.base(b"BT /F 10 Tf %d Tr (A) Tj ET"%mode,
                               {3:page,5:font,6:descriptions.details(),7:b"[667]"},modern)
                # A local substitute also makes the render comparison incomplete.
                self.source.write_bytes(data)
                result=core.probe("validate", self.source, timeout=20)
                report=json.loads(result.stdout)
                self.assertIn(result.returncode,(0,3),report)
                self.assertTrue(all(i["Code"]=="ReaderWarning" and i["Message"].startswith("Substituted font")
                                    for i in report["Issues"]),report["Issues"])
                self.assertEqual("FontEmbedding" in {r["Code"] for r in report["PortabilityAdvice"]},
                                 modern and mode!=3)


if __name__=="__main__":
    unittest.main()
