"""Interactions between encoder entries, subset glyphs and form appearances."""
import struct
import unittest

import pymupdf as mu
import test_document as doc
import test_pdf as core
import test_fonts as fonts
import test_validation as checks
import test_glyph_programs as glyph
import test_programs as programs
from test_font_iso import post2, remap_font
from test_text_dictionaries import details
import test_form_save as forms
from test_form_save import DR, appearance


class TestFontPolicies(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate

    def test_subset_glyph_zero_matches_notdef_when_named(self):
        def tagged(post):
            raw = remap_font(fonts.truetype(),post=post)
            return programs.simple(raw,name=b"ABCDEF+Shapes",modern=True)
        for data in (post2(0,36,37),post2(258,36,37,custom=b"\x07.notdef"),
                     struct.pack(">I28x",0x30000),struct.pack(">I28xH3b",0x25000,3,0,35,35)):
            self.validate(tagged(data))
        for bad in (post2(36,37,0),post2(258,36,37,custom=b"\x03Bad"),
                    struct.pack(">I28xH3b",0x25000,3,1,35,35)):
            self.validate(tagged(bad),"font.subsetNotdef")

    def test_indirect_null_is_not_a_font_program(self):
        for modern in (False,True):
            for raw,kind,entry,subtype in ((programs.drawn_tt(variant=bytes(2)),b"FontFile2",None,b"TrueType"),
                                           (fonts.cff(),b"FontFile3",b"/Subtype /Type1C",b"Type1")):
                args = dict(paint=True,modern=modern)
                plain = programs.simple(raw,kind,entry,subtype,**args)
                self.render(plain)
                self.assertEqual(self.rgb.getextrema()[0][0],0)
                reference = self.rgb.tobytes()
                indirect = b"/FontFile 8 0 R "+(b"/FontFile2 8 0 R" if kind==b"FontFile3" else b"")
                data = programs.simple(raw,kind,entry,subtype,more=indirect,extra={8:b"null"},**args)
                self.render(data)
                self.assertTrue(self.rgb.tobytes()==reference)
                self.validate(data)

    def test_type_three_encoding_metadata_and_empty_name(self):
        def source(keys,modern):
            enc = b"<< "+keys+b" /Differences [65 /A /B] >>"
            return glyph.source(font=glyph.FONT.replace(glyph.ENCODING,enc),modern=modern)
        for modern in (False,True):
            self.validate(source(b"/Type /Encoding /BaseEncoding /WinAnsiEncoding",modern))
            for bad in (b"/Type /Other",b"/BaseEncoding /Bad",b"/Type (Encoding)"):
                self.validate(source(bad,modern),"font.glyphEncoding")
            font = glyph.FONT.replace(b"[65 /A /B]",b"[65 / /B]").replace(b"/A 6 0 R",b"/ 6 0 R")
            data = glyph.source(font=font,modern=modern)
            self.validate(data)
            self.render(data)
            self.assertEqual(self.rgb.getpixel((25,60)),(255,0,0))
            # Code 64 has no slot. It must not be sent to the empty-name procedure.
            self.render(glyph.source(b"BT /F 50 Tf 10 12 Td (@) Tj ET",font=font,modern=modern))
            self.assertEqual(self.rgb.getpixel((25,60)),(255,255,255))

    def test_recommended_truetype_encodings_and_annex_d(self):
        def codes(encoding,modern=True,symbolic=False):
            descriptor = details(b"Shapes")[:-2]+b"/FontFile2 7 0 R >>"
            if symbolic:
                descriptor = descriptor.replace(b"/Flags 32",b"/Flags 4")
            raw = programs.simple(fonts.truetype(),encoding=encoding,modern=modern,extra={6:descriptor})
            self.validate(raw)
            return {r["Code"] for r in self.report["PortabilityAdvice"]}
        win = b"/Encoding /WinAnsiEncoding"
        base = b"/Encoding << /BaseEncoding /WinAnsiEncoding /Differences [%s] >>"
        exceptions = base%b"160 /nonbreakingspace 173 /softhyphen"
        self.assertIn("TrueTypeEncoding",codes(b""))
        self.assertNotIn("TrueTypeEncoding",codes(win))
        self.assertNotIn("TrueTypeEncoding",codes(exceptions))
        self.assertIn("TrueTypeEncoding",codes(exceptions,False))
        self.assertNotIn("TrueTypeEncoding",codes(base.replace(b"WinAnsi",b"MacRoman")%b"202 /nonbreakingspace"))
        self.assertIn("TrueTypeEncoding",codes(base%b"159 /nonbreakingspace"))
        self.assertIn("TrueTypeEncoding",codes(base%b"173 /B"))
        self.assertTrue({"TrueTypeSymbolic","TrueTypeMacMap"}<=codes(win,symbolic=True))
        self.assertIn("FontWidths",codes(win))

    def test_pdf_10_type_three_binding(self):
        def original(value):
            return glyph.source(b"q Q",font=glyph.FONT.replace(b"/Name /Shapes",value)).replace(b"%PDF-1.7",b"%PDF-1.0")
        self.validate(original(b"/Name /F"))
        self.validate(original(b"/Name /A"),"font.binding")
        self.validate(original(b""),"font.resourceName")

    save = forms.TestFormSave.save

    def test_tagged_widget_fallback_describes_generated_font(self):
        for modern in (False,True):
            catalog = doc.catalog(b"/MarkInfo << /Marked true >> /StructTreeRoot 7 0 R /Lang (en) "
                                  b"/AcroForm << /Fields [5 0 R] "+DR+b" >>")
            widget = b"<< /Type /Annot /Subtype /Widget /Rect [0 0 120 90] /FT /Tx /T (given) /V (OLD) >>"
            name = b"Helvetica"
            source = checks.base(b"q Q",{
                1:catalog,3:doc.page(b"/Annots [5 0 R] /Resources << >>"),5:widget,
                6:b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding "
                  b"/FirstChar 65 /LastChar 65 /Widths [667] /FontDescriptor 9 0 R >>",
                7:b"<< /Type /StructTreeRoot /K 8 0 R >>",
                8:b"<< /Type /StructElem /S /Document /P 7 0 R >>",9:details(name)},modern)
            saved = self.save(source,"--set","given","Жук")
            with mu.open(stream=saved,filetype="pdf") as out:
                obj,_ = appearance(out)
                font = int(out.xref_get_key(obj,"Resources/Font/FS1")[1].split()[0])
                self.assertEqual(out.xref_get_key(font,"Subtype"),("name","/Type3"))
                self.assertEqual(out.xref_get_key(font,"Widths")[0],"xref")
                self.assertEqual(out.xref_get_key(font,"FontDescriptor")[0],"xref")
                self.assertEqual(out.xref_get_key(font,"FontDescriptor/Type"),("name","/FontDescriptor"))
                self.assertIn("Жук",out[0].get_text())
