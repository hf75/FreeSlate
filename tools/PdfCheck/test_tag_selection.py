"""ISO 32000-1 14.8.2.3 and 14.8.2.4 and artifact placement in both editions."""
import json
import subprocess
import unittest
import test_pdf as core
import test_document as doc
import test_validation as checks
from test_associated import version2
from test_extraction import sample, show
from test_text_dictionaries import details


def glyph_data(flags=32,stuff=b"",name=b"Shapes",matrix=b"1 0 0 1 4 65",ctm=b""):
    descriptor=details(name)[:-2].replace(b"/Flags 32",b"/Flags %d"%flags)
    return sample(ctm+b" BT /F 10 Tf "+matrix+b" Tm (AB) Tj ET",
                  more={6:descriptor+b" /FontFile3 7 0 R "+stuff+b" >>"},
                  font=b"/Type /Font /Subtype /Type1 /BaseFont /"+name+
                       b" /FirstChar 65 /LastChar 66 /Widths [800 800] /FontDescriptor 6 0 R")


class TestTagSelection(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=checks.TestValidation.validate

    def font(self,data):
        self.source.write_bytes(data)
        proc=subprocess.run([*core.CHECK,"character-properties",self.source,"1"],capture_output=True,timeout=40)
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.assertEqual(self.source.read_bytes(),data)
        return json.loads(proc.stdout)[0]

    def test_tag_ordering_suspect_properties_and_catalog(self):
        def page(program,marker=b"/Suspects true",modern=False):
            items={1:doc.catalog(b"/MarkInfo << "+marker+b" >>"),3:doc.page(b"/Resources << /Properties << /Risk "
                   b"<< /TagSuspect /Ordering >> >> >>")}
            return version2(items,program) if modern else core.pdf(program,items)
        for start in (b"/TagSuspect << /TagSuspect /Ordering >> BDC",b"/TagSuspect /Risk BDC"):
            body=start+b" 0 0 5 5 re f EMC"
            self.validate(page(body))
            for flag in (b"",b"/Suspects false"):
                self.validate(page(body,flag),"content.marked.suspectFlag")
            self.validate(page(body,b"",True))
        for bad in (b"BMC",b"<< >> BDC",b"<< /TagSuspect /Future >> BDC"):
            self.validate(page(b"/TagSuspect "+bad+b" EMC"),"content.marked.suspect")

    def test_background_attachment_uses_page_crop_box(self):
        def background(box,modern,edges=b"/Attached [/Left]"):
            props=b"/Type /Background /BBox ["+box+b"] "+edges
            return checks.base(b"/Artifact << "+props+b" >> BDC EMC",
                               {3:doc.page(b"/CropBox [10 10 110 75] /Rotate 90 /Resources << >>")},modern)
        for modern in (False,True):
            self.validate(background(b"10 10 110 75",modern))
            self.validate(background(b"0 0 120 90",modern))
            self.validate(background(b"10 10 100 74",modern,b""))
            self.validate(background(b"10 10 100 74",modern),"content.artifact.partial")

    def test_font_selector_descriptive_flags_and_generic_priority(self):
        for flags,kind in [(32,"SansSerif"),(34,"Serif"),(42,"Cursive"),(43,"Monospace")]:
            item=self.font(glyph_data(flags+64+131072))["Font"]
            self.assertEqual(item["GenericFontFamily"],kind)
            self.assertEqual(item["Proportional"],not flags&1)
            self.assertEqual(item["Serifed"],bool(flags&2))
            self.assertTrue(item["Italic"] and item["SmallCap"])
            self.assertEqual((item["FontStyle"],item["FontVariant"]),("Italic","SmallCaps"))

    def test_font_selector_explicit_family_stretch_and_weight(self):
        meta=b"/FontFamily (Test Family) /FontWeight 500 /FontStretch /ExtraCondensed"
        font=self.font(glyph_data(32+262144,meta,b"Shapes-Bold"))["Font"]
        self.assertEqual((font["FontFamily"],font["FontWeight"],font["FontStretch"]),("Test Family",500,"ExtraCondensed"))
        self.assertEqual((font["FontVariant"],font["FontStyle"]),("Normal","Normal"))
        # ForceBold and the stem metric are independent of the weight selector.
        fallback=self.font(glyph_data(32+262144))["Font"]
        self.assertEqual(fallback["FontWeight"],400)

    def test_font_selector_subset_suffix_and_standard_fonts(self):
        font=self.font(glyph_data(name=b"ABCDEF+Shapes-SemiCondensedExtraBold"))["Font"]
        self.assertEqual((font["FontFamily"],font["FontStretch"],font["FontWeight"]),("Shapes","SemiCondensed",800))
        for name,family,kind,weight,style in [(b"Times-BoldItalic","Times","Serif",700,"Italic"),
                (b"Courier","Courier","Monospace",400,"Normal"),(b"Helvetica-Oblique","Helvetica","SansSerif",400,"Italic")]:
            source=core.pdf(show(b"(a) Tj"),{3:doc.page(b"/Resources << /Font << /F 5 0 R >> >>"),
                            5:b"<< /Type /Font /Subtype /Type1 /BaseFont /"+name+b" >>"})
            item=self.font(source)["Font"]
            self.assertEqual((item["FontFamily"],item["GenericFontFamily"],item["FontWeight"],item["FontStyle"]),
                             (family,kind,weight,style))

    def test_font_selector_size_follows_the_transformed_height(self):
        for matrix,ctm,expected in [(b"1 0 0 1",b"",10),(b"0 1 -2 0",b"",20),
                (b"-3 0 .4 2",b"",20),(b"1 0 0 1",b"1 0 0 2.5 0 0 cm",25),
                (b"1 0 0 1",b"2 0 0 -3 0 90 cm",30)]:
            self.assertAlmostEqual(self.font(glyph_data(matrix=matrix+b" 4 65",ctm=ctm))["FontSize"],expected)
