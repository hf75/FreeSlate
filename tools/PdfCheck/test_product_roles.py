"""Read, interact, update, re-read and produce a new document with independently observable effects."""
from io import BytesIO
import subprocess
import unittest

import pypdf
import pymupdf as mu

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_incremental_copy as incremental


def swatches(modern):
    def layer(colour):
        return b"<< /Type /OCG /Name ("+colour+b") >>"
    return checks.base(
        b"/OC /A BDC 1 0 0 rg 0 0 120 90 re f EMC\n"
        b"/OC /B BDC 0 0 1 rg 0 0 120 90 re f EMC\n",extra={
            1:doc.catalog(b"/OCProperties << /OCGs [5 0 R 6 0 R] /D << /Name (colors) /Order [5 0 R 6 0 R] "
                          b"/RBGroups [[5 0 R 6 0 R]] /OFF [6 0 R] >> >>"),
            3:doc.page(b"/Resources << /Properties << /A 5 0 R /B 6 0 R >> >> /Annots [7 0 R]"),
            5:layer(b"A"),6:layer(b"B"),
            7:b"<< /Type /Annot /Subtype /Square /Rect [10 60 40 80] /P 3 0 R /F 4 /AP << /N 8 0 R >> >>",
            8:core.stream(b"0 1 0 rg 0 0 30 20 re f",b"/Type /XObject /Subtype /Form /BBox [0 0 30 20] /Resources << >>")
        },v20=modern)


class TestProductRoles(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate
    amend = incremental.TestIncrementalCopy.amend

    def observe(self,data,version,saves,colour,interactive):
        self.assertFalse(self.validate(data))
        self.assertEqual(self.report["EffectiveVersion"],version)
        self.assertEqual(self.report["RevisionCount"],saves)
        self.assertEqual(self.report["Outcome"],"NoViolationsDetected")
        self.assertFalse(self.report["Recovered"])
        self.assertEqual(self.render(data),colour)
        green = (0,255,0)
        self.assertEqual(self.rgb.getpixel((20,20)),green)
        reader = pypdf.PdfReader(BytesIO(data),strict=True)
        self.assertEqual(len(reader.pages),1)
        self.assertEqual("/Annots" in reader.pages[0],interactive)
        self.assertEqual("/OCProperties" in reader.root_object,interactive)
        with mu.open(stream=data,filetype="pdf") as check:
            self.assertFalse(check.is_repaired)
            pixels = check[0].get_pixmap(alpha=False)
            self.assertEqual(pixels.pixel(60,45),colour)
            self.assertEqual(pixels.pixel(20,20),green)

    def workflow(self,modern):
        version = "2.0" if modern else "1.7"
        original = swatches(modern)
        self.observe(original,version,1,(255,0,0),True)
        saved = self.amend(original,dict(Layers={"1":True}))
        self.observe(saved,version,2,(0,0,255),True)
        cfg = pypdf.PdfReader(BytesIO(saved),strict=True).root_object["/OCProperties"]["/D"]
        self.assertEqual([x.get_object()["/Name"] for x in cfg["/OFF"]],["A"])
        self.source.write_bytes(saved)
        target = self.out / "static.pdf"
        args = [*core.CHECK,"static-copy",self.source,target]
        if modern:
            args.append("--pdf20")
        run = subprocess.run(args,capture_output=True,timeout=90)
        self.assertEqual(run.returncode,0,run.stderr[:300])
        self.assertEqual(self.source.read_bytes(),saved)
        self.observe(target.read_bytes(),version,1,(0,0,255),False)
        self.assertEqual(saved[:len(original)],original)
        self.assertEqual(self.render(original),(255,0,0))

    def test_pdf17_both_product_roles_through_reopen(self):
        self.workflow(False)

    def test_pdf20_interaction_amendment_and_new_file_through_reopen(self):
        self.workflow(True)

    def test_lexical_notation_is_independent_of_ui_language(self):
        # The examples' ellipses stand for omitted text. They are data in a
        # quoted string but cannot substitute for an unquoted number.
        for modern in (False,True):
            source = checks.base(b"1.0 .0 0 rg +0 -0 120.0 090 re f",
                {5:b"<< /Color (A...B) /color (other) /Alternate /A /Alternative /B >>"},v20=modern)
            self.assertFalse(self.validate(source))
            self.assertEqual(self.render(source),(255,0,0))
            keys = pypdf.PdfReader(BytesIO(source),strict=True).get_object(5)
            self.assertEqual((keys["/Color"],keys["/color"],keys["/Alternate"],keys["/Alternative"]),
                             ("A...B","other","/A","/B"))
            for token in (b"1,5",b"..."):
                self.validate(checks.base(extra={5:b"["+token+b"]"},v20=modern),"NumericSyntax")

    def test_byte_tokens_and_unicode_characters_have_separate_roles(self):
        # U+2002 and U+10000 are text, not lexical whitespace delimiters.
        for modern in (False,True):
            value = "A\u2002B\U00010000"
            body = b"<FEFF"+value.encode("utf-16-be").hex().encode()+b">"
            src = checks.base(extra={1:doc.catalog(b"/PageLabels << /Nums [0 << /P "+body+b" >>] >>")},v20=modern)
            self.assertFalse(self.validate(src))
            self.source.write_bytes(src)
            docinfo = doc.TestDocument.inspect(self,src)
            self.assertEqual(docinfo["Page"]["Label"],value)
            self.assertEqual(pypdf.PdfReader(BytesIO(src),strict=True).root_object["/PageLabels"]["/Nums"][1]["/P"],value)

    def test_utf8_signature_not_rendered_as_a_page_label_prefix(self):
        from navigation_real_compare import read_labels
        from test_navigation_copy import as_pdf,leaf,pages
        raw = b"<EFBBBF507265666978>"
        greek = b"<EFBBBFCE94>"
        source = as_pdf({1:doc.catalog(b"/PageLabels << /Nums [0 << /P "+raw+
                            b" /S /r >> 1 << /P "+greek+b" /S /A /St 27 >>] >>"),
                         2:pages([3,5]),3:leaf(),5:leaf()},modern=True)
        self.source.write_bytes(source)
        self.assertEqual(read_labels(pypdf.PdfReader(BytesIO(source),strict=True),2),{1:"Prefixi",2:"\u0394AA"})
        for modern in (False,True):
            self.source.write_bytes(source)
            target = self.out / f"labels-{modern}.pdf"
            cmd = [*core.CHECK,"static-copy",self.source,target,"--navigation","--pages","2,1"]
            if modern:
                cmd.append("--pdf20")
            res = subprocess.run(cmd,capture_output=True,timeout=60)
            self.assertEqual(res.returncode,0,res.stderr[:200])
            read = pypdf.PdfReader(target,strict=True)
            self.assertEqual(read_labels(read,2),{1:"\u0394AA",2:"Prefixi"})
            info = doc.TestDocument.inspect(self,target.read_bytes())
            self.assertEqual(info["Page"]["Label"],"\u0394AA")
