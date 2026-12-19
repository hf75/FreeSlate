"""Annex D.2. Test duplicate Latin slots independently of the appearance."""
import unittest

import test_fonts as fonts
import test_pdf as core
import test_validation as checks
import test_associated as associated
import test_font_annex as vectors
from test_type_extra import TYPE3, COLOR, STENCIL


FACES = ("Courier", "Courier-Bold", "Courier-Oblique", "Courier-BoldOblique",
         "Helvetica", "Helvetica-Bold", "Helvetica-Oblique", "Helvetica-BoldOblique",
         "Times-Roman", "Times-Bold", "Times-Italic", "Times-BoldItalic")


def page(modern,rows):
    objects = {}
    resources,commands = [],[]
    first_map = len(rows)+5
    for i,(face,encoding,characters,mapping) in enumerate(rows):
        extra = "/Encoding " + (encoding if encoding.startswith("<<") else "/" + encoding)
        if mapping is not None:
            extra += f" /ToUnicode {first_map} 0 R"
            objects[first_map] = core.stream(mapping)
            first_map += 1
        objects[i+5] = vectors.font(face,extra)
        resources.append(b"/F%d %d 0 R" % (i,i+5))
        commands.append(b"BT /F%d 27 Tf 1 0 0 1 16 %d Tm 13 Tw <%s> Tj ET" %
                        (i,48*(len(rows)-i)-36,characters))
    objects[3] = (core.PAGE[:-2] + b"/MediaBox [0 0 320 %d] /Resources << /Font << " % (48*len(rows)) +
                  b" ".join(resources) + b" >> >> >>")
    content = b"\n".join(commands)
    return associated.version2(objects,content) if modern else core.pdf(content,objects)


class TestLatinAliases(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = fonts.FontTests.render
    validate = checks.TestValidation.validate

    def test_semantics_do_not_change_ink_or_advances(self):
        rows = [(face,name+"Encoding",payload,None) for face in FACES
                for name,payload in (("WinAnsi",b"412042A0432D44AD4580"),("MacRoman",b"412042CA43DB"))]
        self.render(page(True,rows))
        glyphs = self.page["Glyphs"]
        pixels = self.pixels.tobytes()
        self.assertEqual("".join(g["Text"] for g in self.page["Glyphs"]), "A B C-D-E€A B C¤"*len(FACES))
        self.render(page(False,rows))
        self.assertEqual("".join(g["Text"] for g in self.page["Glyphs"]), "A B\u00a0C-D\u00adE€A B\u00a0C¤"*len(FACES))
        self.assertEqual(self.pixels.tobytes(), pixels)
        project = lambda g: (g["X"],g["Y"],g["Id"],g["CharacterCode"])
        self.assertEqual(list(map(project, self.page["Glyphs"])), list(map(project, glyphs)))
        for i in range(len(FACES)):
            row = glyphs[16*i:16*i+16]
            for a,b in [(1,3),(5,7),(11,13)]:
                self.assertEqual(row[a]["Id"],row[b]["Id"])
                # Only byte 0x20 gets the additional word spacing.
                wa = row[a+1]["X"]-row[a]["X"]
                wb = row[b+1]["X"]-row[b]["X"]
                self.assertAlmostEqual(wa-wb,13 if a!=5 else 0,places=4)

    def test_differences_and_to_unicode_take_precedence(self):
        for modern in (False,True):
            rows = [
                ("Helvetica", "<< /BaseEncoding /WinAnsiEncoding /Differences [160 /space 173 /hyphen] >>",
                 b"A0AD",None),
                ("Times-Roman", "<< /BaseEncoding /MacRomanEncoding /Differences [202 /space 219 /Euro] >>",
                 b"CADB",None),
                ("Helvetica", "WinAnsiEncoding", b"A0AD",
                 b"2 beginbfchar <a0> <03a9> <ad> <0394> endbfchar"),
                ("Courier", "<< /BaseEncoding /WinAnsiEncoding /Differences [160 /nonbreakingspace 173 /softhyphen] >>",
                 b"A0AD",None),
                ("Courier", "<< /BaseEncoding /MacRomanEncoding /Differences [202 /nonbreakingspace] >>",
                 b"CA",None)]
            self.render(page(modern,rows))
            self.assertEqual("".join(g["Text"] for g in self.page["Glyphs"])," - €ΩΔ\u00a0\u00ad\u00a0")
            self.assertEqual([x["UnicodeSource"] for x in self.page["Glyphs"][4:6]],["ToUnicode"]*2)

    def test_internal_standard_name_is_not_a_predefined_pdf_encoding(self):
        for modern in (False,True):
            # For a Type 1 font the program's encoding is selected by
            # omission. An explicit name for the same thing is invalid.
            for name in (b"/StandardEncoding", b"/PDFDocEncoding"):
                simple = b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding " + name + b" >>"
                page = core.PAGE[:-2] + b"/Resources << /Font << /F 5 0 R >> >> >>"
                self.validate(checks.base(b"",{3:page,5:simple},v20=modern),"font.encoding")
                # The name option in 1.7 Table 112 does not define any
                # new names. PDF 2.0 requires a dictionary for Type 3.
                prefix,suffix = TYPE3.split(b"/Encoding ",1)
                _,remainder = suffix.split(b" ",1)
                def glyph(encoding):
                    font = prefix + b"/Encoding " + encoding + b" " + remainder
                    return checks.base(b"BT /F 12 Tf (A) Tj ET",
                        {3:page,5:font,6:core.stream(COLOR),7:core.stream(STENCIL)},v20=modern)
                self.validate(glyph(name),"font.glyphEncoding")
                self.validate(glyph(b"<< /BaseEncoding "+name+b" /Differences [65 /A /B] >>"),
                              "font.glyphEncoding")
            self.validate(glyph(b"<< /Differences [65 /A /B] >>"))
            for name in (b"/MacRomanEncoding",b"/WinAnsiEncoding"):
                self.validate(glyph(name),*(["font.glyphEncoding"] if modern else []))
