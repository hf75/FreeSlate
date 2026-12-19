"""Annex D. Apply all six encoding vectors, then test actual ink and advances."""
import hashlib
import json
import unittest

import test_pdf as core
import test_fonts as fonts
import test_document as doc
import test_validation as diag
from test_form_validation import form
from test_pdf_metadata import metadata
from test_associated import version2

# Nonspace slots and the digest of all 256 extracted strings in byte order.
# Reproduced by annex_encodings.py from the locally indexed editions with
# FontTools AGL and the separate ReportLab compatibility check.
EXPECTED = {
    "Standard": (148, "16dceb0a815b601f02c896a1a894d71e7f9d6bbfa0db494063619483efef6c3e"),
    "MacRoman": (206, "54d5ab2124f547fadcf7919a5df77f95cc2395a9be0d1a40590a5294b1b7ba76"),
    "WinAnsi": (222, "43b4e4d12e7400cc82de4c7847797035a3b1b96f057c1cfaf280ac679361d64c"),
    "MacExpert": (164, "81c0576fc7481ca4ed89d472c6c805b45ae99d358f58ddfa660baa37f72d5b66"),
    "Symbol": (188, "dde3977b87a76b8300bd382f35f3cd3fb6d675865bc191ffb928f477e5b44dbd"),
    "ZapfDingbats": (201, "3d1b258cea8a7244ae4bf9d1acde9656dadca0e43af42f46aa99812484db1172")
}


# Annex D.2 of the 2008 edition gives duplicate hyphens and
# spaces distinct semantics while preserving their typographic appearance.
LEGACY = {
    "MacRoman": (206, "e4f58658d3297bdffddd54626eee1069e85a81480627463dabd8a3d122a5f100"),
    "WinAnsi": (222, "2f4ff9a96fe3f0e9d715940b73b760afe73bfa62d61090d3d5b3bf62ff19079d")
}


def digest(seq):
    return hashlib.sha256(json.dumps(seq, ensure_ascii=True).encode("ascii")).hexdigest()


def font(base, extra=""):
    return f"<< /Type /Font /Subtype /Type1 /BaseFont /{base} {extra} >>".encode()


def grid(group, modern, base=None):
    if base is None:
        base = group if group in ("Symbol", "ZapfDingbats") else "Helvetica"
    options = "" if group in ("Symbol", "ZapfDingbats", "Standard") else "/Encoding /" + group + "Encoding"
    page = core.PAGE[:-2] + b"/MediaBox [0 0 1024 1024] /Resources << /Font << /F 5 0 R >> >> >>"
    objects = {3:page, 5:font(base, options)}
    content = b"BT /F 25 Tf\n" + b"".join(
        b"1 0 0 1 %d %d Tm <%02x> Tj\n" % (64*(k%16)+13, 64*(15-k//16)+22, k)
        for k in range(256)) + b"ET"
    return version2(objects, content) if modern else core.pdf(content, objects)


def cell(pixels, code):
    x, y = 64*(code%16), 64*(code//16)
    return pixels.crop((x,y,x+64,y+64)).convert("L")


class TestFontAnnex(unittest.TestCase):
    render = fonts.FontTests.render

    def check_grid(self, name, base=None):
        for modern in (False, True):
            with self.subTest(encoding=name, pdf20=modern, base=base):
                self.render(grid(name, modern, base))
                glyphs = self.page["Glyphs"]
                self.assertEqual(len(glyphs), 256)
                seq = [g["Text"] for g in glyphs]
                count, expected = EXPECTED[name] if modern else LEGACY.get(name, EXPECTED[name])
                self.assertEqual(digest(seq), expected)
                self.assertEqual(sum(bool(t.strip()) for t in seq), count)
                missing = [i for i,g in enumerate(glyphs) if seq[i].strip() and
                           (not g["Id"] or cell(self.pixels,i).getextrema()[0] > 232)]
                self.assertEqual(missing, [], name)
                for i,text in enumerate(seq):
                    if text in (" ", "\u00a0"):
                        self.assertEqual(cell(self.pixels,i).getextrema(), (255,255), (name,i))

    def test_standard_encoding(self):
        self.check_grid("Standard")

    def test_mac_roman_encoding(self):
        self.check_grid("MacRoman")

    def test_win_ansi_encoding(self):
        self.check_grid("WinAnsi")

    def test_mac_expert_encoding(self):
        self.check_grid("MacExpert")

    def test_symbol_encoding(self):
        self.check_grid("Symbol")

    def test_dingbats_encoding(self):
        self.check_grid("ZapfDingbats")

    def test_expert_without_opentype_features(self):
        self.check_grid("MacExpert", "Courier")

    def test_differences_choose_shape_before_to_unicode(self):
        # Move the symbols away from their standard slots. B in ToUnicode
        # must neither replace the named outlines nor change their advances.
        names = ["Asmall", "braceleftmid", "rupiah", "threequartersemdash"]
        options = ("/Encoding << /Differences [65 /" + " /".join(names) + "] >> "
                   "/FirstChar 65 /LastChar 68 /Widths [512 850 901 677]")
        for modern in (False, True):
            page = core.PAGE[:-2] + b"/MediaBox [0 0 300 90] /Resources << /Font << /F 5 0 R >> >> >>"
            content = b"BT /F 50 Tf 10 30 Td (ABCD) Tj ET"
            objects = {3:page, 5:font("Helvetica", options)}
            def run():
                self.render(version2(objects, content) if modern else core.pdf(content, objects))
                glyphs = self.page["Glyphs"]
                self.assertEqual(len(glyphs), 4)
                self.assertTrue(all(g["Id"] for g in glyphs))
                for g,x in zip(glyphs, [10, 35.6, 78.1, 123.15]):
                    self.assertAlmostEqual(g["X"], x, places=5)
                return self.pixels.tobytes(), [g["Id"] for g in glyphs]
            plain = run()
            self.assertEqual([g["Text"] for g in self.page["Glyphs"]], ["\uf761","\uf8f2","\uf6dd","\uf6de"])
            objects[5] = font("Helvetica", options + " /ToUnicode 6 0 R")
            objects[6] = core.stream(b"1 begincodespacerange <00> <ff> endcodespacerange "
                                     b"1 beginbfrange <41> <44> [<0042> <0042> <0042> <0042>] endbfrange")
            self.assertEqual(plain, run())
            self.assertEqual([g["Text"] for g in self.page["Glyphs"]], ["B"]*4)

    def test_expert_ink_position(self):
        from PIL import ImageChops
        options = "/Encoding << /Differences [65 /A /Asmall /centsuperior /centinferior /emdash /threequartersemdash] >>"
        for family in ("Helvetica","Courier"):
            page = core.PAGE[:-2] + b"/MediaBox [0 0 384 64] /Resources << /Font << /F 5 0 R >> >> >>"
            content = b"BT /F 38 Tf " + b" ".join(b"1 0 0 1 %d 17 Tm <%02x> Tj" % (8+64*k,65+k)
                                                  for k in range(6)) + b" ET"
            self.render(core.pdf(content, {3:page,5:font(family,options)}))
            big,small,up,down,long,short = [ImageChops.invert(cell(self.pixels,k)).getbbox() for k in range(6)]
            self.assertLess(small[3]-small[1], big[3]-big[1])
            self.assertLess(up[3]+7, down[3])
            self.assertAlmostEqual((short[2]-short[0])/(long[2]-long[0]), .75, delta=.06)

    def test_no_substitute_for_explicit_notdef_or_embedded_missing_name(self):
        options = b"/Encoding << /Differences [65 /Asmall /braceleftmid] >>"
        self.render(fonts.embedded(fonts.cff(), b"/Subtype /Type1C", encoding=options))
        self.assertEqual([g["Id"] for g in self.page["Glyphs"]], [0,0])
        supplied = font("Helvetica", "/Encoding << /Differences [65 /.notdef /Asmall] >> /ToUnicode 6 0 R")
        self.render(fonts.document(supplied, extra={6:core.stream(b"1 beginbfchar <41> <0042> endbfchar")}))
        g,h = self.page["Glyphs"]
        self.assertEqual((g["Id"],g["Text"]), (0,"B"))
        self.assertTrue(h["Id"])


PDFDOC = "88448c5c35f5c42a93a439ec8c095566fccddc94cbc02b940bd492eb07c8c549"
INVALID = [*range(9),11,12,*range(14,24),127,159,173]


def fields(modern):
    children = {i+5:b"/T (f%d) /FT /Tx /V <%02x>"%(i,c) for i,c in enumerate(INVALID)}
    roots = b"[" + b" ".join(b"%d 0 R"%n for n in children) + b"]"
    return form(children.pop(5), {n:b"<< "+v+b" >>" for n,v in children.items()}, roots=roots, modern=modern)


class TestDocEncoding(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate

    def test_pdfdoc_all_defined(self):
        valid = bytes(c for c in range(256) if c not in INVALID)
        for modern in (False, True):
            source = metadata(info=b"/Title <" + valid.hex().encode() + b">", modern=modern)
            self.validate(source)
            title = self.inspect(source)["Title"]
            self.assertEqual(len(title), 232)
            mapping = dict(zip(valid,title,strict=True))
            self.assertEqual(digest([mapping.get(i,"") for i in range(256)]),PDFDOC)

    def test_pdfdoc_each_invalid(self):
        for modern in (False, True):
            self.validate(fields(modern), "UndefinedPdfDocEncoding")
            errors = self.report["Issues"]
            self.assertEqual(sorted(e["ObjectNumber"] for e in errors if e["Clause"]=="D.3"
                                    and e["Code"]=="UndefinedPdfDocEncoding"), list(range(5,29)))
