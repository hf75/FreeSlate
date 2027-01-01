"""Files for archives: what ISO 19005 asks for is there, what it forbids is gone and reported, and the pages look and say what they did."""
from io import BytesIO
import json
import re
import struct
import subprocess
import unittest

import pymupdf
import pypdf

import archive_check
import test_fonts as fonts
import test_pdf as core
import test_programs as programs
from structure import structure
from test_access_rights import encrypted
from test_comment_editing import sheet
from test_content_editing import LINES, SEAL, TEXT, Content, scene
from test_shrinking import DESCRIPTOR, INNER, SIMPLE, WIDE, typeface

SETTINGS = b"/ExtGState << /S @settings >> "


def packed(data, entries=b""):
    return core.stream(data.hex().encode() + b">", b"/Filter /ASCIIHexDecode " + entries)


class Archives(Content):
    def archive(self, data, fail=None, look=None, wrong=(), expected=(), **request):
        """The file for the archive. Its pages look as before unless told."""
        self.source.write_bytes(data)
        path, target = self.out / "archive.json", self.out / f"archive-{len(list(self.out.glob('archive-*.pdf')))}.pdf"
        path.write_text(json.dumps(request), encoding="utf-8")
        p = subprocess.run([*core.CHECK, "archive", self.source, target, path], capture_output=True, timeout=60)
        self.assertEqual(self.source.read_bytes(), data)
        if fail:
            self.assertEqual(p.returncode, 2, p.stderr)
            self.assertIn(fail, p.stderr.decode("utf-8"))
            self.assertFalse(target.exists())
            return None
        self.assertEqual(p.returncode, 0, p.stderr)
        self.told = json.loads(p.stdout)
        out = target.read_bytes()
        self.assertEqual(archive_check.problems(out), sorted(wrong))
        self.assertEqual(self.told["Conforms"], not wrong)
        self.assertTrue(out.startswith(b"%PDF-1.7"))
        self.assertLessEqual(self.findings(out) - set(expected), self.findings(data))
        with pymupdf.open(stream=out) as new:
            self.assertFalse(new.is_repaired)
            pages = len(new)
        if look is not False and not request.get("Password"):
            for page in range(1, pages + 1):
                for one, other in zip(self.pixels(data, page), self.pixels(out, page), strict=True):
                    if look is None:
                        self.assertTrue((one == other).all())
                    else:
                        self.assertLessEqual(abs(one.astype(int) - other).mean(), look)
        return out

    def reader(self, out):
        return pypdf.PdfReader(BytesIO(out))

    def changes(self, *wanted):
        """What the report says, in any order."""
        self.assertEqual(sorted(self.told["Changes"]), sorted(wanted))


class TestArchives(Archives):
    def test_a_page_with_all_that_is_usual(self):
        out = self.archive(scene(LINES + SEAL + b"0 0 1 rg 20 100 50 20 re f\n"), look=6)
        self.assertEqual((self.told["Part"], self.told["Level"], self.told["Problems"]), (2, "U", []))
        self.changes("Font 1: The font Helvetica is missing in the document. Its letters come from Arial, which is part of it now.")
        root = self.reader(out).trailer["/Root"]
        self.assertNotIn("/Version", root)
        intent = root["/OutputIntents"][0]
        self.assertEqual((intent["/S"], intent["/OutputConditionIdentifier"]), ("/GTS_PDFA1", "sRGB IEC61966-2.1"))
        self.assertIn(b"<pdfaid:part>2</pdfaid:part>", root["/Metadata"].get_data())
        self.assertIn(b"<pdfaid:conformance>U</pdfaid:conformance>", root["/Metadata"].get_data())
        # An archive of an archive is the same once more.
        self.archive(out)
        self.changes()

    def test_pdf_2_becomes_1_7(self):
        out = self.archive(sheet(content=b"BT /F 10 Tf 20 200 Td (Modern) Tj ET", modern=True, catalog=b"/Version /2.0"), look=6)
        self.assertNotIn("/Version", self.reader(out).trailer["/Root"])

    def test_the_level_that_is_wanted(self):
        out = self.archive(scene(LINES), look=6, Level="A", Language="en")
        self.assertEqual(self.told["Level"], "A")
        document, root, _ = structure(out)
        self.assertEqual((document.kids[0].role, root["/Lang"]), ("P", "en"))
        self.assertIn("Content: The document has got tags.", self.told["Changes"])
        self.archive(scene(LINES), look=6, Level="B")
        self.assertEqual(self.told["Level"], "B")

    def test_what_cannot_become_one(self):
        data = encrypted(pymupdf.PDF_ENCRYPT_AES_256, pymupdf.PDF_PERM_PRINT)
        self.archive(data, fail="UnauthorizedAccessException", Password="reader")
        self.assertNotIn(b"/Encrypt", self.archive(data, Password="owner", look=False))


class TestFonts(Archives):
    def file(self, content, program=None, parts=None, details=b"", resources=b"", metrics=b"/Identity", **more):
        program = program or typeface()
        extra = dict(simple=SIMPLE, wide=WIDE, inner=INNER % metrics, details=DESCRIPTOR % details, program=packed(program, b"/Length1 %d" % len(program)))
        return sheet(content=content, extra=extra | (parts or {}), resources=b"/Font << /S @simple /W @wide >> " + resources, **more)

    def test_the_program_of_a_font_stays(self):
        program = typeface()
        out = self.archive(self.file(b"BT /S 40 Tf 20 200 Td (AZX) Tj ET", program))
        self.changes()
        font = self.reader(out).pages[0]["/Resources"]["/Font"]["/S"]
        self.assertEqual(font["/FontDescriptor"]["/FontFile2"].get_data(), program)

    def test_widths_are_those_of_the_document(self):
        for name in (b"S", b"W"):
            with self.subTest(font=name):
                text = b"(AZA)" if name == b"S" else b"<000200030002>"
                parts = {"simple": SIMPLE.replace(b"600 " * 224, b"450 " * 224), "inner": INNER % b"/Identity" + b""}
                parts["inner"] = parts["inner"].replace(b"/DW 600", b"/DW 450")
                out = self.archive(self.file(b"BT /%s 40 Tf 20 200 Td %s Tj ET" % (name, text), parts=parts))
                self.assertEqual([c.split(": ")[1] for c in self.told["Changes"]], ["The font Shapes says the same widths for its letters now as the document."])

    def test_a_letter_with_two_widths_is_two_letters(self):
        parts = {"inner": (INNER % b"@map").replace(b"/DW 600", b"/DW 600 /W [1 [500 600]]"), "map": packed(struct.pack(">3H", 0, 2, 2))}
        out = self.archive(self.file(b"BT /W 40 Tf 20 200 Td <000100020001> Tj ET", parts=parts))
        font = self.reader(out).pages[0]["/Resources"]["/Font"]["/W"]["/DescendantFonts"][0]
        places = struct.unpack(">3H", font["/CIDToGIDMap"].get_data())
        self.assertEqual(len(set(places)), 3)

    def test_nothing_shows_what_is_missing(self):
        # Code 3 leads to nothing. What a reader draws for that is a letter of its own now.
        parts = {"inner": INNER % b"@map", "map": packed(struct.pack(">4H", 0, 2, 0, 3))}
        out = self.archive(self.file(b"BT /W 40 Tf 20 200 Td <000100020003> Tj ET", parts=parts), look=.5)
        font = self.reader(out).pages[0]["/Resources"]["/Font"]["/W"]["/DescendantFonts"][0]
        self.assertNotEqual(struct.unpack(">4H", font["/CIDToGIDMap"].get_data())[2], 0)

    def test_fonts_that_are_missing(self):
        fonts = b"/H << /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Narrow /FirstChar 32 /LastChar 126 /Encoding /WinAnsiEncoding /Widths [" + b"456 " * 95 + b"] >>"
        out = self.archive(sheet(content=b"BT /F 20 Tf 20 200 Td (Courier) Tj /H 20 Tf 0 -40 Td (Narrow letters) Tj 3 Tr (unseen) Tj ET", resources=b"/Font << " + fonts + b" >>"), look=6)
        self.assertEqual(self.reader(out).pages[0].extract_text().split(), ["Courier", "Narrow", "lettersunseen"])
        self.changes("Font 1: The font Courier is missing in the document. Its letters come from Courier New, which is part of it now.",
                     "Font 1: The font Helvetica-Narrow is missing in the document. Its letters come from Arial, which is part of it now.")

    def test_a_font_that_nobody_sees_may_be_missing(self):
        out = self.archive(scene(b"BT 3 Tr /T 10 Tf 20 200 Td (Recognized) Tj ET\n"))
        self.changes()
        self.assertNotIn("/FontDescriptor", self.reader(out).pages[0]["/Resources"]["/Font"]["/T"])

    def test_other_programs(self):
        program, lengths = fonts.type1()
        for name, data in (("bare", programs.compact(fonts.cff(), paint=True)), ("wider", programs.compact(fonts.cff(), widths=b"500 800", paint=True)),
                           ("composite", programs.cid(fonts.cff(), content=b"BT /F 50 Tf 1 10 Td <00010002> Tj ET")), ("Type 1", programs.simple(program, b"FontFile", lengths, b"Type1", paint=True))):
            with self.subTest(name=name):
                self.archive(data, look=.3)

    def test_letters_that_are_programs(self):
        parts = {"own": b"<< /Type /Font /Subtype /Type3 /FontBBox [0 0 1000 1000] /FontMatrix [.001 0 0 .001 0 0] /FirstChar 65 /LastChar 66 /Widths [700 700] /Encoding << /Differences [65 /box] >> /CharProcs << /box @box >> >>",
                 "box": core.stream(b"700 0 d0 /F 1 Tf /Bad gs 0 0 600 600 re f")}
        out = self.archive(sheet(content=b"BT /O 40 Tf 20 200 Td (ABA) Tj ET", extra=parts, resources=b"/Font << /O @own >> "), look=.1)
        font = self.reader(out).pages[0]["/Resources"]["/Font"]["/O"]
        self.assertIn("/Resources", font)
        self.assertEqual(len(font["/CharProcs"]), 2)


class TestColors(Archives):
    def test_four_colors_say_what_they_are(self):
        out = self.archive(scene(b"1 0 0 0 k 20 200 60 40 re f 0 0 0 1 K 2 w 20 100 60 40 re S\n"), look=20)
        space = self.reader(out).pages[0]["/Resources"]["/ColorSpace"]["/DefaultCMYK"]
        self.assertEqual((space[0], space[1]["/N"]), ("/ICCBased", 4))
        self.changes("Color: Colors made of cyan, magenta, yellow and black say now what they look like on a screen.")

    def test_a_press_keeps_its_own_colors(self):
        profile = self.press()
        intent = {"press": b"<< /Type /OutputIntent /S /GTS_PDFX /OutputConditionIdentifier (Press) /DestOutputProfile @profile >>", "profile": packed(profile, b"/N 4")}
        out = self.archive(scene(b"1 0 0 0 k 20 200 60 40 re f 1 0 0 rg 20 100 60 40 re f\n", more=intent, catalog=b"/OutputIntents [@press]"), look=20)
        page = self.reader(out)
        self.assertEqual({i["/S"] for i in page.trailer["/Root"]["/OutputIntents"]}, {"/GTS_PDFX", "/GTS_PDFA1"})
        self.assertEqual({i["/DestOutputProfile"].get_data() for i in page.trailer["/Root"]["/OutputIntents"]}, {profile})
        self.assertEqual(list(page.pages[0]["/Resources"]["/ColorSpace"]), ["/DefaultRGB"])

    def press(self):
        """The profile that an archive with four colors gets."""
        out = self.archive(scene(b"1 0 0 0 k 20 200 60 40 re f\n"), look=20)
        return self.reader(out).pages[0]["/Resources"]["/ColorSpace"]["/DefaultCMYK"][1].get_data()

    def test_the_profile_of_the_caller(self):
        profile = self.press()
        changed = profile[:24] + b"\x07\xd1" + profile[26:]
        path = self.out / "press.icc"
        path.write_bytes(changed)
        out = self.archive(scene(b"1 0 0 0 k 20 200 60 40 re f\n"), look=20, Press=str(path))
        self.assertEqual(self.reader(out).pages[0]["/Resources"]["/ColorSpace"]["/DefaultCMYK"][1].get_data(), changed)
        path.write_bytes(b"no profile")
        self.archive(scene(LINES), fail="ArgumentException", Press=str(path))

    def test_inks_look_alike_everywhere(self):
        tint = lambda c: b"<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [0 0 0] /C1 [%s] >>" % c
        spaces = b"/ColorSpace << /A [/Separation /Gold /DeviceRGB %s] /B [/Separation /Gold /DeviceRGB %s] /C [/DeviceN [/Gold /Silver] /DeviceRGB @both] >> " % (tint(b"1 .8 0"), tint(b"1 .8 .1"))
        both = core.stream(b"{ pop dup .8 mul 0 }", b"/FunctionType 4 /Domain [0 1 0 1] /Range [0 1 0 1 0 1]")
        out = self.archive(scene(b"/A cs 1 scn 20 200 60 40 re f /B cs 1 scn 20 100 60 40 re f /C cs 1 .5 scn 120 100 60 40 re f\n", more={"both": both}, resources=spaces), look=1)
        space = self.reader(out).pages[0]["/Resources"]["/ColorSpace"]["/C"]
        self.assertEqual(sorted(space[4]["/Colorants"]), ["/Gold", "/Silver"])


class TestPrograms(Archives):
    def test_only_what_the_standard_knows(self):
        out = self.archive(scene(b"BX 1 2 unknown EX /Fancy ri q 1 0 0 rg 20 200 60 40 re f Q /Missing Do /Missing gs\n"))
        program = self.reader(out).pages[0].get_contents().get_data()
        self.assertEqual([w for w in (b"unknown", b"Fancy", b"Missing") if w in program], [])

    def test_settings_of_a_printer_go(self):
        settings = b"<< /Type /ExtGState /TR @curve /TR2 @curve /HT << /Type /Halftone /HalftoneType 1 /Frequency 60 /Angle 45 /SpotFunction /Round >> /OPM 1 /OP true /op true /CA .5 /ca .5 >>"
        out = self.archive(scene(b"/S gs 1 0 0 rg 20 200 60 40 re f\n", more={"settings": settings, "curve": b"<< /FunctionType 2 /Domain [0 1] /N 1 >>"}, resources=SETTINGS))
        kept = self.reader(out).pages[0]["/Resources"]["/ExtGState"]["/S"]
        self.assertEqual(sorted(set(kept) - {"/Type"}), ["/CA", "/OP", "/OPM", "/ca", "/op"])

    def test_pictures(self):
        image = packed(bytes(range(0, 240, 20)), b"/Type /XObject /Subtype /Image /Width 2 /Height 2 /BitsPerComponent 8 /ColorSpace /DeviceRGB /Interpolate true /Alternates [<< /Image @image /DefaultForPrinting true >>] /OPI << /2.0 << /Type /OPI /Version 2.0 /F (x) >> >> /Intent /Odd")
        line = b"q 40 0 0 40 120 200 cm BI /W 2 /H 2 /BPC 8 /CS /G /I true ID \x00\x40\x80\xff EI Q\n"
        out = self.archive(scene(SEAL + b"q 40 0 0 40 20 100 cm /Other Do Q " + line, more={"other": image}, forms=b"/Other @other"), look=12)
        self.assertNotIn(b"/Interpolate true", out)
        self.assertEqual({k for k in self.reader(out).pages[0]["/Resources"]["/XObject"]["/Other"] if k in ("/Interpolate", "/Alternates", "/OPI", "/Intent")}, set())

    def test_every_program_has_its_own_names(self):
        # A form without resources draws with those of the page (7.8.3, obsolete).
        out = self.archive(scene(b"/Form Do\n", more={"form": core.stream(b"1 0 0 rg 0 0 50 50 re f BT 0 g /T 10 Tf 5 5 Td (Form) Tj ET", b"/Type /XObject /Subtype /Form /BBox [0 0 100 100]")}, forms=b"/Form @form"), look=6)
        self.assertIn("/Font", self.reader(out).pages[0]["/Resources"]["/XObject"]["/Form"]["/Resources"])

    def test_a_printer_language_is_left_out(self):
        out = self.archive(scene(b"/Ps Do " + LINES, more={"ps": core.stream(b"showpage", b"/Type /XObject /Subtype /PS")}, forms=b"/Ps @ps"), look=6)
        self.assertNotIn(b"showpage", out)
        self.assertIn("Content 1: Commands that only a printer understood are left out.", self.told["Changes"])


class TestDocuments(Archives):
    LAYERS = b"/OCProperties << /OCGs [@one @two] /D << /Order [@one] /AS [<< /Event /View /OCGs [@one] /Category [/View] >>] /OFF [@two] >> /Configs [<< /Name (Other) >> << /Name (Other) >>] >>"

    def test_scripts_and_actions_go(self):
        out = self.archive(scene(LINES, catalog=b"/OpenAction << /S /JavaScript /JS (app.alert\\(1\\)) >> /AA << /WC << /S /JavaScript /JS (1) >> >> /Names << /JavaScript << /Names [(a) << /S /JavaScript /JS (2) >>] >> >>",
                                 entries=b"/AA << /O << /S /Launch /F (calc.exe) >> >>"), look=6)
        root = self.reader(out).trailer["/Root"]
        self.assertEqual([k for k in ("/OpenAction", "/AA") if k in root], [])
        self.assertNotIn("/JavaScript", root.get("/Names", {}))
        self.assertNotIn("/AA", self.reader(out).pages[0])

    def test_links_stay(self):
        notes = b"/Annots [<< /Type /Annot /Subtype /Link /Rect [20 100 60 120] /A << /S /URI /URI (https://example.org) >> >> << /Type /Annot /Subtype /Link /Rect [20 60 60 80] /A << /S /Launch /F (a.exe) /Next << /S /GoTo /D [0 /Fit] >> >> >>]"
        out = self.archive(scene(LINES, entries=notes), look=6)
        links = [n.get_object() for n in self.reader(out).pages[0]["/Annots"]]
        self.assertEqual([(n["/A"]["/S"], n["/F"]) for n in links], [("/URI", 4), ("/GoTo", 4)])

    def test_layers_have_names(self):
        groups = {"one": b"<< /Type /OCG /Name (One) >>", "two": b"<< /Type /OCG /Name (Two) >>"}
        out = self.archive(scene(b"/OC /A BDC 1 0 0 rg 20 200 50 50 re f EMC /OC /B BDC 20 100 50 50 re f EMC\n", more=groups, resources=b"/Properties << /A @one /B @two >> ", catalog=self.LAYERS))
        layers = self.reader(out).trailer["/Root"]["/OCProperties"]
        self.assertEqual(len(layers["/D"]["/Order"]), 2)
        self.assertNotIn("/AS", layers["/D"])

    def attached(self, name, data):
        parts = {"file": b"<< /Type /Filespec /F (%s) /EF << /F @data >> >>" % name, "data": packed(data, b"/Type /EmbeddedFile")}
        return scene(LINES, more=parts, catalog=b"/Names << /EmbeddedFiles << /Names [(%s) @file] >> >>" % name)

    def test_attached_files(self):
        # What belongs to a document has an entry for it since PDF 2.0. ISO 19005-3 wants it in PDF 1.7 as well.
        out = self.archive(self.attached(b"table.csv", b"1;2"), look=6, expected=[("VersionExtension", "Limitation")])
        self.assertEqual(self.told["Part"], 3)
        root = self.reader(out).trailer["/Root"]
        self.assertEqual([(f["/UF"], f["/AFRelationship"]) for f in (r.get_object() for r in root["/AF"])], [("table.csv", "/Unspecified")])
        # The second part only knows archives within an archive.
        out = self.archive(self.attached(b"table.csv", b"1;2"), look=6, Part=2)
        self.assertEqual((self.told["Part"], self.reader(out).attachments), (2, {}))
        self.assertIn("Attachment: The attached file table.csv is left out. It is no PDF/A file itself.", self.told["Changes"])
        inner = self.archive(scene(LINES), look=6)
        out = self.archive(self.attached(b"inner.pdf", inner), look=6)
        self.assertEqual((self.told["Part"], self.reader(out).attachments["inner.pdf"]), (2, [inner]))

    def test_properties(self):
        writer = pypdf.PdfWriter(clone_from=BytesIO(scene(LINES)))
        writer.metadata = {"/Title": "A title", "/Author": "Someone", "/Customer": "Number 7", "/CreationDate": "D:20240102030405+01'00'"}
        made = BytesIO()
        writer.write(made)
        out = self.archive(made.getvalue(), look=6)
        packet = self.reader(out).trailer["/Root"]["/Metadata"].get_data().decode()
        for text in ("A title", "Someone", "2024-01-02T03:04:05+01:00"):
            self.assertIn(text, packet)
        self.assertEqual((self.reader(out).metadata.title, self.reader(out).metadata["/Customer"]), ("A title", "Number 7"))

    def test_properties_of_other_programs(self):
        packet = (b'<?xpacket begin="" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:my="http://example.org/my/" '
                  b'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:mm="http://ns.adobe.com/xap/1.0/mm/" my:Customer="Number 7"><my:Places><rdf:Bag><rdf:li>Rome</rdf:li><rdf:li>Oslo</rdf:li></rdf:Bag></my:Places>'
                  b'<dc:title><rdf:Alt><rdf:li xml:lang="x-default">A title</rdf:li><rdf:li xml:lang="de">Ein Titel</rdf:li></rdf:Alt></dc:title><mm:DocumentID>uuid:1</mm:DocumentID></rdf:Description></rdf:RDF></x:xmpmeta><?xpacket end="w"?>')
        out = self.archive(scene(LINES, more={"packet": core.stream(packet, b"/Type /Metadata /Subtype /XML")}, catalog=b"/Metadata @packet"), look=6)
        kept = self.reader(out).trailer["/Root"]["/Metadata"].get_data().decode()
        for text in ("Number 7", "Rome", "Oslo", "A title", "Ein Titel", "uuid:1", "pdfaExtension", "http://example.org/my/"):
            self.assertIn(text, kept)


class TestComments(Archives):
    def test_comments_are_printed(self):
        notes = b"/Annots [@shown @hidden @sound @popup @film]"
        look = core.stream(b"0 0 1 rg 0 0 40 20 re f", b"/Type /XObject /Subtype /Form /BBox [0 0 40 20]")
        parts = {"shown": b"<< /Type /Annot /Subtype /Square /Rect [20 200 60 220] /AP << /N @look /D @look >> /Contents (Shown) /Popup @popup >>", "popup": b"<< /Type /Annot /Subtype /Popup /Rect [100 200 160 260] /Parent @shown >>",
                 "hidden": b"<< /Type /Annot /Subtype /Square /F 2 /Rect [20 150 60 170] /AP << /N @look >> >>", "sound": b"<< /Type /Annot /Subtype /Sound /F 4 /Rect [20 100 60 120] /AP << /N @look >> /Sound @noise >>",
                 "film": b"<< /Type /Annot /Subtype /Movie /F 4 /Rect [20 50 60 70] /AP << /N @look >> /Movie << /F (a.avi) >> >>",
                 "noise": packed(bytes(8), b"/Type /Sound /R 8000"), "look": look}
        # MuPDF does not draw sounds and films.
        out = self.archive(scene(b"", more=parts, entries=notes), look=4)
        self.assertEqual([n.get_object()["/Subtype"] for n in self.reader(out).pages[0]["/Annots"]], ["/Square", "/Popup"])
        self.changes("Comment 1: Comments that were not printed are printed now.", "Comment 1: A hidden comment is left out.", "Field: Fields and comments look the same whether the mouse is over them or not.",
                     "Comment 1: A sound cannot be part of an archive. What was to be seen of it is part of the page now.", "Comment 1: A film cannot be part of an archive. What was to be seen of it is part of the page now.")

    def test_fields_keep_their_values(self):
        parts = {"form": b"<< /Fields [@text @check] /NeedAppearances true /DR << /Font << /F @font >> >> /DA (/F 10 Tf 0 g) >>",
                 "text": b"<< /Type /Annot /Subtype /Widget /F 4 /FT /Tx /T (Name) /V (Mary) /Rect [20 200 120 220] /DA (/F 10 Tf 0 g) /AA << /K << /S /JavaScript /JS (1) >> >> >>",
                 "check": b"<< /Type /Annot /Subtype /Widget /F 4 /FT /Btn /T (Yes) /V /On /AS /On /Rect [20 150 40 170] /AP << /N << /On @on /Off @off >> /D << /On @off >> >> /A << /S /ResetForm >> >>",
                 "on": core.stream(b"0 g 0 0 20 20 re f", b"/Type /XObject /Subtype /Form /BBox [0 0 20 20]"), "off": core.stream(b"", b"/Type /XObject /Subtype /Form /BBox [0 0 20 20]")}
        out = self.archive(scene(b"", more=parts, entries=b"/Annots [@text @check]", catalog=b"/AcroForm @form"), look=6)
        fields = self.reader(out).get_fields()
        self.assertEqual((fields["Name"]["/V"], fields["Yes"]["/V"]), ("Mary", "/On"))
        with pymupdf.open(stream=out) as new:
            self.assertEqual([w.field_value for w in new[0].widgets()], ["Mary", "On"])


if __name__ == "__main__":
    unittest.main()
