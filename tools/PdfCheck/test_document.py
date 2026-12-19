"""Public document API, reading order, optional content and embedded streams."""
import hashlib
import json
from check_session import probe
import subprocess
import unittest
import zlib
import test_pdf as core


def catalog(entries):
    return core.CATALOG[:-2] + entries + b" >>"


def page(entries):
    return core.PAGE[:-2] + entries + b" >>"


class TestDocument(unittest.TestCase):
    setUp = core.TestImport.setUp

    def inspect(self, data, *parameters):
        self.source.write_bytes(data)
        result = probe(core.CHECK, "inspect", self.source, *parameters, timeout=30)
        self.assertEqual(result.returncode, 0, result.stderr.decode("utf8"))
        return json.loads(result.stdout)

    def test_fractional_export_dimensions(self):
        import pymupdf
        data = core.pdf(extra={
            2: b"<< /Type /Pages /Count 2 /Kids [3 0 R 5 0 R] /MediaBox [0 0 595.32 841.92] >>",
            5: b"<< /Type /Page /Parent 2 0 R /Rotate 90 /MediaBox [11 22 427.831 341.456] /Contents 4 0 R >>"})
        self.source.write_bytes(data)
        subprocess.run([*core.CHECK, "render", self.source, self.out, "72", "--export"],
                       capture_output=True, timeout=30, check=True)
        with pymupdf.open(self.source) as original, pymupdf.open(self.out / "export.pdf") as exported:
            self.assertFalse(exported.is_repaired)
            self.assertEqual(len(exported), 2)
            for a, b in zip(original, exported):
                self.assertAlmostEqual(a.rect.width, b.rect.width, places=3)
                self.assertAlmostEqual(a.rect.height, b.rect.height, places=3)
                self.assertEqual(a.get_pixmap().samples, b.get_pixmap().samples)
        info = self.inspect((self.out / "export.pdf").read_bytes(), "2")
        self.assertEqual(info["PageCount"], 2)
        self.assertEqual(info["Warnings"], [])

    def test_reading_order(self):
        data = core.pdf(b"""BT /F 10 Tf 2 50 Td /Artifact BMC (header) Tj EMC
            /P << /MCID 2 >> BDC (B) Tj EMC
            /P /First BDC /Span << /ActualText (inside) >> BDC (A) Tj EMC EMC
            /Span << /ActualText () >> BDC (discard) Tj EMC ET /X Do""", {
            1: catalog(b"""/Lang (de-DE) /MarkInfo << /Marked true >>
                /StructTreeRoot << /RoleMap << /Intro /P >> /K << /S /Document /Pg 3 0 R /K [
                << /S /Intro /K 1 >> << /S /P /K 2 >> << /S /Figure /Alt (image) >>
                << /S /P /K << /Type /MCR /Stm 6 0 R /MCID 2 >> >> ] >> >>"""),
            3: page(b"""/Resources << /Font << /F 5 0 R >> /XObject << /X 6 0 R >>
                /Properties << /First << /MCID 1 /ActualText <FEFF00C4> >> >> >>"""),
            5: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            6: core.stream(b"/P << /MCID 2 /ActualText (form) >> BDC EMC",
                           b"/Type /XObject /Subtype /Form /BBox [0 0 10 10]")})
        doc = self.inspect(data)
        self.assertEqual(doc["Language"], "de-DE")
        self.assertTrue(doc["IsTagged"])
        self.assertEqual(doc["Text"], "headerBÄform")
        self.assertEqual(doc["MarkedContent"], {"1": "Ä", "2": "B"})
        self.assertEqual(doc["LogicalText"].splitlines(), ["Ä", "B", "image", "form"])

    def test_labels_and_metadata(self):
        xmp = b"""<x xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
            <dc:title><rdf:Alt><rdf:li xml:lang="de">Titel</rdf:li><rdf:li xml:lang="x-default">Title</rdf:li></rdf:Alt></dc:title>
            <dc:creator><rdf:Seq><rdf:li>A</rdf:li><rdf:li>B</rdf:li></rdf:Seq></dc:creator></x>"""
        for style, label in [(b"/r", "x-xxviii"), (b"/A", "x-BB"), (b"/D", "x-28")]:
            data = core.pdf(extra={1: catalog(b"/PageLabels << /Kids [<< /Nums [0 << /St 28 /P (x-) /S " +
                                            style + b" >>] >>] >> /Metadata 5 0 R"),
                                   3: page(b"/Rotate -90 /Dur 5 /Trans << /S /Dissolve >> /TrimBox [5 5 115 85]"),
                                   5: core.stream(xmp, b"/Type /Metadata /Subtype /XML")})
            doc = self.inspect(data)
            self.assertEqual((doc["Title"], doc["Author"]), ("Title", "A, B"))
            self.assertEqual(doc["Page"]["Label"], label)
            self.assertEqual(doc["Page"]["Rotation"], 270)
            self.assertEqual(doc["Page"]["Transition"], "Dissolve")
            self.assertEqual(doc["Page"]["TrimBox"], [5, 5, 115, 85])

    def test_embedded_files_and_fields(self):
        content = b"\x00\x01Hello.\xff"
        data = core.pdf(extra={
            1: catalog(b"""/AF [5 0 R] /Names << /EmbeddedFiles << /Names [(doc) 5 0 R] >> >>
                /AcroForm << /Fields [7 0 R << /T (Password) /FT /Tx /Ff 8192 /V (secret) >>] >>"""),
            3: page(b"/Annots [9 0 R]"),
            5: b"<< /Type /Filespec /F (doc.txt) /EF << /F 6 0 R >> /AFRelationship /Data >>",
            6: core.stream(zlib.compress(content), b"/Type /EmbeddedFile /Filter /FlateDecode /Subtype /text#2Fplain"),
            7: b"<< /T (user) /Kids [8 0 R] /FT /Ch /Opt [[(A) (Alpha)] (Beta)] >>",
            8: b"<< /T (name) /Parent 7 0 R /V [(A) (Beta)] /Kids [9 0 R] >>",
            9: b"<< /Type /Annot /Subtype /Widget /Parent 8 0 R /Rect [10 10 70 30] >>"})
        doc = self.inspect(data)
        self.assertNotIn("secret", json.dumps(doc))
        field = doc["Fields"][0]
        self.assertEqual((field["Name"], field["Choices"], field["Pages"]), ("user.name", ["Alpha", "Beta"], [1]))
        self.assertEqual(len(doc["Attachments"]), 1)
        item = doc["Attachments"][0]
        self.assertEqual(item["Info"]["MediaType"], "text/plain")
        self.assertEqual(item["Hash"], hashlib.sha256(content).hexdigest().upper())

    def test_radio_layers(self):
        data = core.pdf(b"""/OC /A BDC /P << /ActualText (A) >> BDC EMC EMC
            /OC /B BDC /P << /ActualText (B) >> BDC EMC EMC""", {
            1: catalog(b"""/OCProperties << /OCGs [5 0 R 6 0 R]
               /D << /OFF [6 0 R] /RBGroups [[5 0 R 6 0 R]] >> >>"""),
            3: page(b"/Resources << /Properties << /A 5 0 R /B 6 0 R >> >>"),
            5: b"<< /Type /OCG /Name (First) >>", 6: b"<< /Type /OCG /Name (Second) >>"})
        self.assertEqual(self.inspect(data)["LogicalText"], "A")
        toggled = self.inspect(data, "--layer", "1", "on")
        self.assertEqual(toggled["LogicalText"], "B")
        self.assertFalse(toggled["Layers"][0]["Visible"])


if __name__ == "__main__":
    unittest.main()
