"""What an editing session changes about a document as a whole: properties, opening, view, the files it carries, and other revisions."""
import base64
from io import BytesIO
import json
import os
import re
import subprocess
import unittest

import pymupdf
import pypdf

import test_pdf as core
from atlas import Facts, atlas
from test_access_rights import encrypted
from test_fdf_annotation_revision import note, package
from test_page_editing import Editing
import test_signature_changes as signing
from test_timestamp_policy import OfflineTrust

PLACE = dict(Page=4, Place=[20, 30.5], Zoom=1.5)


def carried(name, data=b"data", **more):
    return dict(Name=name, Data=base64.b64encode(data).decode(), **more)


class Setting(Editing):
    def settings(self, data, password=None):
        self.source.write_bytes(data)
        env = dict(os.environ, **({"FREESLATE_PDF_PASSWORD": password} if password else {}))
        p = subprocess.run([*core.CHECK, "settings", self.source], capture_output=True, timeout=60, env=env)
        self.assertEqual(p.returncode, 0, p.stderr)
        return json.loads(p.stdout)

    def catalog(self, data, password=None):
        return pypdf.PdfReader(BytesIO(data), password=password).root_object

    def files(self, data):
        """Name and data of the files, in the order of the directory."""
        found = []

        def walk(node):
            for kid in node.get("/Kids", []):
                walk(kid.get_object())
            for spec in node.get("/Names", [])[1::2]:
                found.append((str(spec.get_object()["/UF"]), spec.get_object()["/EF"]["/F"].get_data()))
        walk(self.catalog(data).get("/Names", {}).get("/EmbeddedFiles", {}))
        with pymupdf.open(stream=data, filetype="pdf") as file:
            self.assertEqual([file.embfile_get(i) for i in range(file.embfile_count())], [d for _, d in found])
        return found


class TestProperties(Setting):
    WANTED = dict(Title="Bericht für März", Subject="Zahlen – Q1", Authors=["Ann", "Bob Müller"], Keywords="Umsatz, Kosten", Creator="A tool",
                  CreationTime="2025-03-01T10:20:30+01:00")

    def test_both_places_say_the_same(self):
        for modern in (False, True):
            for how in (dict(), dict(Revision=True)):
                with self.subTest(modern=modern, **how):
                    source = atlas(modern)
                    self.assertNotIn(b"/Info", source)
                    data = self.edit(source, dict(Do="properties", Properties=self.WANTED), order=[1, 2, 3, 4], **how)
                    self.assertEqual(self.report[0]["Steps"], ["Change properties"])
                    reader = pypdf.PdfReader(BytesIO(data))
                    packet = reader.xmp_metadata
                    self.assertEqual((packet.dc_title["x-default"], packet.dc_description["x-default"]), ("Bericht für März", "Zahlen – Q1"))
                    self.assertEqual((packet.dc_creator, packet.pdf_keywords, packet.xmp_creator_tool), (["Ann", "Bob Müller"], "Umsatz, Kosten", "A tool"))
                    self.assertEqual(packet.xmp_create_date.isoformat(), "2025-03-01T09:20:30")
                    info = reader.metadata
                    self.assertEqual(info["/CreationDate"], "D:20250301092030Z")
                    if not modern:
                        self.assertEqual((info.title, info.subject, info.author, info["/Keywords"], info.creator),
                                         ("Bericht für März", "Zahlen – Q1", "Ann, Bob Müller", "Umsatz, Kosten", "A tool"))
                        with pymupdf.open(stream=data, filetype="pdf") as file:
                            self.assertEqual((file.metadata["title"], file.metadata["keywords"]), ("Bericht für März", "Umsatz, Kosten"))
                    self.assertEqual(self.settings(data)["Title"], "Bericht für März")

    def test_what_is_not_named_stays(self):
        data = self.edit(atlas(), dict(Do="properties", Properties=self.WANTED), dict(Do="properties", Properties=dict(Title="Another")), Revision=True)
        info = pypdf.PdfReader(BytesIO(data)).metadata
        self.assertEqual((info.title, info.subject, info.author), ("Another", "Zahlen – Q1", "Ann, Bob Müller"))
        self.assertEqual(data.count(b"/Info "), 1)
        # A document that has properties already gets them changed by a revision as well.
        again = self.edit(data, dict(Do="properties", Properties=dict(Title="Third", Keywords="x")), dict(Do="rotate", Pages=[1], By=90), Revision=True)
        self.assertTrue(again.startswith(data))
        reader = pypdf.PdfReader(BytesIO(again))
        self.assertEqual((reader.metadata.title, reader.metadata.subject, reader.metadata["/Keywords"]), ("Third", "Zahlen – Q1", "x"))
        self.assertEqual((reader.xmp_metadata.dc_title["x-default"], reader.xmp_metadata.pdf_keywords, reader.xmp_metadata.dc_creator), ("Third", "x", ["Ann", "Bob Müller"]))
        self.assertEqual(again.count(b"startxref"), 3)
        # The step before is there again after an undo, and a step without a change is none.
        data = self.edit(atlas(), dict(Do="properties", Properties=dict(Title="One")), dict(Do="properties", Properties=dict(Title="Two")), dict(Do="undo"),
                         dict(Do="properties", Properties=dict()))
        self.assertEqual(self.report[-1]["Steps"], ["Change properties"])
        self.assertEqual(self.settings(data)["Title"], "One")
        # Titles in several languages.
        data = self.edit(atlas(), dict(Do="properties", Properties=dict(Titles={"x-default": "Report", "de": "Bericht"})))
        self.assertEqual(pypdf.PdfReader(BytesIO(data)).xmp_metadata.dc_title, {"x-default": "Report", "de": "Bericht"})

    def test_packets_of_other_programs(self):
        """Some have other kinds of lists or none, and some cannot be read at all."""
        rdf = b'<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/" %s</rdf:Description></rdf:RDF>'
        plain = rdf % b"><dc:creator>Old</dc:creator><dc:title>Older</dc:title><dc:format>application/pdf</dc:format><dc:rights>Mine</dc:rights>"
        lists = rdf % (b"><dc:creator><rdf:Bag><rdf:li>Old</rdf:li><rdf:li>Older</rdf:li></rdf:Bag></dc:creator>"
                       b"<dc:title><rdf:Seq><rdf:li>One</rdf:li><rdf:li>Two</rdf:li></rdf:Seq></dc:title><dc:description><rdf:Alt><rdf:li>What</rdf:li></rdf:Alt></dc:description>")
        short = rdf % b'dc:title="Old" dc:creator="Older">'
        for packet in (plain, lists, short, b"<secret>x</secret>", b"no packet"):
            with self.subTest(packet):
                source = atlas(catalog=b" /Metadata @packet", packet=core.stream(packet.replace(b"@", b""), b"/Type /Metadata /Subtype /XML"))
                data = self.edit(source, dict(Do="properties", Properties=dict(Titles={"x-default": "New", "de": "Neu"}, Authors=["Ann"])))
                found = pypdf.PdfReader(BytesIO(data)).xmp_metadata
                self.assertEqual((found.dc_title, found.dc_creator), ({"x-default": "New", "de": "Neu"}, ["Ann"]))
                self.assertEqual(self.settings(data)["Title"], "New")
                stored = self.catalog(data)["/Metadata"].get_data()
                self.assertEqual(b"Mine" in stored, packet == plain)
                self.assertNotIn(b"Old", stored)

    def test_protected_and_signed_documents(self):
        OfflineTrust.setUpClass()
        signed = signing.initial(OfflineTrust.author, 3)
        for step in (dict(Do="properties", Properties=dict(Title="x")), dict(Do="opening", Link=dict(Target=dict(Page=1))), dict(Do="view", View=dict(FitWindow=True)),
                     dict(Do="attach", Attached=[carried("a.txt")])):
            self.edit(signed, dict(step, Fails="UnauthorizedAccessException"))
        source = encrypted(4, -4, atlas())
        data = self.edit(source, dict(Do="properties", Properties=dict(Title="Geheim")), password="owner")
        self.assertNotIn(b"Geheim", data)
        self.assertEqual(self.settings(data, "reader")["Title"], "Geheim")
        locked = encrypted(4, -44 & ~8, atlas())
        for step in (dict(Do="properties", Properties=dict(Title="x")), dict(Do="opening"), dict(Do="view", View=dict(FitWindow=True)),
                     dict(Do="attach", Attached=[carried("a.txt")])):
            self.edit(locked, dict(step, Fails="UnauthorizedAccessException"), password="reader")
        self.edit(atlas(), dict(Do="properties", Properties=dict(CreationTime="2025-03-01T10:20:30.5Z"), Fails="ArgumentException"))


class TestOpening(Setting):
    def test_the_document_opens_somewhere_else(self):
        source = atlas()
        self.assertEqual(self.settings(source)["Opening"]["Page"], 2)
        for how in (dict(), dict(Revision=True)):
            data = self.edit(source, dict(Do="opening", Link=dict(Target=PLACE)), **how)
            self.assertEqual(self.report[0]["Steps"], ["Change opening"])
            self.assertEqual(Facts(data).opening(), 4)
            self.assertEqual(self.settings(data)["Opening"]["View"], dict(Page=4, Mode="XYZ", X=20, Y=30.5, Zoom=1.5, Rectangle=None))
        # The same place again is no step, and it goes with its page.
        data = self.edit(source, dict(Do="opening", Link=dict(Target=PLACE)), dict(Do="opening", Link=dict(Target=PLACE)), dict(Do="delete", Pages=[4]))
        self.assertEqual(self.report[-1]["Steps"], ["Delete page 4", "Change opening"])
        self.assertIsNone(Facts(data).opening())
        data = self.edit(source, dict(Do="opening"))
        self.assertNotIn("/OpenAction", self.catalog(data))
        self.assertIsNone(self.settings(data)["Opening"])
        data = self.edit(source, dict(Do="opening", Link=dict(Target=dict(Script="app.alert('Hallo');"))))
        self.assertEqual(self.catalog(data)["/OpenAction"]["/S"], "/JavaScript")
        self.edit(source, dict(Do="opening", Link=dict(Target=dict(Page=5)), Fails="ArgumentException"))


class TestView(Setting):
    def test_preferences(self):
        source = atlas()
        now = self.settings(source)["View"]
        self.assertEqual((now["PageMode"], now["PrintPageRange"]), ("UseOutlines", [dict(First=1, Last=2), dict(First=4, Last=4)]))
        wanted = dict(PageMode="FullScreen", NonFullScreenPageMode="UseThumbs", PageLayout="TwoPageRight", HideToolbar=True, DisplayDocTitle=True, CenterWindow=True,
                      Direction="R2L", PrintScaling="None", Duplex="DuplexFlipLongEdge", PickTrayByPDFSize=False, PrintPageRange=[dict(First=2, Last=3)], NumCopies=2,
                      ViewArea="TrimBox")
        for how in (dict(), dict(Revision=True)):
            data = self.edit(source, dict(Do="view", View=wanted), dict(Do="view", View=wanted), order=[1, 2, 3, 4], **how)
            self.assertEqual(self.report[-1]["Steps"], ["Change view"])
            self.assertEqual(self.settings(data)["View"], now | wanted)
            root = self.catalog(data)
            self.assertEqual((root["/PageMode"], root["/PageLayout"]), ("/FullScreen", "/TwoPageRight"))
            self.assertEqual(dict(root["/ViewerPreferences"]), {
                "/NonFullScreenPageMode": "/UseThumbs", "/HideToolbar": True, "/DisplayDocTitle": True, "/CenterWindow": True, "/Direction": "/R2L", "/PrintScaling": "/None",
                "/Duplex": "/DuplexFlipLongEdge", "/PickTrayByPDFSize": False, "/PrintPageRange": [2, 3], "/NumCopies": 2, "/ViewArea": "/TrimBox"})
        # What a reader does anyway is not written.
        data = self.edit(data, dict(Do="view", View=now | dict(PageMode="UseNone", PrintPageRange=[])))
        root = self.catalog(data)
        self.assertFalse({"/PageMode", "/PageLayout", "/ViewerPreferences"} & set(root))

    def test_what_cannot_be(self):
        for wrong in (dict(PageMode="Everything"), dict(PageLayout="UseNone"), dict(Direction="Down"), dict(Duplex="Twice"), dict(NumCopies=0),
                      dict(PrintPageRange=[dict(First=4, Last=5)]), dict(PrintPageRange=[dict(First=3, Last=2)]), dict(EnforcePrintScaling=True)):
            with self.subTest(wrong):
                self.edit(atlas(), dict(Do="view", View=wrong, Fails="ArgumentException"))
        self.edit(atlas(), dict(Do="view", View=dict(PrintScaling="None", EnforcePrintScaling=True), Fails="NotSupportedException"))
        self.edit(atlas(True), dict(Do="view", View=dict(ViewArea="ArtBox"), Fails="NotSupportedException"))
        data = self.edit(atlas(True), dict(Do="view", View=dict(PrintScaling="None", EnforcePrintScaling=True, NonFullScreenPageMode="UseAttachments")))
        self.assertEqual(self.catalog(data)["/ViewerPreferences"]["/Enforce"], ["/PrintScaling"])


class TestAttachments(Setting):
    def test_files_are_carried(self):
        many = [carried("a.txt", b"one", Description="Die erste Datei"), carried("C:\\Daten\\Grüße.txt", b"two", Modified="2025-03-01T10:20:30Z"),
                carried("a.txt", b"three"), carried("empty.bin", b""), carried("table.xlsx", b"four", MediaType="application/x-other")]
        for modern in (False, True):
            for how in (dict(), dict(Revision=True)):
                with self.subTest(modern=modern, **how):
                    data = self.edit(atlas(modern), dict(Do="attach", Attached=many), order=[1, 2, 3, 4], **how)
                    self.assertEqual(self.report[0]["Steps"], ["Add attachments"])
                    self.assertEqual(sorted(self.files(data)), sorted([("a.txt", b"one"), ("Grüße.txt", b"two"), ("a.txt", b"three"), ("empty.bin", b""), ("table.xlsx", b"four")]))
                    found = {(a["Name"], bytes.fromhex(a["Data"])): a for a in self.settings(data)["Attachments"]}
                    self.assertEqual(found["a.txt", b"one"]["Description"], "Die erste Datei")
                    self.assertEqual({n: a["MediaType"] for (n, _), a in found.items()},
                                     {"a.txt": "text/plain", "Grüße.txt": "text/plain", "empty.bin": "application/octet-stream", "table.xlsx": "application/x-other"})
                    self.assertEqual(len({n for a in found.values() for n in a["TreeNames"]}), 5)
                    # The names that were in the directory are still there.
                    self.assertEqual(Facts(data).names(), Facts(atlas(modern)).names())
        with pymupdf.open(stream=data, filetype="pdf") as file:
            self.assertEqual([file.embfile_get(i) for i in range(5) if file.embfile_info(i)["modDate"].startswith("D:20250301102030")], [b"two"])

    def test_files_that_belong_to_the_document(self):
        """An electronic invoice is a file with a relationship to the document."""
        for modern in (False, True):
            # In PDF 1.7 it is an extension, which PDF/A-3 has brought.
            data = self.edit(atlas(modern), dict(Do="attach", Attached=[carried("factur-x.xml", b"<a/>", Relationship="Alternative", Description="Invoice")]),
                             expected=() if modern else {("VersionExtension", "Limitation")})
            root = self.catalog(data)
            spec, = [s.get_object() for s in root["/AF"]]
            self.assertEqual((spec["/AFRelationship"], spec["/UF"], spec["/EF"]["/F"]["/Subtype"]), ("/Alternative", "factur-x.xml", "/text/xml"))
            self.assertEqual(self.settings(data)["Associated"], [dict(Name="factur-x.xml", Relationship="Alternative", Sources=[dict(Scope="Catalog", Page=None)])])
            data = self.edit(data, dict(Do="detach", Indices=[0]))
            self.assertEqual(self.files(data), [])
            self.assertNotIn("/AF", self.catalog(data))
            self.assertNotIn(b"factur", data)
        for wrong in ("Other", "", "FormData2"):
            self.edit(atlas(), dict(Do="attach", Attached=[carried("a.xml", Relationship=wrong)], Fails="ArgumentException"))

    def test_files_go(self):
        source = self.edit(atlas(), dict(Do="attach", Attached=[carried(n, n.encode()) for n in ("a.txt", "b.txt", "c.txt")]),
                           dict(Do="view", View=dict(PageMode="UseAttachments")))
        self.assertEqual([a["Name"] for a in self.settings(source)["Attachments"]], ["a.txt", "b.txt", "c.txt"])
        for how in (dict(), dict(Revision=True)):
            data = self.edit(source, dict(Do="detach", Indices=[1]), dict(Do="describe", Index=1, Text="Rest"), order=[1, 2, 3, 4], **how)
            self.assertEqual(self.files(data), [("a.txt", b"a.txt"), ("c.txt", b"c.txt")])
            self.assertEqual([a["Description"] for a in self.settings(data)["Attachments"]], ["", "Rest"])
            self.assertEqual(self.catalog(data)["/PageMode"], "/UseAttachments")
        data = self.edit(source, dict(Do="detach", Indices=[0, 1, 2]))
        self.assertEqual(self.files(data), [])
        self.assertNotIn("/PageMode", self.catalog(data))
        self.assertNotIn("/EmbeddedFiles", self.catalog(data)["/Names"])
        self.assertEqual(Facts(data).names(), Facts(atlas()).names())
        for wrong in ([3], [-1]):
            self.edit(source, dict(Do="detach", Indices=wrong, Fails="ArgumentOutOfRangeException"))

    def test_a_comment_goes_with_its_file(self):
        source = self.edit(atlas(comments=True), dict(Do="comment", At=3, Comment=dict(Kind="File", Place=[50, 40], FileName="note.txt", Data=b"noted".hex())),
                           dict(Do="attach", Attached=[carried("other.txt")]))
        names = [a["Name"] for a in self.settings(source)["Attachments"]]
        self.assertEqual(sorted(names), ["note.txt", "other.txt"])
        before = len(pypdf.PdfReader(BytesIO(source)).pages[2]["/Annots"])
        data = self.edit(source, dict(Do="detach", Indices=[names.index("note.txt")]))
        self.assertEqual([a["Name"] for a in self.settings(data)["Attachments"]], ["other.txt"])
        self.assertEqual(len(pypdf.PdfReader(BytesIO(data)).pages[2]["/Annots"]), before-1)
        self.assertNotIn("FileAttachment", str(Facts(data).tags()))

    def test_a_portfolio_keeps_what_is_left(self):
        parts = dict(file=core.stream(b"x", b"/Type /EmbeddedFile"), spec=b"<< /Type /Filespec /F (x.txt) /UF (x.txt) /EF << /F @file >> >>",
                     more=core.stream(b"y", b"/Type /EmbeddedFile"), extra=b"<< /Type /Filespec /F (y.txt) /UF (y.txt) /EF << /F @more >> >>",
                     directory=b"<< /EmbeddedFiles << /Names [(x.txt) @spec (y.txt) @extra] >> >>")
        source = atlas(catalog=b" /Collection << /Type /Collection /D (x.txt) /View /D >>", **parts)
        old = source[source.index(b"/Names << /Dests"):source.index(b" /Dests ", source.index(b"/Names << /Dests")+20)]
        new = b"/Names %s 0 R" % re.search(rb"\n(\d+) 0 obj\n<< /EmbeddedFiles", source)[1]
        source = source.replace(old, new+b" "*(len(old)-len(new)))
        self.assertEqual(self.files(source), [("x.txt", b"x"), ("y.txt", b"y")])
        data = self.edit(source, dict(Do="detach", Indices=[0]))
        self.assertEqual(self.files(data), [("y.txt", b"y")])
        self.assertEqual(dict(self.catalog(data)["/Collection"]), {"/Type": "/Collection", "/View": "/D"})
        data = self.edit(source, dict(Do="detach", Indices=[1]))
        self.assertEqual(self.catalog(data)["/Collection"]["/D"], "x.txt")
        self.assertNotIn("/Collection", self.catalog(self.edit(source, dict(Do="detach", Indices=[0, 1]))))


class TestRevisions(Setting):
    def test_comments_of_a_data_file(self):
        """Somebody has commented a copy of the document and sent only the comments."""
        path = self.out / "comments.fdf"
        path.write_bytes(package(note(b"n1", b"1", extra=b"/Contents (Please check) /T (Bob)", rect=b"20 20 40 40"),
                                 note(b"n2", b"2", b"Square", b"/Contents (Here) /C [1 0 0]", b"50 20 90 40")))
        for how in (dict(), dict(Revision=True)):
            data = self.edit(atlas(), dict(Do="import", File=str(path), Most=2), order=None, **how)
            self.assertEqual(self.report[0]["Steps"], ["Import comments"])
            pages = pypdf.PdfReader(BytesIO(data)).pages
            self.assertEqual([[str(a.get_object()["/Contents"]) for a in p["/Annots"]][-1] for p in pages], ["yes", "Please check", "Here", "button"])
            self.assertIn("/N", pages[2]["/Annots"][-1].get_object()["/AP"])
            self.assertIn("Please check", str(Facts(data).tags()))
        path.write_bytes(package(note(page=b"7")))
        self.edit(atlas(), dict(Do="import", File=str(path), Most=1, Fails="InvalidDataException"))
        path.write_bytes(package())
        self.edit(atlas(), dict(Do="import", File=str(path)))
        self.assertEqual(self.report[0]["Steps"], [])

    def test_other_changes_are_steps(self):
        """What can be written as a separate copy can be done in a session as well."""
        layers = dict(catalog=b" /OCProperties << /OCGs [@layer] /D << /Order [@layer] >> >>", layer=b"<< /Type /OCG /Name (Plan) >>")
        source = atlas(**layers)
        for how in (dict(), dict(Revision=True)):
            data = self.edit(source, dict(Do="apply edit", Name="Hide the plan", Edit=dict(Layers={"0": False}, Values=dict(name="Bob"), Metadata=dict(Title="All at once"),
                                                                                     Pages=[dict(Page=2, Rotation=0)])), **how)
            self.assertEqual(self.report[0]["Steps"], ["Hide the plan"])
            root = self.catalog(data)
            self.assertEqual([o.get_object()["/Name"] for o in root["/OCProperties"]["/D"]["/OFF"]], ["Plan"])
            self.assertEqual(Facts(data).fields()["name"][0], "Bob")
            self.assertEqual(Facts(data).views()[1][0], 0)
            self.assertEqual(self.settings(data)["Title"], "All at once")
        self.edit(source, dict(Do="apply edit", Name="Nothing", Edit=dict()))
        self.assertEqual(self.report[0]["Steps"], [])


if __name__ == "__main__":
    unittest.main()
