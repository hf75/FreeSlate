"""Independent ISO 32000 printer's mark annotations, forms and print plates."""
import json
import unittest
import pymupdf as mu

import test_pdf as core
import test_document as doc
import test_incremental_copy as incremental
import test_validation as diag
import test_signature_changes as signatures
import test_plates as printing
import test_output_intents as outputs
import test_artwork_poster as artwork
from test_note_revision import note
from test_access_rights import encrypted
from test_prepress_guides import printer
from test_preseparated import separated
from test_incremental_copy import rect


def mark(symbol="RegistrationTarget", area=None, **kw):
    return dict(Rectangle=area or rect(0, 35, 20, 55), Name=symbol,
                Appearances=[dict(Symbol=symbol, **kw)])


def edit(*marks, **changes):
    return dict(Pages=[dict(Page=1, PrinterMarks=marks)], **changes)


def paper(modern=True, profile=False):
    page = doc.page(b"/TrimBox [20 15 100 75] /Resources << " + printing.SPOT + b" >>")
    objects = {3: page}
    if profile:
        objects.update({1: doc.catalog(b"/OutputIntents [" + outputs.direct(5) + b"]"), 5: outputs.material(.5)})
    return diag.base(b"/Spot cs 0.6 scn 25 25 10 10 re f", objects, modern)


def strip():
    return [mark(StrokeWidth=2, Style="Passer ✓"),
            mark("ColorBar", rect(20, 75, 100, 85), Style="Prozessfarben"),
            mark("GrayRamp", rect(20, 5, 100, 15), Steps=5),
            mark("Cut", rect(105, 15, 115, 75), StrokeWidth=2)]


class TestPrinterMarkCreation(unittest.TestCase):
    setUp = core.TestImport.setUp
    amend = incremental.TestIncrementalCopy.amend
    read = incremental.TestIncrementalCopy.read
    validate = diag.TestValidation.validate
    inspect = doc.TestDocument.inspect
    plate = printing.TestPlateRendering.plate
    poster = artwork.TestArtworkPoster.poster

    def test_independent_mark_annotations_and_separation_dictionaries(self):
        for modern in (False, True):
            raw = paper(modern, profile=True)
            data = self.amend(raw, edit(*strip(), CompressObjects=modern))
            self.validate(data)
            self.assertFalse(any(i["Code"] == "PrinterMarkTrim" for i in self.report["PortabilityAdvice"]))
            previous = self.read(raw).pages[0]
            current = self.read(data).pages[0]
            self.assertEqual(current.get_contents().get_data(), previous.get_contents().get_data())
            entries = current["/Annots"]
            self.assertEqual(len({entry.idnum for entry in entries}), 4)
            for raw_entry, spec in zip(entries, strip()):
                ann = raw_entry.get_object()
                self.assertEqual((ann["/P"].indirect_reference.idnum, ann["/Subtype"], ann["/F"]),
                                 (3, "/PrinterMark", 68))
                self.assertEqual(ann["/MN"], "/" + spec["Name"])
                self.assertNotIn("/AS", ann)
                program = ann["/AP"]["/N"]
                self.assertEqual(program["/Subtype"], "/Form")
                self.assertEqual(program.get("/MarkStyle"), spec["Appearances"][0].get("Style"))
                for name, space in program.get("/Colorants", {}).items():
                    actual = space.get_object()
                    self.assertEqual(actual[:3], ["/Separation", name, "/DeviceCMYK"])
                    self.assertEqual(space.idnum, program["/Resources"]["/ColorSpace"].raw_get(name).idnum)
            inspected = self.inspect(data)["PrinterMarks"]
            self.assertEqual([r["Name"] for r in inspected], [m["Name"] for m in strip()])
            self.assertEqual(set(inspected[1]["Forms"][0]["Colorants"]), set(printing.PROCESS))
            self.assertEqual(inspected[2]["Forms"][0]["Colorants"], ["Black"])

    def test_registration_targets_and_cuts_reach_process_and_spot_plates(self):
        saved = self.amend(paper(), edit(*strip()))
        for i, ink in enumerate((*printing.PROCESS, "RedInk")):
            plane = self.plate(saved, ink)
            self.assertEqual([plane.getpixel((x, 45)) for x in (10, 110)], [0, 0])
            self.assertEqual([plane.getpixel((x, 10)) for x in (30, 50, 70, 90)],
                             [0 if i == j else 255 for j in range(4)])
            values = [plane.getpixel((x, 80)) for x in (28, 44, 60, 76, 92)]
            self.assertEqual(values, [255, 191, 128, 64, 0] if ink == "Black" else [255] * 5)

    def test_unprofiled_cmyk_preview_reports_device_limitation(self):
        data = self.amend(paper(), edit(mark("ColorBar")))
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertEqual(proc.returncode, 3)
        issues = json.loads(proc.stdout)["Issues"]
        self.assertEqual({(i["Severity"], i["Message"]) for i in issues},
                         {("Limitation", "DeviceCMYK converted without output profile")})

    def test_explicit_appearance_selection_and_reselection(self):
        control = dict(Rectangle=rect(20, 75, 100, 85), State="Black",
                       Appearances=[dict(Symbol="GrayRamp", State="Black", Steps=2),
                                    dict(Symbol="Cut", State="All", StrokeWidth=2, Style="Alle Platten")])
        data = self.amend(paper(profile=True), edit(control))
        self.validate(data)
        ann = self.read(data).pages[0]["/Annots"][0].get_object()
        self.assertNotIn("/MN", ann)
        self.assertEqual(ann["/AS"], "/Black")
        self.assertEqual(set(ann["/AP"]["/N"]), {"/Black", "/All"})
        self.assertEqual(self.plate(data, "RedInk").getpixel((60, 10)), 255)
        saved = self.amend(data, dict(Pages=[dict(Page=1, PrinterMarkStates={"0": "All"})]))
        self.validate(saved)
        self.assertEqual(self.plate(saved, "RedInk").getpixel((60, 10)), 0)
        forms = self.inspect(saved)["PrinterMarks"][0]["Forms"]
        self.assertEqual([f["State"] for f in forms if f["Selected"]], ["All"])

    def test_measured_positions_match_independent_form_rendering(self):
        marks = [mark(), mark("GrayRamp", rect(100, 10, 120, 80), Steps=2)]
        data = self.amend(paper(), edit(*marks))
        with mu.open(stream=data, filetype="pdf") as out:
            page = out[0]
            self.assertFalse(out.is_repaired)
            before = page.get_pixmap(dpi=144, annots=False)
            after = page.get_pixmap(dpi=144, annots=True)
            self.assertEqual(before.pixel(220, 40), (255, 255, 255))
            self.assertLess(max(after.pixel(220, 40)), 90)
            self.assertEqual(after.pixel(220, 140), (255, 255, 255))
            self.assertLess(max(after.pixel(20, 90)), 220)

    def test_coexistence_with_additions_and_private_note_array_updates(self):
        for modern in (False, True):
            first = self.amend(paper(modern), edit(mark(), Notes=[note("one"), note("two")]))
            self.validate(first)
            old = self.read(first).pages[0]
            self.assertEqual([e.get_object()["/Subtype"] for e in old["/Annots"]],
                             ["/Text", "/Text", "/PrinterMark"])
            update = edit(mark("Cut", rect(105, 15, 115, 75)), CompressObjects=True,
                          NoteChanges=[dict(Page=1, Index=0, Delete=True)])
            saved = self.amend(first, update)
            self.validate(saved)
            new = self.read(saved).pages[0]
            self.assertEqual(new.raw_get("/Annots").idnum, old.raw_get("/Annots").idnum)
            notes = [e.get_object() for e in new["/Annots"]]
            self.assertEqual([e["/Subtype"] for e in notes], ["/Text", "/PrinterMark", "/PrinterMark"])
            self.assertEqual(notes[0]["/Contents"], "two")
            self.assertEqual(notes[1]["/MN"], "/RegistrationTarget")
            self.assertEqual(notes[2]["/MN"], "/Cut")

    def test_artwork_poster_and_printer_mark_survive_successive_saves(self):
        raw = artwork.art(entries=b"/F 4")
        marked = self.amend(raw, edit(mark()))
        first, _ = self.poster(marked)
        prior, _ = self.poster(raw)
        second = self.amend(prior, edit(mark()))
        for saved in (first, second):
            self.validate(saved)
            entries = [e.get_object() for e in self.read(saved).pages[0]["/Annots"]]
            self.assertEqual([a["/Subtype"] for a in entries], ["/3D", "/PrinterMark"])
            self.assertTrue(all("/N" in a["/AP"] for a in entries))

    def test_state_geometry_symbol_and_history_guards(self):
        raw = paper()
        choice = dict(Symbol="Cut", State="A")
        for wrong in [mark("Cut", StrokeWidth=0), mark("ColorBar", Steps=3), mark("GrayRamp", Steps=1),
                      mark("GrayRamp", StrokeWidth=0.1), mark("Missing"), mark(area=rect(1, 2, 1, 4)),
                      dict(Rectangle=rect(), Appearances=[]), dict(mark(), Name="bad\0name"),
                      dict(mark(), Appearances=[choice, choice], State="A"),
                      dict(mark(), Appearances=[choice], State="B"), dict(mark(), State="A")]:
            self.amend(raw, edit(wrong), fail=True)
        self.amend(printer(trap=True), edit(mark()), fail=True)
        self.assertEqual(self.amend(raw, edit()), raw)
        old = diag.base().replace(b"PDF-1.7", b"PDF-1.3")
        self.amend(old, edit(mark()), fail=True)
        raised = self.amend(old, edit(mark(), TargetVersion="1.4"))
        self.validate(raised)
        self.assertEqual(self.read(raised).root_object["/Version"], "/1.4")

    def test_preserve_single_ink_on_preseparated_pages(self):
        for modern in (False, True):
            source = separated(modern)
            data = self.amend(source, edit(mark()))
            self.validate(data)
            self.amend(source, edit(mark("ColorBar")), fail=True)
            self.amend(source, edit(mark("GrayRamp")), fail=True)
            black = separated(modern, edits=[(3, b"/Cyan", b"/Black")], profile=True)
            self.validate(self.amend(black, edit(mark("GrayRamp"))))

    def test_annotation_permission_and_protected_style(self):
        change = edit(mark(Style="Confidential"))
        access = mu.PDF_PERM_MODIFY | mu.PDF_PERM_ASSEMBLE
        raw = encrypted(mu.PDF_ENCRYPT_AES_128, access, paper(False))
        self.amend(raw, change, password="reader", fail=True)
        saved = self.amend(raw, change, password="owner")
        self.assertNotIn(b"Confidential", saved[len(raw):])
        ann = self.read(saved, "owner").pages[0]["/Annots"][0].get_object()
        self.assertEqual(ann["/AP"]["/N"]["/MarkStyle"], "Confidential")
        self.assertIn(b"/All CS", ann["/AP"]["/N"].get_data())


class TestSignedPrinterMarkCreation(signatures.OfflineTrust, unittest.TestCase):
    setUp = core.TestImport.setUp
    amend = incremental.TestIncrementalCopy.amend

    def test_protected_history_rejects_production_mark_creation(self):
        for policy in (dict(p=0), dict(p=3), dict(usage=b"/Form [/FillIn] /P true")):
            data = signatures.initial(self.author, modern=False, **policy)
            self.amend(data, edit(mark()), fail=True)
