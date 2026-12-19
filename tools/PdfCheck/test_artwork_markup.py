"""Checked 3D markup revisions for both editions, including PDF 2.0 projection pairs."""
import hashlib
import json
import os
import subprocess
import unittest
import zlib

import pymupdf as mu
from PIL import Image

import test_pdf as core
import test_incremental_copy as revision
from test_access_rights import encrypted
from test_artwork import DEFAULT, POINTS, art, measurements, model, run


def box(x=20, y=15, width=35, height=28):
    return dict(Left=x, Bottom=y, Right=x+width, Top=y+height)


def point(x, y, z):
    return dict(X=x, Y=y, Z=z)


def anchor(size=10):
    return dict(Position=point(0, 0, 3), TextPosition=point(1, 1, 3), Node="face",
                Title="Bolt", TextSize=size, Columns=12, Rows=3)


def comment(kind="Text", **extra):
    item = dict(Kind=kind, Author="Mira", Contents="Check the hinge", Rect=box(), Color=point(0, 0, 1))
    if kind == "Projection":
        item["Anchor"] = anchor()
    return dict(item, **extra)


def drawing(modern=True, inline=False, extra=None, other=b"", entries=b"", flags=4):
    # MuPDF expects nonempty payloads when wrapping the fixture in AES.
    resources = {4: core.stream(b"q Q"), 7: core.stream(b"q Q",
        b"/Type /XObject /Subtype /Form /BBox [0 0 100 80] /Resources << >>")}
    if inline:
        resources[6] = core.stream(zlib.compress(model()),
            b"/Type /3D /Subtype /U3D /Filter /FlateDecode /VA [<< /Type /3DView /XN (V0) " + DEFAULT + b" >>]")
    resources.update(extra or {})
    return art((DEFAULT, DEFAULT), entries=b"/F %d /3DA << /A /PO >> " % flags + entries,
               extra=resources, other=other, modern=modern)


class TestArtworkMarkup(unittest.TestCase):
    setUp = core.TestImport.setUp
    read = revision.TestIncrementalCopy.read

    def write(self, data, request, password="", fail=None):
        self.source.write_bytes(data)
        target = self.out / ("revision-%d.pdf" % len(list(self.out.glob("revision-*.pdf"))))
        env = os.environ.copy()
        if password:
            env["FREESLATE_PDF_PASSWORD"] = password
        process = subprocess.run([*core.CHECK, "artwork-markup", self.source, target, json.dumps(request)],
                                 capture_output=True, timeout=60, env=env)
        self.assertEqual(self.source.read_bytes(), data)
        self.assertEqual(process.returncode, 0, process.stderr)
        result = json.loads(process.stdout)
        if fail:
            self.assertEqual((result["status"], result["Length"]), (fail, 0), result)
            self.assertFalse(target.exists())
            return result
        self.assertEqual(result["status"], "written", result)
        self.assertEqual(result["Outcome"], "NoViolationsDetected")
        saved = target.read_bytes()
        self.assertTrue(saved.startswith(data))
        self.assertGreater(len(saved), len(data))
        self.assertEqual(result["Length"], len(saved))
        return saved, result

    def entry(self, data, password=""):
        entries = self.read(data, password).pages[0]["/Annots"]
        self.assertEqual(len(entries), 2)
        return entries[1].get_object()

    def test_artwork_markup_create_modify_delete_exact_view(self):
        for modern in (False, True):
            raw = drawing(modern)
            added, first = self.write(raw, comment(Current=True, Contents="Check ä and Δ"))
            self.assertEqual((first["RevisionCount"], first["unchanged"]), (2, 0))
            item, = first["notes"]
            self.assertEqual((item["kind"], item["Contents"], item["AnnotationIndex"]), ("Text", "Check ä and Δ", 1))
            old = self.entry(added)
            self.assertEqual((old["/T"], old["/Contents"]), ("Mira", "Check ä and Δ"))
            self.assertEqual(old["/ExData"]["/Subtype"], "/Markup3D")
            self.assertEqual(old["/ExData"].raw_get("/3DA").idnum, 5)
            self.assertEqual(old["/ExData"].raw_get("/3DV").idnum, 8)
            old_ap = old["/AP"].raw_get("/N")
            revised, second = self.write(added, dict(Index=1, Contents="Revised", Author="Kai",
                                                    Color=point(0, 1, 0), Rect=box(25, 30)))
            self.assertEqual((second["RevisionCount"], second["unchanged"]), (3, 1))
            updated = self.entry(revised)
            self.assertEqual((updated["/T"], updated["/Contents"]), ("Kai", "Revised"))
            self.assertEqual(updated["/NM"], old["/NM"])
            self.assertEqual(updated["/CreationDate"], old["/CreationDate"])
            new_ap = updated["/AP"].raw_get("/N")
            self.assertNotEqual(old_ap.idnum, new_ap.idnum)
            self.assertNotEqual(old_ap.get_object().get_data(), new_ap.get_object().get_data())
            states = run(self.source, revised, "activate", "view:1", "view:0", "nav:.1:0:0:0:0:1")["log"]
            self.assertEqual([len(s["Comments"]) for s in states], [0, 1, 0, 1, 0])
            deleted, third = self.write(revised, dict(Index=1, Delete=True))
            self.assertEqual((third["RevisionCount"], third["unchanged"], third["notes"]), (4, 1, []))
            self.assertEqual(len(self.read(deleted).pages[0]["/Annots"]), 1)

    def test_artwork_markup_shapes_paint_only_for_their_view(self):
        for modern in (False, True):
            for kind, operator in (("Square", b" re "), ("Circle", b" c "), ("Line", b" l ")):
                saved, _ = self.write(drawing(modern), comment(kind, Stroke=3, Compress=True))
                item = self.entry(saved)
                self.assertEqual(item["/Subtype"], "/" + kind)
                self.assertEqual(item["/BS"]["/W"], 3)
                self.assertEqual(list(item["/C"]), [0, 0, 1])
                ap = item["/AP"]["/N"]
                self.assertEqual(list(ap["/BBox"]), [0, 0, 35, 28])
                self.assertIn(operator, ap.get_data())
                if kind == "Line":
                    self.assertEqual(list(item["/L"]), [21.5, 16.5, 53.5, 41.5])
                first, other, paper = [self.out / f"{modern}-{kind}-{i}.png" for i in range(3)]
                run(self.source, saved, "activate", f"page:{first}", "view:1", f"page:{other}", f"print:{paper}")
                for picture, visible in [(first, True), (other, False), (paper, True)]:
                    with Image.open(picture) as image:
                        count = sum(1 for r, g, b in image.convert("RGB").getdata()
                                    if b > 220 and r < 30 and g < 30)
                    self.assertEqual(count > 20, visible, picture)

    def test_artwork_markup_projection_reciprocal_pair_and_label(self):
        added, first = self.write(drawing(), comment("Projection", Current=True, Compress=True))
        item, = first["notes"]
        annotation = self.entry(added)
        self.assertEqual(annotation["/Subtype"], "/Projection")
        self.assertEqual(annotation["/ExData"]["/Subtype"], "/3DM")
        link = annotation["/ExData"].raw_get("/M3DREF")
        self.assertEqual(link.idnum, item["MeasurementObject"])
        measurement = link.get_object()
        self.assertEqual(measurement["/Subtype"], "/3DC")
        self.assertEqual(measurement.raw_get("/S").idnum, item["ObjectNumber"])
        self.assertEqual(measurement["/UT"], annotation["/Contents"])
        self.assertEqual((measurement["/N1"], measurement["/TRL"], measurement["/TS"]), ("face", "Bolt", 10))
        self.assertEqual(list(measurement["/TB"]), [12, 3])
        self.assertEqual(list(measurement["/A1"]), [0, 0, 3])
        self.assertEqual(list(measurement["/TP"]), [1, 1, 3])
        revised, second = self.write(added, dict(Index=1, Contents="New note", Anchor=anchor(15)))
        replacement = self.entry(revised)
        self.assertEqual(second["notes"][0]["MeasurementObject"], item["MeasurementObject"])
        self.assertEqual(replacement["/ExData"]["/M3DREF"]["/UT"], "New note")
        self.assertEqual(replacement["/ExData"]["/M3DREF"]["/TS"], 15)
        self.assertNotEqual(replacement["/AP"].raw_get("/N").idnum, annotation["/AP"].raw_get("/N").idnum)
        states = run(self.source, revised, "activate", "view:1", "view:0", "visible:face:0")["log"]
        self.assertEqual([len(s["measurements"]) for s in states], [0, 1, 0, 1, 0])
        removed, final = self.write(revised, dict(Index=1, Delete=True))
        self.assertEqual(final["notes"], [])
        pages = self.read(removed).pages
        self.assertEqual(len(pages[0]["/Annots"]), 1)
        self.assertNotIn("/MA", pages[0]["/Annots"][0].get_object()["/3DD"]["/VA"][0].get_object())

    def test_artwork_markup_zero_area_projection_has_no_appearance(self):
        raw, _ = self.write(drawing(), comment("Projection", Rect=box(width=0)))
        self.assertNotIn("/AP", self.entry(raw))
        revised, _ = self.write(raw, dict(Index=1, Rect=box()))
        self.assertIn("/N", self.entry(revised)["/AP"])
        changed, _ = self.write(revised, dict(Index=1, Rect=box(height=0)))
        self.assertNotIn("/AP", self.entry(changed))
        self.assertEqual(len(run(self.source, changed, "activate")["log"][-1]["measurements"]), 1)

    def test_artwork_markup_inline_view_promotion_and_unchanged_model(self):
        for kind in ("Text", "Projection"):
            saved, result = self.write(drawing(inline=True), comment(kind))
            page = self.read(saved).pages[0]
            stream = page["/Annots"][0].get_object()["/3DD"]
            self.assertEqual(stream.get_data(), model())
            self.assertEqual(stream["/Filter"], "/FlateDecode")
            self.assertEqual(stream["/VA"][0].idnum, result["view"])
            state = run(self.source, saved, "activate")["log"][-1]
            self.assertEqual(len(state["measurements" if kind == "Projection" else "Comments"]), 1)

    def test_artwork_markup_stale_identity_and_cancelled_output(self):
        raw = drawing()
        self.write(raw, comment(Foreign=True), fail="ArgumentException")
        self.write(raw, comment(Current=True, Move=True), fail="InvalidOperationException")
        self.write(raw, comment(Current=True, Retarget=1), fail="InvalidOperationException")
        self.write(raw, comment(Cancel=True), fail="OperationCanceledException")
        changed, _ = self.write(raw, comment())
        self.write(changed, dict(Index=1, Retarget=1, Delete=True), fail="InvalidOperationException")
        self.write(changed, dict(Index=1, Kind="Square"), fail="InvalidOperationException")
        self.write(changed, dict(Index=1, Contents="new", Foreign=True), fail="ArgumentException")

    def test_artwork_markup_limits_and_edition_boundaries(self):
        raw = drawing()
        self.write(drawing(False), comment("Projection"), fail="NotSupportedException")
        for request in [comment(Rect=box(width=0)), comment("Square", Stroke=100),
                        comment(Color=point(0, -1, 0)), comment("Projection", Anchor=anchor(0)),
                        comment("Projection", Anchor=dict(anchor(), Columns=None))]:
            self.write(raw, request, fail="ArgumentOutOfRangeException")
        for request in [comment("Projection", Anchor=None), comment(Author=""), comment(Contents=""),
                        comment("Square", Anchor=anchor()), comment(Delete=True)]:
            self.write(raw, request, fail="ArgumentException")

    def test_artwork_markup_shared_view_is_not_modified_through_another_owner(self):
        other = (b"<< /Type /Annot /Subtype /3D /NM (other) /Rect [20 10 100 80] "
                 b"/AP << /N 7 0 R >> /3DD 11 0 R >>")
        raw = drawing(entries=b"/3DD 11 0 R", other=b"10 0 R", extra={
            10: other, 11: b"<< /Type /3DRef /3DD 6 0 R >>"})
        self.write(raw, comment("Projection"), fail="InvalidOperationException")
        marked, _ = self.write(raw, comment())
        left = run(self.source, marked, "activate", index=0)["log"][-1]
        right = run(self.source, marked, "activate", index=1)["log"][-1]
        self.assertEqual((len(left["Comments"]), len(right["Comments"])), (1, 0))

    def test_artwork_markup_permission_and_locked_annotation_checks(self):
        access = mu.PDF_PERM_COPY | mu.PDF_PERM_ACCESSIBILITY
        secured = encrypted(mu.PDF_ENCRYPT_AES_256, access | mu.PDF_PERM_PRINT, drawing())
        self.write(secured, comment(), "reader", "UnauthorizedAccessException")
        self.write(secured, comment("Projection"), "reader", "UnauthorizedAccessException")
        added, _ = self.write(secured, comment(Contents="protected secret"), "owner")
        self.assertNotIn(b"protected secret", added[len(secured):])
        self.assertEqual(self.entry(added, "owner")["/Contents"], "protected secret")
        limited = encrypted(mu.PDF_ENCRYPT_AES_256, access | mu.PDF_PERM_ANNOTATE, drawing())
        allowed, _ = self.write(limited, comment(), "reader")
        self.assertEqual(self.entry(allowed, "reader")["/Contents"], "Check the hinge")
        self.write(limited, comment("Projection"), "reader", "UnauthorizedAccessException")
        locked = (b"<< /Type /Annot /Subtype /Text /T (Mira) /Contents (Locked) /Rect [2 3 26 30] "
                  b"/F 128 /AP << /N 7 0 R >> /ExData << /Type /ExData /Subtype /Markup3D "
                  b"/3DA 5 0 R /3DV 8 0 R >> >>")
        raw = drawing(other=b"10 0 R", extra={10: locked})
        self.write(raw, dict(Index=1, Contents="new"), fail="UnauthorizedAccessException")
        self.write(raw, dict(Index=1, Delete=True), fail="UnauthorizedAccessException")


    def test_artwork_markup_model_checksum_survives_stale_updates(self):
        for modern in (False, True):
            raw = drawing(modern)
            saved, _ = self.write(raw, comment())
            checksum = hashlib.md5(model(), usedforsecurity=False).digest()
            self.assertEqual(self.entry(saved)["/ExData"]["/MD5"].original_bytes, checksum)
            state = run(self.source, saved, "activate")["log"][-1]
            self.assertEqual(state["ChangedComments"], [])
            replacement = model([(b"face", POINTS, [(0, 1, 2)], (0, 0, 1))])
            self.assertEqual(len(replacement), len(model()))
            stale = saved.replace(model(), replacement)
            self.assertNotEqual(stale, saved)
            updated, _ = self.write(stale, dict(Index=1, Contents="For the previous version"))
            self.assertEqual(self.entry(updated)["/ExData"]["/MD5"].original_bytes, checksum)
            state = run(self.source, updated, "activate")["log"][-1]
            self.assertEqual(state["ChangedComments"], [0])

    def test_artwork_markup_owner_or_stream_default_view(self):
        special = b"<< /Type /3DView /XN (Detail) " + DEFAULT + b" >>"
        for owner in (False, True):
            if owner:
                data = drawing(entries=b"/3DV " + special)
            else:
                data = drawing(extra={6:core.stream(model(), b"/Type /3D /Subtype /U3D /VA [8 0 R 9 0 R] /DV " + special)})
            saved, output = self.write(data, comment(View=2, Current=True, Compress=True))
            page = self.read(saved).pages[0]
            annotation = page["/Annots"][0].get_object()
            view = annotation.raw_get("/3DV") if owner else annotation["/3DD"].raw_get("/DV")
            self.assertEqual(view.idnum, output["view"])
            self.assertEqual(view.get_object()["/XN"], "Detail")
            self.assertEqual(view.idnum, self.entry(saved)["/ExData"].raw_get("/3DV").idnum)
            log = run(self.source, saved, "activate", "view:0")["log"]
            self.assertEqual([len(s["Comments"]) for s in log], [0, 1, 0])

    def test_artwork_markup_projection_deletion_preserves_other_measurements(self):
        data = drawing(entries=b"/3DD 10 0 R", extra={
            8: b"<< /Type /3DView /XN (V0) " + DEFAULT + b" /MA [11 0 R] >>",
            10: b"<< /Type /3DRef /3DD 6 0 R >>", 11: measurements()[12]})
        saved, _ = self.write(data, comment("Projection"))
        self.assertEqual(run(self.source, saved, "activate")["log"][-1]["measurements"], ["note", "Check the hinge"])
        removed, _ = self.write(saved, dict(Index=1, Delete=True))
        annotation = self.read(removed).pages[0]["/Annots"][0].get_object()
        self.assertEqual(annotation.raw_get("/3DD").idnum, 10)
        model_stream = annotation["/3DD"]["/3DD"]
        self.assertEqual([x.idnum for x in model_stream["/VA"][0].get_object()["/MA"]], [11])
        self.assertEqual(run(self.source, removed, "activate")["log"][-1]["measurements"], ["note"])

    def test_artwork_markup_existing_line_keeps_orientation(self):
        line = (b"<< /Type /Annot /Subtype /Line /T (Mira) /Contents (Before) /Rect [20 10 60 40] "
                b"/L [55 12 23 30] /BS << /W 2 >> /AP << /N 7 0 R >> "
                b"/ExData << /Type /ExData /Subtype /Markup3D /3DA 5 0 R /3DV 8 0 R >> >>")
        for modern in (False, True):
            raw = drawing(modern, extra={10: line}, other=b"10 0 R")
            edited, _ = self.write(raw, dict(Index=1, Contents="Updated line"))
            annotation = self.entry(edited)
            self.assertEqual(list(annotation["/L"]), [55, 12, 23, 30])
            self.assertIn(b"35 2 m 3 20 l", annotation["/AP"]["/N"].get_data())
            self.write(raw, dict(Index=1, Rect=box(0, 0, 5, 5)), fail="ArgumentOutOfRangeException")
            dashed = drawing(modern, extra={10: line.replace(b"/W 2", b"/W 2 /S /D /D [2 3]")}, other=b"10 0 R")
            self.write(dashed, dict(Index=1, Contents="Special"), fail="NotSupportedException")

    def test_artwork_markup_locked_model_blocks_view_edits(self):
        for flags in (64, 128, 512):
            data = drawing(flags=flags)
            self.write(data, comment("Projection"), fail="UnauthorizedAccessException")
            self.write(drawing(flags=flags, inline=True), comment(), fail="UnauthorizedAccessException")
        # A separate comment on an existing indirect view leaves the owner unchanged.
        annotated, _ = self.write(drawing(flags=128), comment())
        self.assertEqual(self.read(annotated).pages[0]["/Annots"][0].get_object()["/F"], 128)

    def test_artwork_markup_attached_reply_blocks_deletion(self):
        original = (b"<< /Type /Annot /Subtype /Text /T (Mira) /Contents (Initial) /Rect [2 3 26 30] "
                    b"/AP << /N 7 0 R >> /ExData << /Type /ExData /Subtype /Markup3D "
                    b"/3DA (art) /3DV 8 0 R >> >>")
        reply = (b"<< /Type /Annot /Subtype /Text /T (Alex) /Contents (Reply) /IRT 10 0 R "
                 b"/Rect [40 40 60 60] /AP << /N 7 0 R >> >>")
        raw = drawing(other=b"10 0 R 11 0 R", extra={10: original, 11: reply})
        self.write(raw, dict(Index=1, Delete=True), fail="InvalidOperationException")
