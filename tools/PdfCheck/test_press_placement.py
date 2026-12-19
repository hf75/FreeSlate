"""Independent sheet checks for the production examples in 14.11.2.1."""
import json
import os
import subprocess
import unittest

import pymupdf as mu

import test_pdf as core
import test_document as doc
import test_print_sheets as sheets
from test_access_rights import encrypted
from test_appearance_iso import modern, paint, WHITE, GREEN, RED
from test_presentation_frames import rectangle

TRIM = b"/TrimBox [30 40 110 90] "
BLEED = b"/BleedBox [16 27 122 107] "
ART = b"/ArtBox [35 45 95 85] "
BOXES = TRIM + BLEED + ART


def proof(v20=False, *, angle=0, unit=1, boxes=BOXES, mark=False, settings=b""):
    pages = core.PAGES.replace(b"[0 0 120 90]", b"[10 20 130 110] /CropBox [24 30 118 100]")
    page = b"/Resources << >> /Rotate %d /UserUnit %d " % (angle, unit) + boxes
    if mark:
        page += b"/Annots [5 0 R]"
    data = {1: doc.catalog(b"/ViewerPreferences << " + settings + b" >>"), 2: pages, 3: doc.page(page)}
    if mark:
        data.update({
            5: b"<< /Type /Annot /Subtype /PrinterMark /Rect [15 30 25 38] /F 68 /AS /Print "
               b"/AP << /N << /Print 6 0 R /Other 7 0 R >> /R 7 0 R /D 7 0 R >> >>",
            6: paint(b"0 1 0"), 7: paint(b"0 0 1")
        })
    pdf = core.pdf(b"1 0 0 rg -100 -100 500 500 re f", data)
    return modern(pdf) if v20 else pdf


def layout(press=None, scale=1):
    cell = sheets.piece(w=150, h=140, OffsetX=30, OffsetY=34, Scale=scale)
    if press is not None:
        cell["Press"] = press
    return sheets.sheet(150, 140, cell)


class TestPressPlacement(unittest.TestCase):
    setUp = core.TestImport.setUp
    impose = sheets.TestPrintSheets.impose

    def test_press_anchors_trim_and_images_bleed_independently(self):
        for v20 in (False, True):
            data = proof(v20, settings=b"/PrintArea /MediaBox /PrintClip /ArtBox")
            usual, press, usual_again = self.impose(data, [layout(), layout({}), layout()])
            self.assertEqual(rectangle(usual), (55, 59, 115, 99))
            self.assertEqual(rectangle(press), (16, 17, 122, 97))
            self.assertEqual(usual.tobytes(), usual_again.tobytes())

    def test_rotated_anchor_and_physical_user_units(self):
        expected = [(16, 17, 122, 97), (17, 20, 97, 126), (18, 21, 124, 101), (13, 22, 93, 128)]
        for angle, box in zip((0, 90, 180, 270), expected):
            im, = self.impose(proof(True, angle=angle, unit=2), [layout({}, .5)])
            self.assertEqual(rectangle(im), box)
        cell = sheets.piece(w=260, h=190, OffsetX=55, OffsetY=42, Press={})
        im, = self.impose(proof(unit=2), [sheets.sheet(260, 190, cell)])
        self.assertEqual(rectangle(im), (27, 8, 239, 168))

    def test_advertisement_clips_opposite_edges_against_different_boxes(self):
        ad = dict(Anchor="ArtBox", ClipLeft="ArtBox", ClipBottom="ArtBox")
        for angle, box in [(0, (30, 12, 117, 74)), (90, (30, 34, 92, 121))]:
            data = proof(angle=angle)
            im, = self.impose(data, [layout(ad)])
            self.assertEqual(rectangle(im), box)
        reverse = dict(Anchor="ArtBox", ClipRight="ArtBox", ClipTop="ArtBox")
        im, = self.impose(proof(), [layout(reverse)])
        self.assertEqual(rectangle(im), (11, 34, 90, 92))

    def test_inherited_defaults_empty_intersection_and_media_edges(self):
        for boxes, expected in [(b"", (30, 34, 124, 104)),
                                (TRIM, (24, 24, 118, 94)),
                                (TRIM + b"/BleedBox [150 150 -40 -30] ", (10, 14, 130, 104)),
                                (TRIM + b"/BleedBox [150 150 180 190] ", None)]:
            im, = self.impose(proof(True, boxes=boxes), [layout({})])
            self.assertEqual(rectangle(im), expected)

    def test_sheet_cells_and_printer_mark_obey_bleed(self):
        im, = self.impose(proof(True, mark=True), [layout({})])
        self.assertEqual(im.getpixel((15, 90)), WHITE)
        self.assertEqual(im.getpixel((17, 90)), GREEN)
        self.assertEqual(im.getpixel((26, 90)), RED)
        cells = [sheets.piece(5, 10, 80, 50, Press={}), sheets.piece(95, 10, 80, 50, Press={}, Scale=.5)]
        im, = self.impose(proof(), [sheets.sheet(180, 75, *cells)])
        for p in [(5, 10), (84, 59), (95, 10), (140, 39)]:
            self.assertEqual(im.getpixel(p), RED)
        for p in [(4, 10), (85, 10), (94, 10), (95, 9), (142, 39), (120, 45)]:
            self.assertEqual(im.getpixel(p), WHITE)

    def test_crossed_edges_bad_box_and_enforced_scale(self):
        separate = proof(boxes=TRIM + b"/ArtBox [15 22 40 90] /BleedBox [50 30 120 80] ")
        for option in [dict(ClipRight="ArtBox"), dict(Clip="Unknown"), dict(Anchor=2)]:
            self.impose(separate, [layout(option)], True)
        locked = proof(True, settings=b"/PrintScaling /None /Enforce [/PrintScaling]")
        self.impose(locked, [layout({}, .5)], True)
        self.impose(locked, [layout({})])

    def test_disabled_and_restricted_press_printing(self):
        for permission in (0, mu.PDF_PERM_PRINT):
            data = encrypted(mu.PDF_ENCRYPT_AES_128, permission, proof())
            self.source.write_bytes(data)
            target = self.out / f"press-{permission}.pdf"
            proc = subprocess.run([*core.CHECK, "print-copy", self.source, target, "--sheets"],
                                  input=json.dumps([layout({})]).encode(), capture_output=True, timeout=60,
                                  env=dict(os.environ, FREESLATE_PDF_PASSWORD="reader"))
            self.assertEqual(proc.returncode, 0 if permission else 3, proc.stderr)
            self.assertEqual(self.source.read_bytes(), data)
            if not permission:
                self.assertFalse(target.exists())
                continue
            with mu.open(target) as copy:
                self.assertFalse(copy.is_repaired)
                page = copy[0]
                image, = page.get_images()
                self.assertEqual(image[2:4], (300, 280))
                pix = page.get_pixmap()
                self.assertEqual(pix.pixel(20, 25), RED)
                self.assertEqual(pix.pixel(10, 18), WHITE)
