"""Legacy annotation coordinates and the PDF 2.0 Path override (EC3 #444)."""
import unittest
import test_pdf as core
import test_annotation_validation as annotations
from test_annotation_validation import annot, document
from test_annotations import annotations as display
from test_appearance_iso import modern, BLUE, WHITE
from test_annotation_details import AP, RES


def shape(kind, entries):
    return display(b"/Subtype /"+kind+b" /Rect [0 0 120 90] /C [0 0 1] /BS << /W 4 >> "+entries)


class TestShapeMarkup(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    audit = annotations.TestAnnotationValidation.audit

    def test_vertices_close_only_the_polygon_and_fill_its_interior(self):
        for kind in (b"Polygon",b"PolyLine"):
            data = shape(kind,b"/Vertices [10 10 110 10 110 80] /IC [1 0 0]")
            self.render(data)
            self.assertEqual(self.rgb.getpixel((60,80)),BLUE)
            self.assertEqual(self.rgb.getpixel((60,45)),BLUE if kind==b"Polygon" else WHITE)
            self.assertEqual(self.rgb.getpixel((90,60)),(255,0,0) if kind==b"Polygon" else WHITE)
            self.audit(document(annot(kind,b"/F 2 /Vertices [0 0 2 4 5 7]")))
            self.audit(document(annot(kind,b"/F 2 /Vertices [0 0 2 4 (5) 7]")),"vertices")

    def test_ink_multiple_paths_and_single_point(self):
        self.render(shape(b"Ink",b"/InkList [[10 10 110 10] [10 80 110 80] [30 45]]"))
        for pt in ((60,10),(60,80),(30,45)):
            self.assertEqual(self.rgb.getpixel(pt),BLUE,pt)
        self.assertEqual(self.rgb.getpixel((60,45)),WHITE)
        self.audit(document(annot(b"Ink",b"/F 2 /InkList [[10 20] [0 1 4 3]]")))
        for invalid in (b"[]",b"[[]]",b"[[1 2 3]]",b"[0 1]",b"[[(x) 2]]"):
            self.audit(document(annot(b"Ink",b"/F 2 /InkList "+invalid)),"ink")

    def test_edition_selects_geometry_for_paint_and_validation(self):
        for kind in (b"PolyLine",b"Polygon",b"Ink"):
            legacy = b"/InkList [[10 10 110 10]]" if kind==b"Ink" else b"/Vertices [10 10 110 10 90 18]"
            path = b" /Path [[10 65][110 65][90 78]]"
            original = shape(kind,legacy+path)
            for newer in (False,True):
                self.render(modern(original) if newer else original)
                self.assertEqual(self.rgb.getpixel((60,80)),WHITE if newer else BLUE)
                self.assertEqual(self.rgb.getpixel((60,25)),BLUE if newer else WHITE)
            broken = (b"/InkList [[0 1 2]]" if kind==b"Ink" else b"/Vertices [0 1 2]") + path
            self.audit(document(annot(kind,broken)), "ink" if kind==b"Ink" else "vertices")
            self.audit(document(annot(kind,AP+broken),modern=True,more=RES))

    def test_degenerate_first_and_last_polyline_segments_keep_endings(self):
        style = b"/LE [/ClosedArrow /ClosedArrow] /IC [0 1 0] /Vertices "
        self.render(shape(b"PolyLine",style+b"[20 45 100 45]"))
        expected = self.rgb.tobytes()
        self.assertIn((0,255,0),self.rgb.getdata())
        self.render(shape(b"PolyLine",style+b"[20 45 20 45 100 45 100 45]"))
        self.assertEqual(self.rgb.tobytes()==expected,True)
        found = self.audit(document(annot(b"PolyLine",b"/Vertices [0 1 2 3] /LE [/None]")),"endings")
        self.assertEqual(found["endings"]["Clause"],"12.5.6.9")
