"""PDF layer controls, annotation display and blend modes."""
import json
import subprocess
import unittest
from PIL import Image
import test_document as doc
import test_pdf as core
from test_type_extra import type3


def layered(preserve=True, chain=b"/JavaScript /JS (not run)"):
    return core.pdf(b"/OC /A BDC 1 0 0 rg 0 0 120 90 re f EMC /OC /B BDC 0 0 1 rg 0 0 120 90 re f EMC", {
        1: doc.catalog(b"""/OCProperties << /OCGs [5 0 R 6 0 R 7 0 R]
            /D << /Order [[(Versions) 6 0 R [5 0 R]] 7 0 R] /OFF [6 0 R] /RBGroups [[5 0 R 6 0 R]]
            /Locked [5 0 R] /ListMode /VisiblePages >>
            /Configs [<< /Name (None) /Order [] >> << /Name (Inherited) >>] >>"""),
        3: doc.page(b"/Resources << /Properties << /A 5 0 R /B 6 0 R >> >> /Annots [8 0 R]"),
        5: b"<< /Type /OCG /Name (Red) >>",
        6: b"<< /Type /OCG /Name (Blue) >>",
        7: b"<< /Type /OCG /Name (Other) >>",
        8: b"<< /Subtype /Link /Rect [10 10 100 80] /Border [0 0 0] /A << /S /SetOCGState /State [/ON 6 0 R] "
           b"/PreserveRB %s /Next << /S %s >> >> >>" % (b"true" if preserve else b"false", chain)
    })


class TestLayerInteraction(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect

    def custom(self, data, *parameters):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK, "render", self.source, self.out, "72", "1", *parameters],
                              capture_output=True, timeout=30)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        with Image.open(self.out / "page-1.png") as im:
            self.rgb = im.convert("RGB")
        return json.loads((self.out / "page-1.json").read_bytes())

    def test_layer_order_and_visible_pages(self):
        data = layered()
        info = self.inspect(data)
        self.assertEqual([(i["Label"], i["LayerIndex"], i["Depth"]) for i in info["LayerPanel"]],
                         [("Versions", None, 0), ("Blue", 1, 1), ("Red", 0, 2)])
        self.assertEqual(self.inspect(data, "--config", "1")["LayerPanel"], [])
        inherited = self.inspect(data, "--config", "2")
        self.assertEqual(inherited["ActiveLayerConfiguration"], 2)
        self.assertEqual(inherited["LayerPanel"][-1]["Label"], "Other")

    def test_explicit_layer_action_and_radio_switch(self):
        data = layered()
        self.assertEqual(self.render(data), (255, 0, 0))
        self.assertIn('#pdf-ocg-1-0', self.html)
        self.assertNotIn('not run', self.html)
        self.custom(data, "--activate-layer", "1", "0")
        self.assertEqual(self.rgb.getpixel((60, 45)), (0, 0, 255))
        for preserve in (False, True):
            info = self.inspect(layered(preserve), "--activate-layer", "1", "0")
            self.assertEqual([x["Visible"] for x in info["Layers"]], [not preserve, True, True])

    def test_locked_user_controls_and_ordered_chain(self):
        data = layered(chain=b"/SetOCGState /State [/Toggle 6 0 R /ON 5 0 R]")
        info = self.inspect(data, "--activate-layer", "1", "0")
        self.assertEqual([x["Visible"] for x in info["Layers"]], [True, False, True])

    def test_annotation_zoom_and_appearance_blend(self):
        data = core.pdf(b"1 1 0 rg 0 0 120 90 re f", {
            3: doc.page(b"/Resources << >> /Annots [5 0 R]"),
            5: b"<< /Subtype /Square /Rect [10 10 90 80] /F 12 /BM /Multiply /AP << /N 6 0 R >> >>",
            6: core.stream(b"0 1 1 rg 0 0 80 70 re f", b"/Type /XObject /Subtype /Form /BBox [0 0 80 70] /Resources << >>")})
        self.custom(data, "--zoom", "2")
        self.assertEqual(self.rgb.getpixel((20, 20)), (0, 255, 0))
        self.assertEqual(self.rgb.getpixel((60, 30)), (255, 255, 0))
        self.custom(data, "--zoom", "2", "--usage", "Print")
        self.assertEqual(self.rgb.getpixel((60, 30)), (0, 255, 0))

    def test_blend_array_first_supported_mode(self):
        data = core.pdf(b"1 1 0 rg 0 0 120 90 re f /M gs 0 1 1 rg 0 0 120 90 re f", {
            3: doc.page(b"/Resources << /ExtGState << /M << /BM [/Unknown /Multiply /Normal] >> >> >>")})
        self.assertEqual(self.render(data), (0, 255, 0))

    def test_colored_tiling_pattern_inside_stencil_glyph(self):
        data = type3(b"/Pattern cs /Cell scn BT /F 100 Tf 20 10 Td (B) Tj ET", extra={
            3: doc.page(b"/Resources << /Font << /F 5 0 R >> /Pattern << /Cell 8 0 R >> >>"),
            8: core.stream(b"0 1 0 rg 0 0 10 10 re f", b"/Type /Pattern /PatternType 1 /PaintType 1 "
                           b"/TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>")})
        self.assertEqual(self.render(data), (0, 255, 0))
        proc = core.probe("validate", self.source, timeout=30)
        self.assertEqual(proc.returncode, 0, proc.stdout)

    def test_inherited_pattern_position_across_glyphs(self):
        tile = core.stream(b"0 1 0 rg 0 0 10 20 re f 1 0 0 rg 10 0 10 20 re f",
                           b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 "
                           b"/BBox [0 0 20 20] /XStep 20 /YStep 20 /Resources << >>")
        data = type3(b"/Pattern cs /Cell scn BT /F 50 Tf 18 24 Td (BB) Tj ET", extra={
            3: doc.page(b"/Resources << /Font << /F 5 0 R >> /Pattern << /Cell 8 0 R >> >>"), 8: tile})
        self.render(data)
        self.assertEqual([self.rgb.getpixel((x, 45)) for x in [25, 35, 45, 65, 75, 85]],
                         [(0, 255, 0), (255, 0, 0), (0, 255, 0)] * 2)
        self.assertNotIn('<rect width="100%" height="100%" fill="url(', self.html)
        self.assertIn('fill="url(#', self.html)
