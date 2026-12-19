"""Reflow decoration layers, including independently rasterized SVG output."""
import unittest
import xml.etree.ElementTree as ET

import pymupdf as mu

import test_pdf as core
from test_structure_layout import attrs, box, layout, run, structure


def draw(case, style, nodes=None, runs=(), modern=True, **state):
    data = structure({6: (5, b"Document", b""), 7: (6, b"P", attrs(style)), **(nodes or {})}, modern=modern)
    result = layout(case, data, Parent=7, Runs=runs, Paint=state, Area=box(0, 0, 60, 40))
    return result["Drawing"]["Layers"], result["Svg"]


class TestStructurePainting(unittest.TestCase):
    setUp = core.TestImport.setUp

    def test_paint_border_layers_and_background(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                layers, svg = draw(self, b"/BackgroundColor [0 0 1] /BorderThickness 6 "
                                   b"/BorderColor [[1 0 0] [0 1 0] null [0 0 0]] "
                                   b"/BorderStyle [/Double /Solid /Solid /Hidden]", modern=modern)
                self.assertEqual([(i["Kind"], i["Edge"]) for i in layers],
                                 [("Background", None), ("Border", "Top"), ("Border", "Top"), ("Border", "Bottom")])
                self.assertEqual([i["Bounds"] for i in layers],
                                 [box(0, 0, 60, 40), box(0, 0, 60, 2), box(0, 4, 60, 2), box(0, 34, 60, 6)])
                with mu.open(stream=svg.encode(), filetype="svg") as document:
                    raster = document[0].get_pixmap()
                    self.assertEqual([raster.pixel(30, y) for y in [1, 3, 5, 7, 37]], [
                        (255, 0, 0), (0, 0, 255), (255, 0, 0), (0, 0, 255), (0, 255, 0)])
                    self.assertEqual(raster.pixel(1, 20), (0, 0, 255))
                    self.assertEqual(raster.pixel(58, 20), (0, 0, 255))

    def test_relief_uses_backdrop_and_initial_fill(self):
        style = b"/BorderThickness 4 /BorderStyle [/Groove /Ridge /Inset /Outset]"
        dark, _ = draw(self, style, Fill=[1, 0, 0], Backdrop=[0, 0, 0])
        light, _ = draw(self, style, Fill=[1, 0, 0], Backdrop=[1, 1, 1])
        self.assertEqual([p["Color"] for p in dark], [[.5, 0, 0], [.8, .3, .3]] * 2 + [[.5, 0, 0]] * 2)
        for a, b in zip(dark, light):
            for x, y in zip(a["Color"], b["Color"]):
                self.assertAlmostEqual(y - x, .2)

    def test_broken_lines_and_vertical_edges(self):
        layers, svg = draw(self, b"/WritingMode /TbRl /BorderThickness 2 /Padding 1 "
                           b"/BorderStyle [/Dotted /Dashed /None /Solid]", Fill=[0, 1, 0])
        self.assertEqual([(z["Style"], z["Edge"]) for z in layers],
                         [("Dotted", "Right"), ("Dashed", "Left"), ("Solid", "Bottom")])
        self.assertEqual(layers[0]["Bounds"], box(59, -1, 2, 42))
        paths = ET.fromstring(svg).findall("{http://www.w3.org/2000/svg}path")
        self.assertEqual([p.attrib["stroke-linecap"] for p in paths], ["round", "butt"])
        self.assertEqual([p.attrib["stroke-dasharray"] for p in paths], ["0 4", "6 4"])
        self.assertEqual([p.attrib["stroke"] for p in paths], ["#00FF00"] * 2)

    def test_uniform_decoration_and_omitted_children(self):
        children = {
            8: (7, b"Span", b""),
            9: (8, b"Span", attrs(b"/Color [0 0 1] /BaselineShift 2")),
            10: (8, b"Figure", b""),
            11: (8, b"P", b""),
            12: (8, b"Span", b""),
        }
        runs = [run(o, 10, FontSize=s) for o, s in [(8, 10), (9, 6), (10, 8), (11, 10), (12, 9)]]
        for modern in (False, True):
            with self.subTest(modern=modern):
                layers, _ = draw(self, b"/TextDecorationType /Underline /Color [1 0 0]",
                                 children, runs, modern, StrokeWidth=.5, StrokeScale=4)
                self.assertEqual([p["Kind"] for p in layers], ["TextDecoration"] * 2)
                self.assertEqual([p["Color"] for p in layers], [[1, 0, 0]] * 2)
                self.assertEqual([p["Bounds"] for p in layers], [box(0, 10, 20, 2), box(40, 10, 10, 2)])

    def test_vertical_decoration_hairline_and_explicit_color(self):
        for style, x in [(b"Overline", 59), (b"LineThrough", 53.5), (b"Underline", 48)]:
            with self.subTest(style=style):
                layers, _ = draw(self, b"/WritingMode /TbRl /TextDecorationType /" + style +
                                 b" /TextDecorationThickness 0 /TextDecorationColor [1 0 1]",
                                 {8: (7, b"Span", b"")}, [run(8, 23, FontSize=10)], Hairline=1)
                item, = layers
                self.assertEqual(item["Color"], [1, 0, 1])
                self.assertEqual(item["Bounds"], box(x, 0, 1, 23))


if __name__ == "__main__":
    unittest.main()
