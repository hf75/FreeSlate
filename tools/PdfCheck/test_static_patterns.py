"""Static image patterns must retain their pixel lattice, phase and cell clipping."""
from io import BytesIO
import subprocess
import unittest

import pypdf
import pymupdf as mu

import test_pdf as core
import test_document as doc
from test_validation import base


def periodic(scale=b".48",step=b"2",extra=b"",offset=False,clip=b"",matrix=None,kind=2):
    origin = b"10 20" if offset else b"0 0"
    box = origin + (b" 12 22" if offset else b" 2 2")
    if matrix is None:
        matrix = scale+b" 0 0 "+scale+b" 0 71.72"
    tile = (b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType %d /BBox ["%kind +box+
            b"] /Matrix ["+matrix+b"] /XStep "+step+b" /YStep "+step+
            b" /Resources << /XObject << /Cells 6 0 R >> >>")
    image = b"/Type /XObject /Subtype /Image /ColorSpace /DeviceRGB /Width 2 /Height 2 /BitsPerComponent 8"
    colors = b"\xff\xff\x00"*3 + b"\xc0\xc0\xc0"
    return base(b"/Pattern cs /Tile scn 0 0 100 72 re f",
                {2:core.PAGES.replace(b"120 90",b"99.64 71.72"),
                 3:doc.page(b"/Resources << /Pattern << /Tile 5 0 R >> >>"),
                 5:core.stream(b"q "+clip+b" 2 0 0 2 "+origin+b" cm /Cells Do Q "+extra,tile),
                 6:core.stream(colors,image)})


def bitmap(data,dpi):
    with mu.open(stream=data,filetype="pdf") as doc:
        page = doc[0].get_pixmap(dpi=dpi)
        return page.samples


class TestStaticImagePeriods(unittest.TestCase):
    setUp = core.TestImport.setUp

    def export(self,source,modern=False):
        self.source.write_bytes(source)
        target = self.out / f"tile-{len(list(self.out.glob('tile-*.pdf')))}.pdf"
        p = subprocess.run([*core.CHECK,"static-copy",self.source,target,*(["--pdf20"] if modern else [])],
                           capture_output=True,timeout=60)
        self.assertEqual(p.returncode,0,p.stderr)
        check = core.probe("validate", target, timeout=60)
        self.assertEqual(check.returncode,0,check.stdout[:500])
        return target.read_bytes()

    def test_subpoint_period_preserves_both_colours_and_the_image_grid(self):
        source = periodic()
        for modern in (False,True):
            raw = self.export(source,modern)
            read = pypdf.PdfReader(BytesIO(raw),strict=True)
            pattern, = read.pages[0]["/Resources"]["/Pattern"].values()
            pat = pattern.get_object()
            self.assertEqual((pat["/XStep"],pat["/YStep"]),(2,2))
            self.assertEqual(pat["/BBox"],[0,0,2,2])
            self.assertGreater(float(pat["/Matrix"][3]),0)
            im, = pat["/Resources"]["/XObject"].values()
            self.assertEqual(im.get_object().get_data(),b"\xff\xff\x00"*3+b"\xc0\xc0\xc0")
            if modern:
                self.assertNotIn("/ProcSet",pat["/Resources"])
            for dpi in (36,72,144,216):
                self.assertTrue(bitmap(source,dpi)==bitmap(raw,dpi),dpi)

    def test_displaced_or_rotated_image_cell_keeps_its_phase(self):
        for matrix,offset in [(b"4 0 0 4 0 72",True),(b"0 4 -4 0 8 72",False),
                              (b"-4 0 0 4 8 72",False),(b"4 0 0 -4 8 72",False),
                              (b"-4 0 0 -4 0 72",False)]:
            data = periodic(matrix=matrix,offset=offset)
            raw = self.export(data,modern=True)
            for dpi in (72,144):
                self.assertTrue(bitmap(data,dpi)==bitmap(raw,dpi),(matrix,dpi))

    def test_composite_or_gapped_period_keeps_other_marks_and_clipping(self):
        for data in [periodic(b"6",step=b"4"),periodic(b"6",extra=b"0 0 1 rg 0 0 1 1 re f"),
                     periodic(b"6",clip=b"0 0 1 2 re W n")]:
            raw = self.export(data,modern=True)
            with mu.open(stream=raw,filetype="pdf") as out, mu.open(stream=data,filetype="pdf") as src:
                a = src[0].get_pixmap()
                b = out[0].get_pixmap()
                for x in range(3,95,6):
                    for y in range(3,70,6):
                        self.assertEqual(a.pixel(x,y),b.pixel(x,y),(x,y))
