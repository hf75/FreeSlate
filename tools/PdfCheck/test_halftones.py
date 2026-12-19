"""PDF 10.5 (1.7), 10.6 (2.0) halftone screen proofs."""
import subprocess
import unittest
from PIL import Image
import test_pdf as core
import test_validation as validation


def sample(ht, objects=None, content=b".5 g 0 0 120 90 re f"):
    return core.pdf(content, {
        3: core.PAGE[:-2] + b"/Resources << /ExtGState << /H << /HT " + ht + b" >> >> >> >>",
        **(objects or {})})


def threshold(data, entries):
    return sample(b"5 0 R", {5: core.stream(data, b"/Type /Halftone /HalftoneType " + entries)})


def spot(name=b"/LineX", more=b""):
    return b"<< /HalftoneType 1 /Frequency 18 /Angle 0 /SpotFunction " + name + b" " + more + b" >>"


class TestHalftones(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = validation.TestValidation.validate

    def proof(self, data, plane="Gray", fail=False):
        self.source.write_bytes(data)
        target = self.out / "screen.png"
        target.unlink(missing_ok=True)
        p = subprocess.run([*core.CHECK, "halftone", self.source, "1", "H", "72", target, plane],
                           capture_output=True, timeout=20)
        if fail:
            self.assertNotEqual(p.returncode, 0)
            self.assertFalse(target.exists())
            return
        self.assertEqual(p.returncode, 0, p.stderr)
        with Image.open(target) as img:
            plane = img.convert("L")
        self.assertEqual(plane.size, (120, 90))
        self.assertEqual(set(plane.getdata()), {0, 255})
        return plane

    def test_halftone_byte_threshold_and_zero_rule(self):
        ht = core.stream(bytes([0, 127, 128, 255]), b"/HalftoneType 6 /Width 4 /Height 1")
        data = sample(b"5 0 R", {5: ht}, b".50196 g 0 0 120 90 re f 0 g 0 0 120 10 re f")
        self.validate(data)
        plane = self.proof(data)
        self.assertEqual(list(plane.crop((0,0,8,1)).getdata()), [255,255,255,0]*2)
        self.assertEqual(plane.getpixel((0,87)), 0)

    def test_halftone_two_square_lattice(self):
        data = threshold(bytes([255,0,255,0,255]), b"10 /Xsquare 2 /Ysquare 1")
        self.validate(data)
        plane = self.proof(data)
        for y in range(1,8):
            for x in range(8):
                self.assertEqual(plane.getpixel((x,y)), plane.getpixel((x+2,y-1)))
                self.assertEqual(plane.getpixel((x,y)), plane.getpixel((x+1,y+2)))
        self.assertEqual(plane.getpixel((0,2)), 0)

    def test_halftone_word_big_endian_paired_rectangles(self):
        data = threshold(b"\x01\xff\xfe\x01"*4, b"16 /Width 3 /Height 2 /Width2 1 /Height2 2")
        self.validate(data)
        plane = self.proof(data)
        self.assertEqual(list(plane.crop((0,0,3,2)).getdata()), [255,0]*3)
        for x in range(6):
            self.assertEqual(plane.getpixel((x,3)), plane.getpixel((x+3,1)))
            self.assertEqual(plane.getpixel((x,3)), plane.getpixel((x+1,5)))

    def test_halftone_order_and_custom_spot_function(self):
        fn = core.stream(b"{ pop }", b"/FunctionType 4 /Domain [-1 1 -1 1] /Range [-1 1]")
        for data in [sample(spot()), sample(spot(b"5 0 R"), {5: fn}), sample(spot(more=b"/AccurateScreens true"))]:
            self.validate(data)
            plane = self.proof(data)
            self.assertEqual(list(plane.crop((0,0,8,1)).getdata()), [255,255,0,0]*2)

    def test_halftone_all_named_functions_and_component_transfer(self):
        names = ("SimpleDot InvertedSimpleDot DoubleDot InvertedDoubleDot CosineDot Double InvertedDouble "
                 "Line LineX LineY Round Ellipse EllipseA InvertedEllipseA EllipseB EllipseC InvertedEllipseC "
                 "Square Cross Rhomboid Diamond")
        states = b" ".join(b"/C%d << /HT " % i + spot(b"/"+name.encode()) + b" >>"
                           for i,name in enumerate(names.split()))
        self.validate(core.pdf(b"", {3: core.PAGE[:-2]+b"/Resources << /ExtGState << "+states+b" >> >> >>"}))
        table = bytes([50,150,240])
        a = core.stream(table, b"/HalftoneType 6 /Width 3 /Height 1 /TransferFunction /Identity")
        b = core.stream(table, b"/HalftoneType 6 /Width 3 /Height 1 /TransferFunction "
                        b"<< /FunctionType 2 /N 1 /Domain [0 1] /C0 [1] /C1 [0] >>")
        data = sample(b"<< /HalftoneType 5 /Default 5 0 R /Violet 6 0 R >>", {5:a,6:b},
                      b".25 g 0 0 120 90 re f")
        self.validate(data)
        self.assertEqual(self.proof(data,"Red").getpixel((1,1)), 0)
        self.assertEqual(self.proof(data,"Violet").getpixel((1,1)), 255)

    def test_halftone_malformed_definitions(self):
        self.validate(sample(spot(b"/Unknown")), "halftone.spot")
        self.validate(sample(spot().replace(b"18", b"0")), "halftone.screen")
        self.validate(sample(b"<< /HalftoneType 5 /Red << /HalftoneType 5 >> >>"),
                      "halftone.default", "halftone.component")
        self.validate(threshold(bytes(5), b"16 /Width 1 /Height 2 /Height2 1"), "halftone.dimensions")
        data = threshold(bytes(3), b"10 /Xsquare 2 /Ysquare 1")
        self.validate(data, "halftone.length")
        self.proof(data, fail=True)
        self.proof(sample(spot().replace(b"18", b"-.000001")), fail=True)

    def test_large_valid_screen_period(self):
        # The 72-million-pixel cell begins at the left of the sheet.
        # This entire strip is within the first half of a LineX rank map.
        data = sample(spot().replace(b"18", b".000001"),
                      content=b".5 g 0 0 120 90 re f 0 g 0 0 120 45 re f")
        self.validate(data)
        self.assertEqual(self.proof(data).tobytes(), b"\xff"*(120*45) + bytes(120*45))


if __name__ == "__main__":
    unittest.main()
