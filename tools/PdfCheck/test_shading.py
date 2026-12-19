"""Original, generated ISO 32000 function and mesh examples for PdfCheck.

Run alongside test_pdf.py. Set FREESLATE_PDF_ORACLES=1 for additional pixel
comparisons with independently installed PyMuPDF and Poppler (test only).
"""
import os
import subprocess
import unittest

from PIL import Image

import test_pdf as fixture


RGB = b"/ColorSpace /DeviceRGB "
RANGE = b"/Range [0 1 0 1 0 1] "
XY = b"/Domain [0 1 0 1] "
IDENTITY = b"<< /FunctionType 2 /Domain [0 1] /N 1 >>"
RED, GREEN, BLUE, WHITE = (255, 0, 0), (0, 255, 0), (0, 0, 255), (255, 255, 255)


def shading(definition, *more, content=b"/S sh"):
    page = fixture.PAGE[:-2] + b"/Resources << /Shading << /S 5 0 R >> >> >>"
    return fixture.pdf(content, {3: page, 5: definition, **dict(enumerate(more, 6))})


def surface(function, matrix=b"120 0 0 90 0 0"):
    return shading(b"<< /ShadingType 1 " + RGB + b"/Matrix [" + matrix + b"] /Function 6 0 R >>", function)


def calculator(code):
    return surface(fixture.stream(code, b"/FunctionType 4 " + XY + RANGE))


def pack(*fields):
    bits = "".join(f"{n:0{width}b}" for n, width in fields)
    bits += "0" * (-len(bits) % 8)
    return int(bits, 2).to_bytes(len(bits) // 8, "big")


def mesh(kind, data, extra=b"", coords=8, components=8, flags=8, function=None):
    spec = (b"/ShadingType %d /BitsPerCoordinate %d /BitsPerComponent %d "
            % (kind, coords, components)) + RGB
    spec += b"/VerticesPerRow 2 " if kind == 5 else b"/BitsPerFlag %d " % flags
    spec += b"/Decode [0 120 0 90 0 1" + (b"] /Function 6 0 R " if function else b" 0 1 0 1] ") + extra
    return shading(fixture.stream(data, spec), *([function] if function else []))


def triangles(kind):
    data = b""
    for flag, x, y, color in [(0, 0, 0, RED), (0, 255, 0, GREEN), (0, 0, 255, BLUE), (1, 255, 255, WHITE)]:
        data += bytes(([flag] if kind == 4 else []) + [x, y, *color])
    return mesh(kind, data)


def patch(kind, curved=False):
    points = [(0, 0), (85, 0), (170, 0), (255, 0), (255, 85), (255, 170),
              (255, 255), (170, 255), (85, 255), (0, 255), (0, 170), (0, 85)]
    if curved:
        points[1:3] = [(85, 55), (170, 75)]
    if kind == 7:
        points += [(145 if curved else 85, 85), (230 if curved else 170, 85), (170, 170), (85, 170)]
    data = b"\0" + b"".join(bytes(p) for p in points) + bytes(RED + GREEN + WHITE + BLUE)
    return mesh(kind, data)


class TestShading(unittest.TestCase):
    setUp = fixture.TestImport.setUp
    render = fixture.TestImport.render

    def close(self, xy, expected, tolerance=5):
        actual = self.rgb.getpixel(xy)
        self.assertLessEqual(max(abs(a-b) for a, b in zip(actual, expected)), tolerance,
                             f"{xy} expected {expected}, got {actual}")

    def check(self, data, probes=((15, 15), (90, 15), (34, 43), (18, 61), (103, 56)), tolerance=14):
        self.render(data)
        self.assertFalse(self.info["Warnings"])
        if os.environ.get("FREESLATE_PDF_ORACLES") != "1":
            return
        import pymupdf
        with pymupdf.open(stream=data, filetype="pdf") as doc:
            pix = doc[0].get_pixmap(dpi=72)
            mupdf = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        subprocess.run(["pdftoppm", "-r", "72", "-png", "-singlefile", self.source, self.out / "ref"],
                       check=True, capture_output=True, timeout=15)
        with Image.open(self.out / "ref.png") as poppler:
            for name, reference in [("MuPDF", mupdf), ("Poppler", poppler)]:
                with self.subTest(reference=name):
                    for xy in probes:
                        self.close(xy, reference.getpixel(xy), tolerance)

    def test_function_based_calculator(self):
        self.check(calculator(b"{ % x y -> x y rms\n 2 copy dup mul exch dup mul add 2 div sqrt }"))
        self.close((59, 45), (126, 126, 126))

    def test_conditional_stack_and_logic(self):
        self.render(calculator(b"{ pop dup .5 lt { pop true false xor { 6 1 bitshift 3 idiv 4 eq "
                               b"{ 1 0 0 } if } if } { pop 1 0 0 3 1 roll } ifelse }"))
        self.close((20, 45), RED)
        self.close((90, 45), GREEN)

    def test_calculator_trigonometry_and_casts(self):
        self.render(calculator(b"{ pop pop 30 sin 1 0 atan 90 div 4.7 cvi 3 and cvr }"))
        self.close((60, 45), (128, 255, 0))

    def test_numeric_boolean_and_stack_operators(self):
        checks = [
            b"-2 abs 2 eq", b"-1.5 round -1 eq", b".9 ceiling 1 eq", b"-.25 floor -1 eq",
            b"-1.8 truncate -1 eq", b"5 3 sub 2 eq", b"8 3 mod 2 eq", b"2 3 exp 8 eq",
            b"0 cos 1 eq", b"1 ln 0 eq", b"100 log 2 eq", b"1 neg -1 eq", b"1 0 gt",
            b"3 3 ge", b"4 4 le", b"1 2 ne", b"3 5 or 7 eq", b"7 4 xor 3 eq",
            b"0 not -1 eq", b"false not", b"false true or", b"8 -2 bitshift 2 eq",
            b"1 2 1 index 1 eq 3 1 roll pop pop", b"1 2 3 3 -1 roll 1 eq 3 1 roll pop pop",
        ]
        code = b"{ pop pop true " + b" ".join(check + b" and" for check in checks) + b" { 1 0 0 } { 0 0 0 } ifelse }"
        self.render(calculator(code))
        self.close((60, 45), RED)

    def test_reject_unsafe_or_broken_expressions(self):
        for expression in [b"{ 1 { quit } repeat }", b"{ pop pop pop }", b"{ 0 0 div }", b"{ 9999 copy }",
                           b"{" * 40 + b"}" * 40, b"{ false { (abc) run } if }"]:
            with self.subTest(expression=expression):
                self.render(calculator(expression), fail="InvalidDataException")

    def test_multidimensional_samples(self):
        for bits in (1, 2, 4, 8, 12, 16, 24, 32):
            with self.subTest(bits=bits):
                values = [0,0,0, 1,0,0, 0,1,0, 1,1,1]
                data = pack(*[(v * (2**bits - 1), bits) for v in values])
                spec = b"/FunctionType 0 /Size [2 2] /BitsPerSample %d " % bits + XY + RANGE
                self.check(surface(fixture.stream(data, spec)))
                self.close((59, 45), (126, 126, 63))

    def test_sample_order_and_decode(self):
        # A reversed first axis, a constant second axis, and cubic interpolation.
        spec = (b"/FunctionType 0 /Size [4 1] /BitsPerSample 8 /Order 3 /Encode [3 0 0 0] "
                b"/Decode [0 1 1 0 0 .5] " + XY + RANGE)
        data = bytes([0]*6 + [255]*6)
        self.render(surface(fixture.stream(data, spec)))
        self.close((59, 45), (131, 124, 66))
        self.close((10, 45), (255, 0, 128))

    def test_device_n_three_input_transform(self):
        page = (fixture.PAGE[:-2] + b"/Resources << /ColorSpace << /N "
                b"[/DeviceN [/A /B /C] /DeviceRGB 5 0 R] >> >> >>")
        # A three-dimensional RGB cube with the first dimension varying fastest.
        samples = bytes(channel for z in [0, 255] for y in [0, 255] for x in [0, 255] for channel in (x, y, z))
        fn = fixture.stream(samples, b"/FunctionType 0 /Size [2 2 2] /BitsPerSample 8 /Domain [0 1 0 1 0 1] " + RANGE)
        self.check(fixture.pdf(b"/N cs .25 .5 .75 scn 0 0 120 90 re f", {3: page, 5: fn}))
        self.close((60, 45), (64, 128, 191))

    def test_transformed_domain_and_function_array(self):
        spec = b"/FunctionType 4 /Domain [-1 1 0 2] /Range [0 1]"
        data = shading(b"<< /ShadingType 1 /Domain [-1 1 0 2] /Matrix [0 40 -50 0 110 45] "
                       b"/ColorSpace /DeviceRGB /Function [6 0 R 7 0 R 8 0 R] >>",
                       *(fixture.stream(code, spec) for code in (b"{ pop 1 add 2 div }",
                                                                  b"{ exch pop 2 div }", b"{ pop pop .25 }")))
        self.check(data)
        self.close((60, 45), (126, 126, 64))
        self.close((2, 45), WHITE)

    def test_axial_single_extension_and_stitching(self):
        fn = (b"<< /FunctionType 3 /Domain [0 1] /Functions [" + IDENTITY + b" " + IDENTITY +
              b"] /Bounds [.5] /Encode [0 1 1 0] >>")
        self.check(shading(b"<< /ShadingType 2 " + RGB + b"/Coords [20 0 100 0] /Extend [false true] "
                           b"/Function [6 0 R 6 0 R 6 0 R] >>", fn))
        self.close((5, 45), WHITE)
        self.close((116, 45), (0, 0, 0))
        self.close((60, 45), WHITE, 6)

    def test_radial_partial_extension(self):
        self.check(shading(b"<< /ShadingType 3 /ColorSpace /DeviceGray /Coords [60 45 12 60 45 40] "
                           b"/Extend [false true] /Function 6 0 R >>", IDENTITY))
        self.close((60, 45), WHITE)
        self.close((86, 45), (132, 132, 132))

    def test_radial_finite_extension_reaches_zero_radius(self):
        black = b"<< /FunctionType 2 /Domain [0 1] /N 1 /C0 [0] /C1 [0] >>"
        for coords, extend in [(b"20 45 8 60 45 4", b"false true"), (b"60 45 4 20 45 8", b"true false")]:
            data = shading(b"<< /ShadingType 3 /ColorSpace /DeviceGray /Coords [" + coords +
                           b"] /Extend [" + extend + b"] /Function 6 0 R >>", black)
            # The extrapolated centre reaches x=100 before the radius vanishes.
            self.check(data, probes=((30, 45), (77, 45), (106, 45), (45, 70)))
            self.close((77, 45), (0, 0, 0))
            self.close((106, 45), WHITE)

    def test_many_small_radial_shadings_fit_pixel_budget(self):
        resources = b"/Resources << /Shading << /S 5 0 R >> >> >>"
        page = fixture.PAGE[:-2] + resources
        pages = fixture.PAGES.replace(b"120 90", b"595 842")
        # Thirty-three individually transformed disks on a large page.
        # A page-sized backing image for each disk exhausts the pixel budget.
        program = b"".join(b"q 0 9 -15 0 %d %d cm /S sh Q\n" % (60 + 44*(n%11), 797 - 45*(n//11))
                           for n in range(33))
        spec = (b"<< /ShadingType 3 /ColorSpace /DeviceGray /Coords [0 0 0 0 0 1] "
                b"/Extend [true false] /Function 6 0 R >>")
        data = fixture.pdf(program, {2: pages, 3: page, 5: spec, 6: IDENTITY})
        self.check(data, probes=((60, 45), (67, 45), (60, 59), (500, 135)), tolerance=24)
        self.assertLess(self.rgb.getpixel((60, 45))[0], 35)
        self.close((60, 59), WHITE)
        self.assertLess(self.rgb.getpixel((500, 135))[0], 35)

    def test_freeform_and_lattice(self):
        for kind in (4, 5):
            with self.subTest(kind=kind):
                self.check(triangles(kind))
                self.close((29, 67), (128, 63, 64))
                self.close((89, 22), (128, 190, 191))

    def test_packed_coordinates_and_nonlinear_transfer(self):
        vertices = [(0, 0, 0, 0), (0, 4095, 0, 15), (0, 0, 4095, 0), (1, 4095, 4095, 15)]
        function = b"<< /FunctionType 2 /Domain [0 1] /C0 [0 0 0] /C1 [1 1 1] /N 2 >>"
        for flags in (2, 4):
            data = b"".join(pack((flag, flags), (x, 12), (y, 12), (t, 4)) for flag, x, y, t in vertices)
            source = mesh(4, data, coords=12, components=4, flags=flags, function=function)
            # MuPDF reads across vertex padding for the 30-bit case.
            if flags == 4:
                self.check(source)
            else:
                self.render(source)
            self.close((60, 45), (65, 65, 65))

    def test_coons_and_tensor(self):
        for kind in (6, 7):
            with self.subTest(kind=kind):
                self.check(patch(kind))
                self.close((59, 45), (128, 126, 126))
                self.check(patch(kind, curved=True))
                self.close((60, 87), WHITE)

    def test_joined_patches(self):
        first = [0,0, 42,0, 84,0, 126,0, 126,85, 126,170, 126,255, 84,255, 42,255, 0,255, 0,170, 0,85]
        second = [168,255, 210,255, 252,255, 252,170, 252,85, 252,0, 210,0, 168,0]
        data = bytes([0] + first) + bytes(RED + GREEN + GREEN + RED) + bytes([1] + second) + bytes(BLUE + BLUE)
        self.check(mesh(6, data))
        self.close((58, 45), GREEN, 7)
        self.close((89, 45), (0, 125, 130))
        # Both patch layouts occur in practice. The two independent renderers
        # disagree about inter-patch padding, so check the known colors here.
        a = [(0, 2)] + [(n, 8) for n in bytes(first) + bytes(RED + GREEN + GREEN + RED)]
        b = [(1, 2)] + [(n, 8) for n in bytes(second) + bytes(BLUE + BLUE)]
        for raw in [pack(*a, *b), pack(*a) + pack(*b)]:
            self.render(mesh(6, raw, flags=2))
            self.close((89, 45), (0, 125, 130))

    def test_pattern_background_and_box(self):
        page = fixture.PAGE[:-2] + b"/Resources << /Pattern << /P 5 0 R >> >> >>"
        data = fixture.pdf(b"/Pattern cs /P scn 0 0 120 90 re f", {
            3: page, 5: b"<< /PatternType 2 /Shading 6 0 R >>",
            6: b"<< /ShadingType 1 /BBox [10 10 110 80] /Background [1 0 0] /Matrix [60 0 0 50 30 20] "
               b"/ColorSpace /DeviceRGB /Function 7 0 R >>",
            7: fixture.stream(b"{ pop pop 0 1 0 }", b"/FunctionType 4 " + XY + RANGE)})
        self.render(data)
        self.close((5, 45), WHITE)
        self.close((15, 45), RED)
        self.close((60, 45), GREEN)

    def test_truncated_vertex(self):
        self.render(mesh(4, b"\0\0\0"), fail="Short PDF sample stream")


if __name__ == "__main__":
    unittest.main()
