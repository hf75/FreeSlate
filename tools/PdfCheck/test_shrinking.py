"""Documents that take less room: pictures with no more pixels than anybody sees, photos compressed as far as the quality allows,
and fonts without the letters that nothing shows."""
from io import BytesIO
import re
import struct
import unittest
import zlib

import numpy
from PIL import Image
import pymupdf
import pypdf

import test_pdf as core
from test_access_rights import encrypted
from test_comment_editing import sheet
from test_redaction_editing import Redacting, packed, picture, pictured, resourced, saved

NOISE = numpy.random.RandomState(7)
RGB, GRAY = b"/ColorSpace /DeviceRGB /BitsPerComponent 8", b"/ColorSpace /DeviceGray /BitsPerComponent 8"


def scene(width, height, mode="RGB", noise=6):
    """What a camera sees: soft shapes, and noise in every pixel."""
    soft = Image.fromarray(NOISE.randint(0, 256, (6, 6, 3), numpy.uint8), "RGB").resize((width, height), Image.BICUBIC)
    shown = numpy.asarray(soft).astype(float) + NOISE.normal(0, noise, (height, width, 1))
    return Image.fromarray(shown.clip(0, 255).astype(numpy.uint8), "RGB").convert(mode)


def drawing(width, height):
    """A few surfaces with sharp edges, like in a drawing or on a screen."""
    rows, columns = numpy.mgrid[0:height, 0:width]
    chosen = columns * 5 // width + rows * 3 // height * 5
    colors = numpy.array([[(i * 53) % 256, (i * 97) % 256, (i * 151) % 256] for i in range(15)], numpy.uint8)
    return chosen, colors


def flat(image, extra=RGB):
    return picture(*image.size, zlib.compress(image.tobytes()), extra, b"/FlateDecode")


def plain(data):
    """The file without the digits that stand for the bytes of its pictures. They would count twice."""
    writer = pypdf.PdfWriter(clone_from=BytesIO(data))
    for item in writer._objects:
        names = item.get("/Filter") if isinstance(item, pypdf.generic.StreamObject) else None
        if isinstance(names, list) and names[0] == "/ASCIIHexDecode":
            item._data = bytes.fromhex(item._data.rstrip(b">").decode())
            item[pypdf.generic.NameObject("/Filter")] = names[1]
            if "/DecodeParms" in item:
                item[pypdf.generic.NameObject("/DecodeParms")] = item["/DecodeParms"][1]
    out = BytesIO()
    writer.write(out)
    return out.getvalue()


def shown(image, content, more=None):
    return plain(pictured(image, content, more))


def middle(image, size):
    """The picture with fewer pixels. Each is the middle of those it stands for."""
    pixels = numpy.asarray(image).astype(float)
    for axis, made in ((1, size[0]), (0, size[1])):
        old = pixels.shape[axis]
        edges = numpy.arange(made + 1) * old / made
        shares = numpy.clip(numpy.minimum(edges[1:, None], numpy.arange(old) + 1) - numpy.maximum(edges[:-1, None], numpy.arange(old)), 0, None) * made / old
        pixels = numpy.moveaxis(numpy.tensordot(shares, pixels, (1, axis)), 0, axis)
    return pixels


def far(a, b):
    """How far two pictures are from each other, in decibel. Above 30 nobody sees it."""
    error = ((numpy.asarray(a).astype(float) - numpy.asarray(b)) ** 2).mean()
    return 99 if error == 0 else 10 * numpy.log10(65025 / error)


class Shrinking(Redacting):
    def shrink(self, data, *steps, look=None, **options):
        out = self.edit(data, *steps, dict(Do="shrink", Shrink=options))
        self.saved = self.report[-1]["Saved"]
        self.pictures = self.stored(out)
        if look is not None:
            self.assertGreaterEqual(far(self.seen(data), self.seen(out)), look)
        return out

    def seen(self, data, page=0, dpi=72):
        with pymupdf.open(stream=data) as file:
            p = file[page].get_pixmap(dpi=dpi)
            return numpy.frombuffer(p.samples, numpy.uint8).reshape(p.height, p.width, 3)

    def stored(self, data, pages=None):
        """The pictures of the pages: width, height, bits, color space, filter and how many bytes they take."""
        with pymupdf.open(stream=data) as file:
            found = {}
            for page in pages or range(len(file)):
                for x, mask, width, height, bits, space, _, name, codec, _ in file[page].get_images(full=True):
                    found[name] = (width, height, bits, space, codec, len(file.xref_stream_raw(x)))
                    if mask:
                        get = lambda key: file.xref_get_key(mask, key)[1]
                        found[name + "/mask"] = (int(get("Width")), int(get("Height")), int(get("BitsPerComponent")), get("ColorSpace").strip("/"), get("Filter").strip("/"), len(file.xref_stream_raw(mask)))
            return found

    def pixels(self, data, name="Im", page=0):
        with pymupdf.open(stream=data) as file:
            x = next(i[0] for i in file[page].get_images(full=True) if i[7] == name)
            p = pymupdf.Pixmap(file, x)
            return numpy.frombuffer(p.samples, numpy.uint8).reshape(p.height, p.width, -1).squeeze()


class TestShrinking(Shrinking):
    PLACE = b"q %g 0 0 %g 20 100 cm /Im Do Q"

    def test_photos_have_the_pixels_their_place_needs(self):
        image = scene(400, 300)
        data = shown(flat(image), b"BT /F 10 Tf 20 60 Td (Under the picture) Tj ET " + self.PLACE % (96, 72))
        before = self.stored(data)["Im"][5]
        for options, size in ((dict(), (200, 150)), (dict(Resolution=72), (96, 72)), (dict(Resolution=100.5, Tolerance=2), (134, 101)), (dict(Resolution=190), (254, 190))):
            with self.subTest(options=options):
                out = self.shrink(data, look=30, **options)
                width, height, bits, space, codec, length = self.pictures["Im"]
                self.assertEqual((width, height, bits, space, codec), (*size, 8, "DeviceRGB", "DCTDecode"))
                self.assertEqual(self.saved, before - length)
                self.assertLess(length, before / 6)
                self.assertGreater(far(middle(image, size), self.pixels(out)), 29)
        # Not where only a few would go: then only the way it is stored changes.
        self.shrink(data, look=30, Resolution=201)
        self.assertEqual(self.pictures["Im"][:2] + self.pictures["Im"][4:5], (400, 300, "DCTDecode"))
        back = self.edit(data, dict(Do="shrink"), dict(Do="undo"))
        self.assertEqual(self.stored(back)["Im"][:5], (400, 300, 8, "DeviceRGB", "FlateDecode"))
        self.edit(data, dict(Do="shrink"), Revision=True, fail="Only a complete file")

    def test_a_photo_is_as_good_as_its_quality(self):
        image = scene(300, 200)
        data = shown(flat(image), self.PLACE % (144, 96))
        lengths = []
        for quality in (30, 75, 95):
            # Another library stores it as well, with codes that are made for it.
            other = saved(image, "JPEG", quality=quality, optimize=True)
            out = self.shrink(data, Quality=quality)
            lengths.append(self.pictures["Im"][5])
            self.assertLess(lengths[-1], len(other) * 1.03)
            self.assertGreater(far(image, self.pixels(out)), far(image, Image.open(BytesIO(other))) - .3)
        self.assertEqual(lengths, sorted(lengths))
        out = self.shrink(data, Quality=None)
        self.assertEqual(far(image, self.pixels(out)), 99)
        for mode, space in (("L", b"/DeviceGray"), ("CMYK", b"/DeviceCMYK")):
            image = scene(300, 200, mode)
            out = self.shrink(shown(flat(image, b"/ColorSpace %s /BitsPerComponent 8" % space), self.PLACE % (144, 96)), look=30)
            self.assertEqual(self.pictures["Im"][3:5], (space.decode()[1:], "DCTDecode"))

    def test_jpeg_files_only_where_it_is_worth_it(self):
        image = scene(300, 200)
        jpeg = lambda quality, **more: picture(300, 200, saved(image, "JPEG", quality=quality, **more), RGB, b"/DCTDecode")
        self.shrink(shown(jpeg(95), self.PLACE % (144, 96)), look=33)
        self.assertEqual(self.pictures["Im"][:2], (300, 200))
        self.assertGreater(self.saved, 4096)
        for data in (shown(jpeg(75), self.PLACE % (144, 96)), shown(jpeg(40), self.PLACE % (144, 96))):
            untouched = self.edit(data)
            self.assertEqual(self.shrink(data), untouched)
            self.assertEqual((self.saved, self.report[0]["Steps"], self.report[0]["Changed"]), (0, [], False))
        # With fewer pixels it always is.
        self.shrink(shown(jpeg(75, progressive=True), self.PLACE % (72, 48)), look=33)
        self.assertEqual(self.pictures["Im"][:2] + self.pictures["Im"][4:5], (150, 100, "DCTDecode"))
        icon = scene(32, 32, noise=0)
        self.shrink(shown(picture(32, 32, saved(icon, "JPEG", quality=95), RGB, b"/DCTDecode"), self.PLACE % (24, 24)))
        self.assertEqual(self.saved, 0)

    def test_drawings_only_lose_pixels(self):
        chosen, colors = drawing(400, 300)
        figure = Image.fromarray(colors[chosen], "RGB")
        out = self.shrink(shown(flat(figure), self.PLACE % (96, 72)), look=30)
        self.assertEqual(self.pictures["Im"][:5], (200, 150, 8, "DeviceRGB", "FlateDecode"))
        self.assertLessEqual(numpy.abs(middle(figure, (200, 150)) - self.pixels(out)).max(), .51)
        out = self.shrink(shown(flat(figure), self.PLACE % (192, 144)))
        self.assertEqual(far(figure, self.pixels(out)), 99)
        # The numbers of colors have no middle, their colors do. As long as that does not take more room they stay numbers.
        chosen = (chosen + NOISE.randint(0, 2, (300, 400))) % 15
        figure = Image.fromarray(colors[chosen], "RGB")
        for bits, decode in ((4, b""), (8, b"/Decode [255 0]")):
            values = chosen if not decode else 255 - chosen
            table = b"[/Indexed /DeviceRGB 14 <%s>]" % colors.tobytes().hex().encode()
            image = picture(400, 300, zlib.compress(packed(values, bits)), b"/ColorSpace %s /BitsPerComponent %d %s" % (table, bits, decode), b"/FlateDecode")
            out = self.shrink(shown(image, self.PLACE % (96, 72)), look=30)
            self.assertEqual(self.pictures["Im"][:4], (200, 150, 8, "DeviceRGB"))
            self.assertLessEqual(numpy.abs(middle(figure, (200, 150)) - self.pixels(out)).max(), .51)
            out = self.shrink(shown(image, self.PLACE % (192, 144)))
            self.assertEqual(self.pictures["Im"][:4], (400, 300, bits, "Indexed"))
            self.assertGreaterEqual(far(self.seen(shown(image, self.PLACE % (192, 144))), self.seen(out)), 99)

    def test_scanned_pages(self):
        # A page of text with 600 pixels an inch, as fax machines and scanners store it.
        with pymupdf.open(stream=sheet(content=b"BT /F 9 Tf 12 TL 20 300 Td " + b"(Many letters stand on this page) ' " * 20 + b"ET")) as file:
            p = file[0].get_pixmap(dpi=600, colorspace=pymupdf.csGRAY)
            page = Image.fromarray(numpy.frombuffer(p.samples, numpy.uint8).reshape(p.height, p.width) > 127)
        width, height = page.size
        tiff = saved(page, "TIFF", compression="group4", tiffinfo={278: height})
        with Image.open(BytesIO(tiff)) as file:
            (at,), (size,) = file.tag_v2[273], file.tag_v2[279]
        tiff = tiff[at:at + size]
        for codec, extra in ((b"/CCITTFaxDecode", b"/DecodeParms [null << /K -1 /Columns %d >>] /ColorSpace /DeviceGray /BitsPerComponent 1" % width),
                             (b"/CCITTFaxDecode", b"/DecodeParms [null << /K -1 /Columns %d >>] /ImageMask true /BitsPerComponent 1" % width)):
            with self.subTest(extra=extra):
                data = shown(picture(width, height, tiff, extra, codec), b".2 0 0 rg q 240 0 0 340 0 0 cm /Im Do Q")
                before = self.stored(data)["Im"][5]
                out = self.shrink(data, look=22)
                self.assertEqual(self.pictures["Im"][:3], (1000, 1417, 1))
                self.assertLess(self.pictures["Im"][5], before / 2)
                # Every pixel is what most of the old ones are.
                most, rest = middle(page, (1000, 1417)), self.pixels(out)
                clear = numpy.abs(most - .5) > .001
                self.assertTrue(((most > .5) == (rest > 0))[clear].all() or ((most > .5) != (rest > 0))[clear].all())
                self.assertEqual(set(numpy.unique(rest)), {0, 255})
                self.shrink(data, LineResolution=600, look=99)
                self.assertEqual(self.pictures["Im"][:3], (width, height, 1))
                self.assertGreater(self.saved, 0)

    def test_masks(self):
        # What is not seen of a picture does not color its edge.
        rows, columns = numpy.mgrid[0:300, 0:400]
        round_ = ((columns - 200) ** 2 / 180 ** 2 + (rows - 150) ** 2 / 130 ** 2 < 1)
        colors = numpy.where(round_[:, :, None], numpy.asarray(scene(400, 300, noise=12)) // 3 + [150, 0, 0], [0, 255, 0]).astype(numpy.uint8)
        mask = flat(Image.fromarray((round_ * 255).astype(numpy.uint8)), GRAY)
        for entries in (b"/SMask @mask ", b""):
            image = flat(Image.fromarray(colors, "RGB"), RGB + b" " + entries)
            for quality in (75, None):
                data = shown(image, b"0 0 1 rg 0 0 240 340 re f " + self.PLACE % (96, 72), dict(mask=mask))
                out = self.shrink(data, look=33, Quality=quality)
                self.assertEqual(self.pictures["Im"][:2] + self.pictures["Im"][4:5], (200, 150, "DCTDecode" if quality else "FlateDecode"))
                edge = self.seen(out)[168:240, 20:116].astype(int)
                if entries:
                    self.assertEqual(self.pictures["Im/mask"][:5], (200, 150, 8, "DeviceGray", "FlateDecode"))
                    self.assertLess((edge[:, :, 1] - 90).max(), 12)
                    self.assertEqual(self.saved, sum(p[5] for p in self.stored(data).values()) - sum(p[5] for p in self.pictures.values()))
        # One that has only two values, with more pixels than its picture.
        bits = picture(1200, 900, zlib.compress(packed((~round_).astype(int).repeat(3, 0).repeat(3, 1), 1)), b"/ImageMask true /BitsPerComponent 1", b"/FlateDecode")
        data = shown(flat(Image.fromarray(colors, "RGB"), RGB + b" /Mask @mask"), self.PLACE % (96, 72), dict(mask=bits))
        out = self.shrink(data, look=33)
        with pymupdf.open(stream=out) as file:
            masks = [file.xref_object(x) for x in range(1, file.xref_length()) if file.xref_get_key(x, "ImageMask")[1] == "true"]
        self.assertEqual(len(masks), 1)
        self.assertIn("/Width 400", masks[0])

    def test_what_stays_as_it_is(self):
        image, mask = scene(400, 300), flat(scene(400, 300, "L"), GRAY + b" /Matte [0 0 0]")
        for extra, parts in ((b"/SMask @mask", dict(mask=mask)), (b"/Mask [0 0 0 0 0 0]", {}), (b"/Alternates [<< /Image @other >>]", dict(other=flat(scene(40, 30))))):
            with self.subTest(extra=extra):
                data = shown(flat(image, RGB + b" " + extra), self.PLACE % (96, 72), parts)
                self.shrink(data)
                self.assertEqual((self.saved, self.report[0]["Steps"]), (0, []))
        # The cell of a pattern, a picture of a comment, and one that is damaged.
        cell = core.stream(b"q 48 0 0 36 0 0 cm /Im Do Q", b"/PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 48 36] /XStep 48 /YStep 36 /Resources << /XObject << /Im @image >> >>")
        data = plain(resourced(b"/Pattern << /P @cell >> /XObject << /Im @image >>", b"/Pattern cs /P scn 0 0 240 340 re f " + self.PLACE % (96, 72), dict(cell=cell, image=flat(image))))
        self.shrink(data)
        self.assertEqual(self.saved, 0)
        stamp = core.stream(b"q 96 0 0 72 0 0 cm /Im Do Q", b"/Type /XObject /Subtype /Form /BBox [0 0 96 72] /Resources << /XObject << /Im @image >> >>")
        data = plain(resourced(b"/XObject << /Im @image >>", self.PLACE % (96, 72), dict(stamp=stamp, image=flat(image)), entries=b"/Annots [<< /Type /Annot /Subtype /Stamp /Rect [20 200 116 272] /F 4 /AP << /N @stamp >> >>]"))
        self.shrink(data)
        self.assertEqual(self.saved, 0)
        damaged = core.stream(b"nothing", RGB + b" /Type /XObject /Subtype /Image /Width 400 /Height 300 /Filter /DCTDecode")
        self.edit(shown(damaged, self.PLACE % (96, 72)), dict(Do="shrink"))

    def test_the_largest_place_counts(self):
        # The picture is shown on two pages and in a form that is turned.
        image = scene(600, 400)
        form = core.stream(b"q 0 1 -1 0 60 0 cm 60 0 0 40 0 0 cm /Im Do Q", b"/Type /XObject /Subtype /Form /BBox [0 0 60 60] /Resources << /XObject << /Im @image >> >>")
        second = b"<< /Type /Page /Parent @pages /MediaBox [0 0 240 340] /Resources << /XObject << /Im @image >> >> /Contents @again >>"
        for again, size in ((b"q 180 0 0 120 0 0 cm /Im Do Q", (375, 250)), (b"q 0 50 -40 0 90 9 cm /Im Do Q", (250, 167))):
            data = plain(resourced(b"/XObject << /Im @image /Fm @form >>", b"q 24 0 0 16 0 0 cm /Im Do Q q 2 0 0 2 100 100 cm /Fm Do Q", dict(
                image=flat(image), form=form, second=second, again=core.stream(again), pages=b"<< /Type /Pages /Kids [@page @second] /Count 2 >>")))
            out = self.shrink(data, look=30)
            self.assertEqual(self.pictures["Im"][:2], size)
            self.assertGreater(far(self.seen(data, 1), self.seen(out, 1)), 30)

    def test_options_and_rights(self):
        data = pictured(flat(scene(400, 300)), self.PLACE % (96, 72))
        for options in (dict(Resolution=0), dict(LineResolution=-1), dict(Tolerance=.5), dict(Quality=0), dict(Quality=101)):
            self.edit(data, dict(Do="shrink", Shrink=options), fail="shrinking")
        self.edit(encrypted(4, -44 & ~8, data), dict(Do="shrink"), password="reader", fail="prohibit")
        for method in (2, 3, 4, 5):
            with self.subTest(method=method):
                out = self.edit(encrypted(method, -44, data), dict(Do="shrink"), password="owner")
                self.assertGreater(self.report[0]["Saved"], 0)
                with pymupdf.open(stream=out) as file:
                    self.assertTrue(file.authenticate("reader"))
                    self.assertGreater(far(self.seen(data), numpy.frombuffer(file[0].get_pixmap().samples, numpy.uint8).reshape(340, 240, 3)), 30)


def outline(*points):
    """The glyph of a TrueType font that is a polygon."""
    across, up = zip(*points)
    steps = lambda values: b"".join(struct.pack(">h", b - a) for a, b in zip((0, *values), values))
    data = struct.pack(">5hHH", 1, min(across), min(up), max(across), max(up), len(points) - 1, 0) + b"\1" * len(points) + steps(across) + steps(up)
    return data + bytes(-len(data) % 4)


def composed(*parts):
    """The glyph that is made of others, each with its place."""
    data = struct.pack(">5h", -1, 0, 0, 600, 900)
    for i, (glyph, x, y) in enumerate(parts):
        data += struct.pack(">2H2h", 3 + (32 if i < len(parts) - 1 else 0), glyph, x, y)
    return data + bytes(-len(data) % 4)


# The letters A to Z have the glyphs 2 to 27. An accent and an A with it follow, and an X that only a table for the Macintosh knows.
ACCENT, ACCENTED, OTHER = 28, 29, 30
IDLE = {b"GPOS", b"GSUB", b"DSIG", b"kern", b"hdmx"}


def typeface(rights=0, wide=False):
    noise = numpy.random.RandomState(3)
    letter = lambda: outline(*((int(x), int(y)) for x, y in zip(noise.randint(50, 550, 40), noise.randint(0, 700, 40))))
    glyphs = [outline((50, 0), (550, 0), (550, 700), (50, 700)), b"", *(letter() for _ in range(26)), outline((250, 750), (300, 900), (350, 750)), composed((2, 0, 0), (ACCENT, 10, 0)), letter()]
    # 32, 65 to 90 and 193
    segments = [(32, 32, 1), (65, 90, 2), (193, 193, ACCENTED), (65535, 65535, 0)]
    columns = zip(*((last, first, (glyph - first) % 65536, 0) for first, last, glyph in segments))
    ends, starts, steps, offsets = (struct.pack(">4H", *c) for c in columns)
    words = struct.pack(">7H", 4, 48, 0, 8, 8, 2, 0) + ends + bytes(2) + starts + steps + offsets
    roman = bytearray(256)
    for code in (32, *range(65, 91)):
        roman[code] = OTHER if code == 88 else 1 if code == 32 else code - 63
    roman[231] = ACCENTED
    count, places = len(glyphs), [sum(map(len, glyphs[:i])) for i in range(len(glyphs) + 1)]
    bulk = lambda size: noise.bytes(size)
    return packed_font({
        b"cmap": struct.pack(">2H2HI2HI", 0, 2, 1, 0, 20, 3, 1, 282) + struct.pack(">3H", 0, 262, 0) + roman + words,
        b"glyf": b"".join(glyphs),
        b"head": struct.pack(">4I2H16x4h2H3h", 65536, 0, 0, 0x5F0F3CF5, 0, 1000, 0, 0, 600, 900, 0, 8, 2, wide, 0),
        b"hhea": struct.pack(">I3hH4x3h10x2H", 65536, 800, -200, 0, 600, 0, 1, 0, 0, count)[:36].ljust(34, b"\0")[:34] + struct.pack(">H", count),
        b"hmtx": struct.pack(">Hh", 600, 0) * count,
        b"loca": b"".join(struct.pack(">I" if wide else ">H", p if wide else p // 2) for p in places),
        b"maxp": struct.pack(">I14H", 65536, count, 40, 1, 40, 2, 2, 0, 0, 0, 0, 0, 0, 2, 1),
        b"post": struct.pack(">I28x", 0x30000),
        b"OS/2": struct.pack(">HhHHH", 4, 600, 400, 5, rights) + bytes(86),
        b"name": struct.pack(">3H", 0, 0, 6),
        **{tag: bulk(3000) for tag in IDLE}})


def packed_font(parts):
    size = 12 + 16 * len(parts)
    power = len(parts).bit_length() - 1
    directory, data = struct.pack(">I4H", 65536, len(parts), 16 << power, power, 16 * len(parts) - (16 << power)), b""
    for tag, table in sorted(parts.items()):
        padded = table + bytes(-len(table) % 4)
        directory += struct.pack(">4s3I", tag, sum(struct.unpack(">%dI" % (len(padded) // 4), padded)) % 2 ** 32, size + len(data), len(table))
        data += padded
    return directory + data


def tables(font):
    """The tables of a font, whose sums are checked on the way."""
    found = {}
    for i in range(struct.unpack(">H", font[4:6])[0]):
        tag, total, at, length = struct.unpack(">4s3I", font[12 + 16 * i:28 + 16 * i])
        data = found[tag] = font[at:at + length]
        assert at % 4 == 0 and len(data) == length
        if tag == b"head":
            data = data[:8] + bytes(4) + data[12:]
        data += bytes(-length % 4)
        assert sum(struct.unpack(">%dI" % (len(data) // 4), data)) % 2 ** 32 == total, tag
    return found


def drawn_glyphs(font):
    """The glyphs that still have an outline, with it."""
    parts = tables(font)
    kind = ">I" if struct.unpack(">h", parts[b"head"][50:52])[0] else ">H"
    places = [p[0] * (1 if kind == ">I" else 2) for p in struct.iter_unpack(kind, parts[b"loca"])]
    return {i: parts[b"glyf"][a:b] for i, (a, b) in enumerate(zip(places, places[1:])) if b > a}


DESCRIPTOR = b"<< /Type /FontDescriptor /FontName /Shapes /Flags 32 /FontBBox [0 0 600 900] /ItalicAngle 0 /Ascent 800 /Descent -200 /CapHeight 700 /StemV 80 /FontFile2 @program %s >>"
SIMPLE = b"<< /Type /Font /Subtype /TrueType /BaseFont /Shapes /FirstChar 32 /LastChar 255 /Widths [" + b"600 " * 224 + b"] /Encoding /WinAnsiEncoding /FontDescriptor @details >>"
WIDE = b"<< /Type /Font /Subtype /Type0 /BaseFont /Shapes /Encoding /Identity-H /DescendantFonts [@inner] >>"
INNER = b"<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Shapes /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 600 /CIDToGIDMap %s /FontDescriptor @details >>"


class TestFontShrinking(Shrinking):
    def file(self, content, program=None, details=b"", parts=None, resources=b"", **more):
        program = program or typeface()
        extra = dict(simple=SIMPLE, wide=WIDE, inner=INNER % b"/Identity", details=DESCRIPTOR % details, program=core.stream(program.hex().encode() + b">", b"/Filter /ASCIIHexDecode /Length1 %d" % len(program)))
        data = resourced(b"/Font << /S @simple /W @wide >> " + resources, content, extra | (parts or {}), **more)
        self.program = program
        writer = pypdf.PdfWriter(clone_from=BytesIO(data))
        for item in writer._objects:
            if "/Length1" in item:
                item._data = zlib.compress(program)
                item[pypdf.generic.NameObject("/Filter")] = pypdf.generic.NameObject("/FlateDecode")
        out = BytesIO()
        writer.write(out)
        return out.getvalue()

    def cut(self, data, *steps, **options):
        out = self.shrink(data, *steps, look=99, **options)
        self.assertEqual(self.drawn(data).tobytes(), self.drawn(out).tobytes())
        self.assertEqual(self.findings(out) - self.findings(data), set())
        with pymupdf.open(stream=data) as old, pymupdf.open(stream=out) as new:
            self.assertEqual(old[0].get_text(), new[0].get_text())
            self.names, lengths = [], []
            for file in (old, new):
                x = next(x for x in range(1, file.xref_length()) if file.xref_get_key(x, "Length1")[0] == "int")
                font = file.xref_stream(x)
                lengths.append(len(file.xref_stream_raw(x)))
                self.assertEqual(int(file.xref_get_key(x, "Length1")[1]), len(font))
            for x in range(1, new.xref_length()):
                self.names += [new.xref_get_key(x, key)[1] for key in ("BaseFont", "FontName") if "Shapes" in new.xref_get_key(x, key)[1]]
        self.assertEqual(self.saved, lengths[0] - lengths[1])
        return font

    def test_a_font_keeps_the_letters_in_use(self):
        for wide in (False, True):
            with self.subTest(wide=wide):
                before = typeface(wide=wide)
                font = self.cut(self.file(b"BT /S 40 Tf 20 200 Td (AZX) Tj 0 -60 Td [(\\301) 20 (B)] TJ ET", before))
                old, new = tables(before), tables(font)
                self.assertEqual(old.keys() - new.keys(), IDLE)
                # What one of its tables says about a letter that readers find in another one stays as well.
                kept = {0, 2, 3, 2 + 23, 27, ACCENT, ACCENTED, OTHER}
                self.assertEqual(drawn_glyphs(font), {i: g for i, g in drawn_glyphs(before).items() if i in kept})
                self.assertEqual({t for t in new if new[t] != old[t]}, {b"glyf", b"loca", b"head"})
                self.assertEqual(sum(struct.unpack(">%dI" % (len(font) // 4), font)) % 2 ** 32, 0xB1B0AFBA)
                name, = set(self.names)
                self.assertRegex(name, r"^/[A-Z]{6}\+Shapes$")
        # Once more there is nothing left to do.
        out = self.shrink(self.file(b"BT /S 40 Tf 20 200 Td (AZX) Tj ET"))
        self.shrink(out)
        self.assertEqual((self.saved, self.report[0]["Steps"]), (0, []))

    def test_fonts_with_numbers_for_letters(self):
        # The numbers of the glyphs, and a table that leads from other numbers to them.
        mapping = b"".join(struct.pack(">H", i) for i in (0, 5, ACCENTED, 7, 1))
        listed = lambda *characters: bytes(sum(128 >> c % 8 for c in characters if c // 8 == i) for i in range(max(characters) // 8 + 1)).hex().encode()
        for way, codes, all_, parts in ((b"/Identity", b"<0002001D0001>", range(31), {}), (b"@map", b"<000200010004>", range(1, 5), dict(map=core.stream(mapping.hex().encode() + b">", b"/Filter /ASCIIHexDecode")))):
            with self.subTest(way=way):
                parts = dict(inner=INNER % way, set=core.stream(listed(*all_) + b">", b"/Filter /ASCIIHexDecode"), **parts)
                data = self.file(b"BT /W 40 Tf 20 200 Td " + codes + b" Tj ET", details=b"/CIDSet @set", parts=parts)
                font = self.cut(data)
                letters = {0, 2, ACCENT, ACCENTED} | ({5} if parts.get("map") else set())
                self.assertEqual(set(drawn_glyphs(font)), letters)
                # The other font that has the same program is one of them.
                self.assertEqual((len(self.names), len(set(self.names))), (4, 1))
                self.assertRegex(self.names[0], r"^/[A-Z]{6}\+Shapes$")
        # Two fonts can share a program.
        font = self.cut(self.file(b"BT /W 40 Tf 20 200 Td <0005> Tj /S 40 Tf (B) Tj ET"))
        self.assertEqual(set(drawn_glyphs(font)), {0, 3, 5})
        self.assertEqual(len(set(self.names)), 1)

    def test_what_draws_elsewhere_keeps_its_letters(self):
        text = b"BT /S 40 Tf 20 200 Td (A) Tj ET"
        form = lambda content, entries=b"", name=b"simple": core.stream(content, b"/Type /XObject /Subtype /Form /BBox [0 0 100 100] /Resources << /Font << /S @" + name + b" >> >> " + entries)
        inside = b"BT /S 40 Tf 10 10 Td (Q) Tj ET"
        cases = dict(
            comment=dict(parts=dict(look=form(inside)), entries=b"/Annots [<< /Type /Annot /Subtype /Stamp /Rect [20 20 120 120] /F 4 /AP << /N @look >> >>]"),
            mask=dict(content=b"q /G gs 0 0 240 340 re f Q " + text, resources=b"/ExtGState << /G << /SMask << /S /Alpha /G @look >> >> >>", parts=dict(look=form(inside, b"/Group << /S /Transparency >>"))),
            pattern=dict(content=b"/Pattern cs /P scn 0 0 240 100 re f " + text, resources=b"/Pattern << /P @look >>", parts=dict(
                look=core.stream(inside, b"/PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 60 60] /XStep 60 /YStep 60 /Resources << /Font << /S @simple >> >>"))),
            letter=dict(content=b"BT /T 40 Tf 20 100 Td (a) Tj ET " + text, resources=b"", parts=dict(
                drawn=b"<< /Type /Font /Subtype /Type3 /FontBBox [0 0 600 700] /FontMatrix [.001 0 0 .001 0 0] /CharProcs << /a @look >> /Encoding << /Differences [97 /a] >> /FirstChar 97 /LastChar 97 /Widths [600] /Resources << /Font << /S @simple >> >> >>",
                look=core.stream(b"600 0 0 0 600 700 d1 BT /S 900 Tf (Q) Tj ET"))))
        for name, case in cases.items():
            with self.subTest(name=name):
                content = case.pop("content", text)
                data = self.file(content, **case) if name != "letter" else self.file(content, resources=b"", parts=case["parts"] | dict(
                    page=b"<< /Type /Page /Parent @pages /MediaBox [0 0 240 340] /Resources << /Font << /S @simple /T @drawn >> >> /Contents @content >>"))
                font = self.cut(data)
                self.assertEqual(drawn_glyphs(font), drawn_glyphs(self.program))
                self.assertEqual(tables(self.program).keys() - tables(font).keys(), IDLE)
                self.assertEqual(set(self.names), {"/Shapes"})
        # A form that the page draws is not elsewhere.
        font = self.cut(self.file(b"q 1 0 0 1 20 20 cm /X Do Q " + text, resources=b"/XObject << /X @look >>", parts=dict(look=form(inside))))
        self.assertEqual(set(drawn_glyphs(font)), {0, 2, 2 + 16})

    def test_fonts_that_stay_as_they_are(self):
        text = b"BT /S 40 Tf 20 200 Td (A) Tj ET"
        form = b"/AcroForm << /Fields [] /DR << /Font << /Sh @simple >> >> /DA (/Sh 0 Tf 0 g) >>"
        for data, options in ((self.file(text, typeface(256)), {}), (self.file(text), dict(Fonts=False)), (self.file(text, catalog=form), {}), (self.file(text, b"\0\1\0\0" + bytes(400)), {})):
            self.shrink(data, **options)
            self.assertEqual((self.saved, self.report[0]["Steps"]), (0, []))
        # One whose name already says that letters are missing keeps it.
        data = self.file(text, parts=dict(simple=SIMPLE.replace(b"/Shapes", b"/ABCDEF+Shapes"), details=DESCRIPTOR.replace(b"/Shapes", b"/ABCDEF+Shapes") % b""))
        self.assertEqual(set(drawn_glyphs(self.cut(data))), {0, 2})
        self.assertEqual(set(self.names), {"/ABCDEF+Shapes"})
        back = self.edit(data, dict(Do="shrink"), dict(Do="undo"))
        with pymupdf.open(stream=back) as file:
            self.assertIn(self.program, [file.xref_stream(x) for x in range(1, file.xref_length()) if file.xref_is_stream(x)])


if __name__ == "__main__":
    unittest.main()
