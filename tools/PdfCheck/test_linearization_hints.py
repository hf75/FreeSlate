"""Annex F page groups, column packing, overflow and bounded range inputs."""
import json
import struct
import subprocess
import unittest
import zlib

import pymupdf
from PIL import Image

import test_pdf as core
from test_more import linearized


def column(width, values):
    bits = "".join(format(n, f"0{width}b") for n in values)
    return int(bits + "0" * (-len(bits) % 8), 2).to_bytes((len(bits) + 7) // 8, "big")


def linear(*, split=True, modern=True, fault="", compress=False, encryption=None, auxiliary=True, inherited=False):
    # Physical order 2, 1, 3. The second and third groups share form 5.
    def obj(i, value):
        return b"%d 0 obj\n" % i + value + b"\nendobj\n"

    def page(i, commands):
        d = (b"<< /Type /Page /Parent 6 0 R " + (b"" if inherited else box) + b"/Resources " +
             (b"<< >>" if i == 9 else b"<< /XObject << /F 5 0 R >> >>") +
             b" /Contents %d 0 R >>" % (i + 1))
        return [obj(i, d), obj(i + 1, core.stream(commands))]

    box = b"/MediaBox [0 0 120 90] "
    sections = [page(9, core.RED), page(1, b"/F Do"), page(3, b" " * 65536 + b"/F Do")]
    lengths = [sum(map(len, items)) for items in sections]
    form = obj(5, core.stream(b"0 1 0 rg 0 0 120 90 re f", b"/Subtype /Form /BBox [0 0 120 90] /Resources << >>"))
    tree = obj(6, b"<< /Type /Pages /Count 3 /Kids [1 0 R 9 0 R 3 0 R] " + (box if inherited else b"") + b">>")
    # Keep linearization fields and xref positions fixed across passes.
    places = [0] * 14
    security = b"/ID [<00112233445566778899aabbccddeeff><00112233445566778899aabbccddeeff>]" if modern and not auxiliary else b""
    if encryption:
        assert split
        security = b"/Encrypt 13 0 R /ID [<00112233445566778899aabbccddeeff><00112233445566778899aabbccddeeff>]"
    end = main = total = at = 0
    h1 = h2 = b""
    for _ in range(6):
        body = bytearray(core.HEADER.replace(b"1.7", b"2.0") if modern else core.HEADER)

        def append(i, value):
            places[i] = len(body)
            body.extend(value)

        def table(begin, count):
            return b"".join(b"%010d 00000 n \n" % x for x in places[begin:begin + count])

        h = b"%010d %010d" % (places[11], len(h1))
        if split:
            h += b" %010d %010d" % (places[12], len(h2))
        append(7, obj(7, b"<< /Linearized 1 /L %010d /H [%s] /O 9 /E %010d /N 3 /T %010d /P 1 >>" %
                      (total, h, end, main + 8)))
        prefix = len(body)
        amount = 5 + split + bool(encryption)
        body += b"xref\n7 %d\n" % amount + table(7, amount)
        body += b"trailer\n<< /Size %d /Root 8 0 R %s /Prev %010d >>\nstartxref\n0\n%%%%EOF\n" % (7 + amount, security, main)
        if encryption:
            append(13, obj(13, encryption))
        append(8, obj(8, b"<< /Type /Catalog /Pages 6 0 R >>"))
        at = len(body)
        first = at + (1 if fault == "offset" else 0)
        shared = at + sum(lengths)
        page_table = struct.pack(">IIHIHIHIHHHHH", 2, first, 33 if fault == "width" else 0,
                                 0, 17, 0, 8, 0, 17, 1, 2, 3, 4)
        page_table += column(17, lengths) + column(1, [0, 1, 1])
        page_table += column(2, [3 if fault == "id" else 1, 1]) + column(3, [0, 5])
        page_table += column(8, [len(item[0]) for item in sections])
        page_table += column(17, [len(item[1]) for item in sections])
        groups = struct.pack(">IIIIHIH", 5, shared, 1, 2, 1, 0, 16)
        groups += column(16, [lengths[0], len(form)]) + column(1, [0, 1]) + bytes(range(16)) + column(1, [1, 0])
        generic = struct.pack(">IIII", 6, shared + len(form), 1, len(tree))
        extra = generic + struct.pack(">IH", 1, 2) + column(2, [1])
        thumbnail = struct.pack(">IIIHIHIHIIII", 5, shared, 1, 2, len(form), 0, 1, 0, 0, 0, 0, 0) + column(2, [2])
        embedded = struct.pack(">IIIHHHH", 5, shared, 1, 3, 1, 8, 1)
        embedded += column(3, [5]) + column(1, [1]) + column(8, [len(form)]) + column(1, [0])
        hints = page_table
        fields = b""
        tables = [(b"S", groups)]
        if auxiliary:
            # Synthetic offsets for exercising individual table readers.
            # The page fixture has no thumbnail or embedded file of its own.
            tables.extend([(b"I", generic), (b"C", extra), (b"T", thumbnail), (b"B", embedded)])
        for name, value in tables:
            fields += b"/%s %d " % (name, len(hints))
            hints += value
        cut = 39 if split else len(hints)
        if fault == "short":
            hints = hints[:cut+2]

        def hint(i, packet, attributes):
            if compress:
                packet = zlib.compress(packet)
                attributes += b"/Filter /FlateDecode"
            return obj(i, core.stream(packet, attributes))

        h1 = hint(11, hints[:cut], fields)
        append(11, h1)
        for i, items in zip([9, 1, 3], sections):
            append(i, items[0])
            append(i + 1, items[1])
            if i == 9:
                end = len(body)
        append(5, form)
        append(6, tree)
        if split:
            h2 = hint(12, hints[cut:], b"/S 10 " if fault == "overflow" else b"")
            append(12, h2)
        main = len(body)
        body += b"xref\n0 7\n0000000000 65535 f \n" + table(1, 6)
        body += b"trailer\n<< /Size 7 >>\nstartxref\n%d\n%%%%EOF\n" % prefix
        total = len(body)
    return bytes(body)


class TestLinearizedHints(unittest.TestCase):
    setUp = core.TestImport.setUp

    def call(self, operation, *params, status=0):
        proc = subprocess.run([*core.CHECK, operation, self.source, *params], capture_output=True, timeout=30)
        self.assertEqual(proc.returncode, status, proc.stderr or proc.stdout[:300])
        return json.loads(proc.stdout) if not status else None

    def test_primary_overflow_and_shared_hint_columns(self):
        for split, modern, compress in [(False, False, False), (True, True, True), (True, False, False)]:
            data = linear(split=split, modern=modern, compress=compress)
            self.source.write_bytes(data)
            hints = self.call("hints")
            self.assertEqual(hints["Denominator"], 4)
            self.assertEqual(hints["FirstPageGroupCount"], 1)
            self.assertEqual([x["ObjectCount"] for x in hints["SharedGroups"]], [2, 1])
            self.assertEqual(hints["SharedGroups"][1]["Signature"], bytes(range(16)).hex().upper())
            for page, obj in zip(hints["Pages"], [1, 9, 3]):
                self.assertEqual(page["Group"]["FirstObject"], obj)
                self.assertEqual(page["Group"]["Offset"], data.index(b"\n%d 0 obj\n" % obj) + 1)
                self.assertEqual(page["Group"]["Offset"] + page["ContentOffset"],
                                 data.index(b"\n%d 0 obj\n" % (obj + 1)) + 1)
            self.assertEqual(hints["Pages"][2]["Numerators"], [5])
            self.assertEqual(hints["Pages"][0]["Group"]["SharedIds"], [1])

    def test_hint_document_thumbnail_and_embedded_tables(self):
        # Reuse known indexed intervals as table payloads to isolate binary
        # table decoding from thumbnail, form and attachment semantics.
        self.source.write_bytes(linear())
        tables = self.call("hints")
        self.assertEqual(tables["DocumentGroups"]["I"]["FirstObject"], 6)
        self.assertEqual(tables["DocumentGroups"]["C"]["SharedIds"], [1])
        self.assertEqual(tables["Thumbnails"][0]["Page"], 3)
        self.assertEqual(tables["EmbeddedFiles"][0]["StreamObject"], 5)
        self.assertEqual(tables["EmbeddedFiles"][0]["Group"]["FirstObject"], 5)

    def test_sparse_linearized_preview_preserves_logical_order(self):
        for split in (False, True):
            data = linear(split=split, compress=True)
            self.source.write_bytes(data)
            with pymupdf.open(stream=data, filetype="pdf") as control:
                self.assertFalse(control.is_repaired)
                for number in (1, 2, 3):
                    png = self.out / f"preview-{split}-{number}.png"
                    result = self.call("preview", png, str(number))
                    self.assertEqual(result["Number"], number)
                    if number != 3:
                        self.assertLess(result["BytesRead"], len(data) // 10)
                    with Image.open(png) as image:
                        self.assertEqual(image.convert("RGB").tobytes(), control[number - 1].get_pixmap().samples)

    def test_bad_hints_disable_later_preview_without_spoiling_first_page(self):
        for fault in ("width", "offset", "id", "short", "overflow"):
            with self.subTest(fault=fault):
                self.source.write_bytes(linear(fault=fault))
                self.call("hints", status=1)
                self.call("preview", self.out / "bad.png", "1", status=3)
                self.call("preview", self.out / (fault + ".png"), "2")
        self.source.write_bytes(linearized()[0])
        self.call("preview", self.out / "bad.png", "0", status=3)
        self.call("preview", self.out / "bad.png", "3", status=3)
