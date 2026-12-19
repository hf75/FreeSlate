"""Annex F.4. One logical page, two genuine embedded file streams."""
import struct
import unittest

import test_pdf as core
import test_validation as diag
import test_linearization_hints as hints


def attached(modern=False, *, typed=True, entries=2, mixed=False, shared=False):
    def obj(number, value):
        return b"%d 0 obj\n" % number + value + b"\nendobj\n"

    def spec(name, number):
        return (b"<< /Type /Filespec /F (%s.txt) /UF (%s.txt) /EF << /F %d 0 R /UF %d 0 R >> >>"
                % (name, name, number, number))

    def attachment(name, number):
        keys = (b"/Type /EmbeddedFile " if typed else b"") + b"/Subtype /text#2Fplain /Params << /Size 1 >>"
        return obj(number, core.stream(name, keys))

    tree, a = (2, 1) if shared else (1, 5)
    directory = [
        obj(tree, b"<< /Type /Pages /Count 1 /Kids [9 0 R] >>"),
        obj(tree + 1, b"<< /Names [(a.txt) %d 0 R (b.txt) %d 0 R] >>" % (tree + 2, tree + 3)),
        obj(tree + 2, spec(b"a", a)), obj(tree + 3, spec(b"b", 6))]
    files = [attachment(b"a", a), attachment(b"b", 6)]
    rest = files[:1] + directory + files[1:] if shared else directory + files
    page = obj(9, b"<< /Type /Page /Parent %d 0 R /MediaBox [0 0 120 90] "
                  b"/Resources << >> /Contents 10 0 R >>" % tree)
    program = obj(10, core.stream(core.RED))
    size = len(page) + len(program)
    positions = [0] * 12
    main = end = length = total = 0

    for _ in range(5):
        body = bytearray(core.HEADER if not modern else core.HEADER.replace(b"1.7", b"2.0"))

        def put(number, value):
            positions[number] = len(body)
            body.extend(value)

        def rows(first, count):
            return b"".join(b"%010d 00000 n \n" % x for x in positions[first:first + count])

        params = b"<< /Linearized 1 /L %010d /H [%010d %010d] /O 9 /E %010d /N 1 /T %010d /P 0 >>"
        put(7, obj(7, params % (total, positions[11], length, end, main + 8)))
        front = len(body)
        body += b"xref\n7 5\n" + rows(7, 5)
        body += (b"trailer\n<< /Size 12 /Root 8 0 R /ID [<11223344556677889900aabbccddeeff>"
                 b" <11223344556677889900aabbccddeeff>] /Prev %010d >>\n" % main)
        put(8, obj(8, b"<< /Type /Catalog /Pages %d 0 R /Names << /EmbeddedFiles %d 0 R >> >>"
                   % (tree, tree + 1)))
        first = len(body)
        packet = struct.pack(">IIHIHIHIHHHHH", 2, first, 0, size, 0, len(page), 0, len(program), 0, 0, 1, 0, 1)
        fields = b"/S %d " % len(packet)
        if shared:
            packet += struct.pack(">IIIIHIH", 1, first + size, 1, 2, 1, 0, 16)
            packet += hints.column(16, [size, len(files[0])]) + b"\x00\x80"
        else:
            packet += struct.pack(">IIIIHIH", 0, 0, 1, 1, 1, size, 0) + b"\x00\x80"
        if entries:
            fields += b"/B %d " % len(packet)
            # The first stream can live entirely in shared group 1. In
            # that case group 6 is the first local stream in this table.
            local = 6 if shared else 5
            offset = first + size + sum(map(len, rest[:local - 1]))
            packet += struct.pack(">IIIHHHH", local, offset, entries, 3, 1, 8, 1)
            packet += hints.column(3, [a, 6][:entries])
            packet += hints.column(1, [int(not shared), 1][:entries])
            packet += hints.column(8, [0 if shared else len(files[0]), len(files[1])][:entries])
            packet += hints.column(1, [int(shared or mixed), 0][:entries])
            if shared or mixed:
                packet += hints.column(1, [1 if shared else 0])
        hint = obj(11, core.stream(packet, fields))
        length = len(hint)
        put(11, hint)
        put(9, page)
        put(10, program)
        end = len(body)
        for i, value in enumerate(rest, 1):
            put(i, value)
        main = len(body)
        body += b"xref\n0 7\n0000000000 65535 f \n" + rows(1, 6)
        body += b"trailer\n<< /Size 7 >>\nstartxref\n%d\n%%%%EOF\n" % front
        total = len(body)
    return bytes(body)


class TestLinearEmbeddedFiles(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate
    call = hints.TestLinearizedHints.call

    def test_linearized_each_embedded_stream_has_an_entry(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                data = attached(modern, typed=not modern)
                self.validate(data)
                groups = self.call("hints")["EmbeddedFiles"]
                self.assertEqual([x["StreamObject"] for x in groups], [5, 6])
                for i, record in zip((5, 6), groups):
                    group = record["Group"]
                    self.assertEqual((group["FirstObject"], group["ObjectCount"]), (i, 1))
                    self.assertTrue(data[group["Offset"]:].startswith(b"%d 0 obj\n" % i))
                # Both F and UF select the same stream. The stream type is
                # optional and a second file needs its own table entry.
                partial = attached(modern, typed=not modern, entries=1)
                issue = self.validate(partial, "LinearEmbeddedHint")["LinearEmbeddedHint"]
                self.assertEqual(issue["ObjectNumber"], 6)
                self.assertEqual(issue["Clause"], "F.4.7" if modern else "F.4.6")
                self.validate(attached(modern, entries=0), "LinearMissingTable")

    def test_linearized_embedded_stream_can_be_entirely_shared(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                data = attached(modern, shared=True)
                self.validate(data)
                packet = self.call("hints")
                shared, local = packet["EmbeddedFiles"]
                self.assertIsNone(shared["Group"])
                self.assertEqual(shared["SharedIds"], [1])
                entry = packet["SharedGroups"][1]
                self.assertEqual((shared["StreamObject"], entry["FirstObject"]), (1, 1))
                self.assertTrue(data[entry["Offset"]:].startswith(b"1 0 obj\n"))
                self.assertEqual((local["StreamObject"], local["Group"]["FirstObject"]), (6, 6))

    def test_linearized_embedded_group_cannot_mix_local_and_shared(self):
        for modern in (False, True):
            with self.subTest(modern=modern):
                self.validate(attached(modern, mixed=True), "LinearizationHintTable")
                self.call("hints", status=1)
