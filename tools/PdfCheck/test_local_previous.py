"""ISO 32000-1 Table 15. Use only a revision's own anchored addresses."""
import struct
import unittest
import zlib

import test_pdf as core
import test_document as doc
import test_validation as diag
import test_revisions as revisions
from test_file_syntax import IDS, appendix
from test_rotation_revision import startxref


def local_hybrid(modern=False, *, flate=False, holder="supplement", value=None, slot=1,
                 first=8, extra=b"", direct=False, indirect_length=False):
    data, positions = core.objects({1: core.CATALOG, 2: core.PAGES, 3: doc.page(b"/Resources << >>"),
                                    4: core.stream(core.RED)})
    body = bytearray(data.replace(b"%PDF-1.7", b"%PDF-2.0", 1) if modern else data)
    fields = b"/Size 9 /Root 1 0 R" + (b" " + IDS if modern else b"")
    visible = b"".join(b"%010d 00000 n \n" % positions[i] for i in range(1, 5))
    initial = len(body)
    body += b"xref\n0 9\n0000000000 65535 f \n" + visible + b"0000000000 65535 f \n" * 4
    body += b"trailer\n<< " + fields + b" >>\nstartxref\n%d\n%%%%EOF\n" % initial
    # Rewrite the four visible objects, so the classic reader can open the
    # new document without consulting any hidden rows or the previous table.
    live = []
    for i, body_part in enumerate((doc.catalog(b"/PageLayout /SinglePage"),
                                   core.PAGES.replace(b"/Count 1", b"/Count 1 /Rotate 0"),
                                   doc.page(b"/Resources << >> /Rotate 180"),
                                   core.stream(b"0 1 0 rg 0 0 120 90 re f")), 1):
        live.append(len(body))
        body += b"%d 0 obj\n" % i + body_part + b"\nendobj\n"
    visible = b"".join(b"%010d 00000 n \n" % at for at in live)
    number = 9 if holder == "table" else 5
    if number == 9:
        fields = fields.replace(b"/Size 9", b"/Size 10")
    # Slot zero is deliberately a different integer. The offset in slot
    # one must be fetched by object number and by index in this exact save.
    payload = b"8 0 7 3 17 " + (str(initial).encode() if value is None else value)
    attributes = b"/Type /ObjStm /N 2 /First %d " % first + extra
    if flate == "chain":
        attributes += b" /Filter [/ASCIIHexDecode /FlateDecode] /DecodeParms [null << /Predictor 1 >>]"
        payload = zlib.compress(payload).hex().encode() + b">"
    elif flate:
        attributes += b" /Filter /FlateDecode"
        payload = zlib.compress(payload)
    stream = core.stream(payload, attributes)
    if indirect_length:
        if number != 9:
            raise ValueError("This length is in the classic table.")
        fields = fields.replace(b"/Size 10", b"/Size 11")
        length_offset = len(body)
        body += b"10 0 obj\n%d\nendobj\n" % len(payload)
        stream = stream.replace(b"/Length %d" % len(payload), b"/Length 10 0 R", 1)
    container = len(body)
    body += b"%d 0 obj\n" % number + stream + b"\nendobj\n"
    supplement = len(body)
    rows = [(1, supplement, 0), (2, number, slot), (2, number, 0)]
    if holder == "supplement":
        rows.insert(0, (1, container, 0))
    packet = b"".join(struct.pack(">BIH", *row) for row in rows)
    keys = b"/Type /XRef /W [1 4 2] /Index [%d %d] " % (9 - len(rows), len(rows))
    body += b"6 0 obj\n" + core.stream(packet, keys + fields) + b"\nendobj\n"
    latest = len(body)
    # The catalog and its mandatory children remain available locally to
    # readers of the classic view independently of any compressed object.
    body += b"xref\n1 4\n" + visible
    if holder == "table":
        body += b"9 1\n%010d 00000 n \n" % container
    if indirect_length:
        body += b"10 1\n%010d 00000 n \n" % length_offset
    prev = str(initial).encode() if direct else b"7 0 R"
    body += b"trailer\n<< " + fields + b" /Prev " + prev + b" /XRefStm %d >>\n" % supplement
    body += b"startxref\n%d\n%%%%EOF\n" % latest
    return bytes(body), initial


def circular():
    """Only the still-unknown older table contains a row for object 5."""
    data, offsets = core.objects({1: core.CATALOG, 2: core.PAGES, 3: doc.page(b"/Resources << >>"),
                                  4: core.stream(core.RED), 5: b"0000000000"})
    initial = len(data)
    original = data.replace(b"5 0 obj\n0000000000", b"5 0 obj\n%010d" % initial)
    original += b"xref\n0 6\n0000000000 65535 f \n"
    original += b"".join(b"%010d 00000 n \n" % offsets[i] for i in range(1, 6))
    original += b"trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % initial
    latest = appendix(original, [(1, doc.catalog(b"/PageLayout /SinglePage")),
                                 (2, core.PAGES.replace(b"/Count 1", b"/Count 1 /Rotate 0")),
                                 (3, doc.page(b"/Resources << >> /Rotate 180")),
                                 (4, core.stream(b"0 1 0 rg 0 0 120 90 re f"))])
    return latest.replace(b"/Prev %d" % initial, b"/Prev 5 0 R")


class TestLocalPrevious(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = diag.TestValidation.validate
    history = revisions.TestRevisions.history

    def test_hybrid_previous_reads_the_exact_local_member(self):
        for options in ({}, dict(flate=True), dict(flate="chain"),
                        dict(holder="table", flate=True, indirect_length=True)):
            with self.subTest(options=options):
                data, initial = local_hybrid(**options)
                self.validate(data)
                self.assertFalse(self.report["Recovered"])
                self.assertEqual(self.render(data), (0, 255, 0))
                before, after = self.history(data)["Revisions"]
                self.assertEqual(before["CrossReferenceOffset"], initial)
                self.assertEqual(after["CrossReferenceOffset"], startxref(data))

    def test_hybrid_previous_keeps_the_pdf20_direct_requirement(self):
        for modern in (False, True):
            self.validate(local_hybrid(modern, direct=True)[0])
        data, initial = local_hybrid(True, flate=True)
        self.validate(data, "TrailerOffset")
        self.assertFalse(self.report["Recovered"])
        self.assertEqual(self.report["RevisionCount"], 2)
        self.assertEqual(self.history(data)["Revisions"][0]["CrossReferenceOffset"], initial)

    def test_hybrid_previous_ignores_a_more_recent_redefinition(self):
        data, initial = local_hybrid()
        changed = appendix(data, [(7, b"0")], size=9)
        self.validate(changed)
        self.assertFalse(self.report["Recovered"])
        expected = [initial, startxref(data), startxref(changed)]
        self.assertEqual([x["CrossReferenceOffset"] for x in self.history(changed)["Revisions"]], expected)

    def test_hybrid_previous_rejects_bad_slot_and_circular_dependencies(self):
        for options in (dict(holder="missing"), dict(slot=0), dict(first=7),
                        dict(value=b"12 34"), dict(value=b"1.0"), dict(value=b"4 0 R")):
            with self.subTest(options=options):
                self.validate(local_hybrid(**options)[0], "TrailerOffset")
                self.assertEqual(self.report["RevisionCount"], 1)
        self.validate(local_hybrid()[0].replace(b"/Prev 7 0 R", b"/Prev 7 1 R"), "TrailerOffset")
        self.validate(circular(), "TrailerOffset")
        self.assertFalse(self.report["Recovered"])
        self.assertEqual(self.report["RevisionCount"], 1)

    def test_hybrid_previous_requires_an_unambiguous_supplement(self):
        data, _ = local_hybrid()
        at = startxref(data)
        # Present a different live definition of 7 in the same classic
        # section. Neither candidate is used to infer the revision chain.
        conflict = b"7 0 obj\n0\nendobj\n"
        table = data[at:].replace(b"trailer", b"7 1\n%010d 00000 n \ntrailer" % at, 1)
        table = table.replace(b"startxref\n%d" % at, b"startxref\n%d" % (at + len(conflict)), 1)
        self.validate(data[:at] + conflict + table, "TrailerOffset")
        self.assertEqual(self.report["RevisionCount"], 1)
        # The ordinary reader can recover the xref packet by looking for
        # its terminator. A repaired extent cannot anchor an indirect Prev.
        broken = data.replace(b"6 0 obj\n<< /Length 28 ", b"6 0 obj\n<< /Length 11 ", 1)
        self.assertNotEqual(data, broken)
        self.validate(broken, "StreamLength", "TrailerOffset")
        self.assertFalse(self.report["Recovered"])
        self.assertEqual(self.report["RevisionCount"], 1)
        # A one-byte cut instead leaves a NUL before endstream. The parser
        # consumes 27 bytes, so this packet is short and cannot even be read.
        short = data.replace(b"6 0 obj\n<< /Length 28 ", b"6 0 obj\n<< /Length 27 ", 1)
        self.validate(short, "CrossReferenceLength", "RecoveredIndex")
        self.assertTrue(self.report["Recovered"])
        self.assertEqual(self.report["RevisionCount"], 0)
