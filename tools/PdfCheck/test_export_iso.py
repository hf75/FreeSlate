"""Exercise the actual exported bytes independently of FreeSlate's parser."""
import json
import re
import subprocess
import unittest
from xml.etree import ElementTree

import test_pdf as core
import test_document as doc


class TestExportIso(unittest.TestCase):
    setUp = core.TestImport.setUp

    def export(self, data, version, dpi=72):
        self.source.write_bytes(data)
        cmd = [*core.CHECK, "render", self.source, self.out, str(dpi), "--export"]
        if version == "2.0":
            cmd.append("--pdf20")
        proc = subprocess.run(cmd, capture_output=True, timeout=30)
        self.assertEqual(proc.returncode, 0, proc.stderr.decode("utf8"))
        self.assertEqual(self.source.read_bytes(), data)
        path = self.out / "export.pdf"
        raw = path.read_bytes()
        self.assertTrue(raw.startswith(f"%PDF-{version}\n".encode() + b"%"))
        self.assertGreaterEqual(sum(c >= 128 for c in raw.split(b"\n", 2)[1]), 4)
        match = re.search(rb"startxref\n([0-9]+)\n%%EOF\n\Z", raw)
        self.assertIsNotNone(match)
        offset = int(match[1])
        table = raw[offset:match.start()]
        header = re.match(rb"xref\n0 ([0-9]+)\n", table)
        self.assertIsNotNone(header)
        count = int(header[1])
        entries = [table[header.end()+20*i:header.end()+20*i+20] for i in range(count)]
        trailer = table[header.end()+20*count:]
        self.assertTrue(trailer.startswith(b"trailer\n<<"))
        self.assertEqual(count, int(re.search(rb"/Size\s+(\d+)", trailer)[1]))
        self.assertNotIn(b"/Prev", trailer)
        self.assertRegex(trailer, rb"/ID\s*\[\s*<([A-F0-9]{32})>\s*<\1>\s*\]")
        self.assertRegex(entries[0], rb"^\d{10} 65535 f \n\Z")
        references = {}
        free = set()
        for i, entry in enumerate(entries):
            self.assertRegex(entry, rb"^\d{10} \d{5} [nf] \n\Z")
            at = int(entry[:10])
            if entry[17] == ord("f"):
                free.add(i)
            else:
                self.assertEqual(entry[11:16], b"00000")
                self.assertTrue(raw[at:].startswith(b"%d 0 obj\n" % i))
                references[i] = at
        p = 0
        while free:
            free.remove(p)
            p = int(entries[p][:10])
        self.assertEqual(0, p)
        objects = {}
        ordered = sorted(references.items(), key=lambda pair: pair[1])
        for (i, start), (_, end) in zip(ordered, ordered[1:] + [(0, offset)]):
            obj = raw[start:end]
            self.assertTrue(obj.rstrip().endswith(b"endobj"))
            objects[i] = obj
            if (stream := re.search(rb">>\s*stream\r?\n", obj)):
                length = int(re.search(rb"/Length\s+(\d+)", obj[:stream.start()])[1])
                self.assertRegex(obj[stream.end()+length:], rb"^\r?\n?endstream\s+endobj\s*\Z")
        root = objects[int(re.search(rb"/Root\s+(\d+) 0 R", trailer)[1])]
        self.assertIn(b"/Catalog", root)
        if version == "2.0":
            self.assertNotIn(b"/Info", trailer)
            packet = objects[int(re.search(rb"/Metadata\s+(\d+) 0 R", root)[1])]
            self.assertRegex(packet, rb"/Type\s*/Metadata")
            self.assertRegex(packet, rb"/Subtype\s*/XML")
            xml = ElementTree.fromstring(packet.split(b"stream\n", 1)[1].rsplit(b"\nendstream", 1)[0])
            self.assertEqual(xml.findtext(".//{http://ns.adobe.com/pdf/1.3/}Producer"), "FreeSlate")
            self.assertEqual(xml.findtext(".//{http://ns.adobe.com/pdf/1.3/}PDFVersion"), "2.0")
        else:
            info = objects[int(re.search(rb"/Info\s+(\d+) 0 R", trailer)[1])]
            self.assertIn(b"/Producer (FreeSlate)", info)
        for obj in objects.values():
            dictionary = obj.split(b"stream\n", 1)[0]
            self.assertNotIn(b"/StructParents", dictionary)
            if version == "2.0":
                self.assertNotIn(b"/ProcSet", dictionary)
        info = json.loads(subprocess.check_output([*core.CHECK, "inspect", path], timeout=30))
        self.assertEqual(info["Version"], version)
        self.assertEqual(info["Producer"], "FreeSlate")
        self.assertEqual(info["Warnings"], [])
        audit = core.probe("validate", path, timeout=30)
        self.assertEqual(audit.returncode, 0, audit.stdout or audit.stderr)
        report = json.loads(audit.stdout)
        self.assertTrue(report["Completed"])
        self.assertFalse(report["Recovered"])
        self.assertEqual(report["Issues"], [])
        self.assertEqual(report["PageCount"], report["PagesExamined"])
        return raw, info

    def test_export_header_trailer_page_tree(self):
        import pymupdf
        data = core.pdf(extra={
            2: b"<< /Type /Pages /Count 2 /Kids [3 0 R 5 0 R] /MediaBox [0 0 121.357 91.481] >>",
            5: b"<< /Type /Page /Parent 2 0 R /Rotate 90 /MediaBox [11 22 427.831 341.456] /Contents 4 0 R >>"})
        for version in ("1.7", "2.0"):
            with self.subTest(version=version):
                raw, info = self.export(data, version)
                self.assertEqual(info["PageCount"], 2)
                with pymupdf.open(stream=data, filetype="pdf") as source, pymupdf.open(stream=raw, filetype="pdf") as copy:
                    self.assertFalse(copy.is_repaired)
                    for a, b in zip(source, copy, strict=True):
                        self.assertAlmostEqual(a.rect.width, b.rect.width, places=3)
                        self.assertAlmostEqual(a.rect.height, b.rect.height, places=3)
                        self.assertEqual(a.get_pixmap().samples, b.get_pixmap().samples)

    def test_large_page_uses_scaled_units(self):
        import pymupdf
        data = core.pdf(b"1 0 0 rg 15900 0 100 90 re f",
                        {3: doc.page(b"/MediaBox [0 0 16000 90]")})
        for version in ("1.7", "2.0"):
            raw, info = self.export(data, version, dpi=9)
            self.assertEqual(info["Page"]["UserUnit"], 2)
            x, y, r, t = info["Page"]["MediaBox"]
            self.assertAlmostEqual((r - x) * 2, 16000, places=3)
            self.assertAlmostEqual((t - y) * 2, 90, places=3)
            with pymupdf.open(stream=raw, filetype="pdf") as copy:
                pix = copy[0].get_pixmap(matrix=pymupdf.Matrix(.125, .125))
                self.assertEqual(pix.pixel(1995, 5), (255, 0, 0))
                self.assertEqual(pix.pixel(995, 5), (255, 255, 255))

    def test_pdf20_masked_image_streams(self):
        import pymupdf
        data = core.pdf(b"q 100 0 0 80 10 5 cm /X Do Q", {
            3: doc.page(b"/Resources <</XObject <</X 5 0 R>> >>"),
            5: core.stream(bytes([255, 0, 0])*4, b"/Type /XObject /Subtype /Image /ColorSpace /DeviceRGB "
                           b"/Width 2 /Height 2 /BitsPerComponent 8 /SMask 6 0 R"),
            6: core.stream(bytes([0, 255, 255, 0]), b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray "
                           b"/Width 2 /Height 2 /BitsPerComponent 8")})
        raw, _ = self.export(data, "2.0")
        with pymupdf.open(stream=raw, filetype="pdf") as copy:
            pix = copy[0].get_pixmap()
            self.assertEqual(pix.pixel(25, 20), (255, 255, 255))
            self.assertEqual(pix.pixel(95, 20), (255, 0, 0))
