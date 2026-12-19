"""ISO 32000-2 7.5.2. Enclosing bytes are outside the PDF coordinate system."""
from io import BytesIO
import json
import re
import struct
import subprocess
import unittest
from unittest.mock import patch

from cryptography.hazmat.primitives.asymmetric import ec
import pypdf
import pymupdf as mu
import test_document as doc
import test_pdf as core
import test_revisions as revisions
import test_validation as validation
from test_rotation_revision import startxref
from test_signatures import signed


def stream_index():
    data, pos = core.objects({1:core.CATALOG,2:core.PAGES,3:doc.page(b"/Resources << >>"),
                              4:core.stream(core.RED)})
    pos[5] = at = len(data)
    rows = struct.pack(">BIH",0,0,65535) + b"".join(struct.pack(">BIH",1,pos[i],0) for i in range(1,6))
    head = b"/Type /XRef /Size 6 /Root 1 0 R /ID [<00112233445566778899aabbccddeeff> <00112233445566778899aabbccddeeff>] /W [1 4 2]"
    data.extend(b"5 0 obj\n" + core.stream(rows,head) + b"\nendobj\nstartxref\n%d\n%%%%EOF\n" % at)
    return bytes(data).replace(b"%PDF-1.7",b"%PDF-2.0")


def displaced(data, preamble):
    # A broken producer counts the surrounding bytes in the xref and startxref.
    n = len(preamble)
    data = re.sub(rb"(?m)^([0-9]{10}) 00000 n ",lambda m:b"%010d 00000 n "%(int(m[1])+n),data)
    return preamble+data.replace(b"startxref\n%d"%startxref(data),b"startxref\n%d"%(startxref(data)+n))


class TestPdfOrigin(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    inspect = doc.TestDocument.inspect
    validate = validation.TestValidation.validate
    history = revisions.TestRevisions.history

    def change(self, data, request=None, fail=False):
        self.source.write_bytes(data)
        dest = self.out / ("changed-%d.pdf" % len(list(self.out.glob("changed-*.pdf"))))
        command = self.out / "change.json"
        command.write_text(json.dumps({"Pages":[{"Page":1,"Rotation":90}]} if request is None else request))
        p = subprocess.run([*core.CHECK,"amend",self.source,dest,command],capture_output=True,timeout=60)
        self.assertEqual(self.source.read_bytes(),data)
        self.assertEqual(p.returncode,2 if fail else 0,p.stderr)
        if fail:
            self.assertFalse(dest.exists())
            return
        return dest.read_bytes()

    def test_header_relative_tables_and_streams(self):
        for kind,data in (("Table",validation.base(v20=True)),("Stream",stream_index())):
            at = startxref(data)
            # If addresses were absolute, this would land on a digit.
            digit = at - next(i for i in range(at-1,0,-1) if 48 <= data[i] <= 57)
            for head in (b"!"*digit, b"\xfe"*32769, b"%PDF-1.6\njunk\x00%PDF-invalid\n"+b"_"*2048):
                with self.subTest(kind=kind,pre=len(head)):
                    self.validate(head+data)
                    self.assertEqual(self.report["HeaderByteOffset"],len(head))
                    self.assertFalse(self.report["Recovered"])
                    info = self.inspect(head+data)
                    self.assertEqual((info["Version"],info["HeaderByteOffset"]),("2.0",len(head)))
                    save, = info["Revisions"]
                    self.assertEqual((save["CrossReferenceKind"],save["CrossReferenceOffset"],save["ByteLength"]),
                                     (kind,at,len(data)))

    def test_header_origin_after_version_selection(self):
        prefix = b"x"*2049
        self.validate(prefix+validation.base(),"HeaderOffset")
        self.change(prefix+validation.base(),fail=True)
        raised = validation.base(extra={1:doc.catalog(b"/Version /2.0")},v20=True).replace(b"%PDF-2.0",b"%PDF-1.7")
        self.validate(prefix+raised)
        self.assertEqual((self.report["HeaderVersion"],self.report["EffectiveVersion"]),("1.7","2.0"))
        absolute = displaced(validation.base(v20=True),b"surrounding data\n")
        self.validate(absolute,"HeaderOrigin")
        self.assertFalse(self.report["Recovered"])
        self.assertEqual(self.render(absolute),(255,0,0))
        self.change(absolute,fail=True)

    def test_binary_wrapper_does_not_require_a_binary_comment(self):
        plain = validation.base(v20=True).replace(b"%\x81\x82\x83\x84",b"%    ")
        self.assertTrue(plain.isascii())
        self.validate(b"\x9c\x00\xae"+plain)
        self.validate(b"\x9c\x00\xae"+plain.replace(b"%    ",b"%   \x82"),"BinaryMarker")

    def test_incremental_file_and_history_preserve_the_enclosure(self):
        prefix = b"container\n" + b"\x00" * 2048
        for data in (validation.base(v20=True),stream_index()):
            with self.subTest(size=len(data)):
                enclosed = prefix+data
                self.assertEqual(self.change(enclosed,{}),enclosed)
                saved = self.change(enclosed)
                self.assertTrue(saved.startswith(enclosed))
                body = saved[len(prefix):]
                history = self.history(saved,"--validate")
                self.assertEqual(history["HeaderByteOffset"],len(prefix))
                self.assertEqual([r["ByteLength"] for r in history["Revisions"]],[len(data),len(body)])
                self.assertEqual([r["CrossReferenceOffset"] for r in history["Revisions"]],
                                 [startxref(data),startxref(body)])
                self.assertTrue(all(r["HeaderByteOffset"]==len(prefix) and not r["Recovered"]
                                    for r in history["Validations"]))
                with mu.open(stream=body,filetype="pdf") as out:
                    self.assertEqual(out[0].rotation,90)
                    self.assertFalse(out.is_repaired)
                reader = pypdf.PdfReader(BytesIO(body),strict=True)
                self.assertEqual(reader.pages[0].rotation,90)
                for n,raw in enumerate((enclosed,saved),1):
                    target = self.out / ("revision-%d-%d.pdf"%(len(data),n))
                    p = subprocess.run([*core.CHECK,"extract-revision",self.source,str(n),target],
                                       capture_output=True,timeout=30)
                    self.assertEqual(p.returncode,0,p.stderr)
                    self.assertEqual(target.read_bytes(),raw)

    def test_signed_pdf_byte_ranges_start_at_percent(self):
        with patch.object(core,"HEADER",core.HEADER.replace(b"1.7",b"2.0")):
            data,_ = signed(ec.generate_private_key(ec.SECP256R1()))
        for prefix,body,expected in [(b"wrap",data,"Match"),(b"\xee"*2000,data,"Match"),
                (b"wrap",data.replace(core.RED,core.RED.replace(b"1 0 0",b"0 1 0")),"Mismatch")]:
            sig, = self.inspect(prefix+body)["Signatures"]
            self.assertEqual(sig["Integrity"],expected)
            self.assertTrue(sig["CoversCurrentFile"])
