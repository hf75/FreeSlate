"""Supplied and embedded bytes for external streams, with no path resolution."""
import base64
import json
import os
import subprocess
import unittest
import zlib

from PIL import Image
import test_pdf as core
import test_document as basic
from test_validation import base
from test_security_iso import aes_stream, standard, secure, string


BLUE=b"0 0 1 rg 0 0 120 90 re f"
GREEN=b"0 1 0 rg 0 0 120 90 re f"
CHAIN=b"/FFilter [/ASCII85Decode /FlateDecode] /FDecodeParms [null << /Predictor 1 >>]"
FILE=b"/F (https://example.invalid/private-resource) "


def encode(data):
    return base64.a85encode(zlib.compress(data))+b"~>"


def outside(modern, extra=b"", local=core.RED, attrs=CHAIN):
    return base(extra={4:core.stream(local,FILE+attrs+b" "+extra)},v20=modern)


def embedded(modern, content=BLUE):
    return base(extra={
        4:core.stream(core.RED,b"/F 5 0 R /FFilter /FlateDecode"),
        5:b"<< /Type /Filespec /F (source.bin) /UF (source.bin) /EF << /F 6 0 R /UF 6 0 R >> >>",
        6:core.stream(zlib.compress(content).hex().encode()+b">",
                      b"/Type /EmbeddedFile /Filter /ASCIIHexDecode /Subtype /application#2Foctet-stream")
    },v20=modern)


class TestExternalStreams(unittest.TestCase):
    setUp=core.TestImport.setUp

    def invoke(self,data,*inputs,render=False,code=0,password=""):
        self.source.write_bytes(data)
        cmd=[*core.CHECK,"render",self.source,self.out,"72","1"] if render else [*core.CHECK,"validate",self.source]
        for i,(obj,generation,raw) in enumerate(inputs):
            target=self.out/f"data-{i}.bin"
            target.write_bytes(raw)
            cmd.extend(["--external",str(obj),str(generation),target])
        proc=subprocess.run(cmd,capture_output=True,timeout=40,env=dict(os.environ,FREESLATE_PDF_PASSWORD=password))
        self.assertEqual(self.source.read_bytes(),data)
        for i,(_,_,raw) in enumerate(inputs):
            self.assertEqual((self.out/f"data-{i}.bin").read_bytes(),raw)
        self.assertEqual(proc.returncode,code,proc.stderr+proc.stdout[:1600])
        if code==2:
            return
        self.assertNotIn(b"private-resource",proc.stdout)
        if render:
            with Image.open(self.out/"page-1.png") as image:
                return image.convert("RGB").getpixel((60,45))
        report=json.loads(proc.stdout)
        self.assertFalse(report["Recovered"])
        self.last=report
        return {issue["Code"]:issue for issue in report["Issues"]}

    def test_external_chain_no_implicit_fetch_or_fallback(self):
        for modern in (False,True):
            source=outside(modern,b"/Filter /FlateDecode")
            self.assertEqual(self.invoke(source,render=True),(255,255,255))
            self.assertIn("ExternalStream",self.invoke(source,code=3))
            self.assertFalse(self.invoke(source,(4,0,encode(BLUE))))
            self.assertEqual(self.invoke(source,(4,0,encode(BLUE)),render=True),(0,0,255))
            self.assertEqual(self.invoke(source,(4,0,encode(GREEN)),render=True),(0,255,0))
            issues=self.invoke(source,(4,0,encode(b"Q")),code=1)
            self.assertEqual(issues["content.graphics.end"]["ObjectNumber"],4)
            self.assertIn("FlateData",self.invoke(source,(4,0,b"z~>"),code=1))
            self.assertEqual(self.invoke(outside(modern,attrs=b""),(4,0,b""),render=True),(255,255,255))

    def test_exact_generation_and_no_override(self):
        for modern in (False,True):
            original=outside(modern)
            data=original.replace(b"4 0 R",b"4 2 R").replace(b"4 0 obj",b"4 2 obj")
            at=data.index(b" 00000 n ",data.index(b"xref")+len(b"xref\n0 5\n")+20*4)
            data=data[:at]+data[at:].replace(b"00000 n",b"00002 n",1)
            self.assertFalse(self.invoke(data,(4,2,encode(BLUE))))
            issues=self.invoke(data,(4,1,encode(BLUE)),code=3)
            self.assertIn("ExternalStreamBinding",issues)
            self.assertIn("ExternalStream",issues)
            self.assertIn("ExternalStreamBinding",self.invoke(base(v20=modern),(4,0,BLUE),code=3))
            self.invoke(original,(4,0,b""),(4,0,b""),code=2)
            self.invoke(original,(4,65535,b""),code=2)

    def test_multiple_independent_streams(self):
        for modern in (False,True):
            data=base(extra={3:basic.page(b"/Resources << >>").replace(b"4 0 R",b"[4 0 R 5 0 R]"),
                             4:core.stream(b"",FILE+CHAIN),
                             5:core.stream(b"",FILE+b"/FFilter /ASCIIHexDecode")},v20=modern)
            left,right=(4,0,encode(b"q 0 0 1 rg ")), (5,0,b"0 0 120 90 re f Q".hex().encode()+b">")
            self.assertFalse(self.invoke(data,right,left))
            self.assertEqual(self.invoke(data,left,right,render=True),(0,0,255))
            self.assertIn("ASCIIHexEOD",self.invoke(data,left,(5,0,right[2][:-1]),code=1))

    def test_embedded_file_before_external_pipeline(self):
        for modern in (False,True):
            source=embedded(modern)
            self.assertFalse(self.invoke(source))
            self.assertEqual(self.invoke(source,render=True),(0,0,255))
            self.assertIn("ExternalStreamBinding",self.invoke(source,(4,0,zlib.compress(GREEN)),code=3))
            cyclic=base(extra={4:core.stream(b"",b"/F 5 0 R"),
                         5:b"<< /Type /Filespec /F (loop) /EF << /F 4 0 R >> >>"},v20=modern)
            self.assertIn("StreamDependency",self.invoke(cyclic,code=1))

    def test_external_data_does_not_inherit_pdf_encryption(self):
        config,key=standard("reader")
        path=string(aes_stream(key,b"private-resource"))
        original=secure(b"",{5:config},b"/F "+path+b" "+CHAIN)
        self.assertFalse(self.invoke(original,(4,0,encode(GREEN)),password="reader"))
        self.assertEqual(self.invoke(original,(4,0,encode(GREEN)),render=True,password="reader"),(0,255,0))
        data=secure(b"",{5:config,
                    6:b"<< /Type /Filespec /F "+path+b" /EF << /F 7 0 R >> >>",
                    7:core.stream(aes_stream(key,encode(BLUE)),b"/Type /EmbeddedFile")},
                    b"/F 6 0 R "+CHAIN)
        self.assertFalse(self.invoke(data,password="reader"))
        self.assertEqual(self.invoke(data,render=True,password="reader"),(0,0,255))

    def test_external_image_and_inactive_source_chain(self):
        for modern in (False,True):
            source=base(b"q 120 0 0 90 0 0 cm /A Do Q",extra={
                3:basic.page(b"/Resources << /XObject << /A 5 0 R >> >>"),
                5:core.stream(b"dummy",b"/Type /XObject /Subtype /Image /ColorSpace /DeviceRGB "
                     b"/BitsPerComponent 8 /Width 1 /Height 1 /Filter /RunLengthDecode "+FILE+CHAIN)
            },v20=modern)
            an_image=(5,0,encode(b"\x22\x99\xee"))
            self.assertFalse(self.invoke(source,an_image))
            info=self.last["Filters"]
            self.assertEqual((info["Streams"],info["Filtered"],info["SuppliedExternal"]),(2,1,1))
            self.assertEqual(info["Stages"],{"ASCII85Decode":1,"FlateDecode":1})
            self.assertEqual(self.invoke(source,an_image,render=True),(34,153,238))
            self.assertIn("FlateData",self.invoke(source,(5,0,b"z~>"),code=1))

    def test_external_detached_program_and_missing_input(self):
        for modern in (False,True):
            form=base(extra={5:core.stream(core.RED,b"/Type /XObject /Subtype /Form /BBox [0 0 2 2] "
                                            b"/Resources << >> "+FILE+CHAIN)},v20=modern)
            self.assertFalse(self.invoke(form,(5,0,encode(GREEN))))
            self.assertIn("ExternalStream",self.invoke(form,code=3))
            self.assertEqual(self.last["Filters"]["UnavailableExternal"],1)
            bad=self.invoke(form,(5,0,encode(b"Q")),code=1)
            self.assertEqual(bad["content.graphics.end"]["ObjectNumber"],5)
            self.assertFalse(self.invoke(embedded(modern)))
            self.assertEqual(self.last["Filters"]["EmbeddedExternal"],1)

    def test_embedded_binding_cannot_be_bypassed_by_a_broken_entry(self):
        for modern in (False,True):
            source=base(extra={
                4:core.stream(b"",b"/F 5 0 R"),
                5:b"<< /Type /Filespec /F (source.bin) /UF (source.bin) /EF << /F 6 0 R >> >>",
                6:b"<< >>"
            },v20=modern)
            result=self.invoke(source,(4,0,BLUE),code=1)
            self.assertIn("ExternalStreamBinding",result)
            self.assertIn("ExternalStream",result)
            self.assertEqual(self.last["Filters"]["SuppliedExternal"],0)

    def test_external_stream_integrity_checked_after_decoding(self):
        import hashlib
        for modern in (False,True):
            prefix=b"/Type /EmbeddedFile /Subtype /application#2Foctet-stream "+FILE+CHAIN
            prefix+=b" /Params << /CheckSum <"+hashlib.md5(BLUE).hexdigest().encode()+b"> /Size %d >>" % len(BLUE)
            src=base(extra={
                1:basic.catalog(b"/Names << /EmbeddedFiles << /Names [(x) 5 0 R] >> >>"),
                5:b"<< /Type /Filespec /F (x) /UF (x) /EF << /F 6 0 R /UF 6 0 R >> >>",
                6:core.stream(b"ignored",prefix)
            },v20=modern)
            self.assertFalse(self.invoke(src,(6,0,encode(BLUE))))
            problems=self.invoke(src,(6,0,encode(b"tampered")),code=1)
            self.assertIn("attachment.checksumMismatch",problems)
            self.assertIn("attachment.sizeMismatch",problems)

    def test_external_chain_keeps_missing_input_distinct_from_empty_data(self):
        for modern in (False,True):
            source=base(extra={
                4:core.stream(b"",b"/F 5 0 R /FFilter /FlateDecode"),
                5:b"<< /Type /Filespec /F (source.bin) /UF (source.bin) /EF << /F 6 0 R /UF 6 0 R >> >>",
                6:core.stream(b"",b"/Type /EmbeddedFile /Subtype /application#2Foctet-stream "+FILE+
                              b"/FFilter /ASCIIHexDecode")
            },v20=modern)
            unavailable=self.invoke(source,code=3)
            self.assertIn("ExternalStream",unavailable)
            self.assertNotIn("FlateData",unavailable)
            self.assertNotIn("ASCIIHexEOD",unavailable)
            input=(6,0,zlib.compress(BLUE).hex().encode()+b">")
            self.assertFalse(self.invoke(source,input))
            self.assertEqual(self.invoke(source,input,render=True),(0,0,255))
            self.assertIn("FlateData",self.invoke(source,(6,0,b">"),code=1))
