"""Declarations, end markers, and byte consumers of image compression filters."""
import base64
import hashlib
import io
import json
import struct
import subprocess
import unittest
import zlib

from PIL import Image
import test_pdf as core
import test_document as basic
import test_jbig as jb
from test_validation import base


def gray(raw, codec):
    with io.BytesIO() as tmp:
        Image.frombytes("L",(len(raw),1),raw).save(tmp,codec,quality=100,subsampling=0)
        data = tmp.getvalue()
    with Image.open(io.BytesIO(data)) as check:
        assert check.tobytes() == raw
    return data


def attachment(modern, data, attrs):
    return base(extra={
        1: basic.catalog(b"/Names << /EmbeddedFiles << /Names [(x) 5 0 R] >> >>"),
        5: b"<< /Type /Filespec /F (x) /UF (x) /EF << /F 6 0 R /UF 6 0 R >> >>",
        6: core.stream(data, b"/Type /EmbeddedFile /Subtype /application#2Foctet-stream " + attrs)
    },v20=modern)


def painted(modern, data, attrs, width=1, height=1, depth=8, *, background=b""):
    props = (b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray /Width %d /Height %d "
             b"/BitsPerComponent %d " % (width,height,depth))
    return base(background+b"q 120 0 0 90 0 0 cm /A Do Q", {
        3: basic.page(b"/Resources << /XObject << /A 5 0 R >> >>"),
        5: core.stream(data,props+attrs)
    },v20=modern)


class TestFilterPipelines(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = basic.TestDocument.inspect

    def report(self,source,*required,code=None):
        self.source.write_bytes(source)
        proc = core.probe("validate", self.source, timeout=35)
        report = json.loads(proc.stdout)
        self.assertNotIn(b"secret-stage",proc.stdout)
        self.assertEqual(self.source.read_bytes(),source)
        self.assertFalse(report["Recovered"])
        self.assertEqual(proc.returncode,int(bool(required)) if code is None else code,report["Issues"])
        findings = {i["Code"]:i for i in report["Issues"]}
        self.assertLessEqual(set(required),set(findings),report["Issues"])
        return report["Filters"]

    def pixel(self,source,value):
        self.source.write_bytes(source)
        proc = subprocess.run([*core.CHECK,"render",self.source,self.out,"72","1"],capture_output=True,timeout=35)
        self.assertEqual(proc.returncode,0,proc.stderr)
        with Image.open(self.out/"page-1.png") as image:
            self.assertEqual(image.convert("RGB").getpixel((60,45)),(value,)*3)

    def test_dct_terminal_bytes_and_intermediate_stages(self):
        for modern in (False,True):
            for pixels,suffix,expected in [(b"x",b"",b"x"),(b"41>",b" /ASCIIHexDecode",b"A"),
                                           (b"\x00*\x80",b" /RunLengthDecode",b"*")]:
                raw = gray(pixels,"JPEG")
                data = attachment(modern,raw,b"/Filter [/DCTDecode"+suffix+b"]")
                info = self.report(data)
                self.assertEqual(info["Stages"]["DCTDecode"],1)
                item, = self.inspect(data)["Attachments"]
                self.assertEqual(item["Hash"],hashlib.sha256(expected).hexdigest().upper())
            raw = gray(b"41>","JPEG")
            data = painted(modern,base64.a85encode(raw)+b"~>",
                           b"/Filter [/ASCII85Decode /DCTDecode /ASCIIHexDecode] "
                           b"/DecodeParms [null << /ColorTransform 0 >> null]")
            self.report(data)
            self.pixel(data,65)
            self.report(attachment(modern,raw+b"extra",b"/Filter /DCTDecode"),"FilterTrailingData")
            self.report(attachment(modern,raw,b"/Filter [/DCTDecode /FlateDecode]"),"FlateData")
            self.report(attachment(modern,b"notjpeg",b"/Filter /DCTDecode"),"ImageFilterData","DctFrame")

    def test_jpx_stage_uses_its_own_reference_grid(self):
        raw = gray(b"3090>","JPEG2000")
        for modern in (False,True):
            attrs = b"/Filter [/JPXDecode /ASCIIHexDecode]"
            data = painted(modern,raw,attrs,width=2)
            self.report(data)
            data = painted(modern,gray(b"41>","JPEG2000"),attrs)
            self.pixel(data,65)
            self.report(attachment(modern,raw,attrs),"JpxFilterOwner")
            self.report(painted(modern,raw[:-14],attrs,width=2),"ImageFilterData")

    def test_jbig_intermediate_grid_and_last_stripe(self):
        # A white 8 by 1 bitmap is FF. Eight vertical(0) T.6 codes then
        # describe an independent 1 by 8 image.
        attrs = (b"/Filter [/JBIG2Decode /CCITTFaxDecode] "
                 b"/DecodeParms [null << /K -1 /Columns 1 /Rows 8 /EndOfBlock false >>]")
        striped = jb.segment(3,48,struct.pack(">IIIIBH",8,0xffffffff,0,0,0x40,0x8001))
        last = jb.segment(4,50,struct.pack(">I",0))
        for modern in (False,True):
            for source in (jb.page(8,1),striped+last):
                data = painted(modern,source,attrs,height=8,depth=1)
                self.report(data)
                self.pixel(data,255)
            self.report(painted(modern,striped,attrs,height=8,depth=1),"ImageFilterData")

    def test_later_stages_do_not_hide_earlier_damage(self):
        for modern in (False,True):
            def hidden(raw,params):
                return base(extra={5:core.stream(raw,params)},v20=modern)
            stats = self.report(hidden(b"z~>",b"/Filter [/ASCII85Decode /FlateDecode /secret-stage]"),
                                "FlateData","UnknownFilter")
            self.assertEqual((stats["UnknownStages"],stats["Cascades"],stats["LongestChain"]),(1,1,3))
            self.assertEqual(stats["Stages"],{"ASCII85Decode":1,"FlateDecode":1})
            self.report(hidden(b"more",b"/Filter [/secret-stage /DCTDecode /FlateDecode] "
                               b"/DecodeParms [null << /ColorTransform 2 >> << /Predictor 3 >>]"),
                        "UnknownFilter","DctColorTransform","PredictorValue")
            self.report(hidden(b"more",b"/Filter [/secret-stage /JBIG2Decode /CCITTFaxDecode] "
                               b"/DecodeParms [null << /JBIG2Globals 1 >> << /Rows -1 >>]"),
                        "UnknownFilter","jbig2.globals","FaxParameters")
            self.report(hidden(b"",b"/Filter /secret-stage"),"UnknownFilter",code=3)
            self.report(hidden(b"",b"/Filter /Crypt /DecodeParms << /Name /Missing /Type /Other >>"),
                        "CryptFilterName","CryptParameterType")
            self.report(hidden(b"",b"/F (x) /FFilter /Crypt /FDecodeParms << /Name /Some >>"),
                        "ExternalCrypt","ExternalStream")

    def test_singleton_indirection_and_chain_limit(self):
        for modern in (False,True):
            attrs = b"/Filter 6 0 R /DecodeParms 7 0 R"
            for parms in (b"<< /Predictor 1 >>",b"[<< /Predictor 1 >>]"):
                data = base(extra={5:core.stream(zlib.compress(b"test"),attrs),
                                   6:b"[8 0 R]",7:parms,8:b"/FlateDecode"},v20=modern)
                self.report(data)
            self.report(base(extra={5:core.stream(b"",b"/Filter [] /DecodeParms []")},v20=modern))
            for n in (16,17):
                attrs = b"/Filter ["+b"/FlateDecode "*n+b"]"
                data = b"final"
                for _ in range(n):
                    data = zlib.compress(data)
                pdf = base(extra={5:core.stream(data,attrs)},v20=modern)
                stats = self.report(pdf) if n==16 else self.report(pdf,"ProcessingLimit",code=3)
                self.assertEqual((stats["LongestChain"],stats["OverLimit"]),(n,n-16))

    def test_inline_stage_restrictions_and_parameters(self):
        def inline(modern,key,parms=b"",raw=b"A"):
            return base(b"BI /W 1 /H 1 /CS /G /BPC 8 /L %d /F " % len(raw)+key+b" "+parms+
                        b" ID\n"+raw+b"\nEI",v20=modern)
        for modern in (False,True):
            raw = zlib.compress(b"A").hex().encode()+b">"
            stats = self.report(inline(modern,b"[/AHx /Fl]",b"/DP [null << /Predictor 1 >>]",raw))
            self.assertEqual((stats["InlineImages"],stats["Filtered"],stats["Cascades"]),(1,1,1))
            self.assertEqual(stats["Stages"],{"ASCIIHexDecode":1,"FlateDecode":1})
            self.report(inline(modern,b"[/AHx /Fl]",b"/DP [null]",raw),"FilterParameters")
            if modern:
                self.report(inline(True,b"/Crypt"),"content.inline.crypt")
            else:
                self.report(inline(False,b"/Crypt"))
            for codec,code in [(b"JBIG2Decode","jbig2"),(b"JPXDecode","jpx")]:
                self.report(inline(modern,b"[/"+codec+b" /Fl]"),"content.inline."+code)

    def test_ccitt_end_sequences_tolerance_and_tail(self):
        eol = "000000000001"
        for modern in (False,True):
            def fax(bits,params=b"",extra=b""):
                return base(extra={5:core.stream(jb.pack(bits)+extra,
                    b"/Filter /CCITTFaxDecode /DecodeParms << /Columns 8 "+params+b" >>")},v20=modern)
            white = "10011"
            self.report(fax(white+6*eol))
            self.report(fax(white),"FaxEOD")
            self.report(fax(white,b"/EndOfBlock false /Rows 8"))
            self.report(fax(white,b"/EndOfBlock false /Rows 1",b"\x00"),"FilterTrailingData")
            self.report(fax("1"+2*eol,b"/K -1"))
            self.report(fax("1"+2*eol,b"/K -1",b"\n"),"FilterTrailingData")
            for k in (1,2,17):
                tag = b"/EndOfLine true /K %d" % k
                self.report(fax(eol+"1"+white+eol+"01"+6*(eol+"1"),tag))
                self.report(fax(eol+"01"+6*(eol+"1"),tag),"FaxTags")
                self.report(fax(eol+"1"+white+6*eol,tag),"FaxTags")
            self.report(fax(white,b"/EndOfLine true"),"FaxData")
            self.report(fax(white,b"/K 1.0 /BlackIs1 1 /Rows -4"),"FaxParameters")
            self.report(fax(white,b"/EncodedByteAlign /No /DamagedRowsBeforeError -1"),"FaxParameters")

    def test_attachment_size_and_digest_use_final_expansion(self):
        for modern in (False,True):
            source=gray(b"41>","JPEG")
            def stored(expected):
                params=b"/Params << /CheckSum <"+hashlib.md5(expected).hexdigest().encode()+b"> /Size %d >>" % len(expected)
                return attachment(modern,source,b"/Filter /DCTDecode "+params)
            self.report(stored(b"41>"))
            self.report(stored(source),"attachment.checksumMismatch","attachment.sizeMismatch")

    def test_nonbyte_grid_repacked_before_next_stage(self):
        # The all-white 1-bit scan line produces the byte FF consumed
        # as eight separate T.6 vertical pass codes in the next stage.
        out=io.BytesIO()
        # An empty packet represents the DC level. Adjust the depth
        # and quantization exponent in the header and codestream together.
        Image.new("L",(8,1),128).save(out,"JPEG2000",num_resolutions=1)
        data=bytearray(out.getvalue())
        data[data.index(b"ihdr")+14]=0
        data[data.index(b"\xff\x51")+40]=0
        data[data.index(b"\xff\x5c")+5]=8
        strip=bytes(data)
        for modern in (False,True):
            attrs=(b"/Filter [/JPXDecode /CCITTFaxDecode] "
                   b"/DecodeParms [null << /K -1 /Columns 1 /Rows 8 /EndOfBlock false >>]")
            data=painted(modern,strip,attrs,height=8,depth=1)
            self.report(data)
            self.pixel(data,255)
