"""Image byte grids, inline extent and passive colour checks across both editions."""
import json
import unittest
import zlib

import test_pdf as core
import test_document as basic
from test_validation import base


def image(data, width=1, height=1, space=b"/DeviceGray", depth=8, extra=b"", compress=False):
    entries = b"/Type /XObject /Subtype /Image /Width %d /Height %d " % (width,height)
    if space:
        entries += b"/ColorSpace " + space + b" "
    if depth is not None:
        entries += b"/BitsPerComponent %d " % depth
    if compress:
        entries += b"/Filter /FlateDecode "
        data = zlib.compress(data)
    return core.stream(data, entries+extra)


def hidden(modern, *objects, prefix=core.RED, page=b""):
    items = {n:obj for n,obj in enumerate(objects,5)}
    if page:
        items[3] = basic.page(page)
    return base(prefix,extra=items,v20=modern)


def inline(raw,attrs=b"",length=True):
    size = b" /L %d" % len(raw) if length else b""
    return b"BI /W 1 /H 1 /BPC 8 /CS /G " + attrs + size + b" ID\n" + raw + b"\nEI"


class TestImageSamples(unittest.TestCase):
    setUp = core.TestImport.setUp

    def audit(self, source, *expected, first=None, code=None):
        self.source.write_bytes(source)
        proc = core.probe("validate", self.source, timeout=40)
        report = json.loads(proc.stdout)
        self.assertEqual(self.source.read_bytes(),source)
        self.assertFalse(report["Recovered"])
        self.assertEqual(proc.returncode,int(bool(expected)) if code is None else code,report["Issues"])
        findings = {i["Code"]:i for i in report["Issues"]}
        self.assertLessEqual(set(expected),set(findings),report["Issues"])
        if first is not None:
            self.assertEqual(findings[expected[0]]["ObjectNumber"],first)
        return report["Images"]

    def test_packed_rows_count_bytes_and_ignore_pad_bits(self):
        for modern in (False,True):
            rows = []
            expected = 0
            for b in (1,2,4,8,16):
                for space,count in [(b"/DeviceGray",1),(b"/DeviceRGB",3),(b"/DeviceCMYK",4)]:
                    for compressed in (True,False):
                        size = ((b*count*5+7)//8)*7
                        rows.append(image(b"\xff"*size,5,7,space,b,compress=compressed))
                        expected += size
            info = self.audit(hidden(modern,*rows))
            self.assertEqual((info["Images"],info["Packed"],info["PackedBytes"],info["Unverified"]),(30,30,expected,0))
            for n in (3,5):
                self.audit(hidden(modern,image(b"\xff"*n,3,4,depth=1)), "ImageDataLength", first=5)
                self.audit(hidden(modern,image(bytes(n),1,2,depth=16,compress=True)), "ImageDataLength", first=5)

    def test_painted_and_unpainted_share_one_sample_inspection(self):
        for modern in (False,True):
            scope = b"/Resources << /XObject << /A 5 0 R /B 6 0 R >> >>"
            program = b"q 30 0 0 30 0 0 cm /A Do /A Do Q"
            a = image(b"\x23",extra=b"/Alternates [<< /Image 6 0 R >>] /Mask [14 15]")
            b = image(b"\x80",compress=True)
            result = self.audit(hidden(modern,a,b,prefix=program,page=scope))
            self.assertEqual((result["Images"],result["Packed"],result["ColorKeys"],result["Alternates"]),(2,2,1,1))
            for objects,number in [([image(b"xx"),b],5),([a,image(b"",compress=True)],6)]:
                self.audit(hidden(modern,*objects,prefix=program,page=scope),"ImageDataLength",first=number)

    def test_colour_space_definition_is_local_to_image_xobject(self):
        for modern in (False,True):
            aliases = b"/Resources << /ColorSpace << /C /DeviceGray >> >>"
            self.audit(hidden(modern,image(b"A",space=b"/C"),page=aliases),"color.family",first=5)
            self.audit(hidden(modern,image(b"A",space=b"/G")),"color.abbreviation")
            self.audit(hidden(modern,image(b"A",space=b"[/Indexed /DeviceRGB 1 <000000>]")),"color.indexed.lookup")
            self.audit(hidden(modern,image(b"A",space=b"[/CalGray << >>]")),"color.white")
            self.audit(hidden(modern,image(b"A",space=b"[/CalGray << /WhitePoint [.95 1 1.08] >>]")))
            self.audit(hidden(modern,image(b"A",space=b"6 0 R"),b"/DeviceGray"))
            resolved = inline(b"A").replace(b"/CS /G",b"/CS /C")
            self.audit(hidden(modern,prefix=resolved,page=aliases))

    def test_inline_size_polarity_and_sample_count(self):
        for modern in (False,True):
            self.audit(base(inline(b"A",length=False),v20=modern),*(("content.inline.missingLength",) if modern else ()))
            stream = inline(b"A")+b"\n"+inline(b"B")
            info = self.audit(base(stream,v20=modern))
            self.assertEqual((info["InlineOccurrences"],info["InlineInspections"]),(2,2))
            self.audit(base(inline(b"A",b"/D [1]"),v20=modern),"content.inline.decode")
            self.audit(base(inline(b"A",b"/D [1 0]"),v20=modern))
            self.audit(base(inline(b"A").replace(b"/CS /G",b"/CS [/I /G 1 <0f>]"),v20=modern),
                       "content.inline.palette")
            self.audit(base(inline(b"A").replace(b"/CS /G",b"/CS [/I /RGB 1 <000000ffffff>]"),v20=modern))
            mask = b"BI /W 1 /H 1 /IM true /D [0 2] /L 1 ID\n\xff EI"
            self.audit(base(mask,v20=modern),"content.inline.decode")
            self.audit(base(mask.replace(b"[0 2]",b"[1 0]"),v20=modern))
            payload = zlib.compress(b"AAA")
            self.audit(base(inline(payload,b"/F /Fl"),v20=modern),"content.inline.samples")
            if modern:
                self.audit(base(inline(b"A").replace(b"/L 1",b"/L 1.0"),v20=True),"content.inline.length")

    def test_filter_specific_sample_size(self):
        for modern in (False,True):
            self.audit(hidden(modern,image(b"\x00\x7f\x80",extra=b"/Filter /RunLengthDecode")))
            self.audit(hidden(modern,image(b"\x00\x7f\x80",depth=1,extra=b"/Filter /RunLengthDecode")),"image.byteDepth")
            fax = b"/Filter /CCITTFaxDecode /DecodeParms << /Columns 8 /Rows 1 /K -1 /EndOfBlock false >>"
            self.audit(hidden(modern,image(b"\x80",8,depth=1,extra=fax)))
            self.audit(hidden(modern,image(b"\x80",7,depth=1,extra=fax)),"image.faxColumns")
            self.audit(hidden(modern,image(b"\x80",8,depth=8,extra=fax)),"image.bilevel")
            self.audit(hidden(modern,image(b"\x80",8,depth=None,space=b"",extra=fax+b" /ImageMask true")))


    def test_unpainted_payload_limit_precedes_expansion(self):
        for modern in (False,True):
            for w,h in [(10001,4000),(100001,1),(1,100001)]:
                raw = image(b"invalid deflate",w,h,extra=b"/Filter /FlateDecode")
                summary = self.audit(hidden(modern,raw),"ImagePayloadLimit",code=3,first=5)
                self.assertEqual((summary["Packed"],summary["Unverified"]),(0,1))
