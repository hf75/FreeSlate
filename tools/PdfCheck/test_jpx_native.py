"""7.4.9. Compare the native JPX samples passed on to a subsequent byte filter."""
import struct
import unittest

from PIL import Image

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_jpx as jp
import test_jpx_more as boxes


def sample_table(raw,depths,*,signed=False,order=None):
    """Make an indexed codestream whose expanded rows equal the required bytes."""
    total = sum(depths)
    assert len(raw)%total==0
    patterns = {}
    indices = bytearray()
    for pos in range(0,len(raw),total):
        value = int.from_bytes(raw[pos:pos+total],"big")
        for bit in reversed(range(8)):
            sample = value>>(total*bit) & ((1<<total)-1)
            indices.append(patterns.setdefault(sample,len(patterns)))
    src = Image.frombytes("L",(8,len(raw)//total),bytes(indices))
    table = bytearray()
    order = order or list(range(len(depths)))
    for sample in patterns:
        for i in order:
            bits = depths[i]
            value = (sample>>sum(depths[i+1:])) & ((1<<bits)-1)
            if signed: value ^= 1<<(bits-1)
            table.extend(value.to_bytes((bits+7)//8,"big"))
    formats = [depths[i]-1+128*signed for i in order]
    data = boxes.palette(src,formats,len(patterns),bytes(table))
    if len(depths)==1:
        data = jp.replace_header(data,lambda h:h.replace(boxes.colr(16),boxes.colr(17)))
    if order!=sorted(order):
        defs = struct.pack(">H",len(order))+b"".join(struct.pack(">HHH",c,0,i+1) for c,i in enumerate(order))
        data = jp.replace_header(data,lambda h:h+jp.box(b"cdef",defs))
    return data


class TestJpxNative(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate

    def assert_rows(self,rows,second=b"ASCIIHexDecode"):
        count = len(rows)
        width = len(rows[0][1])
        fields = {}
        objects = []
        program = bytearray()
        for i,(jp2,expected) in enumerate(rows):
            assert len(expected)==width
            objects.append(b"/A%d %d 0 R" % (i,5+i))
            program += b"q %d 0 0 1 0 %d cm /A%d Do Q\n" % (width,89-i,i)
            attr = (b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray /Width %d /Height 1 "
                    b"/BitsPerComponent 8 /Filter [/JPXDecode /%s]" % (width,second))
            fields[5+i] = core.stream(jp2,attr)
        fields[3] = doc.page(b"/Resources << /XObject << "+
                             b" ".join(objects)+b" >> >>")
        for modern in (False,True):
            source = checks.base(bytes(program),fields,modern)
            self.validate(source)
            self.render(source)
            self.assertFalse(self.info["Warnings"])
            self.assertEqual(self.rgb.crop((0,0,width,count)).convert("L").tobytes(),b"".join(p for _,p in rows))

    def test_all_native_precisions_and_signed_values(self):
        rows = []
        for signed in (False,True):
            for d in range(1,39):
                pixels = bytes((i*17+d*3)%256 for i in range(16))
                text = pixels.hex().encode()
                raw = text+b" "*((-len(text)-1)%d)+b">"
                rows.append((sample_table(raw,[d],signed=signed),pixels))
        self.assert_rows(rows)

    def test_native_mixed_components_in_association_order(self):
        rows = []
        for depths in ([1,38,5],[36,19,17],[16,8,7],[37,2,7]):
            for sequence in ([0,1,2],[2,0,1],[1,2,0]):
                pixels = bytes((13*i+sum(depths))%256 for i in range(24))
                text = pixels.hex().encode()
                raw = text+b" "*((-len(text)-1)%sum(depths))+b">"
                rows.append((sample_table(raw,depths,signed=True,order=sequence),pixels))
        self.assert_rows(rows)

    def test_wide_codestream_preserves_one_unit_residual(self):
        # A single reversible coefficient remains +1 relative to the DC
        # level. The two palette channels frame it as a 5-byte literal
        # and a RunLength end marker. The remainder is zero padding.
        rows = []
        mapping = b"\x00\x00\x01\x00"+bytes(4)+b"\x00\x00\x01\x01"
        for d in range(17,39):
            tail = 48-d
            payload = bytes([4])+int(128).to_bytes((tail+7)//8,"big")
            jp2 = bytearray(boxes.palette(Image.new("L",(1,1),129),[7,tail-1],1,payload,mapping))
            jp2[jp2.index(b"ihdr")+14] = d-1
            jp2[jp2.index(b"\xff\x51")+40] = d-1
            expected = (((1<<(d-1))+1)<<(40-d)).to_bytes(5,"big")
            rows.append((bytes(jp2),expected))
        self.assert_rows(rows,b"RunLengthDecode")

    def test_native_key_comparison_precedes_display_rounding(self):
        import test_filter_pipelines as pipeline
        for d in (17,24,31,32,38):
            # All three values map to the same eight-bit output colour.
            # Only the middle one lies inside the single-valued colour key.
            target = (1<<(d-1))+1
            payload = b"".join(v.to_bytes((d+7)//8,"big") for v in (target-1,target,target+1))
            table = boxes.palette(Image.frombytes("L",(3,1),b"\0\1\2"),[d-1],3,payload)
            raw = jp.replace_header(table,lambda h:h.replace(boxes.colr(16),boxes.colr(17)))
            attrs = b"/Mask [%d %d]" % (target,target)
            rgba = jp.TestJpx.decode(self,raw,(3,1),b"/ColorSpace /DeviceGray "+attrs)
            self.assertEqual(list(rgba.getchannel("A").tobytes()),[255,0,255])
            for modern in (False,True):
                def image(mask):
                    return pipeline.painted(modern,raw,b"/Filter /JPXDecode "+mask,3,1)
                self.validate(image(attrs))
                self.render(image(attrs))
                self.assertEqual([self.rgb.getpixel((x,45))[0] for x in (20,60,100)],[128,255,128])
                self.validate(image(b"/Mask [0 %d]"%(1<<d)),"image.keyRange")
        for keys in (b"/Mask [-1 5]",b"/Mask [5 3]",b"/Mask [0 5.0]"):
            self.validate(image(keys),"image.keyRange")

    def test_jpx_embedded_chroma_key_is_edition_dependent(self):
        from test_jpx_container import parts,filetype
        from test_jpx import box
        rgb = Image.frombytes("RGB",(3,1),bytes((41,52,62,41,52,63,41,52,64)))
        header,stream = parts(rgb)
        data = filetype()+header+box(b"jplh",box(b"opct",bytes([2,3,41,52,63])))+box(b"jp2c",stream)
        for modern in (False,True):
            for mask in (b"",b"/Mask [41 41 52 52 64 64]"):
                attrs = (b"/Type /XObject /Subtype /Image /ColorSpace /DeviceRGB "
                         b"/Width 3 /Height 1 /Filter /JPXDecode "+mask)
                pdf = checks.base(b"120 0 0 90 0 0 cm /A Do",{
                    3:doc.page(b"/Resources << /XObject << /A 5 0 R >> >>"),
                    5:core.stream(data,attrs)},modern)
                self.validate(pdf)
                self.render(pdf)
                white = (255,255,255)
                self.assertEqual(self.rgb.getpixel((20,45)),(41,52,62))
                self.assertEqual(self.rgb.getpixel((60,45)),(41,52,63) if modern else white)
                self.assertEqual(self.rgb.getpixel((100,45)),white if mask else (41,52,64))

    def test_chroma_signed_padding_and_exact_high_precision(self):
        from test_jpx_container import filetype
        from test_jpx import box
        src = Image.frombytes("L",(3,1),b"\0\1\2")
        cols = b"".join(v.to_bytes(5,"big") for v in ((1<<38)-2,(1<<38)-1,0))
        data = boxes.palette(src,[0xa5],3,cols)
        data = jp.replace_header(data,lambda h:h.replace(boxes.colr(16),boxes.colr(17)))
        def keyed(trailer):
            at = data.index(b"jp2c")-4
            return (filetype()+data[data.index(b"jp2h")-4:at]+box(b"jplh",box(b"opct",b"\x02\x01"+trailer))+
                    data[at:])
        # Signed -1 is sign-extended all the way to the start of the field.
        rgba = jp.TestJpx.decode(self,keyed(b"\xff"*5),src.size)
        self.assertEqual(list(rgba.getchannel("A").tobytes()),[255,0,255])
        for bad in [b"\x3f"+b"\xff"*4,b"\xff"*4,b"\xff"*6]:
            jp.TestJpx.decode(self,keyed(bad),src.size,error=True)
