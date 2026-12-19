"""7.4.9. Compare the stored JPEG 2000 image with independently generated samples."""
import io
import random
import struct
import unittest

from PIL import Image
import pymupdf as mu

import test_pdf as core
import test_validation as checks
import test_raster_writing as raster


def jp2_boxes(raw):
    pos = 0
    while pos<len(raw):
        length,tag = struct.unpack_from(">I4s",raw,pos)
        if length<8 or pos+length>len(raw):
            raise ValueError("Invalid box length")
        yield tag,raw[pos+8:pos+length]
        pos+=length


class TestJp2Writing(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate
    write = raster.TestRasterWriting.write

    def test_jp2_reversible_codeblocks_and_padding(self):
        for mode,cs in (("L","DeviceGray"),("RGB","DeviceRGB")):
            rng = random.Random(749)
            samples = {}
            n = len(mode)
            for w,h in ((1,1),(3,4),(1,29),(11,1),(64,64),(65,65),(120,90),(127,97),(193,159)):
                samples[w,h] = rng.randbytes(w*h*n)
            pages = [raster.page(raw,w,h,cs,jpeg2000=True) for (w,h),raw in samples.items()]
            for modern in (False,True):
                data,images = self.write(modern,pages)
                with mu.open(stream=data,filetype="pdf") as out:
                    for i,((size,raw),img) in enumerate(zip(samples.items(),images,strict=True)):
                        with self.subTest(modern=modern,mode=mode,size=size):
                            self.assertEqual(img["/Filter"],"/JPXDecode")
                            self.assertNotIn("/BitsPerComponent",img)
                            self.assertEqual(img["/ColorSpace"],"/"+cs)
                            boxes = dict(jp2_boxes(img._data))
                            self.assertEqual(list(boxes),[b"jP  ",b"ftyp",b"jp2h",b"jp2c"])
                            header = dict(jp2_boxes(boxes[b"jp2h"]))
                            w,h = size
                            self.assertEqual(header[b"ihdr"],struct.pack(">IIHBBBB",h,w,n,7,7,0,0))
                            self.assertEqual(header[b"colr"],struct.pack(">BBBI",1,0,0,17 if n==1 else 16))
                            codestream = boxes[b"jp2c"]
                            self.assertTrue(codestream.startswith(b"\xff\x4f\xff\x51"))
                            self.assertTrue(codestream.endswith(b"\xff\xd9"))
                            self.assertEqual(codestream.count(b"\xff\x90"),((w+63)//64)*((h+63)//64))
                            with Image.open(io.BytesIO(img._data)) as independent:
                                self.assertEqual((independent.size,independent.mode),(size,mode))
                                self.assertEqual(independent.tobytes(),raw)
                            pix = mu.Pixmap(out,img.indirect_reference.idnum)
                            self.assertEqual(pix.samples,raw)
                            if size==(120,90):
                                self.render(data,page=i+1)
                                self.assertEqual(self.rgb.convert(mode).tobytes(),raw)

    def test_jp2_native_grayscale_depth_and_empty_packets(self):
        w,h = 77,68
        pages,expected = [],[]
        for d in (1,2,4,8,16):
            for pattern in ("zero","midpoint","max","ramp"):
                maximum = (1<<d)-1
                values = {"zero":0,"midpoint":1<<(d-1),"max":maximum}
                raw = bytearray()
                pixels = []
                for y in range(h):
                    packed = 0
                    for x in range(w):
                        v = values.get(pattern,(127*x+883*y+301*x*y)&maximum)
                        pixels.append(v)
                        packed = (packed<<d)|v
                    raw.extend((packed<<((-w*d)%8)).to_bytes((w*d+7)//8,"big"))
                pages.append(raster.page(raw,w,h,depth=d,jpeg2000=True))
                expected.append((pattern,pixels,d))
        for modern in (False,True):
            data,images = self.write(modern,pages)
            with mu.open(stream=data,filetype="pdf") as out:
                for img,(pattern,values,d) in zip(images,expected,strict=True):
                    with self.subTest(modern=modern,depth=d,pattern=pattern):
                        codestream = dict(jp2_boxes(img._data))[b"jp2c"]
                        if pattern=="midpoint":
                            self.assertEqual(codestream.count(b"\xff\x93\0\xff"),4)
                        with Image.open(io.BytesIO(img._data)) as independent:
                            if d==16:
                                self.assertEqual(list(independent.convert("I").getdata()),values)
                            elif d==8:
                                self.assertEqual(independent.tobytes(),bytes(values))
                        pix = mu.Pixmap(out,img.indirect_reference.idnum)
                        self.assertEqual((pix.n,pix.width,pix.height),(1,w,h))
                        table = bytes(v>>(d-8) if d>8 else v<<(8-d) for v in values)
                        self.assertEqual(pix.samples,table)

    def test_jpx_single_profiled_codestream_and_cmyk_samples(self):
        import base64
        from test_icc import profile,legacy_lut,swapped_rgb
        rgb = swapped_rgb()
        cmyk = profile(b"CMYK",b"Lab ",{b"A2B0":legacy_lut(8,lambda c,m,y,k:1-k)})
        entries = [(3,"DeviceRGB",rgb),(4,"DeviceCMYK",cmyk)]
        for modern in (False,True):
            pages = [raster.page(raster.scan(69,91,n),69,91,space,iccProfile=base64.b64encode(icc).decode(),
                                 jpeg2000=True) for n,space,icc in entries]
            _,images = self.write(modern,pages)
            for image,(n,space,icc) in zip(images,entries,strict=True):
                boxes = dict(jp2_boxes(image._data))
                self.assertEqual(list(boxes),[b"jP  ",b"ftyp",b"rreq",b"jp2h",b"jp2c"])
                self.assertIn(b"jpxb",boxes[b"ftyp"])
                self.assertEqual(dict(jp2_boxes(boxes[b"jp2h"]))[b"colr"],b"\x03\0\x01"+icc)
                cs = image["/ColorSpace"]
                self.assertEqual(cs[0],"/ICCBased")
                self.assertEqual(cs[1].get_object().get_data(),icc)
                self.assertEqual(cs[1].get_object()["/N"],n)
                with Image.open(io.BytesIO(boxes[b"jp2c"])) as independent:
                    self.assertEqual(independent.tobytes(),raster.scan(69,91,n))

    def test_jp2_reject_unrepresentable_scan_choices(self):
        for invalid in [dict(jpeg={}),dict(filters=[]),dict(colorSpace="DeviceCMYK"),
                        dict(colorSpace="CyanMagenta")]:
            n = {"DeviceCMYK":4,"CyanMagenta":2}.get(invalid.get("colorSpace"),1)
            self.write(True,[raster.page(bytes(n),1,1,space=invalid.pop('colorSpace','DeviceGray'),jpeg2000=True,**invalid)],fail=True)

    def test_jp2_display_resolution_and_image_xmp(self):
        from fractions import Fraction
        from xml.etree import ElementTree
        cases = [72,96,150,300,600,1200,127.5,333.33]
        pages = [dict(raster.page(raster.scan(127,149,1),127,149,jpeg2000=True),dpi=d) for d in cases]
        for modern in (False,True):
            data,images = self.write(modern,pages)
            with mu.open(stream=data,filetype="pdf") as out:
                for i,(dpi,img) in enumerate(zip(cases,images,strict=True)):
                    boxes = dict(jp2_boxes(img._data))
                    header = dict(jp2_boxes(boxes[b"jp2h"]))
                    res = dict(jp2_boxes(header[b"res "]))
                    v,d,h,b,e,f = struct.unpack(">HHHHbb",res[b"resd"])
                    self.assertAlmostEqual(.0254*v/d*10**e,dpi,delta=.00001)
                    self.assertEqual((v,d,e),(h,b,f))
                    meta = img["/Metadata"]
                    self.assertEqual(meta["/Subtype"],"/XML")
                    xmp = ElementTree.fromstring(meta.get_data())
                    def prop(key):
                        return xmp.findtext(".//{http://ns.adobe.com/tiff/1.0/}"+key)
                    self.assertEqual((int(prop("ImageWidth")),int(prop("ImageLength"))),(127,149))
                    self.assertEqual(prop("ResolutionUnit"),"2")
                    for name in ("XResolution","YResolution"):
                        self.assertEqual(Fraction(prop(name)),Fraction(str(dpi)))
                    self.assertAlmostEqual(out[i].mediabox.width,127*72/dpi,delta=.001)
                    self.assertAlmostEqual(out[i].mediabox.height,149*72/dpi,delta=.001)
