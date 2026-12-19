"""7.4.9 and T.801 Annex M. Synthetic vendor colour records with ICC fallback."""
import base64
import io
import struct
import unittest
from uuid import UUID

from PIL import Image, ImageCms
import pymupdf as mu

import test_pdf as core
import test_icc as icc
import test_jp2_writing as jp2
import test_raster_writing as scans
import test_validation as checks

SPACE = UUID("7f8e0065-b567-4698-a4b3-e7d5c910953e")
FEATURE = UUID("6f8e0065-a567-4698-b4b3-d7d5c912953e")


def encoded(data):
    return base64.b64encode(data).decode("ascii")


def lut(channels):
    # Synthetic neutral inks. Only the first and last affect lightness.
    # ICC sampling order is opposite to the PDF grid order.
    header = b"mft1" + bytes(4) + bytes([channels, 3, 2, 0]) + icc.fixed(1,0,0,0,1,0,0,0,1)
    curve = bytes(range(256))
    nodes = b"".join(bytes((0 if x & (1 | (1 << (channels-1))) else 255, 128, 128))
                     for x in range(1 << channels))
    return header + curve * channels + nodes + curve * 3


def profile(channels, version=4, transform=None):
    signature = f"{channels:X}CLR".encode("ascii")
    data = icc.profile(signature, b"Lab ", {b"A2B0": transform or lut(channels)}, version=version)
    return data[:12] + b"scnr" + data[16:]


def vendor(channels, version=4, params=b"\x80\xff\x00test", grid=2):
    tones = bytearray()
    for i in range(grid**channels):
        x, y = i%grid, i//(grid**(channels-1))
        value = round(255*(1-x/(grid-1))*(1-y/(grid-1)))
        tones += bytes((value, value, value))
    return dict(colorSpaceId=str(SPACE),readerFeatureId=str(FEATURE),
                colorants=["Ink " + str(i) for i in range(channels)],
                inputProfile=encoded(profile(channels, version)),alternateSamples=encoded(tones),
                parameters=encoded(params) if params is not None else None,
                gridPoints=grid,profileApproximation=2)


def page(channels, w, h, settings, depth=8):
    raw = scans.scan(w,h,channels) if depth == 8 else bytes((w*channels*depth+7)//8*h)
    return scans.page(raw,w,h,"DeviceN",depth,jpeg2000=True,jpxVendor=settings)


class TestJpxVendor(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate
    write = scans.TestRasterWriting.write

    def test_jpx_vendor_descriptor_and_baseline_fallback(self):
        for modern in (False,True):
            rows = [(2, 2, None, 3), (5, 4, b"\x80\xff\0test", 2)]
            pages = [page(n,120,90,vendor(n,v,params,grid)) for n,v,params,grid in rows]
            data, images = self.write(modern, pages)
            for i, ((n,v,params,grid), image) in enumerate(zip(rows,images,strict=True), 1):
                with self.subTest(modern=modern, channels=n):
                    boxes = dict(jp2.jp2_boxes(image._data))
                    self.assertIn(b"jpxb", boxes[b"ftyp"])
                    fields = list(jp2.jp2_boxes(boxes[b"jp2h"]))
                    self.assertEqual([k for k,_ in fields], [b"ihdr",b"colr",b"colr",b"res "])
                    self.assertEqual(fields[1][1], b"\x04\x01\x01" + SPACE.bytes + (params or b""))
                    self.assertEqual(fields[2][1], b"\x03\0\x02" + profile(n,v))
                    fallback = ImageCms.getOpenProfile(io.BytesIO(fields[2][1][3:]))
                    self.assertEqual(fallback.profile.xcolor_space, f"{n:X}CLR")
                    self.assertTrue(fallback.profile.is_intent_supported(0,0))
                    self.assertEqual(image["/Filter"], "/JPXDecode")
                    self.assertNotIn("/SMaskInData", image)
                    self.assertNotIn("/BitsPerComponent", image)
                    cs = image["/ColorSpace"]
                    self.assertEqual((cs[0],list(cs[1]),cs[2]),
                                     ("/DeviceN",["/Ink "+str(j) for j in range(n)],"/DeviceRGB"))
                    tint = cs[3].get_object()
                    self.assertEqual((tint["/FunctionType"],list(tint["/Size"]),tint["/BitsPerSample"]),
                                     (0,[grid]*n,8))
                    self.assertEqual(tint.get_data(),base64.b64decode(pages[i-1]["jpxVendor"]["alternateSamples"]))
                    raw = scans.scan(120,90,n)
                    if n == 2:
                        with Image.open(io.BytesIO(boxes[b"jp2c"])) as decoder:
                            self.assertEqual(decoder.tobytes(), raw)
                    self.render(data, page=i)
                    self.assertFalse(self.info["Warnings"])
                    expected = [round((255-raw[k])*(255-raw[k+n-1])/255) for k in range(0,len(raw),n)]
                    self.assertLessEqual(max(abs(x-y) for x,y in zip(
                        self.rgb.convert("L").tobytes(),expected,strict=True)), 1)

    def test_jpx_vendor_reader_feature_masks_and_wide_input(self):
        channels = (2,3,4,5,8,10,15)
        settings = [vendor(n) for n in channels]
        grids = [page(n,3,2,s,4) for n,s in zip(channels,settings,strict=True)]
        grids += [page(n,5,1,s) for n,s in zip(channels,settings,strict=True)]
        data, images = self.write(True, grids)
        with mu.open(stream=data,filetype="pdf") as out:
            for n,image in zip(channels,images[len(channels):],strict=True):
                independent = mu.Pixmap(out, image.indirect_reference.idnum)
                self.assertEqual(independent.n,n)
                self.assertEqual(independent.samples,scans.scan(5,1,n))
        for n,image in zip(channels,images[:len(channels)],strict=True):
            boxes = dict(jp2.jp2_boxes(image._data))
            mask = boxes[b"rreq"]
            length,full,display,count = struct.unpack_from(">BHHH",mask)
            self.assertEqual((length,full,display,count),(2,0xffc0,0xffc0,10))
            features = dict(struct.iter_unpack(">HH",mask[7:7+4*count]))
            self.assertEqual(features[44],0x40)
            self.assertEqual(mask[7+4*count:],b"\0\x01"+FEATURE.bytes+b"\0\x40")
            self.assertEqual(sum(features.values()),full)
            header = dict(jp2.jp2_boxes(boxes[b"jp2h"]))
            self.assertEqual(header[b"ihdr"],struct.pack(">IIHBBBB",2,3,n,3,7,0,0))
            self.assertEqual(struct.unpack_from(">H",boxes[b"jp2c"],40)[0],n)

    def test_jpx_vendor_profiled_alternate_is_independent(self):
        cmyk = icc.profile(b"CMYK",b"Lab ",{b"A2B0":icc.legacy_lut(8,lambda c,m,y,k:1-k)})
        table = bytes(4) + bytes((0,0,0,255))*3
        desc = dict(vendor(2), alternateColorSpace="DeviceCMYK", alternateSamples=encoded(table))
        item = dict(page(2,120,90,desc),iccProfile=encoded(cmyk))
        data, images = self.write(True,[item])
        cs = images[0]["/ColorSpace"]
        self.assertEqual(cs[2][0],"/ICCBased")
        self.assertEqual(cs[2][1].get_object()["/N"],4)
        self.assertEqual(cs[2][1].get_object().get_data(),cmyk)
        self.assertEqual(cs[3].get_object().get_data(),table)
        jp2h = dict(jp2.jp2_boxes(images[0]._data))[b"jp2h"]
        self.assertNotIn(cmyk, jp2h)
        self.assertIn(profile(2), jp2h)
        self.render(data)
        self.assertFalse(self.info["Warnings"])
        self.write(False,[dict(item,iccProfile=encoded(icc.swapped_rgb()))],fail=True)

    def test_jpx_vendor_requires_matched_profile_transform(self):
        item=vendor(2)
        good=page(2,1,1,item)
        data=profile(2)
        broken=(profile(3),profile(2,transform=lut(5)),profile(2,transform=lut(2)[:-1]),
                data[:12]+b"link"+data[16:],data.replace(b"A2B0",b"A2B1",1),data[:-1],
                data.replace(b"wtpt",b"none",1),data.replace(b"acsp",b"Acsp",1))
        for i,bad in enumerate(broken):
            with self.subTest(case=i):
                self.write(bool(i%2),[good,page(2,1,1,dict(item,inputProfile=encoded(bad)))],fail=True)

    def test_jpx_vendor_bounds_and_conflicting_options(self):
        item=vendor(2)
        bad=(dict(colorants=["Ink 0","Ink 0"]),dict(colorants=["None","Ink 1"]),
             dict(colorants=["A","All"]),dict(colorants=["Bad\0","Ink 1"]),
             dict(colorants=["Ink"]*16),dict(gridPoints=1),dict(gridPoints=3),
             dict(alternateSamples=encoded(bytes(13))),dict(alternateColorSpace="Pattern"),
             dict(profileApproximation=0),dict(profileApproximation=4),
             dict(colorSpaceId=str(UUID(int=0))),dict(readerFeatureId=str(UUID(int=0))),
             dict(parameters=encoded(bytes((1 << 20)+1))))
        for i,change in enumerate(bad):
            with self.subTest(case=i):
                self.write(bool(i%2),[page(2,1,1,{**item,**change})],fail=True)
        for override in (dict(jpeg2000=False),dict(colorSpace="DeviceRGB"),dict(jpxVendor=None)):
            self.write(False,[{**page(2,1,1,item),**override}],fail=True)
