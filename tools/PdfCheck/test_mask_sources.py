"""Image mask shape, opacity, matte and decoded source ranges in both editions."""
import json
import unittest

from PIL import Image, features

import test_pdf as core
import test_validation as checks
import test_plates as printing
import test_image_extra as packed
import test_icc
import test_jpx

from test_image_extra import page, image, DRAW

RGB = b"/ColorSpace /DeviceRGB "
GRAY = b"/ColorSpace /DeviceGray "
LAB = b"[/Lab << /WhitePoint [.95047 1 1.08883] /Range [-80 80 -80 80] >>]"
TINT = b"[/Separation /Ink /DeviceRGB << /FunctionType 2 /Domain [0 1] /N 2 /C0 [0 1 0] /C1 [1 0 1] >>]"


def version(data,modern):
    if not modern:
        return data
    pair = b"<00112233445566778899aabbccddeeff>"
    return data.replace(b"PDF-1.7",b"PDF-2.0",1).replace(b"/Root 1 0 R >>",b"/Root 1 0 R /ID ["+pair+pair+b"] >>")


def indexed(base, samples, matte, mask=b"\x80\x40", more=(), codes=b"\0\0"):
    cs = (b"/ColorSpace [/Indexed "+base+b" 1 <"+(samples*2).hex().encode()+
          b">] /SMask 6 0 R")
    return page(image(codes,cs,len(codes)),image(mask,GRAY+b"/Matte ["+matte+b"]",len(mask)),*more)


class TestImageMaskSources(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    png = packed.TestImageExtra.png
    validate = checks.TestValidation.validate
    plate = printing.TestPlateRendering.plate

    def test_indexed_matte_applies_to_components_per_pixel(self):
        for modern in (False,True):
            data = version(indexed(b"/DeviceRGB",bytes([64,32,12]),b"0 0 0"),modern)
            self.validate(data)
            self.render(data)
            self.assertFalse(self.info["Warnings"])
            self.assertEqual(self.png().tobytes(),bytes([128,64,24,128,255,128,48,64]))
            cmyk = version(indexed(b"/DeviceCMYK",bytes([64,0,0,32]),b"0 0 0 0"),modern)
            # A legal native CMYK image still raises the independent
            # profile warning on an uncalibrated display. Check both cases.
            self.validate(cmyk.replace(DRAW,b" "*len(DRAW)))
            self.source.write_bytes(cmyk)
            proc = core.probe("validate", self.source, timeout=30)
            issues = json.loads(proc.stdout)["Issues"]
            self.assertEqual([(i["Code"],i["Message"]) for i in issues],
                             [("ReaderWarning","DeviceCMYK converted without output profile")])
            for ink,want in (("Cyan",64),("Black",32),("Yellow",0)):
                plane = self.plate(cmyk,ink)
                self.assertEqual([255-plane.getpixel((x,45)) for x in (20,100)],[want,want])

    def test_indexed_lab_icc_and_separation_precede_conversion(self):
        for modern in (False,True):
            profile = core.stream(test_icc.swapped_rgb(),b"/N 3")
            for space,raw,matte,more,expected in (
                (LAB,bytes([64,64,64]),b"0 -80 -80",(),(119,119,119)),
                (b"[/ICCBased 7 0 R]",bytes([128,0,0]),b"0 0 0",(profile,),(0,0,255)),
                (TINT,bytes([64]),b"0",(),(64,191,64)),
            ):
                with self.subTest(modern=modern,space=space):
                    data = version(indexed(space,raw,matte,more=more),modern)
                    self.validate(data)
                    self.render(data)
                    for got,want in zip(self.png().getpixel((0,0)),(*expected,128)):
                        self.assertAlmostEqual(got,want,delta=1)
                    self.assertFalse(any("Matte" in w for w in self.info["Warnings"]))

    def test_matte_ranges_and_matching_dimensions(self):
        for modern in (False,True):
            for space,raw,matte in [(b"/DeviceRGB",bytes(3),b"0"),(b"/DeviceCMYK",bytes(4),b"0 0 1.01 0"),
                                    (LAB,bytes(3),b"50 -81 0"),(LAB,bytes(3),b"101 0 0"),
                                    (TINT,bytes(1),b"-1")]:
                report = self.validate(version(indexed(space,raw,matte),modern),"image.matte")
                self.assertEqual(report["image.matte"]["Clause"],"11.6.5.2" if modern else "11.6.5.3")
            self.validate(version(indexed(LAB,bytes(3),b"50 -80 80"),modern))
            mismatched = version(indexed(b"/DeviceRGB",bytes(3),b"0 0 0",mask=b"\xff"),modern)
            self.validate(mismatched,"image.matte")
            self.render(mismatched)
            self.assertTrue(any("differently sized" in w for w in self.info["Warnings"]))

    def test_soft_mask_grid_interpolation_on_nonlinear_separation(self):
        # The two source samples are first converted through t squared.
        # The three mask samples occupy their own unit square, also after rotation.
        for rotate in (False,True):
            for smooth in (False,True):
                draw = b"0 90 -120 0 120 0 cm /A Do" if rotate else DRAW
                data = page(image(b"\xff\x80",b"/ColorSpace "+TINT+b" /SMask 6 0 R",2),
                            image(b"\0\xff\x40",GRAY+(b"/Interpolate true" if smooth else b""),3),content=draw)
                self.validate(data)
                self.render(data)
                n = 90 if rotate else 120
                for x in range(1,n-1):
                    t = (x+.5)/n
                    if smooth:
                        k = min(2,max(0,t*3-.5))
                        alpha = k if k<=1 else 1-(k-1)*191/255
                    else:
                        alpha = [0,1,64/255][int(3*t)]
                    source = (255,0,255) if t<.5 else (64,191,64)
                    location = (45,n-1-x) if rotate else (x,45)
                    for c,w in zip(self.rgb.getpixel(location),source):
                        self.assertAlmostEqual(c,round(255*(1-alpha)+w*alpha),delta=3,
                                               msg=(rotate,smooth,x,alpha,location))

    @unittest.skipUnless(features.check("jpg_2000"),"JPEG 2000 encoder required")
    def test_embedded_jpx_overrides_explicit_and_colour_key_masks(self):
        for mode,raw in ((1,(135,90,0,85)),(2,(45,30,0,85))):
            encoded = test_jpx.encode(Image.new("RGBA",(16,16),raw))
            for mask,extra in ((b"/Mask [0 255 0 255 0 255]",()),(b"/Mask 6 0 R",(image(b"\x80",b"/ImageMask true",bits=1),))):
                data = version(page(image(encoded,RGB+b"/Filter /JPXDecode /SMaskInData %d "%mode+mask,16,16),*extra),True)
                self.render(data)
                self.assertEqual(self.png().getpixel((7,7)),(135,90,0,85))

    def test_plate_selector_uses_shape_and_never_blends_region_numbers(self):
        for ais in (False,True):
            for count in (3,6):
                samples = b"".join(bytes([c])*(count//3) for c in (0,128,255))
                content = b"/Base gs .25 0 0 0 k 0 0 120 90 re f /I gs "+DRAW
                data = printing.proof(content,b"/Base << /TR "+printing.INVERT+b" >> /I << /AIS "+
                                      (b"true" if ais else b"false")+b" >>",b"/XObject << /A 5 0 R >>",{
                    5:image(b"\xbf\0\0\0"*3,b"/ColorSpace /DeviceCMYK /SMask 6 0 R",3),
                    6:image(samples,GRAY,count)})
                result = self.plate(data,"Cyan")
                actual = [255-result.getpixel((x,45)) for x in (20,60,100)]
                for got,want in zip(actual,(191 if ais else 64,128,191)):
                    self.assertAlmostEqual(got,want,delta=1,msg=(ais,count,actual))


def examples(out):
    out.mkdir(parents=True,exist_ok=True)
    for nm,space,raw,matte,more in (
     ("rgb",b"/DeviceRGB",bytes([64,32,12]),b"0 0 0",()),
     ("lab",LAB,bytes([64,64,64]),b"0 -80 -80",()),
     ("icc",b"[/ICCBased 7 0 R]",bytes([128,0,0]),b"0 0 0",(core.stream(test_icc.swapped_rgb(),b"/N 3"),)),
     ("spot",TINT,bytes([64]),b"0",()),
     ):
     (out/(nm+'.pdf')).write_bytes(version(indexed(space,raw,matte,more=more),True))
    for rotate in (False,True):
     for smooth in (False,True):
        draw = b"0 90 -120 0 120 0 cm /A Do" if rotate else DRAW
        data = page(image(b"\xff\x80",b"/ColorSpace "+TINT+b" /SMask 6 0 R",2),
                    image(b"\0\xff\x40",GRAY+(b"/Interpolate true" if smooth else b""),3),content=draw)
        (out/f'grid-{int(rotate)}-{int(smooth)}.pdf').write_bytes(data)


if __name__ == "__main__":
    import sys
    from pathlib import Path
    if len(sys.argv)==3 and sys.argv[1]=="--examples":
        examples(Path(sys.argv[2]))
    else:
        unittest.main()
