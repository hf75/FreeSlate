"""Positive-paper RGB device pixels and access to reusable raster output."""
from math import floor,ceil
import os
import random
import subprocess
import unittest

from PIL import Image
import pymupdf as mu
import test_pdf as core
import test_plates as plates
from test_halftone_levels import state
from test_access_rights import encrypted


class TestDeviceRaster(unittest.TestCase):
    setUp=core.TestImport.setUp

    def scan(self,data,dpi=72):
        self.source.write_bytes(data)
        p=subprocess.run([*core.CHECK,"render",self.source,self.out,str(dpi),"1","--scan"],
                         capture_output=True,timeout=30)
        self.assertEqual(p.returncode,0,p.stderr)
        with Image.open(self.out/"page-1.png") as img:
            result=img.convert("RGB")
        self.assertEqual(result.size,(ceil(120*dpi/72),ceil(90*dpi/72)))
        self.assertEqual(self.source.read_bytes(),data)
        return result

    def test_device_color_intersections_and_half_open_ceilings(self):
        randomizer=random.Random(1074)
        parts=[]
        shapes=[]
        for _ in range(480):
            color=tuple(randomizer.randrange(2) for _ in range(3))
            rect=(randomizer.randint(-32,1952),randomizer.randint(-32,1472),
                  randomizer.randint(1,80),randomizer.randint(1,80))
            x,y,w,h=[s/16 for s in rect]
            parts.append("%d %d %d rg %.4f %.4f %.4f %.4f re f"%(*color,x,y,w,h))
            shapes.append((tuple(c*255 for c in color),x,y,w,h))
        for dpi in (72,144):
            k=dpi//72
            expected=Image.new("RGB",(120*k,90*k),"white")
            for color,x,y,w,h in shapes:
                expected.paste(color,(floor(x*k),floor((90-y-h)*k),ceil((x+w)*k),ceil((90-y)*k)))
            for modern in (False,True):
                data=plates.proof(" ".join(parts).encode(),modern=modern)
                self.assertEqual(self.scan(data,dpi).tobytes(),expected.tobytes())

    def test_clip_before_pixel_intersection_and_alpha_after_fill(self):
        ops=(b"q .02 3.02 .1 .1 re W n 0 1 0 rg .75 3.7 .05 .02 re f Q "
             b"/A gs 1 0 0 rg 4.1 3.1 .1 .1 re 4.6 3.6 .1 .1 re f")
        for modern in (False,True):
            img=self.scan(plates.proof(ops,b"/A << /ca .5 >>",modern=modern))
            self.assertEqual(img.getpixel((0,86)),(0,255,0))
            self.assertIn(img.getpixel((4,86)),((255,127,127),(255,128,128)))
            self.assertEqual(len([v for v in img.getdata() if v!=(255,255,255)]),2)

    def test_inverse_rgb_samples_across_rotated_and_reflected_edges(self):
        colors=[(255,0,0),(0,255,0),(0,0,255)]
        image=core.stream(bytes(a for c in colors for a in c),
                          b"/Type /XObject /Subtype /Image /ColorSpace /DeviceRGB "
                          b"/Width 3 /Height 1 /BitsPerComponent 8 /Interpolate false")
        ops=(b"q 3 0 0 1 2.5 1.5 cm /I Do Q q .2 0 0 .2 6.75 4.75 cm /I Do Q "
             b"q 0 3 -1 0 9 1 cm /I Do Q q -6 0 0 2 20 2 cm /I Do Q")
        expected=Image.new("RGB",(120,90),"white")
        for i,col in enumerate(colors):
            # In device coordinates y ranges from 87.5 inclusive to 88.5 exclusive.
            expected.putpixel((2+i,87),col)
            expected.putpixel((8,88-i),col)
            expected.paste(col,(18-2*i,86,20-2*i,88))
        for modern in (False,True):
            data=plates.proof(ops,extra=b"/XObject << /I 5 0 R >>",objects={5:image},modern=modern)
            self.assertEqual(self.scan(data).tobytes(),expected.tobytes())

    def test_protected_screen_and_pixel_extraction(self):
        data=encrypted(mu.PDF_ENCRYPT_AES_256,mu.PDF_PERM_PRINT,state(b"/Default",True))
        self.source.write_bytes(data)
        for args in (["screen-levels",self.source,"1","H","72","1","4"],
                     ["render",self.source,self.out,"72","1","--scan"]):
            p=subprocess.run([*core.CHECK,*args],input=b"[16384]\n",capture_output=True,timeout=30,
                             env=dict(os.environ,FREESLATE_PDF_PASSWORD="reader"))
            self.assertNotEqual(p.returncode,0)
            self.assertIn(b"prohibit content extraction",p.stderr)
            self.assertFalse((self.out/"page-1.png").exists())
            self.assertFalse(p.stdout)
