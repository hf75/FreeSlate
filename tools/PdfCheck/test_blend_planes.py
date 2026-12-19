"""Blending on a full input byte grid, including the two discontinuous 1.7 corners."""
import unittest
import zlib

import test_pdf as core
import test_validation as checks
import test_document as doc
from test_process_groups import channel, MODES


def source(modern,modes,size,space=b"DeviceRGB",count=3):
    def gen(samples):
        return core.stream(zlib.compress(bytes(k for i in samples for k in (i,255-i,(i*61)%256)[:count])),
                           b"/Type /XObject /Subtype /Image /ColorSpace /"+space+
                           b" /BitsPerComponent 8 /Interpolate false /Filter /FlateDecode /Width %d /Height %d"%(size,size))
    scale=255//(size-1)
    if 255%(size-1):
        raise ValueError(size)
    objects={5:gen(x*scale for y in range(size) for x in range(size)),
             6:gen(y*scale for y in range(size) for x in range(size))}
    h=size
    w=size*len(modes)
    states=b" ".join(b"/M%d << /BM /"%i+name.encode()+b" >>" for i,name in enumerate(modes))
    objects[3]=doc.page(b"/MediaBox [0 0 %d %d] /Group << /S /Transparency /CS /"%(w,h)+space+b" >> "
                        b"/Resources << /ExtGState << "+states+b" >> /XObject << /B 5 0 R /S 6 0 R >> >>")
    program=b" ".join(b"q %d 0 0 %d %d 0 cm /B Do /M%d gs /S Do Q"%(size,size,size*i,i)
                      for i in range(len(modes)))
    return checks.base(program,objects,v20=modern)


class TestBlendPlanes(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render

    def test_all_byte_pairs_for_both_endpoint_modes(self):
        names=["ColorDodge","ColorBurn"]
        for modern in (False,True):
            self.render(source(modern,names,256))
            self.assertEqual(self.rgb.size,(512,256))
            for i,mode in enumerate(names):
                worst=(0,)
                for y in range(256):
                    for x in range(256):
                        actual=self.rgb.getpixel((x+i*256,y))
                        for j,(b,s) in enumerate(((x,y),(255-x,255-y),(x*61%256,y*61%256))):
                            if not modern and mode=="ColorDodge" and s==255:
                                wanted=255
                            elif not modern and mode=="ColorBurn" and s==0:
                                wanted=0
                            else:
                                wanted=round(255*channel(mode,b/255,s/255))
                            err=abs(actual[j]-wanted)
                            if err>worst[0]:
                                worst=(err,b,s,actual[j],wanted)
                self.assertLessEqual(worst[0],1,(modern,mode,worst))

    def test_nonseparable_modes_on_gray_components(self):
        # Hue and saturation are immaterial for achromatic samples. Only
        # Luminosity replaces the neutral backdrop with the source level.
        names=MODES[-4:]
        for modern in (False,True):
            self.render(source(modern,names,52,b"DeviceGray",1))
            self.assertEqual(self.rgb.size,(208,52))
            for i,mode in enumerate(names):
                for y in range(52):
                    for x in range(52):
                        expected=5*(y if mode=="Luminosity" else x)
                        for sample in self.rgb.getpixel((x+i*52,y)):
                            self.assertAlmostEqual(sample,expected,delta=1,msg=(modern,mode,x,y))
