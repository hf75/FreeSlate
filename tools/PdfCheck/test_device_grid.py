"""Independent byte-plane formulae for the device conversions in clause 10."""
from itertools import product
import unittest
import zlib

import test_pdf as core
import test_plates as plates


def pixels(space,samples,modern,settings=b"",attrs=b""):
    image=core.stream(zlib.compress(samples),b"/Type /XObject /Subtype /Image /ColorSpace /Device"+space+
               b" /BitsPerComponent 8 /Width 120 /Height 90 /Interpolate false /Filter /FlateDecode "+attrs)
    return plates.proof(b"q "+(b"/G gs " if settings else b"")+b"120 0 0 90 0 0 cm /A Do Q",
                        b"/G << "+settings+b" >>",b"/XObject << /A 5 0 R >>",{5:image},modern)


def grid(size):
    # Include every combination of the selected levels. Change the
    # combinations at row seams. Finish with all-channel neutral ramps.
    n=10 if size==4 else 21
    levels=[round(i*255/(n-1)) for i in range(n)]
    cells=list(product(levels,repeat=size))
    cells.extend([(i%256,)*size for i in range(10800-len(cells))])
    return cells,bytes(x for cell in cells for x in cell)


class TestDeviceGrid(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    plate=plates.TestPlateRendering.plate

    def close(self,raw,expect,tol=1):
        self.assertEqual(len(raw),len(expect))
        self.assertLessEqual(max(abs(x-y) for x,y in zip(raw,expect)),tol)

    def test_device_cmyk_to_rgb_and_grayscale_without_intermediate_clip(self):
        cells,raw=grid(4)
        gray=[max(0,255-k-(30*c+59*m+11*y)/100) for c,m,y,k in cells]
        rgb=[max(0,255-p-k) for c,m,y,k in cells for p in (c,m,y)]
        for modern in False,True:
            data=pixels(b"CMYK",raw,modern)
            self.render(data)
            self.close(self.rgb.tobytes(),rgb,0)
            self.close(self.plate(data,"Gray").tobytes(),gray,.501)

    def test_device_gray_conversions_preserve_every_byte(self):
        cells,raw=grid(1)
        for modern in False,True:
            data=pixels(b"Gray",raw,modern)
            self.render(data)
            self.close(self.rgb.tobytes(),bytes(x for v in raw for x in (v,v,v)),0)
            for name in (*plates.PROCESS,"Gray"):
                self.close(self.plate(data,name).tobytes(),raw if name in ("Gray","Black") else b"\xff"*10800,0)

    def test_rgb_negative_undercolor_removal_black_clamp_and_transfer_order(self):
        cells,raw=grid(3)
        # k=min(c,m,y). The test functions cover both limits and the
        # interior. The magenta channel alone receives a square transfer.
        settings=(b"/BG << /FunctionType 2 /Domain [0 1] /C0 [-.25] /C1 [1.25] /N 1 >> "
                  b"/UCR << /FunctionType 2 /Domain [0 1] /C0 [-1.4] /C1 [1.4] /N 1 >> "
                  b"/TR2 [/Identity "+plates.SQUARE+b" /Identity /Identity]")
        def clamp(value):
            return max(0,min(255,round(value)))
        expected=[bytearray() for _ in range(4)]
        gray=[]
        for r,g,b in cells:
            black=255-max(r,g,b)
            removed=max(-255,min(255,2.8*black-1.4*255))
            gray.append((30*r+59*g+11*b)/100)
            for i,v in enumerate((r,g,b)):
                light=clamp(v+removed)
                expected[i].append(round(light**2/255) if i==1 else light)
            expected[3].append(clamp(255-(1.5*black-.25*255)))
        for modern in False,True:
            data=pixels(b"RGB",raw,modern,settings)
            self.close(self.plate(data,"Gray").tobytes(),gray,.501)
            for name,plane in zip(plates.PROCESS,expected):
                self.close(self.plate(data,name).tobytes(),plane)

    def test_rgb_device_channels_transfer_separately_and_ignore_fourth_function(self):
        cells,raw=grid(3)
        settings=b"/TR ["+plates.INVERT+b" "+plates.SQUARE+b" /Identity "+plates.ZERO+b"]"
        expected=bytes(x for r,g,b in cells for x in (255-r,round(g*g/255),b))
        for modern in False,True:
            data=pixels(b"RGB",raw,modern,settings)
            self.render(data)
            self.close(self.rgb.tobytes(),expected,0)
            self.close(self.plate(data,"Gray").tobytes(),bytes(len(cells)),0)


if __name__=="__main__":
    unittest.main()
