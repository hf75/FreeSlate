"""Thresholds apply to the fractional position between neighbouring output levels."""
import json
import struct
import subprocess
import unittest

import test_pdf as core
import test_halftones as screens
import test_device_grid as grid
import test_plates as plates
import test_validation as checks


def state(ht,modern,attrs=b"",objects=None):
    return plates.proof(b"",b"/H << /HT "+ht+b" "+attrs+b" >>",objects=objects,modern=modern)


def code(gray,threshold,levels):
    step,residual=divmod(gray*(levels-1),65535)
    return step+(residual>=max(threshold,1))


def levels(self,data,width,values,count,ink="Gray",dpi=72,reject=None):
    self.source.write_bytes(data)
    proc=subprocess.run([*core.CHECK,"screen-levels",self.source,"1","H",str(dpi),str(width),str(count),ink],
                        input=json.dumps(values,separators=(",",":")).encode()+b"\n",capture_output=True,timeout=60)
    if reject is not None:
        self.assertNotEqual(proc.returncode,0)
        self.assertFalse(proc.stdout)
        self.assertIn(reject,proc.stderr.decode())
        return
    self.assertEqual(proc.returncode,0,proc.stderr)
    return json.loads(proc.stdout)


class TestHalftoneLevels(unittest.TestCase):
    setUp=core.TestImport.setUp
    plate=plates.TestPlateRendering.plate
    validate=checks.TestValidation.validate
    levels=levels

    def test_every_gray_at_two_four_and_wide_device_depths(self):
        values=list(range(65536))
        row=(0,1,2,21845,32767,32768,65534,65535)
        words=core.stream(struct.pack(">8H",*row),b"/HalftoneType 16 /Width 8 /Height 1")
        for modern in (False,True):
            data=state(b"5 0 R",modern,objects={5:words})
            self.validate(data)
            for count in (2,4,16,257,4096,65536):
                with self.subTest(modern=modern,count=count):
                    actual=self.levels(data,256,values,count)
                    if count==65536:
                        self.assertEqual(actual,values)
                    else:
                        self.assertEqual(actual,[code(x,row[x%8],count) for x in values])

    def test_threshold_equality_byte_zero_and_exact_levels(self):
        # A threshold of 0 on an 8-bit table is raised to 1 *before* scaling.
        row=bytes([0,1,85,255])
        values=[x for x in (0,1,85,86,7280,7281,7282,21844,21845,21846,43690,65534,65535)
                for _ in row]
        wanted=[code(v,257*max(1,row[i%4]),4) for i,v in enumerate(values)]
        for modern in (False,True):
            data=state(b"5 0 R",modern,objects={5:plates.screen(row,4)})
            self.assertEqual(self.levels(data,4,values,4),wanted)
            self.assertEqual(self.levels(data,3,[0,21845,43690],4),[0,1,2])
            self.assertEqual(self.levels(state(b"/Default",modern),3,[10922,10923,32768],4),[0,1,2])

    def test_plate_applies_transfer_then_calibration_then_levels(self):
        raw=bytes((17*i+i//71)%256 for i in range(10800))
        calibration=bytes((i*i+127)//255 for i in range(256))
        for modern in (False,True):
            data=grid.pixels(b"Gray",raw,modern,b"/TR2 "+plates.INVERT)
            original=self.plate(data,"Gray","--calibration",calibration.hex()).tobytes()
            self.assertEqual(original,bytes(255-calibration[x] for x in raw))
            for count in (2,4,7,256):
                opts=["--levels",str(count),"--threshold","38000","--calibration",calibration.hex()]
                output=self.plate(data,"Gray",*opts)
                expected=bytes((255*code(257*v,38000,count)+(count-1)//2)//(count-1) for v in original)
                self.assertEqual(output.tobytes(),expected)
                self.assertEqual(self.info["Bilevel"],count==2)
                self.assertEqual(self.info["ScreenLevels"],count)
                if count==2:
                    self.assertEqual(output.tobytes(),self.plate(data,"Gray","--dots",*opts[2:]).tobytes())

    def test_nonprimary_gray_transfer_fallback_is_edition_dependent(self):
        # In 1.7 the last graphics transfer is the fallback for a spot ink on
        # a non-composite screen. EC3 #311 removes that paragraph from 2.0.
        functions=b"/TR2 ["+b" ".join([plates.SQUARE]*3+[plates.INVERT])+b"] "
        drawing=b"/H gs /Spot cs .25 scn 0 0 120 90 re f"
        for modern in (False,True):
            for ht in (b"/Default",b"5 0 R"):
                data=plates.proof(drawing,b"/H << "+functions+b"/HT "+ht+b" >>",plates.SPOT,
                                  {5:plates.screen(b"\x80",1)},modern)
                self.validate(data)
                expected=[0,1,2,3] if modern else [3,2,1,0]
                self.assertEqual(self.levels(data,4,[0,21845,43690,65535],4,"RedInk"),expected)
                self.assertEqual(self.plate(data,"RedInk","--levels","4").getpixel((7,13)),170 if modern else 85)
                self.assertEqual(self.info["TransferFunctions"],0 if modern else 1)
            for ht in (b"5 0 R",b"<< /HalftoneType 5 /Default 5 0 R /RedInk 5 0 R >>"):
                data=state(ht,modern,functions,{5:plates.screen(b"\x80",1,b"/TransferFunction /Identity")})
                self.assertEqual(self.levels(data,4,[0,21845,43690,65535],4,"RedInk"),[0,1,2,3])

    def test_screen_sampling_and_bounds(self):
        data=state(b"/Default",True)
        for count in (1,65537):
            self.levels(data,1,[0],count,reject="levels")
        self.levels(data,2,[0],4,reject="samples")
        self.levels(data,1,[0],4,dpi=0,reject="dpi")
        for count in ("1","257"):
            self.plate(data,"Gray","--levels",count,reject="ScreenLevels")
        self.plate(data,"Gray","--levels","4","--dots",reject="Bilevel")
