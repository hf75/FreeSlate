"""Independent cell ranking and translated screen tiling for both editions."""
from math import cos, sin, radians, floor
import struct
import unittest

import test_pdf as core
import test_halftones as screens
import test_plates as plates
import test_validation as checks
from test_halftone_levels import state,levels,code
from test_spot_order import scores


def spot(name,frequency,angle,accurate):
    extra=b"/AccurateScreens true" if accurate else b""
    return screens.spot(name,extra).replace(b"18 /Angle 0",b"%s /Angle %s"%(str(frequency).encode(),str(angle).encode()))


def tiled(w,h,u,v,ox,oy):
    # Find the source entry by congruence of two independent integer
    # coordinates in the original basis. No row reduction or row lookup.
    area=w*h+u*v
    def key(x,y):
        return ((h*x-u*y)%area,(v*x+w*y)%area)
    points=[(x,y) for y in range(h) for x in range(w)]
    points+=[(x,y+h) for y in range(v) for x in range(u)]
    coords={key(x,y):i for i,(x,y) in enumerate(points)}
    assert len(coords)==area
    return lambda x,y:coords[key(x-ox,y-oy)]


class TestScreenRanks(unittest.TestCase):
    setUp=core.TestImport.setUp
    levels=levels
    validate=checks.TestValidation.validate

    def test_all_named_spot_ranks(self):
        # A complete 16 by 16 tile for each possible count of white dots.
        size=256
        samples=[round(65535*k/size) for k in range(size+1) for p in range(size)]
        table=[scores((i%16-7.5)/8,(i//16-7.5)/8) for i in range(size)]
        self.assertEqual(len(table[0]),21)
        for modern in (False,True):
            for name in table[0]:
                with self.subTest(modern=modern,name=name):
                    data=state(spot(b"/"+name.encode(),4.5,0,False),modern)
                    values=self.levels(data,16,samples,2)
                    self.assertEqual(len(values),len(samples))
                    ranks=[]
                    for i in range(size):
                        gray=values[i::size]
                        white=sum(gray)
                        self.assertEqual(gray,[0]*(size+1-white)+[1]*white)
                        ranks.append(size-white)
                    self.assertEqual(sorted(ranks),list(range(size)))
                    actual=[table[p][name] for p in sorted(range(size),key=ranks.__getitem__)]
                    for left,right in zip(actual,actual[1:]):
                        self.assertLessEqual(left,right+1e-12)

    def test_positive_angle_points_toward_positive_device_y(self):
        for modern in (False,True):
            for accurate in (False,True):
                for angle in (90,-90,450):
                    data=state(spot(b"/LineX",18,angle,accurate),modern)
                    result=self.levels(data,4,[32768]*16,2)
                    expected=[1]*8+[0]*8
                    self.assertEqual(result,expected if angle>0 else expected[::-1])

    def test_high_precision_screen_samples_unsnapped_axes(self):
        for angle in (-31.5,47.25):
            frequency=15.3
            data=state(spot(b"/LineX",frequency,angle,True),True)
            w,h=127,89
            values=self.levels(data,w,[32768]*(w*h),2)
            ax,ay=cos(radians(angle))*frequency/72,sin(radians(angle))*frequency/72
            result=[]
            for y in range(h):
                for x in range(w):
                    a=ax*(x+.5)+ay*(y+.5)
                    result.append(int(a-floor(a)<.5))
            self.assertEqual(values,result)
            plain=state(spot(b"/LineX",frequency,angle,False),True)
            self.assertNotEqual(values,self.levels(plain,w,[32768]*(w*h),2))

    def test_small_and_large_screen_periods(self):
        for modern in (False,True):
            high=state(spot(b"/LineY",144,45,False),modern)
            low=state(spot(b"/LineX",.0625,0,False),modern)
            self.assertEqual(self.levels(high,3,[0,32767,32768,40000,65534,65535],2),[0,0,1,1,1,1])
            self.assertEqual(self.levels(low,1152,[16384]*1152+[49151]*1152,2),
                             [1]*288+[0]*864+[1]*864+[0]*288)
            # On the 256 by 256 rank grid the two central inputs have
            # 32767 and 32769 white points. Only the two boundary columns
            # can differ. The exact order of tied samples is unrestricted.
            for light in (32767,32768):
                values=self.levels(low,1152,[light]*1152,2)
                self.assertEqual(values[:571],[1]*571)
                self.assertEqual(values[581:],[0]*571)
                self.assertEqual(values,sorted(values,reverse=True))
                self.assertIn(sum(values),(571,572,576) if light<32768 else (576,580,581))

    def test_spot_output_checked_after_range_clipping(self):
        for modern in (False,True):
            for limit in (1,2):
                fn=core.stream(b"{ pop 2 mul }",b"/FunctionType 4 /Domain [-1 1 -1 1] /Range [-%d %d]"%(limit,limit))
                data=state(screens.spot(b"5 0 R"),modern,objects={5:fn})
                if limit==1:
                    self.validate(data)
                    self.assertEqual(self.levels(data,4,[32768]*4,2),[1,1,0,0])
                else:
                    self.validate(data,"halftone.spot.output")
                    self.levels(data,4,[32768]*4,2,reject="Spot function output")

    def test_two_square_and_rectangle_tiling_at_translated_origins(self):
        width,height=79,73
        values=[(97*i+13*i*i)%65536 for i in range(width*height)]
        for w,h,u,v in ((5,5,6,6),(4,4,8,8),(2,5,6,3),(7,6,3,4),(1,3,4,9),(3,7,0,0)):
            size=w*h+u*v
            if w==h and u==v:
                row=bytes((107*i+43)%256 for i in range(size))
                obj=core.stream(row,b"/HalftoneType 10 /Xsquare %d /Ysquare %d"%(w,u))
                thresholds=[max(1,x)*257 for x in row]
            else:
                thresholds=[(3511*i+18)%65536 for i in range(size)]
                attrs=b"/HalftoneType 16 /Width %d /Height %d"%(w,h)
                if u:
                    attrs+=b" /Width2 %d /Height2 %d"%(u,v)
                obj=core.stream(struct.pack(">%dH"%size,*thresholds),attrs)
            for modern in (False,True):
                ox,oy=(13000001,-21000005) if modern else (0,0)
                attr=b"/HTO [%d %d]"%(ox,90-oy) if modern else b""
                data=state(b"5 0 R",modern,attr,{5:obj})
                self.validate(data)
                where=tiled(w,h,u,v,ox,oy)
                expected=[code(value,thresholds[where(i%width,i//width)],8) for i,value in enumerate(values)]
                self.assertEqual(self.levels(data,width,values,8),expected)

    def test_private_spot_names_give_one_portability_note_per_screen(self):
        for key in (b"/LineY",b"/Office",b"[/Office /Other /LineX]",b"[/LineX /Round]",b"[]"):
            self.validate(state(screens.spot(key),True))
            notes=[r for r in self.report["PortabilityAdvice"] if r["Code"]=="SpotFunctionName"]
            self.assertEqual(len(notes),int(b"Office" in key))
            if notes:
                self.assertEqual(notes[0]["Clause"],"10.6.5.2")
        self.validate(state(screens.spot(b"/Office"),False),"halftone.spot")
        self.assertNotIn("SpotFunctionName",{r["Code"] for r in self.report["PortabilityAdvice"]})
