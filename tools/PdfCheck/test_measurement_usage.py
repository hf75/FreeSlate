"""Segment, map coordinates, label formatting and access through public PDF APIs."""
import json
import math
import os
import subprocess
import unittest

import pymupdf as mu
import test_pdf as core
from test_measurements import viewport, views, geo, owner, GEOG, PROJ, POINTS
from test_access_rights import encrypted


def unit(label=b"m",factor=b"1",options=b""):
    return b"<< /U ("+label+b") /C "+factor+b" "+options+b" >>"


def measure(x=unit(),y=None,d=unit(),a=unit(b"m2"),t=unit(b"deg"),s=unit(b"%",b"100"),extra=b""):
    parts=[b"<< /Type /Measure /R (line scale)"]
    for key,value in ((b"X",x),(b"Y",y),(b"D",d),(b"A",a),(b"T",t),(b"S",s)):
        if value is not None:
            parts.extend((b"/"+key,b"["+value+b"]"))
    return b" ".join(parts+[extra,b">>"])


def sheet(modern=True,**kw):
    return views([viewport(measure(**kw),b"detail")],modern=modern)


class TestMeasurementUsage(unittest.TestCase):
    setUp=core.TestImport.setUp

    def query(self,pdf,verb,*args,password=None,invalid=False):
        self.source.write_bytes(pdf)
        env=os.environ.copy()
        if password:
            env["FREESLATE_PDF_PASSWORD"]=password
        result=subprocess.run([*core.CHECK,verb,self.source,*map(str,args)],env=env,capture_output=True,timeout=45)
        self.assertEqual(self.source.read_bytes(),pdf)
        self.assertEqual(result.returncode,1 if invalid else 0,result.stderr)
        if invalid:
            self.assertFalse(result.stdout)
            self.assertTrue(result.stderr)
            return result.stderr
        return [json.loads(line) for line in result.stdout.splitlines()]

    def test_reverse_viewport_selection_and_default_coordinates(self):
        for modern in (False,True):
            back=viewport(measure(x=unit(b"m",b".5")),b"back")
            front=viewport(measure(x=unit(b"ft",b"2"),extra=b"/O [20 12]"),b"top",b"50 40 10 5")
            blocked=viewport(name=b"opaque",bounds=b"20 12 30 18")
            pdf=views([back,front,blocked],modern=modern)
            a,b,c,d=self.query(pdf,"measure",1,10,5,80,60, 80,60,10,5, 26,15,0,0, -1,5,10,8)
            self.assertEqual((a["ViewportIndex"],a["Name"],a["DirectionX"],a["DirectionY"]),(1,"top",-1,-1))
            self.assertEqual([a[k]["Value"] for k in ("StartX","StartY","EndX","EndY","DeltaX","DeltaY")],
                             [20,14,-120,-96,-140,-110])
            self.assertEqual((b["ViewportIndex"],b["Name"],b["StartX"]["Value"],b["DeltaY"]["Value"]),(0,"back",40,-27.5))
            self.assertIsNone(c)
            self.assertIsNone(d)

    def test_conversion_and_incomparable_axes(self):
        for modern in (False,True):
            args=dict(x=unit(b"m",b"2"),y=unit(b"cm",b"100"),d=unit(b"km",b".001"),a=unit(b"ha",b".0001"))
            data=sheet(modern,**args,extra=b"/CYX .01")
            a,b,c=self.query(data,"measure",1,0,0,3,8, 2,1,2,-1, 0,0,0,0)
            self.assertAlmostEqual(a["Distance"]["Value"],.01)
            self.assertAlmostEqual(a["Area"]["Value"],.0048)
            self.assertAlmostEqual(a["Angle"]["Value"],math.degrees(math.atan2(8,6)))
            self.assertAlmostEqual(a["Slope"]["Value"],800/6)
            self.assertIsNone(b["Slope"])
            self.assertEqual(b["Angle"]["Value"],-90)
            self.assertEqual(c["Distance"]["Value"],0)
            self.assertIsNone(c["Angle"])
            result,=self.query(sheet(modern,**args),"measure",1,0,0,3,8)
            self.assertEqual([result[k] for k in ("Distance","Area","Angle")],[None]*3)
            self.assertAlmostEqual(result["Slope"]["Value"],80000/6)
            result,=self.query(sheet(modern,t=None,s=None),"measure",1,1,1,2,2)
            self.assertIsNone(result["Slope"])
            self.assertIsNone(result["Angle"])

    def test_mixed_units_and_fractional_remainder(self):
        for modern in (False,True):
            for denominator,fixed,expected in [(8,False,"7 5/8"),(16,False,"7 11/16"),(32,True,"7 22/32")]:
                options=b"/F /F /D %d"%denominator
                distance=unit(b"mi")+unit(b"ft",b"5280")+unit(b"in",b"12",options+(b" /FD true" if fixed else b""))
                sample=sheet(modern,d=distance)
                a,b,c=self.query(sample,"measure",1,0,0,1.4505,0, 0,0,3,0, 0,0,0,0)
                self.assertEqual(a["Distance"]["Display"],f"1 mi 2,378 ft {expected} in ")
                self.assertEqual(b["Distance"]["Display"],"3 mi ")
                self.assertEqual(c["Distance"]["Display"],"0 mi ")

    def test_precision_grouping_rounding_boundaries(self):
        for modern in (False,True):
            for options,expected in [
                (b"/D 1000 /FD true /RT (.) /RD (,) /O /P /PS () /SS (.)","mm.1.234,500"),
                (b"/D 100 /RD () /RT () /PS () /SS ()","1234.5mm"),
                (b"/D 20 /FD true","1,234.50 mm "),
                (b"/F /R","1,235 mm "),(b"/F /T","1,234 mm "),(b"/F /F","1,234 1/2 mm ")]:
                result,=self.query(sheet(modern,d=unit(b"mm",b"1",options)),"measure",1,0,0,1234.5,0)
                self.assertEqual(result["Distance"]["Display"],expected)
            result,=self.query(sheet(modern,x=unit(b"km")),"measure",1,1,0,-.999,0)
            self.assertEqual(result["DeltaX"]["Display"],"-2 km ")

    def test_map_registration_neatline_and_point_clouds(self):
        opts=b"/Bounds [0 0 1 0 0 1] /PDU [/KM /HA /DEG] /DCS "+PROJ
        vp=viewport(geo(opts),attrs=b"/PtData ["+POINTS+b"]")
        pdf=views([vp])
        table,=self.query(pdf,"registration",1,0)
        self.assertEqual(len(table["Points"]),4)
        self.assertEqual(table["PreferredUnits"],["KM","HA","DEG"])
        self.assertEqual(table["Clouds"][0][1],{"Latitude":49,"Longitude":8,"Altitude":12})
        a,b,c,d=self.query(pdf,"map-page",1,0,0,60,45,91,61,125,1)
        self.assertEqual(a["Method"],"ControlPoint")
        self.assertEqual(b["Method"],"Affine")
        self.assertEqual(b["Source"],{"X":49.5,"Y":7.5,"Z":0})
        self.assertEqual(b["DisplaySystem"]["Epsg"],3857)
        self.assertAlmostEqual(b["Display"]["X"],834896.18094955,6)
        self.assertIsNone(c)
        self.assertIsNone(d)
        # VP orientation controls the mapping of unit points on the page.
        vp=viewport(geo(b"/DCS << /Type /GEOGCS /EPSG 4258 >>"),bounds=b"120 90 0 0")
        a,=self.query(views([vp]),"map-page",1,0,0)
        self.assertEqual(a["Source"],{"X":50,"Y":8,"Z":0})
        self.assertIsNone(a["Display"])

    def test_projected_matrix_has_priority_in_two_and_three_dimensions(self):
        transform=b"/PCSM [2 3 4 5 6 7 8 9 10 11 12 13]"
        for role in (b"Image",b"Form"):
            a,=self.query(owner(role,geo(transform,crs=PROJ)),"geo-position",5,0,0)
            self.assertEqual(a["Method"],"PCSM")
            self.assertEqual(a["Source"],{"X":11,"Y":12,"Z":0})
            b,=self.query(owner(role,geo(transform,crs=GEOG)),"geo-position",5,0,0)
            self.assertEqual(b["Method"],"ControlPoint")
            self.assertEqual(b["Source"],{"X":49,"Y":7,"Z":0})
        for role in (b"3D",b"RichMedia"):
            ties=b"/GPTS [49 7 31] /LPTS [1 2 3]"
            a,=self.query(owner(role,geo(transform,ties,PROJ)),"geo-position",5,1,2,3)
            self.assertEqual(a["Source"],{"X":47,"Y":54,"Z":61})
            data=owner(role,geo(transform,ties,GEOG))
            b,=self.query(data,"geo-position",5,1,2,3)
            self.assertEqual(b["Source"],{"X":49,"Y":7,"Z":31})
            c,=self.query(data,"geo-position",5,1,2,4)
            self.assertIsNone(c)

    def test_ambiguous_or_incomplete_ties_do_not_imply_a_transform(self):
        for t in (b"/GPTS [0 0 2 0 2 2 0 3] /LPTS [0 0 1 0 1 1 0 1]",
                  b"/GPTS [0 0 2 0 3 0] /LPTS [0 0 .1 0 1 0]",
                  b"/GPTS [0 0] /LPTS [0 0]"):
            pdf=views([viewport(geo(ties=t))])
            a,b=self.query(pdf,"map-page",1,0,0,60,45)
            self.assertEqual(a["Method"],"ControlPoint")
            self.assertIsNone(b)
        ambiguous=owner(b"Image",geo(ties=b"/GPTS [0 0 1 3] /LPTS [0 0 0 0]"))
        result,=self.query(ambiguous,"geo-position",5,0,0)
        self.assertIsNone(result)
        self.query(owner(b"Form",geo(ties=b"/GPTS [1 2]")),"registration",5,invalid=True)
        self.query(sheet(x=unit(b"z",options=b"/D 0")),"measure",1,0,1,2,3,invalid=True)
        self.query(sheet(),"measure",1,0,1,2,"NaN",invalid=True)

    def test_measurement_extraction_requires_copy_rights(self):
        for pdf,verb,args in [(sheet(),"measure",[1,0,0,5,4]),
                              (views([viewport(geo())]),"map-page",[1,0,0]),
                              (owner(b"Image",geo()),"registration",[5])]:
            secured=encrypted(mu.PDF_ENCRYPT_AES_256,mu.PDF_PERM_PRINT,pdf)
            error=self.query(secured,verb,*args,password="reader",invalid=True)
            self.assertIn(b"prohibit content extraction",error)
            response,=self.query(secured,verb,*args,password="owner")
            self.assertIsNotNone(response)
