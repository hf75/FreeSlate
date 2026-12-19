"""Rectilinear and geographic registration under 12.9 and 12.10."""
import json
import unittest

import test_pdf as core
from test_document import page
from test_validation import base

GEOG=b"<< /Type /GEOGCS /EPSG 4326 >>"
PROJ=b"<< /Type /PROJCS /EPSG 3857 >>"
TIES=b"/GPTS [49 7 49 8 50 8 50 7] /LPTS [0 0 1 0 1 1 0 1]"
BASIC=b"/Type /Measure /Subtype /GEO /GCS "+GEOG+b" "
POINTS=b"<< /Type /PtData /Subtype /Cloud /Names [/LAT /LON /ALT] /XPTS [[49 7 3] [49 8 12]] >>"
NUMBER=b"<< /Type /NumberFormat /U (m) /C 0.1 >>"
SCALE=b"<< /Type /Measure /Subtype /RL /R (scale) /X [6 0 R] /D [6 0 R] /A [6 0 R] >>"


def geo(extra=b"",ties=TIES,crs=GEOG):
    return b"<< /Type /Measure /Subtype /GEO /GCS "+crs+b" "+ties+b" "+extra+b" >>"


def viewport(measure=b"",name=b"",bounds=b"0 0 120 90",attrs=b""):
    return (b"<< /Type /Viewport /BBox ["+bounds+b"] /Name ("+name+b") "+
            (b"/Measure "+measure if measure else b"")+b" "+attrs+b" >>")


def views(entries,more=None,modern=True):
    items={3:page(b"/Resources << >> /VP ["+b" ".join(entries)+b"]")}
    items.update(more or {})
    return base(extra=items,v20=modern)


def owner(role,measure,other=b"",more=None):
    if role==b"Viewport":
        return views([viewport(measure,attrs=other)],{5:b"null",**more} if more else None)
    key=b"/GEO " if role in (b"3D",b"RichMedia") else b"/Measure "
    fields=b"/Subtype /"+role+b" "+key+measure+b" "+other
    if role==b"Image":
        node=core.stream(b"A",fields+b"/Type /XObject /Width 1 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceGray")
    elif role==b"Form":
        node=core.stream(b"",fields+b"/Type /XObject /BBox [0 0 1 1] /Resources << >>")
    else:
        node=b"<< /Type /Annot /Rect [0 0 2 2] "+fields+b" >>"
    return base(extra={5:node,**(more or {})},v20=True)


class TestMeasurements(unittest.TestCase):
    setUp=core.TestImport.setUp

    def audit(self,source,*required,code=None):
        self.source.write_bytes(source)
        proc=core.probe("validate", self.source, timeout=30)
        self.assertEqual(self.source.read_bytes(),source)
        self.assertNotIn(b"secret-map",proc.stdout)
        self.assertNotIn(b"private-column",proc.stdout)
        report=json.loads(proc.stdout)
        self.assertFalse(report["Recovered"])
        measured={item["Code"][8:] for item in report["Issues"] if item["Code"].startswith("measure.")}
        self.assertEqual(measured,set(required),report["Issues"])
        if code!="check":
            self.assertEqual(proc.returncode,int(bool(required)) if code is None else code,report["Issues"])
        return report["Measurements"]

    def test_viewport_rectangle_label_and_reused_measure(self):
        for modern in (False,True):
            source=views([viewport(b"5 0 R",bounds=b"100 70 0 0"),viewport(b"5 0 R"),viewport()],
                         {5:SCALE,6:NUMBER},modern)
            stats=self.audit(source)
            self.assertEqual((stats["Viewports"],stats["Rectilinear"],stats["NumberFormats"]),(3,1,1))
            self.audit(views([b"<< /Type /Other /Name /X /Measure 7 >>"],modern=modern),
                       "viewportType","viewportBounds","dictionary","text")
            self.audit(views([viewport(b"<< /R 1 /X [] /O [0] /CYX /X >>")],modern=modern),
                       "text","units","origin","conversion")
            self.audit(views([viewport(b"<< /Subtype /Custom >>")],modern=modern),"subtype",code=3)

    def test_rectilinear_number_formats(self):
        for modern in (False,True):
            def source(num,units=b"[6 0 R]"):
                return views([viewport(b"5 0 R")],{5:SCALE.replace(b"/X [6 0 R]",b"/X "+units),6:num},modern)
            extra=(b"[6 0 R << /U (mm) /C 1000 /F /F /D 8 /FD true /O /P /RT (.) /RD (,) /PS () /SS () >>]")
            self.audit(source(NUMBER,extra))
            self.audit(source(b"<< /U (mm) /C .001 /D 100 /FD false /F /D >>"))
            self.audit(source(b"<< /U () /C 10 /F /D /D 4 >>"),"precision")
            self.audit(source(b"<< /U () /C 10 /F /F /D 0 >>"),"precision")
            self.audit(source(b"<< /Type /Other /O /X /FD /No /F /Z /U 3 >>"),"formatType","factor","text","formatOptions")
            self.audit(source(NUMBER,b"[6 0 R << /U (km) /C 0.001 >>]"),"unitOrder")
            self.audit(source(NUMBER,b"[false]"),"format")

    def test_all_geospatial_measure_owners_and_point_arrays(self):
        for kind in (b"Image",b"Form",b"Viewport"):
            source=owner(kind,geo(b"/DCS "+PROJ+b" /PDU [/KM /SQM /DEG]"),
                         b"/PtData [6 0 R 6 0 R]",{6:POINTS})
            stats=self.audit(source)
            self.assertEqual((stats["Geospatial2D"],stats["Geographic"],stats["Projected"],
                             stats["RegistrationPoints"],stats["PointSets"],stats["PointRows"]),(1,1,1,4,1,2))
            self.audit(owner(kind,geo(ties=b"/GPTS [0 0]")),"localPoints")
            self.audit(owner(kind,geo(ties=b"/GPTS [0 0 1 1] /LPTS [0 0]")),"pointCount")
            self.audit(owner(kind,geo(ties=b"/GPTS [0 0 8] /LPTS [0 0 2]")),"globalPoints","localPoints")
            self.audit(owner(kind,geo(ties=b"/GPTS [0 0] /LPTS [-1 0]")),"localPoints")
            self.audit(owner(kind,geo(b"/Bounds [0 1 0 0] /PCSM [1 0] /PDU [/M /A /DEGREES]")),
                       "bounds","matrix","displayUnits")

    def test_coordinate_system_identifiers_and_wkt(self):
        def crs(space):
            return owner(b"Image",geo(crs=b"<< "+space+b" >>"))
        self.audit(crs(b"/Type /GEOGCS /EPSG 4326"))
        self.audit(crs(b"/Type /PROJCS /EPSG 3857"))
        self.audit(crs(b"/Type /GEOGCS"),"crsDefinition")
        self.audit(crs(b"/Type /GEOGCS /EPSG 123.0"),"epsg")
        self.audit(crs(b"/Type /Bad /EPSG 4326"),"crsType")
        for value in (b"secret-map",b'GEOGCS["secret-map"]',b'GEOGCS["x",DATUM["y"],UNIT["z",1])',b"\x80"):
            self.audit(crs(b"/Type /GEOGCS /WKT <"+value.hex().encode()+b">"),"wkt")
        self.audit(crs(b"/Type /GEOGCS /WKT (secret-map) /EPSG 1"),"wkt","crsDefinition")
        self.audit(owner(b"Image",geo(crs=b"false")),"coordinates")

    def test_point_cloud_shape_and_private_names(self):
        def pts(raw):
            return owner(b"Image",geo(),b"/PtData "+raw)
        self.audit(pts(POINTS))
        self.audit(pts(POINTS.replace(b"/Cloud",b"/Other")),"pointType")
        self.audit(pts(POINTS.replace(b"/Names",b"/Other")),"pointColumns")
        self.audit(pts(POINTS.replace(b"/LAT",b"(LAT)")),"pointName")
        self.audit(pts(POINTS.replace(b"49 7 3",b"49 7")),"pointWidth")
        self.audit(pts(POINTS.replace(b"49 7 3",b"49 7 (secret-map)")),"pointValue")
        self.audit(pts(POINTS.replace(b"/ALT",b"/private-column")),"pointExtension",code=3)
        self.audit(pts(b"[true]"),"pointSet")
        self.audit(views([viewport(attrs=b"/PtData "+POINTS)]),"pointOwner")

    def test_three_dimensional_registration_points(self):
        for role in (b"3D",b"RichMedia"):
            ties=b"/GPTS [49 7 250 49.5 8 200] /LPTS [800 -7 0 300 800 2]"
            stats=self.audit(owner(role,geo(ties=ties)),code="check")
            self.assertEqual((stats["Geospatial3D"],stats["RegistrationPoints"]),(1,2))
            self.audit(owner(role,geo()),"globalPoints","localPoints",code="check")
