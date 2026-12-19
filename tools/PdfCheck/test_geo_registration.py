"""PDF 2.0 12.10. Three-dimensional controls, display units and CRS identity."""
import unittest

import test_measurements as checks
import test_measurement_usage as usage
from test_measurements import geo,viewport,views,owner,GEOG,PROJ,POINTS


def crs(projected,code=None,wkt=None):
    raw=b"<< /Type /"+(b"PROJCS" if projected else b"GEOGCS")
    if code is not None:
        raw+=b" /EPSG %d"%code
    if wkt is not None:
        raw+=b" /WKT <"+wkt.hex().encode()+b">"
    return raw+b" >>"


def registered(source,target,x,y):
    ties=f"/GPTS [{x:.14f} {y:.14f}] /LPTS [0 0]".encode()
    return views([viewport(geo(b"/DCS "+target,ties,source))])


class TestGeoRegistration(unittest.TestCase):
    setUp=usage.TestMeasurementUsage.setUp
    query=usage.TestMeasurementUsage.query
    audit=checks.TestMeasurements.audit

    def test_registration_non_coplanar_controls_and_ambiguous_volume(self):
        for kind in (b"3D",b"RichMedia"):
            local=b"10 20 30  11 20 30  10 21 30  10 20 31"
            world=b"49 7 110  50 7 110  49 9 110  49 7 114"
            def table(global_points=world,points=local,matrix=b"",system=GEOG):
                ties=b"/GPTS ["+global_points+b"] /LPTS ["+points+b"]"
                return owner(kind,geo(matrix,ties,system))
            mid,=self.query(table(),"geo-position",5,10.25,20.25,30.25)
            self.assertEqual((mid["Method"],mid["Source"]),("Affine",{"X":49.25,"Y":7.5,"Z":111}))
            bad=table(world+b" 0 0 0",local+b" 10 20 31")
            self.assertEqual(self.query(bad,"geo-position",5,10.25,20.25,30.25),[None])
            plane=table(points=local.replace(b"10 20 31",b"11 21 30"))
            self.assertEqual(self.query(plane,"geo-position",5,10.25,20.25,30),[None])
            matrix=b"/PCSM [1 0 0 0 1 0 0 0 2 0 0 1]"
            self.assertEqual(self.query(table(matrix=matrix),"geo-position",5,10.25,20.25,30.25),[mid])
            result,=self.query(table(matrix=matrix,system=PROJ),"geo-position",5,10.25,20.25,30.25)
            self.assertEqual((result["Method"],result["Source"]["Z"]),("PCSM",61.5))

    def test_registration_display_units_consistency_and_axis_order(self):
        units=[("M","SQM",1,1),("KM","HA",1000,10000),("FT","SQKM",.3048,1e6),
               ("USFT","SQFT",1200/3937,(1200/3937)**2),("MI","A",1609.344,4046.8564224),
               ("NM","SQMI",1852,1609.344**2)]
        for linear,area,m,sq in units:
            attrs=f"/PDU [/{linear} /{area} /GRD]".encode()
            data=views([viewport(geo(attrs+b" /DCS "+PROJ))])
            table,=self.query(data,"registration",1,0)
            self.assertAlmostEqual(table["DisplayUnits"]["MetresPerUnit"],m,10)
            self.assertAlmostEqual(table["DisplayUnits"]["SquareMetresPerUnit"],sq,8)
            row,=self.query(data,"map-page",1,60,45)
            self.assertEqual(row["PreferredUnit"],linear)
            self.assertAlmostEqual(row["PreferredDisplay"]["X"],row["Display"]["X"]/m,8)
        numerical=views([viewport(geo(b"/PDU [/M /SQM /GRD]"))])
        point,=self.query(numerical,"map-page",1,60,45)
        self.assertEqual(point["PreferredUnit"],"GRD")
        self.assertAlmostEqual(point["PreferredDisplay"]["X"],55)
        self.assertAlmostEqual(point["PreferredDisplay"]["Y"],7.5/.9)
        for bad in (b"[]",b"/M",b"[/FT /FT /GRD]",b"[/DEG /A /M]"):
            pdf=views([viewport(geo(b"/PDU "+bad))])
            self.audit(pdf,"displayUnits")
            self.query(pdf,"registration",1,0,invalid=True)

    def test_registration_optional_viewport_type_and_reordered_point_attributes(self):
        points=POINTS.replace(b"/LAT /LON /ALT",b"/ALT /LAT /LON").replace(
            b"[49 7 3] [49 8 12]",b"[100 49 7] [115 49 8]")
        item=viewport(geo(),attrs=b"/PtData "+points).replace(b"/Type /Viewport",b"")
        data=views([b"5 0 R"],{5:item})
        table,=self.query(data,"registration",5)
        self.assertEqual(self.query(data,"registration",1,0),[table])
        self.assertEqual(table["Clouds"][0][1],{"Latitude":49,"Longitude":8,"Altitude":115})
        self.assertEqual([(p["X"],p["Y"]) for p in table["Bounds"]],[(0,0),(0,1),(1,1),(1,0)])

    def test_registration_wkt_root_identifier_and_declared_epsg(self):
        wkt1=(b'GEOGCS["Synthetic NAD83",DATUM["North American Datum 1983",'
              b'SPHEROID["GRS 1980",6378137,298.257222101],AUTHORITY["EPSG","6269"]],'
              b'PRIMEM["Greenwich",0],UNIT["degree",0.0174532925199433],AUTHORITY["EPSG","4269"]]')
        wkt2=(b'PROJCRS["Synthetic UTM",BASEGEOGCRS["NAD83",DATUM["North American Datum 1983",'
              b'ELLIPSOID["GRS 1980",6378137,298.257222101]],ID["EPSG",4269]],'
              b'CONVERSION["UTM zone 10N",METHOD["Transverse Mercator",ID["EPSG",9807]],'
              b'PARAMETER["Latitude of natural origin",0],PARAMETER["Longitude of natural origin",-123],'
              b'PARAMETER["Scale factor at natural origin",0.9996],PARAMETER["False easting",500000],'
              b'PARAMETER["False northing",0]],CS[Cartesian,2],AXIS["Easting",east],AXIS["Northing",north],'
              b'LENGTHUNIT["metre",1,ID["EPSG",9001]],ID["EPSG",26910]]')
        g=crs(False,wkt=wkt1)
        for p in (crs(True,wkt=wkt2),crs(True,26910,wkt2)):
            data=registered(g,p,46.6,-122.3)
            self.audit(data)
            row,=self.query(data,"map-page",1,0,0)
            self.assertIsNone(row["System"]["Epsg"])
            self.assertAlmostEqual(row["Display"]["X"],553613.6939758377,6)
            self.assertAlmostEqual(row["Display"]["Y"],5160953.085424144,6)
        conflicting=registered(g,crs(True,26911,wkt2),46.6,-122.3)
        self.audit(conflicting,"crsMismatch")
        self.query(conflicting,"map-page",1,0,0,invalid=True)
        no_id=wkt2.replace(b',ID["EPSG",26910]',b'')
        row,=self.query(registered(g,crs(True,wkt=no_id),46.6,-122.3),"map-page",1,0,0)
        self.assertIsNone(row["Display"])

    def test_registration_world_mercator_and_nad83_albers_reference(self):
        # Independent offline PROJ 9.8.1 coordinates in metres.
        cases=[(4326,3395,49.5,7.5,834896.1809495518,6327621.186434161),
               (4269,5070,38.5,-95.25,64793.02202283927,1719123.1478913384),
               (4269,26910,46.6,-122.3,553613.6939758377,5160953.085424144)]
        for src,dst,x,y,e,n in cases:
            g=crs(False,src)
            p=crs(True,dst)
            a,=self.query(registered(g,p,x,y),"map-page",1,0,0)
            b,=self.query(registered(p,g,e,n),"map-page",1,0,0)
            self.assertAlmostEqual(a["Display"]["X"],e,6)
            self.assertAlmostEqual(a["Display"]["Y"],n,6)
            self.assertAlmostEqual(b["Display"]["X"],x,10)
            self.assertAlmostEqual(b["Display"]["Y"],y,10)
        for src,dst,x,y in [(4326,5070,38,-96),(4269,5070,20,-96),(4326,3395,85,0)]:
            data=registered(crs(False,src),crs(True,dst),x,y)
            row,=self.query(data,"map-page",1,0,0)
            self.assertIsNone(row["Display"])
