"""PDF 2.0 12.10.2. The display CRS can differ from the map's own CRS."""
import unittest
import test_measurement_usage as usage
from test_measurements import geo, viewport, views, owner


def crs(code):
    kind = b"GEOGCS" if code in (4326,4979,4258,4937) else b"PROJCS"
    return b"<< /Type /%s /EPSG %d >>" % (kind,code)


def point(source, target, x, y, z=None):
    coord = f"{x:.14f} {y:.14f}".encode()
    if z is None:
        ties = b"/GPTS ["+coord+b"] /LPTS [0 0]"
    else:
        ties = b"/GPTS ["+coord+b" "+str(z).encode()+b"] /LPTS [0 0 0]"
    return geo(b"/DCS "+crs(target),ties,crs(source))


def batch(positions):
    # Query the lower-left control point in each non-overlapping viewport.
    # The odd gaps prevent a point on one boundary selecting an adjacent view.
    items = [viewport(point(*p),bounds=b"%d 0 %d 1"%(2*i,2*i+1)) for i,p in enumerate(positions)]
    return views(items),[a for i in range(len(items)) for a in (2*i,0)]


class TestMapDisplay(unittest.TestCase):
    setUp = usage.TestMeasurementUsage.setUp
    query = usage.TestMeasurementUsage.query

    def positions(self,entries):
        pdf, points = batch(entries)
        rows = self.query(pdf,"map-page",1,*points)
        self.assertEqual(len(rows), len(entries))
        return rows

    def test_wgs84_utm_both_hemispheres_boundaries_and_extended_zones(self):
        # Reference coordinates from the offline pyproj/PROJ comparison.
        entries = [(32632,49.5,7.5,391390.555443337,5484122.006382937),
                   (32756,-33.8,151.2,333374.815694989,6258562.961119425),
                   (32633,78,10,384085.475123261,8663320.20140382),
                   (32632,60,4,221288.770247631,6661953.040544909),
                   (32601,0,-180,166021.443080541,0),
                   (32660,0,180,833978.556919462,0)]
        forward = self.positions([(4326,z,x,y) for z,x,y,e,n in entries])
        inverse = self.positions([(z,4326,e,n) for z,x,y,e,n in entries])
        for (z,x,y,e,n),a,b in zip(entries,forward,inverse):
            self.assertEqual(a["DisplaySystem"]["Epsg"],z)
            self.assertAlmostEqual(a["Display"]["X"],e,6)
            self.assertAlmostEqual(a["Display"]["Y"],n,6)
            self.assertAlmostEqual(b["Display"]["X"],x,10)
            self.assertAlmostEqual(b["Display"]["Y"],y,10)

    def test_etrs89_and_wgs84_utm_use_separate_datums(self):
        a,b,c = self.positions([(4258,25832,49.5,7.5),(25832,4258,391390.555442304,5484122.006260053),
                                (3857,32632,834896.180949552,6360130.74092142)])
        self.assertAlmostEqual(a["Display"]["X"],391390.555442304,6)
        self.assertAlmostEqual(a["Display"]["Y"],5484122.006260053,6)
        self.assertAlmostEqual(b["Display"]["X"],49.5,10)
        self.assertAlmostEqual(b["Display"]["Y"],7.5,10)
        self.assertAlmostEqual(c["Display"]["Y"],5484122.006382937,6)
        for row in self.positions([(4258,32632,48,9),(4326,25832,48,9),(25832,3857,500000,5400000),
                                   (4326,32600,45,9),(4326,32761,-45,10),(4326,32632,-1,9),
                                   (4326,32732,1,9),(4326,32632,85,9),(4326,32732,-81,9),
                                   (4326,32632,48,60),(32632,4326,500000,10000000)]):
            self.assertIsNone(row["Display"])
            self.assertIsNotNone(row["Source"])

    def test_utm_3d_leaves_height_unchanged(self):
        for kind in (b"3D",b"RichMedia"):
            for src,dst in ((4979,32632),(4937,25832)):
                data = owner(kind,point(src,dst,48,9,175.25))
                row, = self.query(data,"geo-position",5,0,0,0)
                self.assertEqual(row["Display"]["Z"],175.25)
                self.assertAlmostEqual(row["Display"]["X"],500000,7)
