"""12.9. Measure whole paths in one viewport and round the final unit."""
import math
import unittest

import test_measurement_usage as usage
from test_measurement_usage import unit,measure,sheet
from test_measurements import viewport,views


class TestMeasurementPaths(unittest.TestCase):
    setUp=usage.TestMeasurementUsage.setUp
    query=usage.TestMeasurementUsage.query

    def path(self,pdf,*points,closed=False):
        result,=self.query(pdf,"measure-path",1,"closed" if closed else "open",*points)
        return result

    def test_measurement_first_viewport_applies_to_the_complete_path(self):
        for modern in (False,True):
            back=viewport(measure(x=unit(b"m",b"10")),b"back")
            front=viewport(measure(x=unit(b"m",b"2"),y=unit(b"cm",b"300"),
                                   d=unit(b"km",b".001"),a=unit(b"ha",b".0001"),extra=b"/CYX .01"),
                           b"front",b"2 2 0 0")
            data=views([back,front],modern=modern)
            route=self.path(data,0,0,3,0,3,4)
            self.assertEqual((route["Name"],route["Vertices"],route["Closed"],route["Area"]),("front",3,False,None))
            self.assertAlmostEqual(route["Distance"]["Value"],.018)
            polygon=self.path(data,0,0,3,0,3,4,closed=True)
            self.assertAlmostEqual(polygon["Distance"]["Value"],(18+math.hypot(6,12))/1000)
            self.assertAlmostEqual(polygon["Area"]["Value"],.0036)
            self.assertEqual(polygon["ViewportIndex"],1)
            reverse=self.path(data,3,4,3,0,0,0,closed=True)
            self.assertEqual((reverse["Name"],reverse["Area"]["Value"],reverse["Distance"]["Value"]),("back",600,120))
            self.assertIsNone(self.path(data,-1,0,0,0,3,4))
            front=viewport(name=b"opaque",bounds=b"0 0 2 2")
            self.assertIsNone(self.path(views([back,front],modern=modern),1,1,3,4))

    def test_measurement_concave_polygon_distant_origin_and_explicit_return(self):
        for modern in (False,True):
            base=12345678
            anchor=b"%d %d %d %d"%(base+8,base,base,base+8)
            data=views([viewport(measure(extra=b"/O [12 34]"),bounds=anchor)],modern=modern)
            points=[(0,0),(0,5),(2,5),(2,1),(4,1),(4,0)]
            for order in (points,points[::-1],points+[points[0]]):
                result=self.path(data,*(base+c for pair in order for c in pair),closed=True)
                self.assertEqual((result["Distance"]["Value"],result["Area"]["Value"]),(18,12))
            result=self.path(sheet(modern,y=unit(b"s")),0,0,1,1,1,3,closed=True)
            self.assertEqual((result["Distance"],result["Area"]),(None,None))
            self.query(data,"measure-path",1,"closed",0,0,1,1,invalid=True)
            self.query(data,"measure-path",1,"open",0,0,"NaN",1,invalid=True)

    def test_measurement_exact_decimal_midpoints_and_last_unit_flags(self):
        for modern in (False,True):
            x=unit(b"u",options=b"/D 100 /FD true /O /P /PS () /SS (.)")
            data=sheet(modern,x=x,d=unit(b"m",options=b"/D 100 /FD true /RD (,) /RT (.)"))
            rows=self.query(data,"measure",1,0,0,1.005,0,0,0,-1.005,0,0,0,1.0049999999,0,
                            0,0,999.995,0,0,0,4,0)
            self.assertEqual([r["DeltaX"]["Display"] for r in rows[:3]],["u.1.01","u.-1.01","u.1.00"])
            self.assertEqual([r["Distance"]["Display"] for r in rows],[
                "1,01 m ","1,01 m ","1,00 m ","1.000,00 m ","4 m "])
            larger=unit(b"ft",options=b"/F /R")
            smaller=unit(b"in",b"12",b"/F /F /D 8 /FD true")
            mixed=self.path(sheet(modern,d=larger+smaller),0,0,1,0,1.625,0)
            self.assertEqual(mixed["Distance"]["Display"],"1 ft 7 4/8 in ")
