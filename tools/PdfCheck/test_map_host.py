"""12.10.2. An optional host supplies an otherwise unavailable display CRS."""
import unittest

import test_measurement_usage as usage
from test_measurements import geo,viewport,views,GEOG,PROJ
from test_geo_registration import crs,registered


class TestMapHost(unittest.TestCase):
    setUp=usage.TestMeasurementUsage.setUp
    query=usage.TestMeasurementUsage.query

    def test_registration_custom_projection_host_is_explicit_and_bounded(self):
        target=crs(True,wkt=(b'PROJCS["Local survey",GEOGCS["Synthetic",'
            b'DATUM["Reference",SPHEROID["WGS 84",6378137,298.257223563]],'
            b'PRIMEM["Greenwich",0],UNIT["degree",0.0174532925199433]],'
            b'PROJECTION["Local survey"],UNIT["metre",1]]'))
        data=views([viewport(geo(b"/Bounds [0 0 1 0 0 1] /DCS "+target))])
        direct,=self.query(data,"map-page",1,60,45)
        self.assertIsNone(direct["Display"])
        used,excluded=self.query(data,"map-host-check",1,60,45,119,89)
        self.assertEqual(used["calls"],1)
        self.assertEqual(used["result"]["Source"],direct["Source"])
        self.assertEqual(used["result"]["Display"],{"X":90,"Y":247.5,"Z":0})
        self.assertEqual(excluded,{"calls":0,"result":None})
        known,=self.query(registered(GEOG,PROJ,49,7),"map-host-check",1,0,0)
        self.assertEqual(known["calls"],0)
        self.assertIsNotNone(known["result"]["Display"])
        outside,=self.query(registered(GEOG,PROJ,89,7),"map-host-check",1,0,0)
        self.assertEqual(outside["calls"],0)
        self.assertIsNone(outside["result"]["Display"])
