"""EC3 issue 156, Table 323a. AP 242 occurrence identity after host decoding."""
import base64
import unittest
import test_pdf as core
from test_artwork import run
from test_artwork_instances import models


KEY=b"00112233-4455-6677-8899-aabbccddeeff"
OTHER=b"88664422-0011-4321-8754-112233445566"


class TestArtworkStep(unittest.TestCase):
    setUp=core.TestImport.setUp

    def test_artwork_step_match_occurrence_from_host_decoder(self):
        for subtype in (b"step",b"step+xml",b"step+zip",b"step-xml+zip"):
            data=models(b"model#2F"+subtype,KEY,OTHER+b","+KEY.upper())
            rows=run(self.source,data,"step-host","activate","node:"+KEY.decode(),
                     "visible:"+KEY.decode()+":0")["log"]
            self.assertTrue(rows[1]["Active"])
            self.assertEqual(rows[1]["poses"][-1]["Opacity"],.5)
            self.assertIsNone(rows[1]["poses"][0]["Opacity"])
            self.assertEqual(base64.b64decode(rows[2]["value"]),b"first")
            self.assertEqual([p["Visible"] for p in rows[3]["poses"]],[True,False])
        data=models(b"model#2Fstep",KEY,KEY.upper(),selected=14)
        rows=run(self.source,data,"step-host","activate","node:"+KEY.decode())["log"]
        self.assertEqual(rows[1]["poses"][0]["Opacity"],.25)
        self.assertEqual(base64.b64decode(rows[2]["value"]),b"\x01\xff")

    def test_artwork_step_missing_duplicate_and_caption_only_are_rejected(self):
        for keys in (OTHER,b"!"+KEY,b"caption",KEY+b","+KEY.upper()):
            data=models(b"model#2Fstep",KEY,keys)
            result=run(self.source,data,"step-host","try")["log"][-1]
            self.assertFalse(result["Active"])
            self.assertEqual(result["Status"],"U")
        data=models(b"model#2Fstep",KEY,KEY)
        run(self.source,data,"step-host","activate","visible:"+OTHER.decode()+":1",fail=True)
        self.assertFalse(run(self.source,data,"try")["log"][-1]["Active"])
