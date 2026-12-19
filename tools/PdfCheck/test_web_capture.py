"""Independent Web Capture fixtures. No request in these files is executed."""
from hashlib import md5,sha256
import json
import subprocess
import unittest
import zlib

import test_pdf as core
import test_document as doc
import test_validation as checks
from test_associated import version2


ID=md5(b"shared bytes").hexdigest().encode()
PDF_ID=b"<"+ID+b">"
URL=b"http://origin.test/path/content"
REQUEST=b"mode=example&v=1\0"
HEADER=b"X-Example: restricted\r\nX-Second: two\r\n"


def captured(modern=True,changes=(),post=True):
    history= b"/SpiderInfo << /V 1.0 /C [8 0 R 7 0 R] >>"
    ids= b"/IDS << /Names ["+PDF_ID+b" [9 0 R 10 0 R]] >>"
    urls= b"/URLS << /Names [("+URL+b") [10 0 R 9 0 R]] >>"
    resources=b"/Resources << /XObject << /Frame 11 0 R /Other 12 0 R /Nested 13 0 R >> >>"
    page=b"/ID "+PDF_ID+b" "+resources
    image=b"/Type /XObject /Subtype /Image /ColorSpace /DeviceRGB /Width 1 /Height 1 /BitsPerComponent 8 /ID "+PDF_ID
    commands=b"q 20 0 0 20 10 10 cm /Frame Do /Frame Do /Other Do Q"
    data={
        1:doc.catalog(history+b" /Names << "+ids+b" "+urls+b" >>"),
        2:b"<< /Type /Pages /Count 2 /MediaBox [0 0 120 90] /Kids [3 0 R 5 0 R] >>",
        3:doc.page(page+b" /PZ 1.5"),
        5:doc.page(page).replace(b"/Contents 4 0 R",b"/Contents 6 0 R"),
        6:core.stream(b"/Nested Do /Nested Do"),
        7:b"<< /URL (http://origin.test/path/post) /L 3 /F 3 /H <"+HEADER.hex().encode()+b"> "+
          (b"/P 14 0 R " if post else b"")+b"/S 15 0 R >>",
        8:b"<< /URL (http://origin.test/path/search?q=term) /F 4 >>",
        9:b"<< /Type /SpiderContentSet /S /SPS /ID "+PDF_ID+b" /O [3 0 R 5 0 R] /T (Record) "
          b"/TID <"+md5(b"Record").hexdigest().encode()+b"> /TS (D:20221003125000Z) /CT (text/html) "
          b"/SI [<< /AU << /U ("+URL+b") /C [[(http://old.test/start) (http://next.test/redirect)] "
          b"[(http://other.test/) ("+URL+b")]] >> /TS (D:20240101) /E (D:20250101) /S 2 /C 7 0 R >> "
          b"<< /AU (http://origin.test/path/search?q=term) /S 1 /C 8 0 R >>] >>",
        10:b"<< /S /SIS /ID "+PDF_ID+b" /O [11 0 R 12 0 R] /R [2 1] /CT (image/gif) /SI << /AU ("+URL+b") >> >>",
        11:core.stream(b"\x01\xff\x33",image),
        12:core.stream(b"\x99\x88\x77",image),
        13:core.stream(b"/Part Do /Part Do",b"/Type /XObject /Subtype /Form /BBox [0 0 100 50] "
                       b"/Resources << /XObject << /Part 11 0 R >> >>"),
        14:core.stream(zlib.compress(REQUEST),b"/Filter /FlateDecode"),
        15:b"<< /G << /Mode /Capture /Owner 16 0 R >> /C << /ADBE::1.0:HTML << /Level 2 /Local 16 0 R >> >> >>",
        16:b"<< /Local true >>"}
    for number,before,after in changes:
        if before not in data[number]: raise AssertionError((number,before))
        data[number]=data[number].replace(before,after,1)
    return version2(data,commands) if modern else core.pdf(commands,data)


class TestWebCapture(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=checks.TestValidation.validate

    def inspect(self,data,*args):
        self.source.write_bytes(data)
        proc=subprocess.run([*core.CHECK,"web-capture",self.source,*args],capture_output=True,timeout=60)
        self.assertEqual(proc.returncode,0,proc.stderr)
        self.assertEqual(self.source.read_bytes(),data)
        return json.loads(proc.stdout)

    def test_mixed_name_trees_and_lookup_by_member_identity(self):
        for modern in False,True:
            data=captured(modern)
            self.validate(data)
            record=self.inspect(data,"--url","HTTP://ORIGIN.test:80/path/zoom/../content#fragment",
                                "--id",ID.decode(),"--object","11")
            self.assertEqual(record["Version"],1)
            self.assertEqual((record["ByUrl"],record["ById"],record["Parent"]),([10,9],[9,10],10))
            self.assertEqual([s["Type"] for s in record["Sets"]],["SPS","SIS"])
            self.assertEqual([c["ObjectNumber"] for c in record["Commands"]],[8,7])
            self.assertEqual(record["PreferredZoom"],{"1":1.5})
            first=record["Sets"][0]
            self.assertEqual([m["Page"] for m in first["Objects"]],[1,2])
            self.assertEqual((first["Title"],first["TextIdHex"]),("Record",md5(b"Record").hexdigest().upper()))
            self.assertEqual(first["Objects"][0]["PreferredZoom"],1.5)

    def test_source_history_alias_chains_and_timestamps(self):
        capture=self.inspect(captured())
        page,images=capture["Sets"]
        self.assertEqual((page["ContentType"],page["Created"]),("text/html","D:20221003125000Z"))
        first,second=page["Sources"]
        self.assertEqual(first["Chains"],[["http://old.test/start","http://next.test/redirect",URL.decode()],
                                          ["http://other.test/",URL.decode()]])
        self.assertEqual((first["Checked"],first["Expires"],first["Submission"],second["Submission"]),
                         ("D:20240101","D:20250101",2,1))
        self.assertEqual((first["Command"]["ObjectNumber"],second["Command"]["ObjectNumber"]),(7,8))
        self.assertEqual(images["Sources"][0]["Url"],URL.decode())
        self.assertIsNone(images["Sources"][0]["Command"])

    def test_count_referring_pages_once_through_shared_resources_and_forms(self):
        for modern in False,True:
            items=self.inspect(captured(modern))["Sets"][1]["Objects"]
            self.assertEqual([(i["ObjectNumber"],i["ReferenceCount"],i["ObservedPages"]) for i in items],
                             [(11,2,2),(12,1,1)])
            self.validate(captured(modern,[(10,b"/R [2 1]",b"/R [4 2]")]),"capture.referenceCount")
            changes=[(10,b"/O [11 0 R 12 0 R] /R [2 1]",b"/O [11 0 R] /R 2"),
                     (12,b" /ID "+PDF_ID,b"")]
            self.validate(captured(modern,changes))
            self.validate(captured(modern,changes+[(10,b"/R 2",b"/R [2]")]),"capture.counts")

    def test_get_post_headers_and_engine_settings_without_disclosure(self):
        self.assertNotIn("restricted",str(self.inspect(captured())))
        record=self.inspect(captured(),"--hash-requests")
        get,post=record["Commands"]
        self.assertEqual((get["Method"],get["Submission"],get["Levels"]),("GET",True,1))
        self.assertEqual((post["Method"],post["Submission"],post["ContentType"]),
                         ("POST",True,"application/x-www-form-urlencoded"))
        self.assertTrue(post["SameSite"] and post["SamePath"])
        self.assertEqual(post["HeaderNames"],["X-Example","X-Second"])
        self.assertEqual(post["Settings"]["GlobalKeys"],["Mode","Owner"])
        self.assertEqual(post["Settings"]["Converters"],[dict(Company="ADBE",Product="",Version="1.0",
                         ContentType="HTML",Keys=["Level","Local"])])
        self.assertEqual(record["Requests"][1],dict(ObjectNumber=7,Headers=sha256(HEADER).hexdigest().upper(),
                         Post=sha256(REQUEST).hexdigest().upper()))
        data=captured(changes=[(7,b"/P 14 0 R",b"/P <00feff> /CT (application/octet-stream)")])
        record=self.inspect(data,"--hash-requests")
        self.assertEqual(record["Requests"][1]["Post"],sha256(b"\0\xfe\xff").hexdigest().upper())
        self.assertEqual(record["Commands"][1]["ContentType"],"application/octet-stream")


    def test_external_reference_beyond_converter_settings(self):
        for modern in False,True:
            for index,old,new in (
                (3,b"/PZ",b"/Outside 16 0 R /PZ"),
                (8,b"/F 4",b"/F 4 /S << /G << /Other 16 0 R >> >>"),
                (15,b"/Mode /Capture",b"/Mode 11 0 R"),
                (14,b"/Filter",b"/Private [<< /Key 16 0 R >>] /Filter")
            ):
                self.validate(captured(modern,[(index,old,new)]),"capture.sharedSettings")
            self.validate(captured(modern,[(16,b"/Local true",b"/Back 15 0 R /Local true")]))

    def test_parent_lookup_disambiguates_sets_and_direct_references(self):
        self.validate(captured(changes=[(5,b"/ID",b"/Private 9 0 R /ID")]),"capture.directParent")
        self.validate(captured(changes=[(11,PDF_ID,b"<"+b"11"*16+b">")]),"capture.parent")
        self.validate(captured(changes=[(3,PDF_ID,b"<ff>")]),"capture.identifier")
        self.validate(captured(changes=[(1,PDF_ID,b"<"+b"11"*16+b">")]),"capture.idKey")
        self.validate(captured(changes=[(1,b"http://origin.test/path/content",b"HTTP://ORIGIN.TEST:80/path/content#a")]),
                      "capture.urlKey")

    def test_invalid_members_subtypes_and_required_source(self):
        for index,old,new,key in (
            (9,b"/SpiderContentSet",b"/Other","type"),
            (10,b"/SIS",b"/Image","subtype"),
            (9,b"3 0 R 5 0 R",b"3 0 R 11 0 R","member"),
            (10,b"12 0 R",b"11 0 R","membership"),
            (9,b"/O [3 0 R 5 0 R]",b"/O 3 0 R","objects"),
            (9,b"/SI [",b"/Other [","source"),
            (10,b"/R [2 1]",b"/R [1]","counts"),
            (10,b"/CT (image/gif)",b"/CT (image gif)","contentType"),
            (9,b"/T (Record)",b"/T 42","title"),
            (9,b"/TID",b"/TID <fe> /Private","identifier"),
            (3,b"/PZ 1.5",b"/PZ -1","zoom")
        ):
            with self.subTest(key=key):
                self.validate(captured(changes=[(index,old,new)]),"capture."+key)

    def test_command_flags_headers_and_request_types(self):
        for index,old,new,key in (
            (1,b"/V 1.0",b"/V 1.1","version"),
            (1,b"[8 0 R 7 0 R]",b"7 0 R","history"),
            (1,b"[8 0 R 7 0 R]",b"[<< /URL (https://a.test/) >>]","command"),
            (8,b"/F 4",b"/F 8","flags"),
            (8,b"/F 4",b"/F 0.1","flags"),
            (8,b"/F 4",b"/F 4 /CT (text/plain)","postType"),
            (7,b"/P 14 0 R",b"/P true","post"),
            (7,b"/L 3",b"/L 0","levels"),
            (7,b"/URL",b"/Old","url"),
            (7,HEADER.hex().encode(),HEADER.replace(b"\r\n",b"\n").hex().encode(),"headers"),
            (7,b"/S 15 0 R",b"/S false","settings"),
            (15,b"/G <<",b"/G 0 /NotG <<","global"),
            (15,b"ADBE::1.0:HTML",b"ADBE:HTML","converter")
        ):
            with self.subTest(key=key):
                self.validate(captured(changes=[(index,old,new)]),"capture."+key)

    def test_source_field_scope_alias_shapes_and_expiry_dates(self):
        for index,old,new,key in (
            (9,b"/S 2 /C",b"/S 3 /C","submission"),
            (10,b"/AU",b"/S 1 /AU","submission"),
            (10,b"/AU",b"/C 7 0 R /AU","sourceCommand"),
            (9,b"/C 7 0 R",b"/C << /URL (http://other.test/) >>","command"),
            (9,b"/E (D:20250101)",b"/E (D:20250231)","date"),
            (9,b"/C [[",b"/C [] /Private [[","aliases"),
            (9,b"/U (",b"/Unused (","address"),
            (9,b"(http://other.test/)",b"<ff>","redirect")
        ):
            with self.subTest(key=key):
                self.validate(captured(changes=[(index,old,new)]),"capture."+key)


    def test_selected_copies_removed_pages_and_zero_counts(self):
        for modern in False,True:
            for pages,expected in (("2,1,1,2",[(11,4),(12,2)]),("2,2,2",[(11,3)]),("1",[(11,1),(12,1)]),(",",[])):
                capture=self.inspect(captured(modern),"--pages",pages)
                actual=[(m["ObjectNumber"],m["ReferenceCount"]) for s in capture["ImageSets"] for m in s["Objects"]]
                self.assertEqual(actual,expected)
                self.assertEqual([o["ReferenceCount"] for o in capture["Sets"][1]["Objects"]],[2,1])
            data=captured(modern,[(3,b"/Other 12 0 R",b"/Other 11 0 R"),(10,b"/R [2 1]",b"/R [2 0]")])
            self.validate(data)
            self.assertEqual(len(self.inspect(data,"--pages","1,2")["ImageSets"][0]["Objects"]),1)

    def test_single_directory_entry_optional_zoom_and_mixed_retrieval_history(self):
        changes=[(1,b"[10 0 R 9 0 R]",b"9 0 R"),(3,b" /PZ 1.5",b""),
                 (9,b"/S 2 /C",b"/S 0 /C"),(7,b"/L 3 /F 3",b""),(7,b"/S 15 0 R",b""),(9,b"3 0 R 5 0 R",b"5 0 R 3 0 R")]
        data=captured(changes=changes,post=False)
        self.validate(data)
        capture=self.inspect(data,"--url",URL.decode())
        self.assertEqual(capture["ByUrl"],[9])
        self.assertEqual(capture["PreferredZoom"],{})
        self.assertEqual([o["Page"] for o in capture["Sets"][0]["Objects"]],[2,1])
        cmd=capture["Commands"][1]
        self.assertEqual((cmd["Levels"],cmd["Flags"],cmd["Submission"],cmd["Settings"]),(1,0,False,None))


    def test_soft_mask_id_is_not_a_source_reference(self):
        import test_mask_sources as masks
        import test_image_extra as images
        parent=images.image(images.RED,masks.RGB+b"/SMask 6 0 R")
        opacity=images.image(b"\x80",masks.GRAY+b"/ID (external)")
        for modern in False,True:
            self.validate(masks.version(images.page(parent,opacity),modern))
            ignored=[d["Key"] for d in self.report["DeprecatedFeatures"] if d["Role"]=="XObjectImageSoftMask"]
            self.assertEqual(ignored,["ID"] if modern else [])
