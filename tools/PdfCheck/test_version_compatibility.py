"""Annexes E and I, known declarations, reserved private names and forward reading."""
import json
import unittest

import test_pdf as core
import test_document as doc
import test_rotation_revision as rotation
from test_editions import example


class TestVersions(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    rotate = rotation.TestRotationRevision.rotate

    def audit(self, source):
        self.source.write_bytes(source)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertIn(proc.returncode,(0,1,3),proc.stderr)
        self.report = json.loads(proc.stdout)
        return self.report["DeveloperNames"]

    def test_published_editions_and_catalog_precedence(self):
        for version in [f"1.{i}" for i in range(8)] + ["2.0"]:
            with self.subTest(version=version):
                data = example(version.encode())
                info = self.inspect(data)
                self.assertEqual(info["VersionCompatibility"],dict(Status="Supported",Supported=True,
                                                                    Header=version,Catalog=None))
                self.assertEqual(info["Version"],version)
        for header,version in [(b"1.4",b"1.7"),(b"1.7",b"1.4"),(b"1.7",b"2.0"),(b"2.0",b"1.7")]:
            data = example(header,b"/Version /"+version)
            amended = self.inspect(self.rotate(data,1,90))
            self.assertEqual(amended["Version"],max(header,version).decode())
            self.assertEqual(amended["VersionCompatibility"],dict(Status="Supported",Supported=True,
                              Header=header.decode(),Catalog=version.decode()))

    def test_future_versions_attempt_display_and_preserve_original(self):
        for version,status in [(b"2.1","NewerMinor"),(b"3.0","NewerMajor"),(b"1.9","Unrecognized"),
                               (b"10.0","NewerMajor"),(b"2.01","NewerMinor"),(b"X.Y","Unrecognized")]:
            for catalog in (False,True):
                with self.subTest(version=version,catalog=catalog):
                    data = example(b"1.7",b"/Version /"+version) if catalog else example(b"1.7").replace(
                        core.HEADER,b"%PDF-"+version+b"\n%"+b"\x81"*(7-len(version))+b"\n",1)
                    info = self.inspect(data)
                    self.assertEqual(info["PageCount"],1)
                    self.assertEqual(info["VersionCompatibility"]["Status"],status)
                    self.assertFalse(info["VersionCompatibility"]["Supported"])
                    self.assertTrue(any("unsupported" in warning for warning in info["Warnings"]))
                    self.rotate(data,1,90,fail=True)

    def test_annex_e_prefix_rules_and_contexts(self):
        for modern in (False,True):
            version = b"2.0" if modern else b"1.7"
            url = b" /URL (https://example.invalid/)" if modern else b""
            catalog = (b"/Extensions << /pdfa << /BaseVersion /"+version+b" /ExtensionLevel 42"+url+b" >> >> "
                       b"/pdfa#5FFeature << /XXInner 1 /ISO_:Skipped true >> /pdfa:Extra 4 "
                       b"/ISO_Flag 1 /XXConfidential true /pdfA_Another 5 /Hidden_key 3 /Xx3:Example 1 "
                       b"/XXNull null /pdfa_Unset 7 0 R")
            data = example(version,catalog,b"/Resources << /Properties << /pdfa_Property << >> >> >>",
                           {5:b"<< /pdfa_Info (private) >>",6:b"<< /pdfa_Detached true >>",7:b"null"})
            data = data.replace(b"/Root 1 0 R",b"/Root 1 0 R /Info 5 0 R")
            names = self.audit(data)
            self.assertEqual(self.report["DeveloperNamesOmitted"],0)
            self.assertTrue(all(x["Role"]=="Catalog" and x["Position"]=="Key" for x in names))
            summary = {e["Prefix"]:(e["Class"],e["Registration"],e["Declared"],e["Occurrences"]) for e in names}
            expected = {"pdfa":("Second","PublicListing",True,2 if modern else 1),
                        "XX":("Third","Private",False,1),"pdfA":("Second","Unverified",False,1)}
            if modern:
                expected.update({"ISO_":("Second","PublicListing",False,1),"Xx3:":("Second","Unverified",False,1)})
            self.assertEqual(summary,expected)
            self.assertNotIn("Confidential",json.dumps(self.report))

    def test_annex_e_trailer_private_additions(self):
        for version in (b"1.7",b"2.0"):
            for name in (b"XXHidden",b"pdfa_Document"):
                data = example(version).replace(b"/Root 1 0 R",b"/Root 1 0 R /"+name+b" true")
                self.assertEqual([x["Role"] for x in self.audit(data)],["FileTrailer"])
                advisory = version==b"2.0" and name==b"pdfa_Document"
                records = self.report["PortabilityAdvice" if advisory else "Issues"]
                self.assertIn(("E.1","DeveloperTrailerKey"),[(x["Clause"],x["Code"]) for x in records])
                if advisory:
                    self.assertFalse(any(x["Code"]=="DeveloperTrailerKey" for x in self.report["Issues"]))

    def test_annex_e_new_type_names(self):
        for version in (b"1.7",b"2.0"):
            data = example(version,b"/OpenAction 5 0 R", b"/Resources << >> /Annots [6 0 R]",{
                5:b"<< /Type /Action /S /pdfa_Something >>",
                6:b"<< /Type /Annot /Subtype /XXLocal /Rect [20 20 30 30] >>"})
            entries = self.audit(data)
            self.assertEqual({(e["Role"],e["Position"],e["ObjectNumber"],e["Prefix"]) for e in entries},
                             {("Action","S",5,"pdfa"),("Annotation","Subtype",6,"XX")})
