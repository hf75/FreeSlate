"""Reference scope and concrete interpretation of ISO 32000 clauses 2/3 and 4.2."""
from collections import Counter
import unittest
import zlib

from PIL import Image

import iso_evidence
from iso_references import bindings,RDF
import test_pdf as core
import test_document as doc
import test_validation as checks
import test_dct as dct


def examples():
    # Keep the direction of the link visible in this test. The regression
    # runner checks method uniqueness, source files and actual pass status.
    return {entry["id"]:dict(test=entry["test"] if entry["test"]!="-" else None,
                            locations={v:entry[k] for v,k in iso_evidence.EDITIONS.items() if entry[k]!="-"})
            for entry in iso_evidence.rows("requirements")}


class TestReferenceApplications(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    validate = checks.TestValidation.validate

    def test_external_reference_bindings_and_flate_wire_formats(self):
        rows = iso_evidence.rows("references")
        stats,aliases,errors = bindings(rows,examples())
        self.assertFalse(errors,errors[:8])
        self.assertEqual(Counter(row["edition"] for row in rows),{"1.7":80,"2.0":82})
        self.assertEqual(sum(stats.values()),162)
        for version in ("1.7","2.0"):
            ids = {x["reference"]:x for x in rows if x["edition"]==version}
            self.assertEqual(ids["RFC 1950"]["example"],"flate")
            self.assertEqual(ids["RFC 1951"]["example"],"flate")
            def source(data):
                return checks.base(extra={4:core.stream(data,b"/Filter /FlateDecode")},v20=version=="2.0")
            payload = zlib.compress(core.RED)
            self.assertFalse(self.validate(source(payload)))
            self.assertEqual(self.render(source(payload)),(255,0,0))
            # Bare deflate is not the zlib encoding expected by FlateDecode.
            self.assertEqual(zlib.decompress(payload[2:-4],wbits=-15),core.RED)
            self.validate(source(payload[2:-4]),"FlateData")
            self.validate(source(payload[:-1]+bytes([payload[-1]^1])),"FlateData")

    def test_established_notation_targets_and_jpeg_in_the_correct_edition(self):
        _,terms,errors = bindings(iso_evidence.rows("references"),examples())
        self.assertFalse(errors)
        expected = {
            "UCS":["ISO/IEC 10646"],"UCS-2":["ISO/IEC 10646"],"JPEG":["ISO/IEC 10918 series"],
            "XFDF":["ISO 19444-1:2019"],"RDF":[RDF],"sRGB":["IEC 61966-2-1:1999 + Amd 1:2003"],
            "Group 3":["ITU T.4"],"Group 4":["ITU T.6"],"CCITT facsimile":["ITU T.4","ITU T.6"],
            "TIFF":["TIFF 6.0"],"XMP":["ISO 16684-1"],"DSA":["FIPS 186-4"],"PKCS #7":["RFC 2315"],
            "SHA":["FIPS 180-4"],"CAdES":["ETSI EN 319 122-1 v1.1.1","ETSI EN 319 122-2 v1.1.1"],
            "PAdES":["ETSI EN 319 142-1 v1.1.1","ETSI EN 319 142-2 v1.1.1"],
            **{"Adobe-"+key:["Adobe-"+key+"-"+suffix] for key,suffix in
               [("Japan1","7"),("Japan2","0"),("Korea1","2"),("CNS1","7"),("GB1","5")]}}
        self.assertEqual(terms,expected)
        payload = dct.jpeg(Image.new("RGB",(17,15),(68,86,173)))
        image = dct.tile(payload)
        data = checks.base(b"120 0 0 90 0 0 cm /Tile Do",
            {3:doc.page(b"/Resources << /XObject << /Tile 5 0 R >> >>"),5:image},v20=True)
        self.assertFalse(self.validate(data))
        colour = self.render(data)
        self.assertLessEqual(max(abs(x-y) for x,y in zip(colour,(68,86,173),strict=True)),2)

    def test_reference_dispositions_require_exact_edition_and_reachable_evidence(self):
        entries = iso_evidence.rows("references")
        known = examples()
        row = next(x for x in entries if x["edition"]=="1.7" and x["reference"]=="RFC 1950")
        for changes in (dict(example="missing"),dict(example="password-preparation"),dict(source="2 p5"),
                        dict(application=""),dict(review="verified"),dict(review="external"),
                        dict(notation="JPEG"),dict(example="-")):
            with self.subTest(changes=changes):
                self.assertTrue(bindings([dict(row,**changes)],known)[2])
        self.assertTrue(bindings([row,row],known)[2])
        unbound = dict(row,example="-",review="external")
        self.assertFalse(bindings([unbound],known)[2])
