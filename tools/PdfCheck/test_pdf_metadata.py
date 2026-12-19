"""Document information and XMP projections, grammar and dates."""
import unittest
import test_document as doc
import test_pdf as core
import test_validation as diag


def packet(props=b"", attrs=b""):
    return (b'<x:xmpmeta xmlns:x="adobe:ns:meta/">'
            b'<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
            b'<rdf:Description xmlns:xmp="http://ns.adobe.com/xap/1.0/" '
            b'xmlns:pdf="http://ns.adobe.com/pdf/1.3/" xmlns:custom="urn:example" '
            b'xmlns:dc="http://purl.org/dc/elements/1.1/" rdf:about="" ' +
            attrs + b'>' + props + b'</rdf:Description></rdf:RDF></x:xmpmeta>')


def metadata(xmp=None, info=None, modern=True, extra=b"", stream_type=b"/Type /Metadata /Subtype /XML"):
    objects = {}
    if xmp is not None:
        extra += b" /Metadata 5 0 R"
        objects[5] = core.stream(xmp, stream_type)
    objects[1] = doc.catalog(extra)
    if info is not None:
        index = 6 if xmp is not None else 5
        objects[index] = b"<< " + info + b" >>"
    data = diag.base(extra=objects, v20=modern)
    if info is not None:
        data = data.replace(b"/Root 1 0 R", b"/Root 1 0 R /Info %d 0 R" % index)
    return data


class TestPdfMetadata(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate

    def test_metadata_localized_arrays_and_resources(self):
        xmp = packet(b"""<dc:title><rdf:Alt><rdf:li xml:lang="x-default">Default</rdf:li>
          <rdf:li xml:lang="en">Title EN</rdf:li><rdf:li xml:lang="de">Titel</rdf:li>
          </rdf:Alt></dc:title>
          <dc:language><rdf:Bag><rdf:li>de-DE</rdf:li><rdf:li>en-IE</rdf:li></rdf:Bag></dc:language>
          <dc:subject><rdf:Bag><rdf:li>Wind</rdf:li><rdf:li>Sun</rdf:li></rdf:Bag></dc:subject>
          <dc:creator><rdf:Seq><rdf:li>Ada</rdf:li><rdf:li>Bob</rdf:li></rdf:Seq></dc:creator>
          <custom:resource rdf:resource="https://invalid.example/never"/>
          <custom:qualified rdf:parseType="Resource"><rdf:value>data</rdf:value>
            <custom:context>ignore</custom:context></custom:qualified>""", b'custom:flag="ok"')
        data = metadata(xmp)
        self.validate(data)
        info = self.inspect(data)
        self.assertEqual(info["Title"], "Default")
        self.assertEqual(info["Language"], "de-DE")
        self.assertEqual(info["LocalizedTitle"], "Titel")
        self.assertEqual(info["Keywords"], "Wind, Sun")
        self.assertEqual(info["Author"], "Ada, Bob")
        properties = info["MetadataProperties"]
        custom = {p["Name"]: p for p in properties if p["Namespace"] == "urn:example"}
        self.assertEqual(custom["qualified"]["Value"], "data")
        self.assertTrue(custom["resource"]["IsResource"])
        self.assertEqual(custom["flag"]["Value"], "ok")
        self.assertEqual([p["Language"] for p in properties if p["Container"] == "Alt"],
                         ["x-default", "en", "de"])

    def test_metadata_info_xmp_precedence_and_dates(self):
        xmp = packet(b"""<custom:nested><rdf:Description><dc:title>Other</dc:title>
           </rdf:Description></custom:nested><dc:title><rdf:Alt><rdf:li xml:lang="x-default">Modern</rdf:li></rdf:Alt></dc:title>""",
           b'xmp:CreateDate="2004-02-29T14:01:02.0045-03:30" xmp:ModifyDate="2024-12"')
        info = (b"/Title (Original) /Trapped /Unknown /Project (FreeSlate) "
                b"/CreationDate (D:20040229140102+01'30') /ModDate (D:2012)")
        for modern in (False, True):
            data = metadata(xmp, info, modern, b"/Lang (fr-CA)")
            self.validate(data)
            result = self.inspect(data)
            self.assertEqual(result["Title"], "Modern" if modern else "Original")
            self.assertEqual(result["DocumentInfo"]["Project"], "FreeSlate")
            self.assertEqual(result["DocumentInfo"]["Trapped"], "Unknown")
            self.assertEqual(result["Language"], "fr-CA")
            self.assertEqual(result["Created"]["Day"], 29)
            self.assertEqual(result["Created"]["OffsetMinutes"], -210 if modern else 90)
            self.assertEqual(result["Created"]["Fraction"], "0045" if modern else None)
            self.assertEqual(result["Modified"]["Year"], 2024 if modern else 2012)
            self.assertEqual(result["Modified"]["Month"], 12 if modern else None)
            self.assertIsNone(result["Modified"]["Day"])
            self.assertIsNone(result["Modified"]["OffsetMinutes"])

    def test_metadata_date_grammar_and_timezones(self):
        for date, offset in [("D:20260101000000Z", 0), ("D:19980203040506-05'00", -300),
                             ("D:20000229", None), ("D:1999123123", None)]:
            data = metadata(info=b"/CreationDate (" + date.encode() + b")")
            self.validate(data)
            self.assertEqual(self.inspect(data)["Created"]["OffsetMinutes"], offset)
        for date in (b"D:20230229", b"D:202413", b"D:20240229246000", b"D:20240303000000+10'99", b"D:199"):
            self.validate(metadata(info=b"/CreationDate (" + date + b")"), "InfoDate")

    def test_metadata_invalid_info_types_and_pieceinfo(self):
        data = metadata(info=b"/Title /Name /Custom true /Trapped (True)", extra=b"/PieceInfo << >>", modern=False)
        self.validate(data, "InfoText", "InfoTrapped", "InfoModDate")
        self.validate(metadata(info=b"/ModDate (D:20240731)", extra=b"/PieceInfo << >>", modern=False))

    def test_metadata_stream_type_xml_graph_and_encoding(self):
        self.validate(metadata(extra=b"/Metadata (x)"), "MetadataStream")
        self.validate(metadata(packet(), stream_type=b"/Type /Metadata"), "MetadataType")
        self.validate(metadata(b"<root/>"), "MetadataRdf")
        self.validate(metadata(b"<a>"), "MetadataXml")
        self.validate(metadata(packet().decode().encode("utf-16")), "MetadataEncoding")
        bad = metadata(b'<!DOCTYPE x [<!ENTITY load SYSTEM "file:///never">]><x>&load;</x>', b"/Title (Safe)")
        self.validate(bad, "MetadataXml")
        info = self.inspect(bad)
        self.assertEqual(info["Title"], "Safe")
        self.assertEqual(info["MetadataProperties"], [])
        self.assertIn("Unreadable XMP metadata", info["Warnings"])

    def test_metadata_page_stream_diagnostics(self):
        data = diag.base(extra={3: doc.page(b"/Resources << >> /Metadata 5 0 R"),
                                5: core.stream(b"<bad>", b"/Type /Metadata /Subtype /XML")})
        issue = self.validate(data, "MetadataXml")["MetadataXml"]
        self.assertEqual((issue["Page"], issue["ObjectNumber"]), (1, 5))


if __name__ == "__main__":
    unittest.main()
