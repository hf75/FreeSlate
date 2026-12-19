"""Independent byte fixtures for resource metadata, history and reconciliation."""
import hashlib
import json
import subprocess
import unittest
import zlib

import test_document as doc
import test_pdf as core
import test_validation as diag
from test_pdf_metadata import metadata, packet


MM = (b'xmlns:mm="http://ns.adobe.com/xap/1.0/mm/" '
      b'xmlns:event="http://ns.adobe.com/xap/1.0/sType/ResourceEvent#"')
TYPE = b"/Type /Metadata /Subtype /XML"


def title(text):
    return b'<dc:title><rdf:Alt><rdf:li xml:lang="x-default">' + text + b'</rdf:li></rdf:Alt></dc:title>'


def history():
    return b"""<mm:History><rdf:Seq>
      <rdf:li rdf:parseType="Resource"><event:action>created</event:action>
        <event:instanceID>urn:uuid:before</event:instanceID>
        <event:when>2024-02-29T01:02:03.4500-03:30</event:when></rdf:li>
      <rdf:li><rdf:Description event:action="saved" event:softwareAgent="Writer"
        event:parameters="compressed" event:changed="/metadata; /content" event:when="2025-01-02T00:00Z"/></rdf:li>
    </rdf:Seq></mm:History>"""


def component_file(modern=True, payload=None):
    value = packet(title(b"Component")) if payload is None else payload
    form = b"/Type /XObject /Subtype /Form /BBox [0 0 1 1] /Resources << >> /Metadata 7 0 R"
    image = (b"/Type /XObject /Subtype /Image /ColorSpace /DeviceGray /Width 1 /Height 1 "
             b"/BitsPerComponent 8 /Metadata 7 0 R")
    resources = (b"/Resources << /XObject << /F 5 0 R /Metadata 6 0 R >> "
                 b"/Properties << /Marker << /Metadata 7 0 R >> >> >>")
    return diag.base(b"/Span /Marker BDC /F Do EMC /Metadata Do",
                     {1: doc.catalog(b"/Metadata 8 0 R"), 3: doc.page(resources),
                      5: core.stream(b"", form), 6: core.stream(b"\x91", image),
                      7: core.stream(zlib.compress(value), TYPE + b" /Filter /FlateDecode"),
                      8: core.stream(packet(title(b"Document")), TYPE)}, v20=modern)


class TestXmpResources(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    validate = diag.TestValidation.validate

    def graph(self, data, index=0, *args):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK, "metadata", self.source, str(index), *args],
                              capture_output=True, timeout=30)
        self.assertEqual(self.source.read_bytes(), data)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        return json.loads(proc.stdout)

    def test_metadata_distinct_owners_for_a_shared_stream(self):
        for modern in (False, True):
            data = component_file(modern)
            self.validate(data)
            result = self.graph(data)
            self.assertEqual(result["Title"], "Document")
            self.assertEqual(result["Sources"][0]["Scope"], "Catalog")
            shared = result["Sources"][1:]
            self.assertEqual({row["Scope"] for row in shared}, {"Form", "Image", "MarkedContentProperty"})
            self.assertEqual({row["OwnerObject"] for row in shared}, {3, 5, 6})
            self.assertEqual({row["StreamObject"] for row in shared}, {7})
            self.assertEqual({row["Page"] for row in shared}, {1})
            self.assertEqual([r["Path"] for r in shared if r["OwnerObject"] == 3], ["/Resources/Properties/Marker"])
            for index in range(1, 4):
                graph = self.graph(data, index)
                self.assertEqual(graph["Digest"], hashlib.sha256(packet(title(b"Component"))).hexdigest().upper())
                self.assertEqual(graph["Graph"]["Properties"][0]["Children"][0]["Value"], "Component")

    def test_metadata_only_validates_shared_packet_once(self):
        self.validate(component_file(payload=b"<bad>"), "MetadataXml")
        self.assertEqual([(i["ObjectNumber"], i["Page"]) for i in self.report["Issues"]
                          if i["Code"] == "MetadataXml"], [(7, 1)])

    def test_metadata_unlinked_typed_packet(self):
        for modern in (False, True):
            data = diag.base(extra={5: core.stream(b"<bad>", TYPE)}, v20=modern)
            self.validate(data, "MetadataXml")
            self.assertEqual(self.graph(data, -1)["Sources"], [])
            self.validate(diag.base(extra={5: b"<< /Type /Metadata /Subtype /XML >>"}, v20=modern),
                          "MetadataStream")

    def test_metadata_owner_paths_and_cycles(self):
        data = diag.base(extra={1: doc.catalog(b"/MYNS_Test 5 0 R"),
                                5: b"<< /Self 5 0 R /Arr [2 << /A#2fB~C << /Metadata 6 0 R >> >>] >>",
                                6: core.stream(packet(), TYPE)})
        self.validate(data)
        item, = self.graph(data)["Sources"]
        self.assertEqual((item["OwnerObject"], item["Path"]), (5, "/Arr/1/A~1B~0C"))
        self.assertIsNone(item["Page"])

    def test_metadata_component_pdf20_utf8(self):
        wide = packet().decode().encode("utf-16")
        self.validate(component_file(False, wide))
        self.validate(component_file(True, wide), "MetadataEncoding")
        self.validate(component_file(True, b'<?xml version="1.0" encoding="iso-8859-1"?>' + packet()),
                      "MetadataEncoding")

    def test_xmp_nested_qualified_resources_and_arrays(self):
        p = packet(b"""<custom:list><rdf:Seq><rdf:li rdf:parseType="Resource">
            <rdf:value><rdf:Bag><rdf:li rdf:resource="urn:one"/><rdf:li>two</rdf:li></rdf:Bag></rdf:value>
            <custom:context><rdf:Description custom:source="original"/></custom:context>
          </rdf:li></rdf:Seq></custom:list>
          <custom:scalar><rdf:Description><rdf:value xml:lang="en-GB">blue</rdf:value>
            <custom:confidence>0.75</custom:confidence></rdf:Description></custom:scalar>
          <custom:compact custom:id="123" custom:type="local"/>""")
        self.validate(metadata(p))
        graph = self.graph(metadata(p))["Graph"]
        items, scalar, compact = graph["Properties"]
        bag, = items["Children"]
        self.assertEqual((items["Kind"], bag["Kind"]), ("Seq", "Bag"))
        self.assertEqual([(n["Kind"], n["Value"]) for n in bag["Children"]], [("URI", "urn:one"), ("Text", "two")])
        self.assertEqual(bag["Qualifiers"][0]["Children"][0]["Value"], "original")
        self.assertEqual((scalar["Value"], scalar["Language"], scalar["Qualifiers"][0]["Value"]),
                         ("blue", "en-GB", "0.75"))
        self.assertEqual([v["Value"] for v in compact["Children"]], ["123", "local"])
        flat = self.inspect(metadata(p))["MetadataProperties"]
        self.assertEqual([v["Value"] for v in flat], ["blue"])

    def test_xmp_invalid_structure_and_reserved_names(self):
        for body, code in [(b"<bare>no namespace</bare>", "Name"),
                           (b"<custom:x>one</custom:x><custom:x>two</custom:x>", "Duplicate"),
                           (b'<custom:a rdf:resource="urn:x">also</custom:a>', "Resource"),
                           (b'<custom:a rdf:parseType="Literal"/>', "ParseType"),
                           (b'<custom:a><rdf:Bag><custom:x/></rdf:Bag></custom:a>', "Array"),
                           (b'<custom:a rdf:parseType="Resource"><custom:q/><rdf:value/></custom:a>', "Qualifier"),
                           (b'<custom:a><rdf:Description/>stray</custom:a>', "Structure"),
                           (b'<custom:a rdf:nodeID="id"/>', "Attribute")]:
            with self.subTest(case=code):
                self.validate(metadata(packet(body)), "Metadata" + code)

    def test_xmp_disjoint_subjects_never_replace_title(self):
        foreign = (b'<rdf:Description rdf:about="urn:unrelated" xmlns:dc="http://purl.org/dc/elements/1.1/">'
                   + title(b"Wrong") + b'</rdf:Description>')
        mixed = packet(title(b"Right")).replace(b"<rdf:Description", foreign + b"<rdf:Description", 1)
        self.validate(metadata(mixed), "MetadataSubject")
        self.assertEqual(self.graph(metadata(mixed))["Title"], "Right")
        same = packet(title(b"Named")).replace(b'rdf:about=""', b'rdf:about="urn:named"')
        self.assertEqual(self.graph(metadata(same))["Graph"]["Subject"], "urn:named")

    def test_xmp_known_containers_and_language_errors(self):
        for bad in [b"<dc:creator><rdf:Bag/></dc:creator>", b"<dc:title>Modern</dc:title>",
                    b"<dc:language><rdf:Seq/></dc:language>"]:
            self.validate(metadata(packet(bad)), "MetadataContainer")
        for bad, code in [(b'<rdf:li xml:lang="en">Title EN</rdf:li><rdf:li xml:lang="x-default">Default</rdf:li>',
                           "MetadataLanguageOrder"),
                          (b'<rdf:li xml:lang="de-DE"/><rdf:li xml:lang="DE-de"/>', "MetadataLanguage"),
                          (b'<rdf:li xml:lang="en_GB"/>', "MetadataLanguage"), (b"<rdf:li/>", "MetadataLanguage")]:
            self.validate(metadata(packet(b"<dc:title><rdf:Alt>" + bad + b"</rdf:Alt></dc:title>")), code)
        legacy = metadata(packet(b"<dc:title>Legacy</dc:title>"), modern=False)
        self.assertEqual(self.validate(legacy)["MetadataContainer"]["Severity"], "Warning")
        self.assertEqual(self.inspect(legacy)["Title"], "Legacy")

    def test_xmp_typed_values_and_history_requirements(self):
        good = packet(history(), MM + b' xmp:Rating="4.25" pdf:Trapped="False"')
        self.validate(metadata(good))
        a, b = self.graph(metadata(good))["Graph"]["History"]
        self.assertEqual((a["Action"], a["InstanceID"]), ("created", "urn:uuid:before"))
        self.assertEqual((a["When"]["OffsetMinutes"], a["When"]["Fraction"]), (-210, "4500"))
        self.assertEqual((b["Action"], b["SoftwareAgent"], b["Parameters"]), ("saved", "Writer", "compressed"))
        self.assertEqual(b["ChangedParts"], ["/metadata", "/content"])
        for src, dst, code in [(b"4.25", b"6", "Rating"), (b"4.25", b"-0.5", "Rating"),
                               (b"False", b"false", "Boolean"), (b"2024-02-29", b"2023-02-29", "Event"),
                               (b"event:action", b"event:other", "Event")]:
            self.validate(metadata(good.replace(src, dst)), "Metadata" + code)
        self.validate(metadata(packet(attrs=b'xmp:CreateDate="D:2012"')), "MetadataDate")
        self.validate(metadata(packet(attrs=b'xmp:ModifyDate="2023-02-29"')), "MetadataDate")

    def test_xmp_precedence_time_zone_and_fraction(self):
        info = b"/Title (Info) /ModDate (D:20250102010000+01'00)"
        for stamp, expected, reason in [(b"2025-01-02T00:00:00Z", "Packet", "SameTimestamp"),
                (b"2025-01-01T22:00:00.00000000001-02:00", "Packet", "NewerMetadata"),
                (b"2025-01-02T00:00:01+00:30", "Info", "NewerInfo"),
                (b"2025-01-02T03:04:05", "Info", "IncomparableTimestamps"),
                (b"2025-02", "Info", "IncomparableTimestamps")]:
            xmp = packet(title(b"Packet"), b'xmp:MetadataDate="' + stamp + b'"')
            data = metadata(xmp, info, False)
            self.assertEqual(self.validate(data)["MetadataMismatch"]["Severity"], "Warning")
            result = self.graph(data)
            self.assertEqual((result["Title"], result["MetadataChoices"][0]["Reason"]), (expected, reason))
            self.assertEqual(self.graph(metadata(xmp, info))["Title"], "Packet")

    def test_xmp_compare_all_mirrored_properties(self):
        xmp = packet(title(b"Hello") + b"""<dc:creator><rdf:Seq><rdf:li>A</rdf:li><rdf:li>B</rdf:li>
          </rdf:Seq></dc:creator><dc:description><rdf:Alt><rdf:li xml:lang="en">About</rdf:li>
          </rdf:Alt></dc:description>""", b'pdf:Keywords="Birds" xmp:CreatorTool="Draw" pdf:Producer="Tool" '
          b'pdf:Trapped="True" xmp:CreateDate="2001-01-02T03:04:05.000Z" xmp:ModifyDate="2001-01-01T22:04:05-05:00"')
        info = (b"/Title (Hello) /Author (A, B) /Subject (About) /Keywords (Birds) /Creator (Draw) /Producer (Tool)"
                b" /Trapped /True /CreationDate (D:20010102030405Z) /ModDate (D:20010102030405)")
        for modern in (False, True):
            data = metadata(xmp, info, modern)
            self.assertNotIn("MetadataMismatch", self.validate(data))
            result = self.graph(data)
            self.assertEqual(len(result["MetadataChoices"]), 9)
            self.assertEqual({i["Comparison"] for i in result["MetadataChoices"]}, {"Equal"})
        changes = self.graph(metadata(xmp.replace(b".000Z", b".000001Z").replace(b"-05:00", b""), info))
        pairs = {i["Name"]: i["Comparison"] for i in changes["MetadataChoices"]}
        self.assertEqual((pairs["CreationDate"], pairs["ModDate"]), ("Different", "Indeterminate"))

    def test_xmp_object_and_graph_permissions(self):
        import os
        from test_protected_access import modern
        for clear, identity, explicit, expected in [(False, False, False, False), (False, True, False, True),
                                                  (True, False, False, True), (True, False, True, False)]:
            data = modern(6, clear, identity=identity, explicit=explicit)
            self.source.write_bytes(data)
            def run(index):
                return subprocess.run([*core.CHECK, "metadata", self.source, str(index)], timeout=25,
                                      capture_output=True, env=dict(os.environ, FREESLATE_PDF_PASSWORD="reader"))
            result = json.loads(run(-1).stdout)
            self.assertEqual(result["Title"], "riverbank")
            self.assertEqual(result["Sources"][0]["CanRead"], expected)
            packet_result = run(0)
            self.assertEqual(packet_result.returncode == 0, expected)
            if not expected:
                self.assertNotIn(b"riverbank", packet_result.stdout + packet_result.stderr)
