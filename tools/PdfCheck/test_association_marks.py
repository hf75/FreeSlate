"""Exact source locations for 14.13.5 associations. Generated local fixtures."""
import json
import subprocess
import unittest
import zlib

import test_pdf as core
import test_document as doc
import test_validation as diag
from test_associated import attachment, spec, version2
from test_layer_usage import FORM
from test_type_extra import TYPE3
from test_xmp_resources import TYPE as XML, packet


BASE = {5: spec(b"example.txt", 6, b"/AFRelationship /Data"),
        6: attachment(b"file-data", b"/Params << /ModDate (D:20240102) >>"),
        7: b"<< /MCAF [5 0 R] >>"}
PROPERTIES = b"/Properties << /MF 7 0 R >>"
RES = b"/Resources << " + PROPERTIES + b" >> "
BODY = b"/AF /MF BDC 0 0 10 10 re f EMC"


def named(program=BODY, extra=None):
    return version2({3: doc.page(RES), **BASE, **(extra or {})}, program)


class TestAssociationMarks(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = diag.TestValidation.validate

    def trace(self, data, page=1):
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK, "file-marks", self.source, str(page)], capture_output=True, timeout=30)
        self.assertEqual(self.source.read_bytes(), data)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        return json.loads(proc.stdout)

    def test_association_single_use_offsets_and_owner(self):
        data = named()
        self.validate(data)
        info = self.trace(data)
        source, = info["AssociatedFiles"][0]["Sources"]
        self.assertEqual((source["ObjectNumber"], source["Property"], source["Page"]), (7, "MF", 1))
        item = source["Range"]
        self.assertEqual([item[k]["Offset"] for k in ("Operands", "Operator", "BodyStart", "End")],
                         [0, BODY.index(b"BDC"), BODY.index(b"BDC") + 3, BODY.index(b"EMC")])
        self.assertEqual((item["End"]["OperatorIndex"], item["Operator"]["StreamObject"]), (3, 4))
        self.assertEqual(info["Properties"][0]["Range"], item)

    def test_association_only_on_actual_af_sequences(self):
        for program in (b"", b"/Other /MF BDC EMC", b"/AF BMC EMC", b"/AF MP", b"/AF << /MyApp true >> BDC EMC"):
            data = named(program)
            self.validate(data)
            info = self.trace(data)
            self.assertEqual(info["AssociatedFiles"], [])
            self.assertEqual(len(info["Attachments"]), 1)
        self.validate(named(b"/AF /MF DP"), "content.mcaf-point")
        self.validate(named(b"/AF << /MCAF [<< /F (abc) /AFRelationship /Data >>] >> BDC EMC"), "content.mcaf-property")

    def test_association_ignores_comments_strings_and_inline_samples(self):
        fake = b"/AF /MF BDC EMC"
        program = (b"%" + fake + b"\n /Span << /ActualText (" + fake + b") >> BDC EMC "
                   b"BI /W %d /H 1 /BPC 8 /CS /G ID " % len(fake) + fake + b" EI " + BODY)
        info = self.trace(named(program))
        source, = info["AssociatedFiles"][0]["Sources"]
        self.assertEqual(source["Range"]["Operator"]["Offset"], program.rindex(b"BDC"))

    def test_association_cross_stream_nesting_and_mcids(self):
        a = b"q /AF /MF"
        b = b"BDC /Figure << /MCID 7 >> BDC 1 g EMC /AF /MF BDC 0 g EMC "
        c = b"  EMC Q"
        data = named(a, {3: doc.page(RES).replace(b"4 0 R", b"[4 0 R 8 0 R 9 0 R]"),
                         8: core.stream(zlib.compress(b), b"/Filter /FlateDecode"), 9: core.stream(c)})
        info = self.trace(data)
        outer, nested = [s["Range"] for s in info["AssociatedFiles"][0]["Sources"]]
        self.assertEqual((outer["Operands"]["StreamObject"], outer["Operands"]["Offset"]), (4, 2))
        self.assertEqual((outer["Operator"]["StreamObject"], outer["Operator"]["Offset"]), (8, 0))
        self.assertEqual((outer["End"]["StreamObject"], outer["End"]["Offset"]), (9, 2))
        self.assertEqual(outer["End"]["ProgramOffset"], len(a) + len(b) + 4)
        self.assertEqual(outer["MarkedContentIds"], [7])
        self.assertEqual((nested["Depth"], nested["End"]["Offset"]), (1, b.rindex(b"EMC")))

    def test_association_repeated_forms_and_local_aliases(self):
        def parent(prop,child):
            return core.stream(b"/Inner Do", FORM + b"/Resources << /Properties << /MF %d 0 R >> " % prop
                               + b"/XObject << /Inner %d 0 R >> >>" % child)

        def nested(other=12,inner=RES,page=b""):
            return named(b"/A Do /B Do /A Do", {
                3: doc.page(b"/Resources << /XObject << /A 8 0 R /B 9 0 R >> "+page+b" >>"),
                8: parent(11,10), 9: parent(7,other),
                10: core.stream(BODY, FORM + inner),
                11: b"<< /MCAF [<< /F (other.bin) /AFRelationship /Supplement >>] >>",
                12: core.stream(BODY, FORM + RES.replace(b"7 0 R",b"11 0 R"))})

        # Each nested form defines its own name, shadowing the caller.
        info = self.trace(nested())
        first, second = sorted(info["AssociatedFiles"],key=lambda entry:entry["Relationship"])
        self.assertEqual((first["Relationship"], len(first["Sources"])), ("Data", 2))
        self.assertEqual((second["Relationship"], len(second["Sources"])), ("Supplement", 1))
        calls = [e["Range"]["Program"] for e in info["Properties"]]
        self.assertEqual([e["Parent"]["CalledAt"]["Offset"] for e in calls], [3, 9, 15])
        self.assertEqual([e["ObjectNumber"] for e in calls], [10, 12, 10])
        self.assertEqual(len({e["Instance"] for e in calls}), 3)

        # A shared object retains its own association on all three calls.
        one, = self.trace(nested(other=10))["AssociatedFiles"]
        self.assertEqual((one["Relationship"],len(one["Sources"])),("Data",3))
        # Invalid PDF 2.0 with no local Resources. During recovery only
        # the page can supply the missing dictionary (7.8.3, 8.10.2).
        self.assertEqual(self.trace(nested(10,b""))["AssociatedFiles"],[])
        via_page, = self.trace(nested(10,b"",PROPERTIES))["AssociatedFiles"]
        self.assertEqual((via_page["Relationship"],len(via_page["Sources"])),("Data",3))

    def test_association_appearance_states_and_icons(self):
        source = named(b"", {3: doc.page(b"/Resources << >> /Annots [8 0 R]"),
            8: b"<< /Subtype /Widget /Rect [1 2 4 5] /MK << /IX 9 0 R >> "
               b"/AP << /N << /Off 9 0 R /On 9 0 R >> /R 9 0 R /D 9 0 R >> >>",
            9: core.stream(BODY, FORM + RES)})
        result = self.trace(source)
        calls = [u["Range"]["Program"] for u in result["AssociatedFiles"][0]["Sources"]]
        self.assertEqual([c["Appearance"] for c in calls], ["IX", "N/Off", "N/On", "R", "D"])
        self.assertEqual({c["AnnotationIndex"] for c in calls}, {0})
        self.assertEqual([c["Kind"] for c in calls], ["Icon"] + ["Appearance"] * 4)

    def test_association_pattern_and_softmask_programs(self):
        tile = b"/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 8 8] /XStep 8 /YStep 8 "
        resources = b"/Resources << /Pattern << /T 8 0 R >> /ExtGState << /M << /SMask << /S /Alpha /G 9 0 R >> >> >> >>"
        data = named(b"/M gs /Pattern cs /T scn", {3: doc.page(resources), 8: core.stream(BODY, tile + RES),
                      9: core.stream(BODY, FORM + RES + b"/Group << /S /Transparency /CS /DeviceGray >>")})
        calls = [u["Range"]["Program"] for u in self.trace(data)["AssociatedFiles"][0]["Sources"]]
        self.assertEqual([(c["Kind"], c["ObjectNumber"]) for c in calls], [("SoftMask", 9), ("Pattern", 8)])

    def test_association_only_invoked_glyph_positions(self):
        face = TYPE3.replace(b"6 0 R", b"9 0 R").replace(b"7 0 R", b"10 0 R")[:-2] + RES + b">>"
        source = named(b"BT /F 12 Tf [(AA) 30 (A)] TJ ET", {
            3: doc.page(b"/Resources << /Font << /F 8 0 R >> >>"), 8: face,
            9: core.stream(b"80 0 d0 " + BODY), 10: core.stream(b"80 0 d0 " + BODY)})
        entries = self.trace(source)["AssociatedFiles"][0]["Sources"]
        glyphs = [e["Range"]["Program"] for e in entries]
        self.assertEqual([(g["TextPart"], g["GlyphOffset"]) for g in glyphs], [(0, 0), (0, 1), (2, 0)])
        self.assertEqual({(g["Kind"], g["ObjectNumber"]) for g in glyphs}, {("Type3", 9)})

    def test_association_metadata_owner_and_property_position(self):
        data = named(BODY, {7: b"<< /Metadata 8 0 R /MCAF [5 0 R] >>",
                           8: core.stream(packet(), XML + b" /AF [5 0 R]")})
        self.validate(data)
        result = self.trace(data)
        self.assertEqual(result["Properties"][0]["MetadataObject"], 8)
        self.assertEqual([s["Scope"] for s in result["AssociatedFiles"][0]["Sources"]],
                         ["MarkedContentProperty", "Metadata"])

    def test_association_shared_resources_keep_page_scope(self):
        data = named(BODY, {2: b"<< /Type /Pages /Count 2 /MediaBox [0 0 120 90] /Kids [3 0 R 8 0 R] " + RES + b">>",
                            3: core.PAGE, 8: core.PAGE.replace(b"4 0 R", b"9 0 R"),
                            9: core.stream(b"/Span /MF BDC EMC")})
        result = self.trace(data, 2)
        source, = result["AssociatedFiles"][0]["Sources"]
        self.assertEqual(source["Page"], 1)
        self.assertEqual(result["Properties"][0]["AssociatedFileCount"], 0)
