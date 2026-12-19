"""Navigation checks cover inert metadata only, including hidden triggers and historical maps."""
import json
import unittest

import test_pdf as core
import test_document as doc
import test_validation as checks
import test_editions


def pdf(catalog=b"", page=b"", extra=None, v20=False):
    return checks.base(extra={1: doc.catalog(catalog), 3: doc.page(b"/Resources << >> " + page),
                              **(extra or {})}, v20=v20)


def action(contents, objects=None, v20=False):
    return pdf(b"/OpenAction << " + contents + b" >>", extra=objects, v20=v20)


def outlines(replace=None):
    nodes = {
        5: b"<< /Type /Outlines /First 6 0 R /Last 7 0 R /Count 3 >>",
        6: b"<< /Title (A) /Parent 5 0 R /Next 7 0 R /First 8 0 R /Last 8 0 R /Count 1 /Dest [3 0 R /Fit] >>",
        7: b"<< /Title (B) /Parent 5 0 R /Prev 6 0 R /A << /S /Named /N /LastPage >> /F 3 /C [0 .5 1] >>",
        8: b"<< /Title (A.1) /Parent 6 0 R /First 9 0 R /Last 9 0 R /Count -1 >>",
        9: b"<< /Title (A.1.a) /Parent 8 0 R >>"}
    for index, old, new in replace or []:
        assert old in nodes[index]
        nodes[index] = nodes[index].replace(old, new)
    return pdf(b"/Outlines 5 0 R", extra=nodes)


class TestNavigationValidation(unittest.TestCase):
    setUp = core.TestImport.setUp
    validate = checks.TestValidation.validate
    audit = test_editions.TestEditions.audit
    inspect = doc.TestDocument.inspect

    def test_explicit_destinations_and_defaults(self):
        for view in (b"Fit", b"FitB", b"FitH null", b"FitV 1", b"FitBH 77", b"FitBV null", b"XYZ null 3 0",
                     b"XYZ -2 null 1.5", b"FitR 1 2 3 4"):
            with self.subTest(view=view):
                self.validate(pdf(b"/OpenAction [3 0 R /" + view + b"]"))
        for bad in (b"FitR 0 1 2", b"Fit 2", b"FitV", b"Bogus", b"XYZ 1 2"):
            with self.subTest(view=bad):
                self.validate(pdf(b"/OpenAction [3 0 R /" + bad + b"]"), "DestinationSyntax")
        self.validate(pdf(b"/OpenAction []"), "DestinationSyntax")
        self.validate(pdf(b"/OpenAction [3 0 R /FitR 0 1 2 null]"), "DestinationParameter")
        self.validate(pdf(b"/OpenAction [3 0 R /XYZ null false 0]"), "DestinationParameter")
        self.validate(pdf(b"/OpenAction [3 0 R /XYZ 1 2 -1]"), "DestinationParameter")

    def test_local_target_must_be_a_page_in_this_tree(self):
        for target in [b"0", b"2 0 R", b"5 0 R", b"<< /Type /Page >>"]:
            with self.subTest(target=target):
                self.validate(action(b"/S /GoTo /D [" + target + b" /Fit]", {5: core.PAGE}), "DestinationPage")
        self.validate(action(b"/S /GoTo"), "DestinationType")
        self.validate(pdf(b"/OpenAction /Illegal"), "ActionDictionary")

    def test_byte_keys_and_legacy_names_are_distinct(self):
        names = b"/Dests 5 0 R /Names << /Dests << /Kids [6 0 R] >> >> "
        objects = {5: b"<< /A [3 0 R /Fit] >>",
                   6: b"<< /Names [(B) << /D [3 0 R /FitH null] >> <80> [3 0 R /Fit]] /Limits [(B) <80>] >>"}
        for target in [b"/A", b"(B)", b"<80>"]:
            self.validate(pdf(names + b"/OpenAction << /S /GoTo /D " + target + b" >>", extra=objects))
        for target in [b"(A)", b"/B", b"<feff0042>"]:
            self.validate(pdf(names + b"/OpenAction << /S /GoTo /D " + target + b" >>", extra=objects),
                          "MissingDestination")
        self.validate(pdf(b"/Dests 5 0 R", extra={5: b"<< /A << /D /A >> >>"}), "DestinationDefinition")
        self.validate(pdf(b"/Dests << /A [3 0 R /Fit] >>"), "DestinationMap")
        self.validate(pdf(b"/Dests << /A [3 0 R /Fit] >>", v20=True))

    def test_remote_destinations_do_not_consult_local_names(self):
        self.validate(action(b"/S /GoToR /F (private.pdf) /D (not-in-this-file) /NewWindow true"))
        self.validate(action(b"/S /GoToR /F (private.pdf) /D [999 /XYZ null null 1]"))
        self.validate(action(b"/S /GoToR /F (private.pdf) /D [3 0 R /Fit]"), "DestinationPage")
        self.validate(action(b"/S /GoToR /F (private.pdf) /D [-1 /Fit]"), "DestinationPage")
        self.validate(action(b"/S /GoToR /D [1 /Fit]"), "ActionParameter")
        self.validate(action(b"/S /GoToR /F (private.pdf) /D [0 /Fit] /NewWindow /Yes"), "ActionParameter")
        self.assertNotIn("private.pdf", json.dumps(self.report))

    def test_embedded_target_chain(self):
        goto = b"/S /GoToE /D [0 /Fit] "
        self.validate(action(goto + b"/T << /R /P /T << /R /C /N (entry) >> >>"))
        self.validate(action(goto + b"/T << /R /C /P (page) /A 2 >>"))
        self.validate(action(goto + b"/F (other.pdf)"))
        self.validate(action(goto), "EmbeddedTarget")
        for raw in [b"/R /X", b"/R /P /P 0", b"/R /C /N /Name", b"/R /C /A 1", b"/R /C /N (x) /A 0 /P 1"]:
            self.validate(action(goto + b"/T <<" + raw + b">>"), "EmbeddedTarget")
        self.validate(action(goto + b"/T 5 0 R", {5: b"<< /R /P /T 5 0 R >>"}), "EmbeddedTarget")

    def test_pdf20_structure_destination(self):
        go = b"/S /GoTo /D [3 0 R /Fit] /SD "
        self.validate(pdf(b"/StructTreeRoot 6 0 R /OpenAction << " + go + b"[5 0 R /Fit] >>",
                          extra={5: b"<< /Type /StructElem /S /Document /P 6 0 R >>",
                                 6: b"<< /Type /StructTreeRoot /K 5 0 R >>"}, v20=True))
        self.validate(action(go + b"[3 0 R /Fit]", v20=True), "StructureDestination")
        self.validate(action(go + b"(x)", v20=True), "StructureDestination")
        self.validate(action(b"/S /GoToR /F (other.pdf) /D [1 /Fit] /SD [(id) /Fit]", v20=True))

    def test_structure_precedes_page_and_retains_view_parameters(self):
        data = pdf(b"/StructTreeRoot 6 0 R /Names << /Dests << /Names [(x) << /D [3 0 R /Fit] /SD [7 0 R /FitH 44] >>] >> >> "
                   b"/OpenAction << /S /GoTo /D [3 0 R /Fit] /SD [8 0 R /XYZ 12 null 1.5] >>",
                   b"/Annots [9 0 R 10 0 R]", {
                       2: b"<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 /MediaBox [0 0 120 90] >>",
                       5: doc.page(b"/Resources << >>"),
                       6: b"<< /Type /StructTreeRoot /K 7 0 R >>",
                       7: b"<< /Type /StructElem /S /Document /P 6 0 R /K 8 0 R >>",
                       8: b"<< /Type /StructElem /S /P /P 7 0 R /Pg 5 0 R /K 0 >>",
                       9: b"<< /Subtype /Link /Rect [2 3 4 5] /Dest [8 0 R /FitB] >>",
                       10: b"<< /Subtype /Link /Rect [3 4 5 6] /Dest (x) >>"}, v20=True)
        document = self.inspect(data)
        preferred = document["OpenAction"]["Destination"]
        self.assertEqual((preferred["Page"], preferred["StructureObjectNumber"], preferred["Mode"],
                          preferred["Left"], preferred["Top"], preferred["Zoom"]), (2, 8, "XYZ", 12, None, 1.5))
        target = document["NamedDestinations"][0]["Destination"]
        self.assertEqual((target["Page"], target["StructureObjectNumber"], target["Top"]), (2, 7, 44))
        a, b = document["PageActions"]
        self.assertEqual(a["Destination"]["StructureObjectNumber"], 8)
        self.assertEqual(b["Destination"], target)
        old = self.inspect(data.replace(b"%PDF-2.0", b"%PDF-1.7", 1))
        self.assertEqual(old["OpenAction"]["Destination"]["Page"], 1)

    def test_inapplicable_structure_target_falls_back_to_page(self):
        objects = {5: b"<< /Type /StructTreeRoot /K 6 0 R >>",
                   6: b"<< /Type /StructElem /S /Document /P 5 0 R >>",
                   7: b"<< /Type /StructElem /S /P /P 6 0 R /Pg 3 0 R >>"}
        for sd in [b"[3 0 R /Fit]", b"[7 0 R /Fit]", b"[99 0 R /Fit]", b"(x)"]:
            with self.subTest(target=sd):
                data = pdf(b"/StructTreeRoot 5 0 R /OpenAction << /S /GoTo /D [3 0 R /FitV 2] /SD " +
                           sd + b" >>", extra=objects, v20=True)
                target = self.inspect(data)["OpenAction"]["Destination"]
                self.assertEqual((target["Page"], target["Mode"], target.get("StructureObjectNumber")), (1, "FitV", None))

    def test_outline_visible_count_respects_closed_branches(self):
        self.validate(outlines())
        self.validate(outlines([(5, b"/Count 3", b"/Count 4"), (6, b"/Count 1", b"/Count 2"),
                                (8, b"/Count -1", b"/Count 1")]))
        for obj, old, new in [(5, b"/Count 3", b"/Count 4"), (6, b"/Count 1", b""),
                              (8, b"/Count -1", b"/Count -2"), (5, b"/Count 3", b"/Count -3")]:
            with self.subTest(object=obj):
                issues = self.validate(outlines([(obj, old, new)]), "OutlineCount")
                self.assertIn(obj, {i["ObjectNumber"] for i in self.report["Issues"] if i["Code"] == "OutlineCount"})

    def test_outline_relationships_and_cycles(self):
        for obj, old, new, code in [(5, b"/Last 7", b"/Last 6", "OutlineEndpoints"),
                                   (6, b"/Last 8 0 R", b"", "OutlineEndpoints"),
                                   (6, b"/Next 7", b"/Prev 7 0 R /Next 7", "OutlineSibling"),
                                   (7, b"/Prev 6 0 R", b"", "OutlineSibling"),
                                   (7, b"/Parent 5", b"/Parent 6", "OutlineParent"),
                                   (7, b"/Prev 6", b"/Next 6 0 R /Prev 6", "OutlineCycle"),
                                   (8, b"/First 9", b"/First 6", "OutlineCycle")]:
            with self.subTest(code=code):
                self.validate(outlines([(obj, old, new)]), code)

    def test_outline_entries(self):
        self.validate(outlines([(7, b"/F 3", b"/F 4"), (7, b"[0 .5 1]", b"[-1 2 3]"),
                                (7, b"/Title (B)", b"/Title /B /Dest [3 0 R /Fit] /SE << >>")]),
                      "OutlineFlags", "OutlineColor", "OutlineTitle", "OutlineTargets", "OutlineStructure")
        self.validate(pdf(b"/Outlines 5 0 R", extra={5: b"<< /Type /Other >>"}), "OutlineRoot")

    def test_action_graph_shared_siblings_and_cycles(self):
        catalog = b"/OpenAction 5 0 R /AA << /WP 6 0 R >>"
        shared = {5: b"<< /Type /Action /S /Named /N /FirstPage /Next [6 0 R 7 0 R] >>",
                  6: b"<< /S /JavaScript /JS (never execute) >>", 7: b"<< /S /Named /N /LastPage /Next 6 0 R >>"}
        self.validate(pdf(catalog, extra=shared))
        shared[6] = b"<< /S /JavaScript /JS (never execute) /Next 5 0 R >>"
        self.assertEqual(self.audit(pdf(catalog, extra=shared), 3), {"ActionCycle"})
        self.assertNotIn("never execute", json.dumps(self.report))
        self.validate(action(b"/Type /Bad /S (Named) /Next [42]"), "ActionType", "ActionSubtype", "ActionDictionary")
        self.assertIn("UnknownAction", self.audit(action(b"/S /PrivateExtension"), 3))

    def test_hidden_link_and_additional_actions(self):
        page = b"/Annots [5 0 R] /AA << /O false >>"
        link = b"<< /Subtype /Link /Rect [5 5 8 8] /F 2 /Dest (absent) /PA << /S /Named /N /LastPage >> >>"
        issues = self.validate(pdf(page=page, extra={5: link}), "MissingDestination", "LinkPreviousAction", "ActionDictionary")
        self.assertEqual((issues["MissingDestination"]["ObjectNumber"], issues["MissingDestination"]["Page"]), (5, 1))
        self.validate(pdf(b"/AA 3"), "AdditionalActions")
        self.validate(pdf(b"/Names << /JavaScript << /Names [(do) << /S /Named /N /FirstPage >>] >> >>"), "ScriptNameTree")

    def test_ocg_sequences_require_operation_and_group(self):
        layer = {5: b"<< /Type /OCG /Name (Group) >>"}
        properties = b"/OCProperties << /OCGs [5 0 R] /D << >> >>"
        self.validate(action(b"/S /SetOCGState /State [/ON 5 0 R]", layer), "MissingOcProperties")
        def command(state):
            return pdf(properties + b" /OpenAction << /S /SetOCGState /State [" + state + b"] >>", extra=layer)
        for state in [b"", b"/Toggle 5 0 R", b"/ON 5 0 R 5 0 R /OFF 5 0 R"]:
            self.validate(command(state))
        for state in [b"5 0 R", b"/ON", b"/Toggle /OFF 5 0 R", b"/OFF 3 0 R"]:
            self.validate(command(state), "LayerAction")

    def test_inert_payloads(self):
        self.validate(action(b"/S /URI /URI (../index) /IsMap false"))
        self.validate(pdf(b"/URI << /Base /NotAString >>"), "UriDictionary")
        for payload in [b"/S /JavaScript /JS 1", b"/S /URI /URI <80>", b"/S /Launch", b"/S /Named /N (NextPage)",
                        b"/S /Hide /T [3]", b"/S /SubmitForm /F true", b"/S /ResetForm /Fields [/bad]",
                        b"/S /Sound /Sound 4 0 R /Volume 2", b"/S /Rendition /OP 0", b"/S /Trans /Trans []",
                        b"/S /RichMediaExecute /TA 3 0 R", b"/S /GoTo3DView /TA 3 0 R /V /Unknown"]:
            with self.subTest(payload=payload):
                self.validate(action(payload, v20=True), "ActionParameter")

    def test_finite_action_chain_exceeds_old_depth(self):
        actions = {i: b"<< /S /Named /N /NextPage /Next %d 0 R >>" % (i + 1) for i in range(5, 110)}
        actions[110] = b"<< /S /Named /N /LastPage >>"
        self.validate(pdf(b"/OpenAction 5 0 R", extra=actions))
