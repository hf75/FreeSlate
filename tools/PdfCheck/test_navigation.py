"""Local destinations, inert actions and event-dependent optional content."""
import json
import subprocess
import unittest

from PIL import Image

import test_document as base
import test_pdf as core


def two_pages(catalog, page, objects=None):
    return core.pdf(extra={
        1: base.catalog(catalog),
        2: b"<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 /MediaBox [0 0 120 90] >>",
        3: base.page(page), 5: core.PAGE, **(objects or {})})


def layers(groups, default, configs=b"", properties=b"", marked=b""):
    refs = [b"%d 0 R" % (i + 5) for i in range(len(groups))]
    extra = {i + 5: b"<< /Type /OCG /Name (Group %d) %s >>" % (i, body)
             for i, body in enumerate(groups)}
    props = b" ".join(b"/G%d %s" % (i, ref) for i, ref in enumerate(refs))
    data = b" ".join(b"/OC /G%d BDC /Span << /ActualText (%c) >> BDC EMC EMC" % (i, 65 + i)
                     for i in range(len(groups)))
    return core.pdf(data + b" " + marked, {
        1: base.catalog(b"/OCProperties << /OCGs [%s] /D << %s >> /Configs [%s] >>" %
                        (b" ".join(refs), default, configs)),
        3: base.page(b"/Resources << /Properties << %s %s >> >>" % (props, properties)),
        **extra})


class TestNavigation(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = base.TestDocument.inspect
    render = core.TestImport.render

    def test_destination_names_open_outline_and_all_fits(self):
        data = two_pages(b"""/Dests << /Here [3 0 R /Fit] >>
            /Names << /Dests << /Kids [6 0 R] >> >>
            /OpenAction [5 0 R /XYZ null 0 1.25] /Outlines << /First 7 0 R >>""",
            b"""/Annots [<< /Subtype /Link /Rect [1 2 3 4] /Dest /Here >>
                << /Subtype /Link /Rect [5 6 7 8] /A << /S /GoTo /D (Here) >> >>]""", {
                6: b"""<< /Names [(Here) 8 0 R (B) [3 0 R /FitB] (H) [3 0 R /FitH null]
                    (BH) [5 0 R /FitBH 43] (V) [5 0 R /FitV 23] (BV) [3 0 R /FitBV 0]] >>""",
                7: b"<< /Title (Part 2) /Dest (Here) >>",
                8: b"<< /D [5 0 R /FitR -1 2 30 55] >>"})
        doc = self.inspect(data)
        dest = doc["OpenAction"]["Destination"]
        self.assertEqual((dest["Page"], dest["Mode"], dest["Left"], dest["Top"], dest["Zoom"]),
                         (2, "XYZ", None, 0, 1.25))
        found = {(d["Name"], d["IsName"]): d["Destination"] for d in doc["NamedDestinations"]}
        self.assertEqual(found["Here", True]["Page"], 1)
        rect = found["Here", False]
        self.assertEqual([rect[k] for k in ("Mode", "Page", "Left", "Bottom", "Right", "Top")],
                         ["FitR", 2, -1, 2, 30, 55])
        self.assertEqual(doc["Bookmarks"][0]["Destination"], rect)
        self.assertEqual(found["B", False]["Mode"], "FitB")
        self.assertIsNone(found["H", False]["Top"])
        self.assertEqual(found["BH", False]["Top"], 43)
        self.assertEqual(found["V", False]["Left"], 23)
        self.assertEqual(found["BV", False]["Left"], 0)
        self.render(data)
        self.assertEqual([a["Target"] for a in self.page["Annotations"]], ["#page-1", "#page-2"])

    def test_named_actions_relative_urls_and_cycles(self):
        data = two_pages(b"/OpenAction 6 0 R /URI << /Base (https://example.org/a/b/) >>",
            b"""/AA << /O << /S /Named /N /LastPage >> >>
                /Annots [<< /Subtype /Link /Rect [0 0 4 5] /A << /S /Named /N /NextPage >>
                /AA << /U << /S /Named /N /FirstPage >> >> >>
                << /Subtype /Link /Rect [8 0 12 5] /A << /S /Named /N /PrevPage >> >>
                << /Subtype /Link /Rect [0 10 5 15] /A << /S /URI /URI (../c) >> >>]""", {
                6: b"""<< /S /GoTo /D [3 0 R /Fit] /Next [6 0 R
                    << /S /JavaScript /JS (DO_NOT_EMIT) >> << /S /Launch /F (DO_NOT_EMIT) >>] >>"""})
        doc = self.inspect(data)
        self.assertNotIn("DO_NOT_EMIT", json.dumps(doc))
        self.assertEqual([a["Type"] for a in doc["OpenAction"]["Next"]], ["JavaScript", "Launch"])
        actions = doc["PageActions"]
        self.assertEqual([(a["Trigger"], a["AnnotationIndex"]) for a in actions],
                         [("O", None), ("A", 0), ("U", 0), ("A", 1), ("A", 2)])
        self.assertEqual([a["Destination"]["Page"] for a in actions[:3]], [2, 2, 1])
        self.assertIsNone(actions[3]["Destination"])
        self.assertEqual(actions[4]["Uri"], "https://example.org/a/c")
        self.render(data)
        self.assertEqual([a["Target"] for a in self.page["Annotations"]],
                         ["#page-2", None, "https://example.org/a/c"])

    def test_remote_and_malformed_targets_stay_inert(self):
        data = two_pages(b"/Names << /Dests 6 0 R >>", b"""/Annots [
            << /Subtype /Link /Rect [0 0 10 10] /A << /S /GoToR /D [5 0 R /Fit] >> >>
            << /Subtype /Link /Rect [0 0 10 10] /A << /S /URI /URI (javascript:ignored) >> >>
            << /Subtype /Link /Rect [0 0 10 10] /A << /S /URI /URI (file:///private.txt) >> >>
            << /Subtype /Link /Rect [0 0 10 10] /Dest (loop) >>
            << /Subtype /Link /Rect [0 0 10 10] /Dest [3 0 R /FitR 1 2 3] >>]""",
            {6: b"<< /Kids [6 0 R] /Names [(loop) << /D (loop) >>] >>"})
        self.assertIsNone(self.inspect(data)["NamedDestinations"][0]["Destination"])
        self.render(data)
        self.assertTrue(all(a["Target"] is None for a in self.page["Annotations"]))
        self.assertNotIn("javascript:", self.html)
        self.assertNotIn("private.txt", self.html)

    def test_document_actions_only_describe_layer_changes(self):
        data = core.pdf(extra={
            1: base.catalog(b"""/OCProperties << /OCGs [5 0 R 6 0 R] /D << /OFF [6 0 R] >> >>
                /OpenAction << /S /SetOCGState /State [/OFF 5 0 R /ON 6 0 R] >>
                /AA << /WP << /S /SetOCGState /State [/Toggle 5 0 R 6 0 R] /PreserveRB false >> >>"""),
            5: b"<< /Type /OCG /Name (On) >>", 6: b"<< /Type /OCG /Name (Off) >>"})
        doc = self.inspect(data)
        self.assertEqual([layer["Visible"] for layer in doc["Layers"]], [True, False])
        self.assertTrue(doc["OpenAction"]["PreserveRadioGroups"])
        self.assertEqual(doc["OpenAction"]["LayerChanges"],
                         [{"Index": 0, "Operation": "OFF"}, {"Index": 1, "Operation": "ON"}])
        action, = doc["DocumentActions"]
        self.assertEqual(action["Trigger"], "WP")
        self.assertFalse(action["PreserveRadioGroups"])
        self.assertEqual(action["LayerChanges"],
                         [{"Index": 0, "Operation": "Toggle"}, {"Index": 1, "Operation": "Toggle"}])

    def test_usage_events_and_combined_categories(self):
        data = layers([
            b"/Usage << /View << /ViewState /ON >> /Print << /PrintState /OFF >> >>",
            b"/Usage << /View << /ViewState /OFF >> /Print << /PrintState /ON >> >>",
            b"/Usage << /View << /ViewState /OFF >> /Export << /ExportState /ON >> >>",
            b"/Usage << /View << /ViewState /OFF >> /Zoom << /min 1 /max 2 >> >>",
            b"/Usage << /Zoom << /min 1 /max 2 >> >>"], b"""/AS [
                << /Event /View /Category [/View /Zoom] /OCGs [5 0 R 6 0 R 7 0 R 8 0 R 9 0 R] >>
                << /Event /Print /Category [/Print] /OCGs [5 0 R 6 0 R] >>
                << /Event /Export /Category [/Export] /OCGs [7 0 R] >>]""")
        for args, expected in [((), "AE"), (("--usage", "print"), "BE"),
                               (("--usage", "Export"), "ACE"), (("--zoom", "0.99"), "A"),
                               (("--zoom", "2"), "A")]:
            with self.subTest(args=args):
                self.assertEqual(self.inspect(data, *args)["LogicalText"], expected)

    def test_language_exact_and_preferred(self):
        data = layers([
            b"/Usage << /Language << /Lang (de-DE) /Preferred /ON >> >>",
            b"/Usage << /Language << /Lang (de-CH) >> >>",
            b"/Usage << /Language << /Lang (en) /Preferred /ON >> >>"],
            b"/AS [<< /Event /View /Category [/Language] /OCGs [5 0 R 6 0 R 7 0 R] >>]")
        for tag, expected in [("de-AT", "A"), ("DE-ch", "B"), ("en-GB", "C"), ("fr", "")]:
            with self.subTest(tag=tag):
                self.assertEqual(self.inspect(data, "--lang", tag)["LogicalText"], expected)

    def test_config_intent_radio_inheritance_and_locked(self):
        data = layers([b"", b"", b"/Intent [/Design]"],
            b"/Name (Viewing) /OFF [6 0 R 7 0 R] /RBGroups [[5 0 R 6 0 R]] /Locked [5 0 R]",
            b"""<< /Name (Design) /BaseState /Unchanged /Intent /All >>
              << /Name (Both) /RBGroups [] /Intent [] /BaseState /OFF >>""")
        doc = self.inspect(data)
        self.assertEqual(doc["LogicalText"], "AC")
        self.assertTrue(doc["Layers"][0]["Locked"])
        self.assertEqual([c["Name"] for c in doc["LayerConfigurations"]], ["Viewing", "Design", "Both"])
        changed = self.inspect(data, "--config", "1", "--layer", "1", "on")
        self.assertFalse(changed["Layers"][0]["Locked"])
        self.assertEqual(changed["LogicalText"], "B")
        self.assertEqual(self.inspect(data, "--config", "2")["LogicalText"], "ABC")

    def test_ignored_intents_in_membership_and_nested_expressions(self):
        data = layers([b"", b"/Intent /Design"], b"/OFF [5 0 R]", properties=b"""
            /Any << /Type /OCMD /OCGs [5 0 R 6 0 R] /P /AnyOn >>
            /All << /Type /OCMD /OCGs [5 0 R 6 0 R] /P /AllOff >>
            /Expr << /Type /OCMD /VE [/And [/Not 5 0 R] [/Not 6 0 R]] >>""", marked=b"""
            /OC /Any BDC /Span << /ActualText (X) >> BDC EMC EMC
            /OC /All BDC /Span << /ActualText (Y) >> BDC EMC EMC
            /OC /Expr BDC /Span << /ActualText (Z) >> BDC EMC EMC""")
        self.assertEqual(self.inspect(data)["LogicalText"], "BYZ")

    def test_invisible_path_still_clips(self):
        data = layers([b""], b"/OFF [5 0 R]",
                      marked=b"/OC /G0 BDC 0 0 20 90 re W n EMC " + core.RED)
        self.assertEqual(self.render(data), (255, 255, 255))
        self.assertEqual(self.rgb.getpixel((10, 45)), (255, 0, 0))

    def test_hidden_text_clips_without_painting_or_extraction(self):
        extra = {
            1: base.catalog(b"/OCProperties << /OCGs [5 0 R] /D << /OFF [5 0 R] >> >>"),
            3: base.page(b"""/Resources << /Properties << /H 5 0 R >>
                /Font << /F << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>"""),
            5: b"<< /Type /OCG /Name (Hidden) >>"}
        visible = b"BT /F 70 Tf 15 15 Td 7 Tr (A) Tj ET "
        hidden = b"BT /F 70 Tf 15 15 Td /OC /H BDC 4 Tr (A) Tj EMC ET "
        self.render(core.pdf(visible + core.RED, extra))
        expected = self.rgb.tobytes()
        self.assertEqual(self.rgb.getextrema(), ((255, 255), (0, 255), (0, 255)))
        self.render(core.pdf(hidden + core.RED, extra))
        self.assertEqual(self.page["Text"], "")
        self.assertEqual(self.page["Glyphs"], [])
        self.assertTrue(self.rgb.tobytes() == expected)

    def test_annotation_print_and_hidden_flags_without_layers(self):
        data = core.pdf(b"", {3: base.page(b"""/Annots [
            << /Subtype /Stamp /Rect [0 0 40 90] /F 0 /AP << /N 5 0 R >> >>
            << /Subtype /Stamp /Rect [40 0 80 90] /F 36 /AP << /N 5 0 R >> >>
            << /Subtype /Stamp /Rect [80 0 120 90] /F 6 /AP << /N 5 0 R >> >>]"""),
            5: core.stream(core.RED, b"/Type /XObject /Subtype /Form /BBox [0 0 120 90]")})
        red, white = (255, 0, 0), (255, 255, 255)
        self.source.write_bytes(data)
        for event, expected in [("View", [red, white, white]), ("Print", [white, red, white])]:
            subprocess.run([*core.CHECK, "render", self.source, self.out, "72", "1", "--usage", event],
                           capture_output=True, timeout=30, check=True)
            with Image.open(self.out / "page-1.png") as png:
                rgb = png.convert("RGB")
                self.assertEqual([rgb.getpixel((x, 45)) for x in (20, 60, 100)], expected)


if __name__ == "__main__":
    unittest.main()
