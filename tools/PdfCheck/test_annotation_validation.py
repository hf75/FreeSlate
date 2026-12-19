"""Object-level checks on stored annotations, independent of visibility or selection."""
import unittest
import json

import test_pdf as core
import test_document as doc
from test_validation import base


def annot(kind=b"Text", data=b"", rect=b"0 0 20 30"):
    return b"<< /Subtype /" + kind + b" /Rect [" + rect + b"] " + data + b" >>"


def document(*items, more=None, second=None, modern=False):
    refs = b" ".join(b"%d 0 R" % n for n in range(5, len(items)+5))
    objects = {3: doc.page(b"/Resources << >> /Annots [" + refs + b"]")}
    objects.update(dict(enumerate(items, 5)))
    if second is not None:
        objects[2] = core.PAGES.replace(b"3 0 R", b"3 0 R 7 0 R").replace(b"/Count 1", b"/Count 2")
        objects[7] = doc.page(b"/Resources << >> /Annots [" + second + b"]")
    objects.update(more or {})
    return base(extra=objects, v20=modern)


class TestAnnotationValidation(unittest.TestCase):
    setUp = core.TestImport.setUp

    def audit(self, data, *expected):
        self.source.write_bytes(data)
        proc = core.probe("validate", self.source, timeout=30)
        self.assertIn(proc.returncode, (0, 1, 3), proc.stderr)
        report = json.loads(proc.stdout)
        self.assertFalse(report["Recovered"], report)
        found = {i["Code"].removeprefix("annotation."): i for i in report["Issues"]
                 if i["Code"].startswith("annotation.")}
        if expected:
            self.assertEqual(proc.returncode, 1, report)
            for key in expected:
                self.assertIn(key, found, report)
                self.assertEqual(found[key]["Severity"], "Error")
        else:
            self.assertEqual(found, {}, report)
        self.assertEqual(self.source.read_bytes(), data)
        return found

    def test_owner_and_names_are_per_page(self):
        item = annot(data=b"/NM (x)")
        self.audit(document(item, more={6: item}, second=b"6 0 R"))
        self.audit(document(item, annot(data=b"/NM <feff0078>")), "name")
        issues = self.audit(document(item, annot(), second=b"5 0 R"), "shared")
        self.assertEqual((issues["shared"]["Page"], issues["shared"]["ObjectNumber"]), (2, 5))

    def test_flags_text_and_optional_content(self):
        self.audit(document(annot(data=b"/F 1023 /M (not a PDF date) /OC 6 0 R"),
                            more={6: b"<< /Type /OCG /Name (Example) >>"}))
        self.audit(document(annot(data=b"/F 1024 /M /M /Contents 12 /StructParent -1 /OC << >>")),
                   "flags", "text", "structParent", "layer")
        for value in (b"3.5", b"-1", b"(1)"):
            self.audit(document(annot(data=b"/F " + value)), "flags")
        self.audit(document(annot(b"ABCD_Custom", b"/F 1")))

    def test_colors_dash_border_and_precedence(self):
        self.audit(document(annot(b"Square", b"/C [] /IC [1 .2 .3 0] /Border [0 0 1 [0 2]]")))
        self.audit(document(annot(b"Circle", b"/Border 1 /BS << /Type /Border /S /D /W 0 /D [] >>")))
        self.audit(document(annot(b"Square", b"/C [.1 .2] /IC [1.01] /Border [0 0 1 [0 0]]")),
                   "color", "interiorColor", "border")
        for style in (b"/S /Foo", b"/W -1", b"/D [1 -1]", b"/Type /Wrong", b"/D [0]"):
            self.audit(document(annot(b"Square", b"/BS << " + style + b" >>")), "borderStyle")

    def test_appearance_subdictionaries_and_shared_stream(self):
        form = core.stream(b"", b"/Subtype /Form /BBox [0 0 10 20]")
        ap = b"/AP << /N 7 0 R /R << /On 7 0 R >> /D << /On 7 0 R >> >>"
        item = annot(b"Square", ap + b" /AS /On")
        self.audit(document(item, item, more={7: form}, modern=True))
        issue = self.audit(document(item, annot(b"Square", ap), more={7: form}), "alternateState")
        self.assertEqual(issue["alternateState"]["ObjectNumber"], 6)
        broken = core.stream(b"", b"/Subtype /Image /BBox [0 1 2 3] /Matrix [0 0]")
        self.audit(document(annot(b"Square", b"/F 2 /AP << /N 6 0 R /D 7 0 R >>"),
                            more={6: form, 7: broken}), "appearanceForm")

    def test_popup_parent_and_actions(self):
        self.audit(document(annot(b"Popup", b"/Parent 6 0 R /Open false"), annot(data=b"/Popup 5 0 R")))
        self.audit(document(annot(data=b"/Popup 6 0 R"), annot(b"Popup")))
        self.audit(document(annot(b"Popup", b"/A << /S /Named /N /NextPage >> /Open /False")),
                   "popupParent", "popupContent", "popupOpen")
        self.audit(document(annot(data=b"/Popup 6 0 R"), annot()), "popup")
        self.audit(document(annot(data=b"/Popup 7 0 R"), annot(data=b"/Popup 7 0 R"),
                            annot(b"Popup", b"/Parent 6 0 R")), "popupOwner", "popupParent")

    def test_threads_groups_and_page_membership(self):
        self.audit(document(annot(data=b"/IRT 6 0 R /RT /Group"), annot()))
        self.audit(document(annot(data=b"/IRT 6 0 R /RT /R"), annot(data=b"/IRT 5 0 R")), "replyCycle")
        self.audit(document(annot(data=b"/IRT 5 0 R")), "replyCycle")
        self.audit(document(annot(data=b"/IRT 6 0 R /RT /Group"), annot(data=b"/IRT 7 0 R"), annot()), "group")
        self.audit(document(annot(data=b"/IRT 6 0 R"), more={6: annot()}, second=b"6 0 R"), "replyTarget")
        self.audit(document(annot(data=b"/RT /Other")), "replyTarget", "replyType")

    def test_review_states_and_markup(self):
        target = b"/T (author) /IRT 5 0 R "
        self.audit(document(annot(), annot(data=target + b"/State (Accepted) /StateModel (Review)")))
        self.audit(document(annot(), annot(data=target + b"/State (Unmarked) /StateModel (Marked)")))
        self.audit(document(annot(), annot(data=target + b"/State (Marked) /StateModel (Review)")), "review")
        self.audit(document(annot(data=b"/State (Marked) /RC 2 /Name (icon) /Open 3")), "review", "markup", "icon", "open")

    def test_insets_line_ends_and_caret(self):
        self.audit(document(annot(b"Circle", b"/RD [1 2 3 4]", b"10 10 0 0")))
        self.audit(document(annot(b"Square", b"/RD [9 0 11 0] /BE << /S /X >>")), "insets", "borderEffect")
        self.audit(document(annot(b"Caret", b"/RD [-1 0 1 2] /Sy /Bad")), "insets", "symbol")
        self.audit(document(annot(b"Line", b"/L [0 0 10 10] /LE [/OpenArrow /Slash]")))
        self.audit(document(annot(b"Line", b"/L [0 0 10 10] /LE [/X /None]")), "endings")

    def test_free_text_and_redaction(self):
        from test_form_validation import FONT
        resources={1: doc.catalog(b"/AcroForm << /Fields [] "+FONT+b" >>")}
        self.audit(document(annot(b"FreeText", b"/DA (/F0 9 Tf 0 g) /CL [1 2 3 4 5 6] /Q 1 /LE /Circle"),more=resources))
        self.audit(document(annot(b"FreeText", b"/DA (0 g) /CL [1 2 3 4 5 6] /Q 1 /LE /Circle")),"appearanceFont")
        self.audit(document(annot(b"FreeText", b"/CL [1 2 3] /Q 3")), "freeText", "callout", "alignment")
        self.audit(document(annot(b"Redact", b"/OverlayText (draft) /Repeat false /DA (/F0 9 Tf 0 g)"),more=resources))
        self.audit(document(annot(b"Redact", b"/OverlayText (draft) /Repeat false /DA (0 g)")),"appearanceFont")
        self.audit(document(annot(b"Redact", b"/OverlayText (draft) /QuadPoints [1 2]")), "overlay", "quad")

    def test_quadrilaterals_and_coordinate_pairs(self):
        self.audit(document(annot(b"Link", b"/Dest [3 0 R /Fit] /H /O /QuadPoints [0 0 20 0 20 30 0 30]")))
        self.audit(document(annot(b"Link", b"/H /B /QuadPoints [0]")), "highlight", "quad")
        for kind in (b"Highlight", b"Underline", b"StrikeOut", b"Squiggly"):
            self.audit(document(annot(kind, b"/F 2")), "quad")
        self.audit(document(annot(b"PolyLine", b"/Vertices [1 2 3 4]")))
        self.audit(document(annot(b"Polygon", b"/Vertices [0 0 1 2 3]")), "vertices")
        self.audit(document(annot(b"Ink", b"/InkList [[0 0] [1 2 3 4]]")))
        self.audit(document(annot(b"Ink", b"/InkList [[1 2 3]]")), "ink")

    def test_media_references_without_opening_resources(self):
        for kind, code in [(b"FileAttachment", "file"), (b"Sound", "sound"), (b"Movie", "movie"),
                           (b"3D", "artwork"), (b"RichMedia", "media")]:
            with self.subTest(kind=kind):
                self.audit(document(annot(kind, b"/F 2")), code)
        self.audit(document(annot(b"FileAttachment", b"/FS (file.bin)")))

    def test_printer_mark_and_watermark(self):
        form = core.stream(b"", b"/Subtype /Form /BBox [0 0 20 30]")
        self.audit(document(annot(b"PrinterMark", b"/F 68 /MN /Crop /AP << /N 6 0 R >>"), more={6: form}))
        self.audit(document(annot(b"PrinterMark", b"/F 4 /MN (Crop)")), "printFlags", "printAppearance", "markName")
        style = b"/Type /FixedPrint /Matrix [1 0 0 1 4 5] /H .5 /V -.5"
        self.audit(document(annot(b"Watermark", b"/FixedPrint << " + style + b" >>")))
        self.audit(document(annot(b"Watermark", b"/FixedPrint << /H (bad) >> /Popup 5 0 R")),
                   "fixedPrint", "watermark")

    def test_trap_network_position_and_history(self):
        form = core.stream(b"", b"/Subtype /Form /PCM /DeviceCMYK /BBox [0 0 20 30]")
        normal = b"/F 68 /AS /Main /AP << /N << /Main 7 0 R >> >> "
        date = b"/LastModified (D:20261217)"
        arrays = b"/Version [4 0 R] /AnnotStates [null]"
        for extra in (date, arrays):
            self.audit(document(annot(), annot(b"TrapNet", normal + extra), more={7: form}))
        self.audit(document(annot(b"TrapNet", normal + date + b" " + arrays), annot(), more={7: form}),
                   "trapOrder", "trapVersion")
        self.audit(document(annot(), annot(b"TrapNet", b"/Version [] /AnnotStates []")),
                   "trapStates", "printFlags", "printAppearance", "trapState")
