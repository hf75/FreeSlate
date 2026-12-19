"""Explicit local actions. No event is fired during parsing or rendering."""
import json
import subprocess
import unittest
from PIL import Image
import test_document as doc
import test_pdf as core


def fixture(action, extra=None, catalog=b""):
    return core.pdf(b"", {
        1: doc.catalog(b"/AcroForm << /Fields [6 0 R 9 0 R 10 0 R 11 0 R 12 0 R 13 0 R] >> " + catalog),
        2: b"<< /Type /Pages /Count 3 /Kids [3 0 R 14 0 R 15 0 R] /MediaBox [0 0 120 90] >>",
        3: doc.page(b"""/Annots [5 0 R 7 0 R 8 0 R 9 0 R 10 0 R 11 0 R 12 0 R 13 0 R 16 0 R]
          /AA << /O << /S /Named /N /LastPage >> >>"""),
        5: b"""<< /Subtype /Link /Rect [0 0 10 10] /Border [0 0 0]
          /AA << /U << /S /Named /N /NextPage >> >> /A 18 0 R >>""",
        6: b"<< /T (order) /Kids [7 0 R 8 0 R] /DV (fallback) /FT /Tx >>",
        7: b"""<< /Parent 6 0 R /Subtype /Widget /Rect [10 10 35 25] /T (item) /V (A)
               /DV <FEFF00E9007400E9> >>""",
        8: b"<< /Parent 6 0 R /Subtype /Widget /Rect [10 30 35 45] /T (id) /V (B) >>",
        9: b"<< /T (extra) /FT /Tx /Subtype /Widget /Rect [5 46 20 60] /V (X) >>",
        10: b"""<< /T (choose) /FT /Ch /Ff 2097152 /Subtype /Widget /Rect [85 45 100 80]
                /Opt [(a) (b) (c)] /V (b) /DV [(c) (a)] >>""",
        11: b"""<< /T (check) /FT /Btn /Subtype /Widget /Rect [10 70 25 85] /V /Off /DV /Yes /AS /Off >>""",
        12: b"<< /T (locked) /FT /Tx /Ff 1 /Subtype /Widget /Rect [0 0 0 0] /V (safe) /DV (new) >>",
        13: b"<< /T (secret) /FT /Tx /Ff 8192 /Subtype /Widget /Rect [0 0 0 0] /DV (never-return) >>",
        14: doc.page(b""),
        15: doc.page(b""),
        16: b"<< /Subtype /Square /Rect [40 25 80 65] /F 4 /AP << /N 17 0 R >> >>",
        17: core.stream(b"1 0 0 rg 0 0 40 40 re f", b"/Type /XObject /Subtype /Form /BBox [0 0 40 40] /Resources << >>"),
        18: b"<< " + action + b" >>", **(extra or {})})


class LocalActions(unittest.TestCase):
    setUp = core.TestImport.setUp
    inspect = doc.TestDocument.inspect
    activate = ("--activate", "1", "0")

    def fields(self, data, *args):
        info = self.inspect(data, *args)
        self.assertNotIn("never-return", json.dumps(info))
        return {f["Name"]: f["Values"] for f in info["Fields"]}

    def test_reset_default_inheritance_and_no_value(self):
        data = fixture(b"/S /ResetForm /Flags 1")
        self.assertEqual(self.fields(data)["order.item"], ["A"])
        self.assertEqual(self.fields(data, "--set", "order.item", "edit", "--reset", "order.item")["order.item"], ["A"])
        result = self.fields(data, "--set", "order.item", "edit", *self.activate)
        self.assertEqual(result, {"order.item": ["été"], "order.id": ["fallback"], "extra": [],
                                  "choose": ["a", "c"], "check": ["Yes"], "locked": ["safe"], "secret": []})

    def test_reset_field_references_names_and_exclusions(self):
        for flag, included in [(0, True), (1, False)]:
            data = fixture(b"/S /ResetForm /Fields [6 0 R (choose)] /Flags %d" % flag)
            result = self.fields(data, *self.activate)
            self.assertEqual(result["order.item"], ["été" if included else "A"])
            self.assertEqual(result["order.id"], ["fallback" if included else "B"])
            self.assertEqual(result["choose"], ["a", "c"] if included else ["b"])
            self.assertEqual(result["extra"], ["X"] if included else [])
        self.assertEqual(self.fields(fixture(b"/S /ResetForm /Fields []"), *self.activate)["order.item"], ["A"])

    def test_hide_show_targets_and_print(self):
        data = fixture(b"/S /Hide /T [16 0 R (order)]")
        info = self.inspect(data, *self.activate)
        self.assertEqual(info["AnnotationVisibilityChanges"], [
            {"Page": 1, "Index": i, "Hidden": True} for i in [1, 2, 8]])
        for options, color in [((), (255, 0, 0)), (self.activate, (255, 255, 255)),
                               ((*self.activate, "--usage", "Print"), (255, 255, 255))]:
            self.source.write_bytes(data)
            subprocess.run([*core.CHECK, "render", self.source, self.out, "72", "1", *options],
                           capture_output=True, timeout=30, check=True)
            with Image.open(self.out / "page-1.png") as im:
                self.assertEqual(im.convert("RGB").getpixel((60, 45)), color)
            # The controlling link itself has no Print flag.
            html = (self.out / "page-1.html").read_text(encoding="utf-8")
            self.assertEqual("#pdf-action-1-0" in html, "Print" not in options)
        shown = fixture(b"/S /Hide /H false /T 16 0 R", {16: b"<< /Subtype /Square /Rect [40 25 80 65] /F 2 >>"})
        self.assertFalse(self.inspect(shown, *self.activate)["AnnotationVisibilityChanges"][0]["Hidden"])

    def test_depth_first_actions_and_guarded_siblings(self):
        data = fixture(b"""/S /GoTo /D [14 0 R /Fit] /Next [
            << /S /Named /N /NextPage /Next << /S /ResetForm /Fields [(extra)] >> >>
            << /S /JavaScript /JS (never-evaluate) /Next << /S /ResetForm >> >>
            << /S /Launch /F (no-application) >>
            << /S /URI /URI (https://example.org) >>
            << /S /Hide /T 16 0 R >> ]""")
        info = self.inspect(data, *self.activate)
        result = info["ActionResults"][0]
        self.assertNotIn("never-evaluate", json.dumps(info))
        self.assertEqual(result["Destination"]["Page"], 3)
        self.assertEqual(result["Applied"], ["GoTo", "Named", "ResetForm", "Hide"])
        self.assertEqual(result["Blocked"], ["JavaScript", "Launch", "URI"])
        self.assertEqual(result["ResetFields"], ["extra"])

    def test_document_page_and_widget_event_opt_in(self):
        data = fixture(b"/S /ResetForm", catalog=b"/OpenAction [14 0 R /FitH 23] /AA << /WS << /S /Named /N /FirstPage >> >>")
        self.assertEqual(self.inspect(data)["ActionResults"], [])
        info = self.inspect(data, "--event", "1", "document", "OpenAction", "--event", "1", "page", "O",
                            "--event", "1", "0", "U", "--event", "3", "document", "WS")
        self.assertEqual([x["Destination"]["Page"] for x in info["ActionResults"]], [2, 3, 2, 1])

    def test_article_beads_by_title_reference_and_index(self):
        for operands in [b"/D (Read) /B 1", b"/D 19 0 R /B 21 0 R", b"/D 0 /B 1", b"/F (other.pdf) /D 0"]:
            data = fixture(b"/S /Thread " + operands, {
                19: b"<< /Type /Thread /F 20 0 R /I << /Title (Read) >> >>",
                20: b"<< /T 19 0 R /P 3 0 R /N 21 0 R /V 21 0 R /R [1 2 3 4] >>",
                21: b"<< /P 15 0 R /N 20 0 R /V 20 0 R /R [10 20 70 80] >>"},
                b"/Threads [19 0 R]")
            result = self.inspect(data, *self.activate)["ActionResults"][0]
            if operands.startswith(b"/F"):
                self.assertEqual(result["Blocked"], ["Thread"])
                self.assertIsNone(result["Destination"])
            else:
                d = result["Destination"]
                self.assertEqual([d[k] for k in ("Page", "Mode", "Left", "Top", "Right", "Bottom")], [3, "FitR", 10, 80, 70, 20])

    def test_local_action_cycles_and_bad_defaults_abort(self):
        for data, error in [(fixture(b"/S /Hide /T 16 0 R /Next 18 0 R"), b"Circular"),
                            (fixture(b"/S /ResetForm", {9: b"<< /T (extra) /FT /Tx /DV 1 >>"}), b"field default")]:
            self.source.write_bytes(data)
            proc = subprocess.run([*core.CHECK, "render", self.source, self.out, *self.activate],
                                  capture_output=True, timeout=30)
            self.assertNotEqual(proc.returncode, 0)
            self.assertIn(error, proc.stderr)

    def test_invalid_layer_action_stops_chain(self):
        catalog = b"/OCProperties << /OCGs [19 0 R] /D << /Order [19 0 R] >> >>"
        for state in (b"", b"/State 1", b"/State [/ON /OFF 19 0 R]", b"/State [/ON 19 0 R /OFF]",
                      b"/State [/ON 19 0 R /Other]", b"/State [/ON 19 0 R] /PreserveRB 1"):
            self.source.write_bytes(fixture(b"/S /SetOCGState /Next << /S /ResetForm >> " + state,
                {19: b"<< /Type /OCG /Name (Group) >>"}, catalog))
            proc = subprocess.run([*core.CHECK, "render", self.source, self.out, *self.activate],
                                  capture_output=True, timeout=30)
            self.assertNotEqual(proc.returncode, 0)
            self.assertIn(b"SetOCGState", proc.stderr)

    def test_repeated_indirect_defaults_limited_before_materialization(self):
        data = fixture(b"/S /ResetForm /Fields [(choose)]", {
            10: b"<< /T (choose) /FT /Ch /Ff 2097152 /DV [" + b"19 0 R " * 2048 + b"] >>",
            19: b"(" + b"a" * 2048 + b")"})
        self.source.write_bytes(data)
        proc = subprocess.run([*core.CHECK, "render", self.source, self.out, *self.activate],
                              capture_output=True, timeout=30)
        self.assertNotEqual(proc.returncode, 0)
        self.assertIn(b"default size limit", proc.stderr)
