"""Local-only navigation rebuilt on the static visual PDF, tested against the emitted bytes."""
import json
import re
import subprocess
import unittest

import pymupdf

import test_pdf as core
import test_document as doc
from test_navigation import two_pages


def fixture():
    title = b"<FEFF" + "Abschnitt (α) → 世界 😀".encode("utf-16-be").hex().encode() + b">"
    return two_pages(
        b"/Outlines 6 0 R /Dests << /Start [3 0 R /Fit] >> "
        b"/Names << /Dests << /Names [(End) [5 0 R /XYZ null 30 1.5]] >> >> "
        b"/OpenAction << /S /JavaScript /JS (DO_NOT_EXPORT) >>",
        b"/MediaBox [10 20 110 100] /Rotate 90 /UserUnit 2 /Annots [11 0 R 12 0 R]", {
            5: doc.page(b"/Rotate 270 /Annots [13 0 R]"),
            6: b"<< /Type /Outlines /First 7 0 R /Last 9 0 R /Count 2 >>",
            7: b"<< /Parent 6 0 R /Title " + title + b" /Dest /Start /Next 9 0 R /First 8 0 R /Last 8 0 R /Count -1 >>",
            8: b"<< /Parent 7 0 R /Title (Child) /A << /S /GoTo /D (End) /Next << /S /Launch /F (DO_NOT_EXPORT) >> >> >>",
            9: b"<< /Parent 6 0 R /Title (End) /Prev 7 0 R /Dest [5 0 R /FitR 3 4 25 31] >>",
            10: b"(unused)",
            11: b"<< /Subtype /Link /Rect [20 30 55 42] /Border [0 0 0] /Dest [5 0 R /FitH 20] >>",
            12: b"<< /Subtype /Link /Rect [35 23 50 35] /A << /S /URI /URI (https://DO_NOT_EXPORT.invalid) >> >>",
            13: b"<< /Subtype /Link /Rect [5 10 60 40] /A << /S /GoTo /D /Start /Next << /S /JavaScript /JS (DO_NOT_EXPORT) >> >> >>"
        })


class TestExportNavigation(unittest.TestCase):
    setUp = core.TestImport.setUp

    def export(self, data, *parameters, selected=None, enabled=True, dpi=72):
        self.source.write_bytes(data)
        cmd = [*core.CHECK, "render", self.source, self.out, str(dpi)]
        if selected is not None:
            cmd.append(str(selected))
        cmd.append("--export")
        if enabled:
            cmd.append("--navigation")
        result = subprocess.run([*cmd, *parameters], capture_output=True, timeout=30)
        self.assertEqual(result.returncode, 0, result.stderr)
        path = self.out / "export.pdf"
        out = path.read_bytes()
        self.assertNotIn(b"DO_NOT_EXPORT", out)
        self.assertNotIn(b"/JavaScript", out)
        self.assertNotIn(b"/Launch", out)
        self.assertNotIn(b"/OpenAction", out)
        self.assertEqual(data, self.source.read_bytes())
        audit = core.probe("validate", path, timeout=30)
        self.assertEqual(audit.returncode, 0, audit.stdout or audit.stderr)
        self.assertEqual(json.loads(audit.stdout)["Issues"], [])
        return out, json.loads(subprocess.check_output([*core.CHECK, "inspect", path], timeout=30))

    def test_explicit_opt_in_and_no_appearance_changes(self):
        original = fixture()
        plain, info = self.export(original, enabled=False)
        self.assertEqual(info["Bookmarks"], [])
        self.assertEqual(info["PageActions"], [])
        self.assertNotIn(b"/Annots", plain)
        for args in ([], ["--pdf20"]):
            raw, info = self.export(original, *args)
            self.assertEqual(info["Version"], "2.0" if args else "1.7")
            with pymupdf.open(stream=raw, filetype="pdf") as out, pymupdf.open(stream=plain, filetype="pdf") as ref:
                self.assertFalse(out.is_repaired)
                for page, baseline in zip(out, ref, strict=True):
                    self.assertEqual(page.get_pixmap().samples, baseline.get_pixmap().samples)
                self.assertEqual([link["page"] for link in out[1].get_links()], [0])
                self.assertEqual(out.get_toc(), [[1, "Abschnitt (α) → 世界 😀", 1], [2, "Child", 2], [1, "End", 2]])

    def test_unicode_hierarchy_closed_counts_and_rotated_targets(self):
        raw, info = self.export(fixture(), "--pdf20")
        root, child, last = info["Bookmarks"]
        self.assertEqual([b["Level"] for b in info["Bookmarks"]], [0, 1, 0])
        self.assertEqual(root["Title"], "Abschnitt (α) → 世界 😀")
        self.assertEqual(root["Destination"]["Mode"], "Fit")
        self.assertIn(b"/Count -1", raw)
        self.assertRegex(raw, rb"/Type /Outlines /First \d+ 0 R /Last \d+ 0 R >>")
        self.assertEqual(child["Destination"]["Mode"], "XYZ")
        self.assertEqual(child["Destination"]["Left"], 60)
        self.assertIsNone(child["Destination"]["Top"])
        self.assertEqual(child["Destination"]["Zoom"], 1.5)
        self.assertEqual([last["Destination"][k] for k in ("Mode", "Left", "Bottom", "Right", "Top")],
                         ["FitR", 59, 3, 86, 25])
        action, = info["PageActions"]
        self.assertEqual(action["Trigger"], "Dest")
        self.assertEqual(action["Destination"]["Mode"], "FitV")
        self.assertEqual(action["Destination"]["Left"], 70)
        values = [float(x) for x in re.search(rb"/Rect \[([^\]]+)\]", raw)[1].split()]
        top = info["Page"]["MediaBox"][3]
        self.assertEqual((values[0], values[2]), (20, 44))
        self.assertAlmostEqual(values[1], top - 90)
        self.assertAlmostEqual(values[3], top - 20)

    def test_open_tree_counts_and_title_style(self):
        data = core.pdf(extra={
            1: doc.catalog(b"/Outlines 5 0 R"),
            5: b"<< /Type /Outlines /First 6 0 R /Last 6 0 R /Count 2 >>",
            6: b"<< /Title (A) /Parent 5 0 R /First 7 0 R /Last 7 0 R /Count 1 /F 3 /C [0.25 0 1] >>",
            7: b"<< /Title (B) /Parent 6 0 R /Dest [3 0 R /Fit] >>"})
        raw, info = self.export(data)
        self.assertEqual(len(info["Bookmarks"]), 2)
        self.assertRegex(raw, rb"/Type /Outlines /First \d+ 0 R /Last \d+ 0 R /Count 2")
        self.assertIn(b"/F 3 /C [0.25 0 1]", raw)
        with pymupdf.open(stream=raw, filetype="pdf") as out:
            row = out.get_toc(simple=False)[0][3]
            self.assertTrue(row["bold"] and row["italic"])
            self.assertFalse(row["collapse"])

    def test_page_subset_rebuilds_references_and_prunes_unreachable_items(self):
        raw, first = self.export(fixture(), selected=1)
        self.assertEqual([(x["Title"], x["Page"]) for x in first["Bookmarks"]], [("Abschnitt (α) → 世界 😀", 1)])
        self.assertNotIn(b"/Annots", raw)
        self.assertNotIn(b"/Count -1", raw)
        raw, last = self.export(fixture(), selected=2)
        self.assertEqual([b["Page"] for b in last["Bookmarks"]], [None, 1, 1])
        self.assertEqual(last["PageActions"], [])
        self.assertNotIn(b"/Annots", raw)

    def test_suppressed_external_and_unresolved_actions_are_omitted(self):
        data = core.pdf(extra={1: doc.catalog(b"/Outlines << /First 5 0 R >>"),
            5: b"<< /Title (DO_NOT_EXPORT) /A << /S /GoToR /D [3 0 R /Fit] /F (DO_NOT_EXPORT) >> /Next 5 0 R >>",
            3: doc.page(b"""/Annots [
              << /Subtype /Link /Rect [0 0 20 30] /Dest [3 0 R /Fit] /F 2 >>
              << /Subtype /Link /Rect [0 0 20 30] /Dest [3 0 R /Fit] /F 32 >>
              << /Subtype /Link /Rect [0 0 20 30] /A << /S /GoToE /D [3 0 R /Fit] >> >>
              << /Subtype /Link /Rect [0 0 20 30] /A << /S /JavaScript /JS (DO_NOT_EXPORT) >> >>
              << /Subtype /Link /Rect [0 0 20 30] /Dest /Unknown >>
              << /Subtype /Link /Rect [0 0 20 30] /Dest [51 0 R /Fit] >>
            ]""")})
        raw, info = self.export(data)
        self.assertNotIn(b"/Annots", raw)
        self.assertNotIn(b"/Outlines", raw)
        self.assertEqual(info["Bookmarks"], [])

    def test_link_quads_and_fallback_for_outside_point(self):
        data = core.pdf(extra={3: doc.page(b"""/Annots [
            << /Subtype /Link /Rect [1 2 50 30] /QuadPoints [1 20 40 20 40 30 1 30 1 5 15 5 15 15 1 15]
               /Dest [3 0 R /Fit] >>
            << /Subtype /Link /Rect [60 20 80 50] /QuadPoints [1 1 2 1 2 2 1 2] /Dest [3 0 R /Fit] >>
        ]""")})
        raw, info = self.export(data, "--pdf20")
        self.assertEqual(len(info["PageActions"]), 2)
        self.assertEqual(raw.count(b"/QuadPoints"), 1)
        self.assertIn(b"/QuadPoints [1 20 40 20 40 30 1 30 1 5 15 5 15 15 1 15 ", raw)

    def test_layer_visibility_and_no_rotate_no_zoom_anchor(self):
        data = core.pdf(extra={
            1: doc.catalog(b"/OCProperties << /OCGs [5 0 R] /D << /OFF [5 0 R] >> >>"),
            3: doc.page(b"""/Rotate 90 /Annots [<< /Subtype /Link /Rect [20 10 60 40]
                        /OC 5 0 R /F 24 /A << /S /Named /N /FirstPage >> >>]"""),
            5: b"<< /Type /OCG /Name (Visibility) >>"})
        raw, info = self.export(data)
        self.assertEqual(info["PageActions"], [])
        raw, info = self.export(data, "--zoom", "2", "--layer", "0", "on")
        self.assertEqual(info["PageActions"][0]["Destination"]["Page"], 1)
        top = info["Page"]["MediaBox"][3]
        values = [float(x) for x in re.search(rb"/Rect \[([^\]]+)\]", raw)[1].split()]
        self.assertEqual((values[0], values[2]), (40, 60))
        self.assertAlmostEqual(values[1], top - 35)
        self.assertAlmostEqual(values[3], top - 20)
        self.assertNotIn(b"/OCProperties", raw)

    def test_structure_destinations_become_explicit_page_destinations(self):
        data = two_pages(b"/StructTreeRoot 6 0 R /MarkInfo << /Marked true >>",
            b"""/Annots [<< /Subtype /Link /Rect [10 10 40 30]
                 /A << /S /GoTo /D [3 0 R /Fit] /SD [7 0 R /XYZ 15 50 2] >> >>]""", {
                6: b"<< /Type /StructTreeRoot /K [7 0 R] >>",
                7: b"<< /Type /StructElem /S /P /P 6 0 R /Pg 5 0 R /K 0 >>"
            }).replace(b"%PDF-1.7", b"%PDF-2.0")
        raw, info = self.export(data, "--pdf20")
        dest = info["PageActions"][0]["Destination"]
        self.assertEqual([dest[k] for k in ("Page", "Mode", "Left", "Zoom")], [2, "XYZ", 15, 2])
        self.assertNotIn(b"/StructTreeRoot", raw)
        self.assertNotIn(b"/SD ", raw)

    def test_large_page_user_unit_and_fractional_media_box(self):
        data = core.pdf(extra={3: doc.page(b"""/MediaBox [0 0 16000 91.25] /Annots [
            << /Subtype /Link /Rect [15800 20 15950 65] /Dest [3 0 R /XYZ 15950 65 0] >>
        ]""")})
        raw, info = self.export(data, dpi=9)
        self.assertEqual(info["Page"]["UserUnit"], 2)
        _, _, _, top = info["Page"]["MediaBox"]
        target = info["PageActions"][0]["Destination"]
        self.assertEqual(target["Left"], 7975)
        self.assertAlmostEqual(target["Top"], top - (91.25 - 65) / 2)
        values = [float(x) for x in re.search(rb"/Rect \[([^\]]+)\]", raw)[1].split()]
        self.assertEqual((values[0], values[2]), (7900, 7975))
        self.assertAlmostEqual(values[1], top - (91.25 - 20) / 2)
        self.assertAlmostEqual(values[3], top - (91.25 - 65) / 2)
