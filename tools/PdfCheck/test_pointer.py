"""Hit geometry, focus traversal and actual input against transient page renderings."""
import json
import subprocess
import unittest

from PIL import Image
import test_pdf as core
from test_annotations import annotations
from test_appearance_iso import paint, RED, BLUE, GREEN, WHITE, modern
from test_rich_appearance import button, colorbox

RECT = b"/Rect [10 10 110 80] "
LINK = b"/Subtype /Link " + RECT
TX = b"/Subtype /Widget /FT /Tx /T (T) " + RECT
NORMAL = b"/AP << /N 6 0 R /R 7 0 R /D 8 0 R >> "
PAINT = {6: paint(b"1 0 0"), 7: paint(b"0 1 0"), 8: paint(b"0 0 1")}
LOCAL = b"<< /S /Named /N /FirstPage >>"
CLICK = [("Press", 0), ("Release", 0)]


class TestPointer(unittest.TestCase):
    setUp = core.TestImport.setUp

    def simulate(self, data, events=(), *options):
        self.source.write_bytes(data)
        command = [*core.CHECK, "render", self.source, self.out, "72", "1", "--areas", "1", *options]
        for kind, value in events:
            command.extend(("--input", kind, "1", str(value)))
        proc = subprocess.run(command, capture_output=True, timeout=30)
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertEqual(self.source.read_bytes(), data)
        report = json.loads(proc.stdout)
        self.events = report["Pointer"]
        self.areas = report["Areas"]
        self.page = json.loads((self.out / "page-1.json").read_bytes())
        with Image.open(self.out / "page-1.png") as im:
            self.rgb = im.convert("RGB")
        return self.rgb.getpixel((60, 45))

    def test_hover_press_and_release_appearance(self):
        for kind in (b"Link", b"Widget", b"Square"):
            data = annotations(b"/Subtype /" + kind + b" /H /P " + RECT + NORMAL, more=PAINT)
            self.assertEqual(self.simulate(data), RED)
            self.assertEqual(self.simulate(data, [("Move", "60,45")]), GREEN)
            self.assertEqual(self.simulate(data, [("Press", "60,45")]), BLUE)
            self.assertEqual(self.simulate(data, CLICK), GREEN)
            self.assertEqual(self.simulate(data, CLICK + [("Move", "-")]), RED)
            self.assertEqual(self.simulate(data, [("Press", 0), ("Cancel", "-")]), RED)

    def test_highlight_overrides_down_and_offset_fallback(self):
        for mode, center in [(b"P", BLUE), (b"T", BLUE), (b"I", (255, 0, 255)), (b"O", GREEN), (b"N", GREEN)]:
            data = annotations(TX + b"/H /" + mode + b" /BS << /W 4 >> " + NORMAL, more=PAINT)
            self.assertEqual(self.simulate(data, [("Press", 0)]), center, mode)
            if mode == b"O":
                self.assertEqual(self.rgb.getpixel((11, 45)), (255, 0, 255))
        data = annotations(TX + b"/H /P /AP << /N 6 0 R >>", more={6: PAINT[6]})
        self.assertEqual(self.simulate(data, [("Press", 0)]), RED)
        self.assertEqual(colorbox(self.rgb), (12, 12, 110, 80))
        self.assertEqual(self.simulate(button().replace(b"/T (button)", b"/H /P      "), [("Press", 0)]), GREEN)

    def test_release_must_match_press_and_activates_once(self):
        data = annotations(LINK + b"/A " + LOCAL, b"/Subtype /Link /Rect [1 1 8 8] /A " + LOCAL)
        for events in [[("Release", 0)], [("Press", 0), ("Release", 1)], [("Press", 0), ("Release", "-")],
                       [("Press", 0), ("Cancel", "-"), ("Release", 0)]]:
            self.simulate(data, events)
            self.assertIsNone(self.events[-1]["Activated"])
            self.assertIsNone(self.events[-1]["Destination"])
        self.simulate(data, [("Press", 0), ("Move", "-"), ("Move", 0), ("Release", 0), ("Release", 0)])
        self.assertEqual([x["Destination"] and x["Destination"]["Page"] for x in self.events], [None,None,None,1,None])

    def test_quad_hit_perimeter_z_order_rotation_and_outside_fallback(self):
        for points in [b"40 10 90 40 60 75 20 55", b"20 55 60 75 40 10 90 40"]:
            data = annotations(LINK + b"/QuadPoints [" + points + b"] /Dest [3 0 R /Fit]", page=b"/Rotate 90")
            self.simulate(data, [("Press", "15,13"), ("Release", "15,13"),
                                 ("Press", "45,50"), ("Release", "45,50")])
            self.assertIsNone(self.events[1]["Activated"])
            self.assertEqual(self.events[-1]["Destination"]["Mode"], "Fit")
            self.assertEqual(len(self.areas[0]["Quadrilaterals"]), 8)
        self.simulate(annotations(LINK + b"/QuadPoints [1 1 80 1 80 65 1 65] /A " + LOCAL),
                      [("Press", "30,30"), ("Release", "30,30")])
        self.assertEqual(self.areas[0]["Quadrilaterals"], [])
        self.assertEqual(self.events[-1]["Destination"]["Page"], 1)

    def test_read_only_hidden_and_overlapping_targets(self):
        for top, expected in [(LINK, 1), (LINK + b"/F 2", 0), (LINK + b"/F 64", 0),
                              (LINK + b"/F 32", 0), (LINK + b"/F 288", 1),
                              (TX + b"/F 64", 1), (TX + b"/Ff 1", 0)]:
            self.simulate(annotations(LINK, top), [("Press", "50,30"), ("Release", "50,30")])
            self.assertEqual(self.events[-1]["Activated"]["Index"], expected, top)
        data = annotations(LINK + b"/F 288 " + NORMAL, more=PAINT)
        self.assertEqual(self.simulate(data), WHITE)
        self.assertEqual(self.simulate(data, [("Move", "30,15")]), GREEN)
        self.assertEqual(self.simulate(data, [("Move", "30,15"), ("Move", "-")]), WHITE)

    def test_event_order_focus_and_primary_precedes_up(self):
        aa = b"/AA << " + b" ".join(b"/" + name + b" " + LOCAL for name in b"E D U X Fo Bl".split()) + b" >> "
        for primary, trigger in [(b"/A " + LOCAL, "A"), (b"", "U")]:
            self.simulate(annotations(TX + aa + primary), CLICK + [("Move","-"), ("Blur","-")])
            self.assertEqual([[i["Trigger"] for i in x["Events"]] for x in self.events],
                             [["E","Fo","D"], [trigger], ["X"], ["Bl"]])
        self.simulate(annotations(TX + aa), [("Focus",0), ("Activate","-"), ("Blur","-")])
        self.assertEqual([[i["Trigger"] for i in x["Events"]] for x in self.events], [["Fo"],["E","D","U","X"],["Bl"]])
        self.assertEqual(self.events[1]["Activated"]["Index"], 0)

    def test_hover_never_returns_external_request(self):
        url = b"<< /S /URI /URI (https://example.invalid/path) >>"
        self.simulate(annotations(LINK + b"/AA << /E " + url + b" >> /A " + url), CLICK)
        self.assertIsNone(self.events[0]["Uri"])
        self.assertEqual(self.events[0]["Events"][0]["Action"]["Blocked"], ["URI"])
        self.assertEqual(self.events[1]["Uri"], "https://example.invalid/path")
        self.simulate(annotations(LINK + b"/A << /S /JavaScript /JS (PRIVATE) >>"), CLICK)
        self.assertIsNone(self.events[-1]["Uri"])
        self.assertNotIn("PRIVATE", str(self.events))

    def test_zoom_invariant_hit_matches_painted_note(self):
        data = annotations(b"/Subtype /Text /Rect [10 10 50 50] /Contents (OK)")
        self.simulate(data, [("Press","40,60"), ("Release","40,60")], "--zoom", "2")
        self.assertIsNone(self.events[-1]["Activated"])
        self.simulate(data, [("Press","15,45"), ("Release","15,45")], "--zoom", "2")
        self.assertIn("OK", self.page["Text"])
        self.assertTrue(self.areas[0]["FixedSize"])
        self.simulate(data, CLICK + CLICK, "--zoom", "2")
        self.assertNotIn("OK", self.page["Text"])

    def test_tabs_rows_columns_widgets_and_annotation_array(self):
        a = [b"/Subtype /Link /Rect [80 10 100 25]", b"/Subtype /Widget /Rect [15 55 50 70]",
             b"/Subtype /Link /Rect [20 10 40 25]", b"/Subtype /Link /Rect [80 60 100 75]"]
        for mode, expected in [(b"R",[1,3,2,0]), (b"C",[1,2,3,0]), (b"W",[1,3,2,0]), (b"A",[0,1,2,3])]:
            self.simulate(modern(annotations(*a,page=b"/Tabs /" + mode)))
            self.assertEqual([x["Index"] for x in sorted(self.areas,key=lambda a:a["TabIndex"])], expected)
        for rotate, expected in [(0,[3,1,0,2]), (90,[1,2,3,0])]:
            self.simulate(annotations(*a,page=b"/Tabs /R /Rotate %d" % rotate,
                                      more={1:core.CATALOG[:-2]+b"/ViewerPreferences << /Direction /R2L >> >>"}))
            self.assertEqual([x["Index"] for x in sorted(self.areas,key=lambda a:a["TabIndex"])], expected)

    def test_structure_order_then_untagged_annotations(self):
        data = annotations(LINK, LINK, LINK, page=b"/Tabs /S", more={
            1: core.CATALOG[:-2]+b"/StructTreeRoot 8 0 R >>",
            8: b"<< /Type /StructTreeRoot /K [9 0 R 10 0 R] >>",
            9: b"<< /Type /StructElem /S /Link /P 8 0 R /Pg 3 0 R /K << /Type /OBJR /Obj 7 0 R >> >>",
            10: b"<< /Type /StructElem /S /Link /P 8 0 R /Pg 3 0 R /K << /Type /OBJR /Obj 5 0 R >> >>"})
        self.simulate(data)
        self.assertEqual([x["TabIndex"] for x in self.areas], [1,2,0])

    def test_drag_defers_enter_and_pairs_exit(self):
        actions = b"/AA << " + b" ".join(b"/" + name + b" " + LOCAL for name in b"E X U D".split()) + b" >> "
        data = annotations(LINK + actions, b"/Subtype /Link /Rect [1 1 9 9] " + actions)
        self.simulate(data, [("Press",0),("Move",1),("Move","-"),("Move",1),("Release",1),("Move","-")])
        self.assertEqual([[str(i["Target"]["Index"]) + i["Trigger"] for i in x["Events"]] for x in self.events],
                         [["0E","0D"], ["0X"], [], [], ["1E"], ["1X"]])
        self.assertIsNone(self.events[4]["Activated"])

    def test_uri_map_uses_displayed_coordinates_and_edition_encoding(self):
        address = b"/A << /S /URI /URI (../map) /IsMap true >>"
        base = {1:core.CATALOG[:-2] + b"/URI << /Base (https://example.invalid/a/b.pdf) >> >>"}
        for rotate, point in [(0,"25.75,22.125"),(90,"67.875,25.75"),(180,"94.25,67.875"),(270,"22.125,94.25")]:
            data = annotations(LINK + address, page=b"/Rotate %d" % rotate, more=base)
            self.simulate(data,[("Press",point),("Release",point)])
            self.assertEqual(self.events[-1]["Uri"], "https://example.invalid/map?16,12",rotate)
        self.simulate(data,[("Activate",0)])
        self.assertEqual(self.events[-1]["Uri"], "https://example.invalid/map")
        data = annotations(LINK + address.replace(b"../map",b"../caf\xc3\xa9"),more=base)
        self.simulate(data,CLICK)
        self.assertIsNone(self.events[-1]["Uri"])
        self.simulate(modern(data),CLICK)
        self.assertEqual(self.events[-1]["Uri"], "https://example.invalid/caf%C3%A9")
        self.simulate(modern(annotations(LINK + address.replace(b"../map",b"../caf\xff"),more=base)),CLICK)
        self.assertIsNone(self.events[-1]["Uri"])
