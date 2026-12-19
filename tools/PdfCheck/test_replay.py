"""Exercise retained PDF scene validation without drawing oversized scenes."""
import json
import subprocess
import unittest

import test_pdf as fixture


def masked(levels, repeats, tiled=False, clips=0, leaf=b"0 0 120 90 re f"):
    """Each form installs one mask shared by its subsequent paint operations."""
    objects = {}
    first = 6 if tiled else 5

    def resources(target):
        return (b"/Resources << /ExtGState << /M << /SMask << /S /Alpha /G %d 0 R >> >> >> >>"
                % target)

    def paint():
        return b"/M gs 1 0 0 rg " + b"0 0 120 90 re f " * repeats

    for level in range(levels):
        n = first + level
        entries = (b"/Type /XObject /Subtype /Form /BBox [0 0 120 90] "
                   b"/Group << /S /Transparency /CS /DeviceRGB >> ")
        content = b"0 0 120 90 re W n " * clips
        if level + 1 == levels:
            content += b"1 g " + leaf
        else:
            entries += resources(n + 1)
            content += paint()
        objects[n] = fixture.stream(content, entries)
    if tiled:
        objects[5] = fixture.stream(paint(), b"/PatternType 1 /PaintType 1 /TilingType 1 "
                                   b"/BBox [0 0 10 10] /XStep 10 /YStep 10 " + resources(first))
        objects[3] = fixture.PAGE[:-2] + b"/Resources << /Pattern << /P 5 0 R >> >> >>"
        return fixture.pdf(b"/Pattern cs /P scn 0 0 120 90 re f", objects)
    objects[3] = fixture.PAGE[:-2] + resources(first) + b" >>"
    return fixture.pdf(paint(), objects)


class TestReplay(unittest.TestCase):
    setUp = fixture.TestImport.setUp
    render = fixture.TestImport.render

    def scan(self, data, error=None):
        self.source.write_bytes(data)
        proc = subprocess.run([*fixture.CHECK, "scan", self.out], capture_output=True, timeout=15)
        result = json.loads(proc.stdout)
        if error:
            self.assertEqual(proc.returncode, 1, result)
            self.assertIn(error, result["error"])
        else:
            self.assertEqual(proc.returncode, 0, result)
            self.assertEqual(result["pages"], 1)

    def test_ordinary_mask_reuse(self):
        for tiled in (False, True):
            with self.subTest(tiled=tiled):
                self.assertEqual(self.render(masked(2, 2, tiled)), (255, 0, 0))

    def test_replay_cost_counts_reused_masks(self):
        for tiled in (False, True):
            with self.subTest(tiled=tiled):
                self.scan(masked(6, 16, tiled), "PDF scene replay limit")

    def test_replayed_path_volume(self):
        self.scan(masked(4, 10, leaf=b"0 0 m 1 0 l " * 9000 + b"S"), "PDF scene replay limit")

    def test_replayed_point_volume(self):
        points = b"0 0 m 0 0 l " * 9000
        # Butt caps discard zero-length strokes. Round caps and the pixel
        # footprints of fills and clips still have to be charged on every use.
        self.scan(masked(4, 10, leaf=points + b"S"))
        for path in (b"1 J " + points + b"S", points + b"f", points + b"W n 0 0 20 20 re f"):
            self.scan(masked(4, 10, leaf=path), "PDF scene replay limit")

    def test_combined_depth_including_mask_clips(self):
        self.scan(masked(3, 1, clips=95), "PDF scene nesting limit")
        self.scan(masked(1, 1, clips=120))

    def test_many_tile_repetitions_record_only_one_cell(self):
        cell = fixture.stream(b"0 0 .01 .01 re f", b"/PatternType 1 /PaintType 1 /TilingType 1 "
                              b"/BBox [0 0 .01 .01] /XStep .01 /YStep .01")
        page = fixture.PAGE[:-2] + b"/Resources << /Pattern << /P 5 0 R >> >> >>"
        self.scan(fixture.pdf(b"/Pattern cs /P scn 0 0 120 90 re f", {3: page, 5: cell}))

    def test_nested_overlaps_charge_each_placement(self):
        # Even with one shared cell per pattern the multipliers compose.
        paint = b"/Pattern cs /P scn 0 0 64 64 re f"
        def resources(n):
            return b"/Resources << /Pattern << /P %d 0 R >> >> " % n
        info = b"/PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 64 64] /XStep 1 /YStep 1 "
        self.scan(fixture.pdf(paint, {
            3: fixture.PAGE[:-2] + resources(5) + b">>",
            5: fixture.stream(paint,info+resources(6)),
            6: fixture.stream(fixture.RED,info+b"/Resources << >>")
        }), "PDF scene replay limit")

    def test_composed_matrix_overflow(self):
        scale = b"1" + b"0" * 200 + b" 0 0 1 0 0 cm "
        for command in [fixture.RED, b"0 0 1 1 re W n"]:
            with self.subTest(command=command):
                self.scan(fixture.pdf(scale * 2 + command), "Non-finite PDF drawing value")
        self.scan(fixture.pdf(b"q " + scale * 2 + b"Q " + fixture.RED))

    def test_float_range_in_tile_cell(self):
        scale = b"1" + b"0" * 40 + b" 0 0 1 0 0 cm "
        self.scan(masked(1, 1, tiled=True, leaf=scale + fixture.RED), "Non-finite PDF drawing value")


if __name__ == "__main__":
    unittest.main()
