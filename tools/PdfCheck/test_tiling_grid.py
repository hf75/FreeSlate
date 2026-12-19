"""ISO 32000, 8.7.3. Device-space tests for all three tiling modes."""
import math
import re
import unittest

import test_pdf as core
import test_more

ROTATED = (.8,.6,-.6,.8,4,3)
SKEWED = (1.01,.22,.37,1.08,-1.25,2.5)
MIRROR = (-.8,.6,.6,.8,-4,4)


def numbers(values):
    return " ".join(str(x) for x in values).encode()


def pattern(kind, matrix=ROTATED, box=(0,0,10,9), steps=(13,12),
            paint=b"1 0 0 rg 2 2 6 5 re f", modern=True):
    entries = (b"/Type /Pattern /PatternType 1 /PaintType 1 /Resources << >> "
               b"/TilingType %d /XStep %s /YStep %s " %
               (kind,numbers(steps[:1]),numbers(steps[1:])) +
               b"/BBox ["+numbers(box)+b"] /Matrix ["+numbers(matrix)+b"]")
    data = core.pdf(b"/Pattern cs /P scn 0 0 120 90 re f",{
        3: core.PAGE[:-2] + b"/Resources << /Pattern << /P 5 0 R >> >> >>",
        5: core.stream(paint, entries)})
    return data.replace(b"PDF-1.7",b"PDF-2.0",1) if modern else data


def matrix_after(html,key):
    return tuple(map(float,re.search(key+r'="matrix\(([^)]+)\)',html)[1].split()))


def vector(m,x,y):
    a,b,c,d,_,_ = m
    return (a*x+c*y,b*x+d*y)


class TestDeviceGrid(unittest.TestCase):
    setUp = core.TestImport.setUp
    render = core.TestImport.render
    custom = test_more.TestMore.custom

    def test_constant_spacing_oblique_integer_vectors(self):
        for matrix in (ROTATED,SKEWED,MIRROR):
            for dpi in (72,144,216):
                for kind in (1,3):
                    with self.subTest(dpi=dpi,kind=kind,matrix=matrix):
                        self.custom(pattern(kind,matrix,modern=dpi!=144), dpi=dpi)
                        pixels = self.rgb.getchannel("G")
                        width,height = pixels.size
                        self.assertEqual(pixels.getextrema(),(0,255))
                        for dx,dy in ((13,0),(0,12)):
                            u,v = vector(matrix,dx,dy)
                            # Look for the repeated pixel values directly on the raster.
                            # Only integer vectors within a device pixel are allowed.
                            deviations = []
                            for i in {math.floor(u*dpi/72),math.ceil(u*dpi/72)}:
                                for j in {math.floor(v*dpi/72),math.ceil(v*dpi/72)}:
                                    if math.hypot(u*dpi/72-i,v*dpi/72-j) > 1.00001:
                                        continue
                                    diffs = [abs(pixels.getpixel((x,y))-pixels.getpixel((x+i,y-j)))
                                             for y in range(max(j,0)+1,height+min(j,0)-1,3)
                                             for x in range(max(-i,0)+1,width-max(i,0)-1,3)]
                                    deviations.append(sum(diffs)/len(diffs))
                            self.assertLess(min(deviations),1.0, deviations)

    def test_undistorted_fractional_steps_keep_phase(self):
        # A long run exposes cumulative rounding even when one repeat looks right.
        for spacing in (8.25,9.375):
            for dpi in (72,144,216):
                self.custom(pattern(2,matrix=(1,0,0,1,1,0),steps=(spacing,8),box=(0,0,6,8),
                                    paint=b"0 g 1 0 3 8 re f"),dpi=dpi)
                row = [self.rgb.getpixel((x,5))[0] < 128 for x in range(self.rgb.width)]
                first = [x for x in range(1,len(row)) if row[x] and not row[x-1]]
                self.assertGreaterEqual(len(first),12)
                for n,pixel in enumerate(first):
                    self.assertLessEqual(abs(pixel - (2+n*spacing)*dpi/72),1)
                gaps = [b-a for a,b in zip(first,first[1:])]
                self.assertLessEqual(max(gaps)-min(gaps),1)

    def test_svg_period_and_bbox_distortion(self):
        for matrix in (ROTATED,SKEWED,MIRROR):
            for kind in (1,2,3):
                for width,height in ((10,9),(68,53)):
                    self.render(pattern(kind,matrix,box=(0,0,width,height)))
                    grid = matrix_after(self.html,"patternTransform")
                    self.assertFalse(self.info["Warnings"])
                    area = grid[0]*grid[3]-grid[1]*grid[2]
                    self.assertGreater(area*(matrix[0]*matrix[3]-matrix[1]*matrix[2]),0)
                    if kind==2:
                        for a,b in zip(matrix,grid):
                            self.assertAlmostEqual(a,b,places=6)
                    else:
                        for dx,dy in ((13,0),(0,12)):
                            for step in vector(grid,dx,dy):
                                self.assertAlmostEqual(step*96/72,round(step*96/72),places=5)
                    copy = matrix_after(self.html,r'<use [^>]+transform') if "cell\" transform=" in self.html else (1,0,0,1,0,0)
                    if kind==1:
                        for x,y in ((width,0),(0,height),(width,height)):
                            expected = vector(matrix,x,y)
                            actual = vector(grid,*vector(copy,x,y))
                            self.assertLessEqual(math.dist(expected,actual)*96/72,1.00001)

    def test_overlapping_cells_keep_offset_ink(self):
        for kind in (1,2,3):
            for sx,sy in ((12,12),(-12,12),(12,-12),(-12,-12)):
                data = pattern(kind,(1,0,0,1,0,0),(-3,-2,25,28),(sx,sy),
                               b"1 0 0 rg 22 23 3 5 re f 0 0 1 rg -1 5 4 2 re f")
                self.render(data)
                self.assertEqual(self.rgb.getpixel((23,89-25)), (255,0,0))
                self.assertEqual(self.rgb.getpixel((25,89-30)), (0,0,255))
                self.assertEqual(self.rgb.getpixel((29,89-29)), (255,255,255))
                self.assertEqual(self.html.count("<use "),9)

    def test_thin_pattern_clip_is_one_device_pixel(self):
        for dpi in (72,144,216):
            for width,height in ((12,0),(0,12),(0,0)):
                self.custom(pattern(1,(1,0,0,1,0,0),(0,0,width,height),(12,12),b"0 g -1 -1 15 15 re f"),dpi=dpi)
                edge = 12*dpi//72
                pixels = self.rgb.getchannel("R")
                sample = pixels.crop((0,pixels.height-edge,edge,pixels.height))
                count = sum(1 for c in sample.tobytes() if c<128)
                self.assertEqual(count,edge if width or height else 1,(dpi,width,height,count))

    def test_near_parallel_vectors_never_collapse_or_reflect(self):
        for kind in (1,3):
            for matrix in ((1.2,.3,1.19,.301,0,0),(1.2,.3,1.19,.291,0,0),(.01,0,0,.01,0,0)):
                self.render(pattern(kind,matrix))
                a,b,c,d,*_ = matrix_after(self.html,"patternTransform")
                self.assertGreater((a*d-b*c)*(matrix[0]*matrix[3]-matrix[1]*matrix[2]),0)


if __name__ == "__main__":
    import sys
    from pathlib import Path
    if len(sys.argv)==3 and sys.argv[1]=="--examples":
        target = Path(sys.argv[2])
        target.mkdir(parents=True,exist_ok=True)
        for k in (1,2,3):
            for name,m in [("rotation",ROTATED),("shear",SKEWED),("mirror",MIRROR)]:
                (target/f"{name}{k}.pdf").write_bytes(pattern(k,m))
            data = pattern(k,(1,0,0,1,0,0),(-3,-2,25,28),(12,12),
                           b"1 0 0 rg 22 23 3 5 re f 0 0 1 rg -1 5 4 2 re f")
            (target/f"origin{k}.pdf").write_bytes(data)
    else:
        unittest.main()
