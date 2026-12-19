"""Compare FreeSlate's unhinted paths and metrics to independently drawn FontTools programs.

Pass individual .ttf / .otf files. No system font installation or font data
in the result. For CFF1 also compare the raw stream in its PDF wrapper.
"""
from collections import Counter
import hashlib
import json
from pathlib import Path
import subprocess
import sys
import tempfile

import fontTools
from fontTools.pens.basePen import BasePen
from fontTools.pens.transformPen import TransformPen
from fontTools.svgLib.path import parse_path
from fontTools.ttLib import TTFont

from test_pdf import CHECK


class Contours(BasePen):
    """Expand implicit on-curve points and record directed Bézier segments."""
    def __init__(self, glyphs=None, y=1):
        super().__init__(glyphs)
        self.y = y
        self.contours = []
        self.edges = []

    def point(self, xy):
        return xy[0], xy[1]*self.y

    def _moveTo(self, p):
        self.start = self.last = self.point(p)

    def edge(self, *points):
        if len(points)>1 or self.last != points[0]:
            self.edges.append((self.last,*points))
        self.last = points[-1]

    def _lineTo(self, p):
        self.edge(self.point(p))

    def _qCurveToOne(self, p1, p2):
        self.edge(self.point(p1), self.point(p2))

    def _curveToOne(self, p1, p2, p3):
        self.edge(self.point(p1), self.point(p2), self.point(p3))

    def _closePath(self):
        self.edge(self.start)
        if self.edges:
            self.contours.append(self.edges)
            self.edges = []

    def _endPath(self):
        self._closePath()


def distance(a,b):
    if len(a)!=len(b):
        return float("inf")
    return max(abs(u-v) for p,q in zip(a,b) for u,v in zip(p,q))


def delta(a,b):
    """Equivalent starting points are allowed on a closed contour."""
    if len(a)!=len(b):
        return float("inf")
    error = 0
    for ring,other in zip(a,b):
        if len(ring)!=len(other):
            return float("inf")
        offsets = [i for i,e in enumerate(other) if distance(e,ring[0])<2]
        best = min((max(distance(u,v) for u,v in zip(ring,other[i:]+other[:i]))
                    for i in offsets),default=float("inf"))
        error = max(error,best)
    return error


def records(path,mode):
    result = subprocess.run([*CHECK,"font-outlines",path,mode],capture_output=True,check=True,timeout=180)
    return map(json.loads,result.stdout.splitlines())


def composite_origin(tt,name):
    """Use the component's phantom origin for USE_MY_METRICS, recursively.

    FontTools' default pen ignores the top-level x offset on components.
    This comparison uses static glyf tables, without variations or hinting.
    """
    if "glyf" not in tt or not tt["glyf"][name].isComposite():
        return 0
    visited = set()
    while name not in visited:
        visited.add(name)
        g = tt["glyf"][name]
        parent = next((c.glyphName for c in getattr(g,"components",[]) if c.flags & 0x200),None)
        if parent is None:
            return tt["hmtx"][name][1]-getattr(g,"xMin",0)
        name = parent
    raise ValueError("Cycle in reference glyph data")


def compare(font,work):
    data = font.read_bytes()
    with TTFont(font) as tt:
        glyphs = tt.getGlyphSet()
        names = tt.getGlyphOrder()
        sources = {"sfnt": records(font,"sfnt")}
        if "CFF " in tt:
            cff = work/"font.cff"
            cff.write_bytes(tt.getTableData("CFF "))
            sources["raw"] = records(cff,"raw")
        units = tt["head"].unitsPerEm
        counts = Counter()
        issues = []
        for source,rows in sources.items():
            meta = next(rows)
            assert meta["count"]==len(names) and meta["UnitsPerEm"]==units, meta
            if meta["badGlyph"] not in (None,-1):
                issues.append((source,meta["badGlyph"],"invalid charstring"))
        maximum = 0
        for index,name in enumerate(names):
            pen = Contours(glyphs)
            offset = composite_origin(tt,name)
            if offset:
                counts["componentOrigins"] += 1
            glyphs[name].draw(TransformPen(pen,(1,0,0,1,offset,0)) if offset else pen)
            reference = pen.contours
            advance = tt["hmtx"][name][0]
            for source,rows in sources.items():
                actual = next(rows)
                assert actual["gid"] == index
                counts["glyphs"] += 1
                counts["points"] += sum(len(edge)-1 for ring in reference for edge in ring)
                if actual["advance"]!=advance or "CFF " in tt and actual["width"]!=advance:
                    issues.append((source,index,"advance",actual["advance"],actual["width"],advance))
                drawing = Contours(y=-1)
                parse_path(actual["path"],drawing)
                error = delta(reference,drawing.contours)
                if error > 0.051:
                    issues.append((source,index,"geometry",str(error)))
                else:
                    maximum = max(maximum,error)
        for rows in sources.values():
            assert next(rows,None) is None
        return dict(filename=font.name,hash=hashlib.sha256(data).hexdigest(),
                    version=tt["name"].getDebugName(5),sources=list(sources),units=units,**counts,
                    maxMatchedError=round(maximum,5),differences=len(issues),examples=issues[:10])


if __name__=="__main__":
    report = dict(fontTools=fontTools.__version__,results=[])
    target = Path(sys.argv[1])
    with tempfile.TemporaryDirectory() as work:
        for name in sys.argv[2:]:
            path = Path(name)
            row = compare(path,Path(work))
            print(row["filename"],row["glyphs"],row["points"],row["differences"],row["examples"][:1],flush=True)
            report["results"].append(row)
            target.write_text(json.dumps(report,indent=2)+"\n",encoding="utf-8")
    sys.exit(any(r["differences"] for r in report["results"]))
