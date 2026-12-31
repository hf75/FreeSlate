"""Circles: ways that end where they began, and points round a middle."""
from math import cos, pi, sin, tan

from registry import recipe
from flows import *


@recipe("cycle1")
def texts(s):
    begin(s)
    flow = ring(s, space=.1, reach=.3, spacer=.3, link=arc("node1", pad=.04, thick=.6))
    flow.words("revTx", "all", margin=.1, kids="ctr")
    flow.close()


@recipe("cycle2")
def stations(s):
    begin(s)
    flow = ring(s, space=.36, reach=.3, pair_space=.5, link=arrow(thick=1.2, pad=.12, pace="radial"))
    flow.words("node1", "all", "ellipse", margin=.05)
    flow.close()


@recipe("cycle3")
def one_ring(s):
    """A single arrow runs from the first card once round to it again."""
    begin(s); towards(s, "cycle", {"stAng": 0, "spanAng": 360}, {"stAng": 0, "spanAng": -360})
    two, many = s.when("cnt", "equ", 2, axis="ch", ptType="node")
    for side, space in ((two, .7), (many, .2)):
        side.let("*@node.font == 65", "first.w = w", "card.w = first.w", f"sibSp = {space} first.w", "way.userA == diam", "way.stemThick == .05 diam", "way.wArH == .05 diam", "way.hArH == .1 diam")
    start = s.each(cnt=1)
    start.words("first", "node1", None, "all", *LEAF).let("h = .56 w")
    behind = start.each("followSib", "sibTrans", cnt=1).node("way", "bgShp")
    for branch, a, b in zip(behind.when("var", "equ", "norm", arg="dir"), ("midR", "midL"), ("midL", "midR")):
        branch.alg("conn", connRout="longCurve", begPts=a, endPts=b, dstNode="first")
        branch.let("userA", "diam = -1 userA" if a == "midR" else "diam = userA", "connDist", "begPad", "endPad")
    behind.shape("conn", zOrderOff=-2).shows("self")
    s.each(st=2).words("card", "node1", None, "all", *LEAF).let("h = .56 w")


@recipe("cycle5", "cycle6")
def thin_arcs(s, key):
    begin(s)
    pointed = key == "cycle5"
    flow = ring(s, ratio=.6, space=.2, spacer=.2, link=arc("sibTrans1D1", thin=True, end="arr" if pointed else "noArr", pad=.14 if pointed else .01))
    flow.words("node1", "all", *LEAF)
    flow.close()


@recipe("cycle7")
def both_ways(s):
    begin(s)

    def link(behind):
        node = behind.node("link", "sibTrans2D1").alg("conn", begPts="auto", endPts="auto", begSty="arr", endSty="arr").shape("conn").shows("self")
        node.let("userA", "h = .55 w", "connDist", "begPad = .06 connDist", "endPad = .06 connDist")
    flow = ring(s, ratio=.56, space=.46, pair="below", link=link)
    flow.words("node1", "all", *LEAF)
    flow.close()


def slice_angles(n, i):
    return (270 + 360 * i / n) % 360, (270 + 360 * (i + 1) / n) % 360, 270 + 360 * (i + .5) / n


def slices(s, *, size, first=0, arrows=False):
    """Slices of a round whole, up to seven. first: how far the first one is pulled out."""
    begin(s)

    def spot(n, i, r):
        a = slice_angles(n, i)[2] * pi / 180
        return .5 + r * cos(a), .5 + r * sin(a)

    def place(n):
        out = ["*@node.font == 65"]
        for i in range(n):
            pull = first if i == 0 and n > 1 else 0
            x, y = spot(n, i, pull)
            out += centered(f"slice{n}{i+1}", x, y, size, size)
            r = 0 if n == 1 else size * (.26 if n == 2 else .3 if n < 5 else .33)
            x, y = spot(n, i, r + pull)
            w = size * (.62 if n == 1 else .5 if n == 2 else {3: .4, 4: .35, 5: .28, 6: .25, 7: .22}[n])
            out += centered(f"text{i+1}", x, y, w, w * (.5 if n < 3 else .7))
            if arrows:
                out += centered(f"turn{n}{i+1}", .5, .5, 1, 1)
        return out
    stage(s, 7, place, ar=1)
    for i, point in points(s, 7):
        pick = point.choose()
        for n in range(i, 8):
            branch = pick.when("cnt", "equ" if n < 7 else "gte", n, axis="par ch", ptType="all node")
            a, b, _ = slice_angles(n, i - 1)
            node = branch.node(f"slice{n}{i}", "node1").alg("sp")
            node.shape(*(("ellipse",) if n == 1 else ("pie", a, b))).shows("desOrSelf", "node")
            if arrows and n > 1:
                branch.mark(f"turn{n}{i}", "fgSibTrans2D1", None, "circularArrow", .045, 7, (b - 11) % 360, (a + 4) % 360, .055)
            elif arrows:
                branch.mark(f"turn{n}{i}", "fgSibTrans2D1", None, "circularArrow", .045, 7, 250, 278, .055)
        point.words(f"text{i}", "node1", None, "all", hidden=True, margin=.02, kids="ctr")


@recipe("cycle8")
def turning_slices(s):
    slices(s, size=.8, arrows=True)


@recipe("chart3")
def pulled_slice(s):
    slices(s, size=.9, first=.05)


def hub(s, *, middle, moon, ray=None, moons=1, apart=.35, near=.22, ratio=1, middle_ratio=None, label="node0", moon_label="node1", behind=None):
    """The first point in the middle, its subpoints round it. ray: what leads from one to the other."""
    begin(s); s.let("hub.font == 65", "moon.font == 65", "moon.font <= hub.font")
    towards(s, "cycle", {"stAng": 0, "spanAng": 360}, {"stAng": 0, "spanAng": -360}, ctrShpMap="fNode")
    s.let("hub.w = w", f"moon.w = {moons} hub.w", f"sp = {apart} moon.w", f"sibSp = {near} moon.w")
    first = s.each(cnt=1)
    first.words("hub", label, None, "self", *middle, margin=.1).let(f"h = {middle_ratio or ratio} w")
    each = first.each()
    if ray:
        ray(each.each("precedSib", "parTrans", st=-1, cnt=1))
    each.words("moon", moon_label, None, "all", *moon, margin=.1).let(f"h = {ratio} w")
    if behind:
        behind(each.each("followSib", "sibTrans", cnt=1, hideLastTrans=0))


def line_out(place):
    line = place.node("ray", "parChTrans1D1").alg("conn", dim="1D", begPts="auto", endPts="auto", begSty="noArr", endSty="noArr").shape("conn").shows("self")
    line.let("connDist", "begPad", "endPad")


def arrow_between(inward):
    def make(place):
        ray = place.node("ray", "parChTrans2D1").alg("conn", begPts="auto", endPts="auto", begSty="arr" if inward else "noArr", endSty="noArr" if inward else "arr").shape("conn").shows("self")
        ray.let("h = 1.1 w", "connDist", "begPad = .1 connDist", "endPad = .1 connDist")
    return make


@recipe("radial1")
def spokes(s):
    hub(s, middle=("ellipse",), moon=("ellipse",), moons=.8, ray=line_out)


@recipe("radial3")
def overlapping(s):
    hub(s, middle=("ellipse",), moon=("ellipse",), moons=.52, apart=-.34, near=.1, label="vennNode1", moon_label="vennNode1")


@recipe("radial4", "radial5")
def pulls(s, key):
    s.let(f"ray.w = .3 hub.w")
    hub(s, middle=("ellipse",), moon=LEAF if key == "radial4" else ("ellipse",), moons=.8, apart=.5, ratio=.8 if key == "radial4" else 1, middle_ratio=1, ray=arrow_between(key == "radial4"))


@recipe("radial6")
def orbit(s):
    """The ring that joins the subpoints is one closed line behind them."""
    def closed(place):
        link = place.node("way", "sibTrans2D1").alg("conn", connRout="curve", begPts="ctr", endPts="ctr", begSty="noArr", endSty="noArr", dstNode="moon").shape("conn", zOrderOff=-999).shows("self")
        link.let("connDist", "begPad", "endPad")
    s.let("way.w = .25 hub.w", "way.h = .16 hub.w", "way.diam == diam")
    hub(s, middle=("ellipse",), moon=("ellipse",), moons=.7, apart=.28, near=.3, behind=closed)


@recipe("RadialCluster")
def cluster(s):
    hub(s, middle=LEAF, moon=LEAF, moons=.67, apart=.5, near=.25, label="node1", moon_label="alignNode1", ray=line_out)


@recipe("CircleRelationship")
def edge(s):
    """The large circle and its subpoints on its edge."""
    begin(s); s.alg("composite"); s.let("world.w = w", "world.h = h")
    first = s.each(cnt=1)
    world = first.node("world"); world.shape().shows()

    def place(n):
        out = centered("globe", .5, .5, .72, .72) + centered("middle", .5, .5, .4, .26) + ["middle.font == 65", *(f"moon{i}.font == 65" if i == 1 else f"moon{i}.font == moon1.font" for i in range(1, n + 1))]
        d = min(.3, .72 * sin(pi / max(n, 3)) * .94) if n else 0
        for i in range(n):
            a = (-90 + 360 * i / n + (45 if n in (2, 4) else 0)) * pi / 180
            out += centered(f"moon{i+1}", .5 + .35 * cos(a), .5 + .35 * sin(a), d, d)
        return out
    stage(world, 9, place, ar=1, least=0)
    world.node("globe", "node0").alg("sp").shape("ellipse").shows("self", "node")
    world.words("middle", "node0", None, "self", hidden=True, margin=.05)
    for i, point in points(world, 9):
        point.words(f"moon{i}", "node1", None, "all", "ellipse", margin=.05)


@recipe("radial2")
def picture_arc(s):
    """A large picture, the points on an arc round it, their subpoints beside them."""
    begin(s)

    def place(n):
        d = min(.3, .998 / (n + .12 * (n - 1))); r = max(.5, .39 + d / 2); step = 1.12 * d
        out = ["*disc1.font == 65", "*text1.font == 40", *(f"*{name}{i}.font == *{name}1.font" for name in ("disc", "text") for i in range(2, n + 1)),
               "globe.l = 0", "globe.dl = .02 h", "globe.cy = .5 h", "globe.w = .66 h", "globe.h = .66 h"]
        for i in range(n):
            y = (i - (n - 1) / 2) * step; x = .35 + (r * r - y * y) ** .5
            out += [f"disc{i+1}.l = 0", f"disc{i+1}.dl = {x - d / 2:.4f} h", f"disc{i+1}.cy = {y + .5:.4f} h", f"disc{i+1}.w = {d:.4f} h", f"disc{i+1}.h = {d:.4f} h"]
            out += [f"text{i+1}.l = 0", f"text{i+1}.dl = {x + d / 2 + .03:.4f} h", f"text{i+1}.r = w", f"text{i+1}.cy = {y + .5:.4f} h", f"text{i+1}.h = {min(step, 1 - 2 * abs(y)) - .0002:.4f} h"]
        return out
    stage(s, 10, place, ar=WIDE)
    s.photo("globe", None, "ellipse", label="alignImgPlace1")
    for i, point in points(s, 10):
        point.words(f"disc{i}", "node1", None, "self", "ellipse", margin=.05)
        some, _ = point.when("cnt", "gte", 1, axis="ch", ptType="node")
        some.words(f"text{i}", "revTx", None, "kids", align="l", margin=.05)


@recipe("arrow1", "arrow5")
def star_of_arrows(s, key):
    """Arrows round a middle, turned with the circle; two of them lie side by side. How far they reach into one
    another's frames depends on their number: outward their shafts meet in the middle, inward their heads."""
    out = key == "arrow1"
    begin(s)
    count = s.choose()
    for n, space in ((1, 0), (2, .06), (3, .03 if out else -.1), (4, -.25 if out else -.4), (5, -.14 if out else -.2), (6, -.11 if out else -.08), (None, -.12 if out else .02)):
        branch = count.when("cnt", "equ", n, axis="ch", ptType="node") if n else count.other()
        start = 270 if n == 2 else 0
        towards(branch, "cycle", {"stAng": start, "spanAng": 360}, {"stAng": (360 - start) % 360, "spanAng": -360}, rotPath="alongPath")
        branch.let("*card.font == 65", "card.w = w", "card.h = card.w", f"sibSp = {space} card.w")
    s.each().words("card", "node1", None, "all", "upArrow" if out else "downArrow", .56, .36, margin=.1, kids="ctr")
