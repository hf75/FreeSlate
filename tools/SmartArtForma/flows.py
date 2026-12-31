"""How the units of a layout follow one another: lines, grids and rings. Each function sizes the frame's parts and returns
a Flow, whose card or words make the unit and whose close makes the space or the arrow behind it."""

LEAF = ("round2DiagRect", .2, 0)      # the card of the set: two of its corners are round
SOFT = ("roundRect", .1)
PILL = ("roundRect", .5)
WIDE = 1.83                           # the proportions of a stage that keeps them in every frame
TIGHT = ["lMarg = .1 font", "rMarg = .1 font", "tMarg = .1 font", "bMarg = .1 font"]


def begin(s, shape=True, **more):
    s.vars(dir=None, **more, resizeHandles="exact")
    if shape:
        s.shape().shows()
    return s


def sizes(s, *fonts, most=65):
    """The texts of these nodes all in one size, as large as fits; "body<title*.8" keeps one within another's (and starts it
    there: Office would rather raise a title than lower a body to its bound)."""
    start = {}
    for font in fonts:
        name, _, limit = font.partition("<")
        limit, _, factor = limit.partition("*")
        start[name] = int(start.get(limit, most) * float(factor or 1) + .5)
        s.let(f"*{name}.font == {start[name]}")
        if limit:
            s.let(f"*{name}.font <= {factor or 1} *{limit}.font")


def towards(s, kind, normal, reverse, **params):
    """An algorithm with one parameter that the button "right to left" turns round."""
    straight, turned = s.when("var", "equ", "norm", arg="dir")
    straight.alg(kind, **normal, **params)
    turned.alg(kind, **reverse, **params)


def across(s, **params):
    """Side by side, in the direction of the diagram."""
    towards(s, "lin", {"linDir": "fromL"}, {"linDir": "fromR"}, **params)


class Flow:
    def __init__(self, scope, unit, ratio=None, gap=0, link=None, tall=None, closed=False, **points):
        self.closed, self.spacer = closed, None
        self.scope, self.unit, self.ratio, self.gap, self.link, self.tall = scope, unit, ratio, gap, link, tall
        self.loop = scope.each(**points)

    def card(self, label=None, *, canvas=False, **params):
        """The unit as a frame for several shapes. Its proportions are the algorithm's ("ar"): a frame that gave itself a
        height would be stretched to the diagram's. canvas: the frame counts as full, however little its shapes fill."""
        if self.tall:
            self.scope.let(f"{self.unit}.h = {self.tall} h")
        if self.ratio:
            params["ar"] = round(1 / self.ratio, 4)
        card = self.loop.node(self.unit, label).alg("composite", **params).shape().shows()
        if canvas:
            card.place("canvas", FULL)
            card.node("canvas").alg("sp").shape().shows()
        return card

    def words(self, label, *arguments, **options):
        """The unit as one shape with text. It gives itself its height: set by the parent it would hold for the first only."""
        if self.tall and not self.ratio:
            self.scope.let(f"{self.unit}.h = {self.tall} h")
        node = self.loop.words(self.unit, label, None, *arguments, **options)
        if self.ratio:
            node.let(f"h = {self.ratio} w")
        return node

    def close(self):
        if self.link or self.gap:
            behind = self.loop
            if self.closed:     # the last point of a ring is followed by the first one, but not by itself
                behind, _ = behind.when("cnt", "gte", 2, axis="par ch", ptType="all node")
            if self.spacer:
                behind.node("gap").alg("sp").shape().shows().let("h = w")
            behind = behind.each("followSib", "sibTrans", cnt=1, hideLastTrans=0 if self.closed else None)
            if self.link:
                self.link(behind)
            else:
                behind.node("gap").alg("sp").shape().shows()


def between(s, gap, link, unit):
    if gap:
        s.let(f"{'link' if link else 'gap'}.w = {gap} {unit}.w")


def row(s, unit="card", *, ratio=None, gap=.1, height=None, link=None, across=None, inner=None):
    """Units from left to right. ratio: height of a unit by its width; height: by the height of the frame."""
    scaled = ratio and not height
    towards(s, "lin", {"linDir": "fromL"}, {"linDir": "fromR"}, vertAlign=across, nodeVertAlign=inner, fallback="2D" if scaled else None)
    s.let(f"{unit}.w = w")
    if scaled:
        s.let(f"{unit}.h = {ratio} {unit}.w")
        return Flow(s, unit, None, gap, link, between(s, gap, link, unit))
    between(s, gap, link, unit)
    return Flow(s, unit, None, gap, link, height or 1)


def column(s, unit="card", *, gap=.1, width=1, height=None, link=None, across=None, along=None):
    """Units from top to bottom. width, height: of a unit by the width of the frame; without a height they fill it."""
    s.alg("lin", linDir="fromT", horzAlign=across, vertAlign=along)
    s.let(f"{unit}.h = {height} w" if height else f"{unit}.h = h")
    if width:
        s.let(f"{unit}.w = {width} w")
    between = "link" if link else "gap"
    if gap:
        s.let(f"{between}.h = {gap} {unit}.h")
    return Flow(s, unit, None, gap, link)


def grid(s, unit="card", *, ratio, gap=.1, rowgap=None, turning=False, down=False, most=None, link=None):
    """Units in rows that break where the diagram gets largest."""
    towards(s, "snake", {"grDir": "tL"}, {"grDir": "tR"}, flowDir="col" if down else "row", contDir="revDir" if turning else "sameDir",
            off="ctr" if not turning else None, bkpt="fixed" if most else None, bkPtFixedVal=most)
    between = "link" if link else "gap"
    s.let(f"{unit}.w = w", f"{unit}.h = {ratio} {unit}.w", f"{between}.w = {gap} {unit}.w", f"sp = {rowgap or gap} {unit}.w")
    return Flow(s, unit, None, gap, link)


def ring(s, unit="card", *, ratio=1, space=.5, reach=None, link=None, spacer=None, pair="beside", pair_space=None, fonts=()):
    """Units round a circle, clockwise from the top; two lie beside or below one another.
    reach: width of a link; spacer: an unseen square in the middle between two units, which keeps room for the arcs."""
    for branch, start in zip(s.when("cnt", "equ", 2, axis="ch", ptType="node"), (270 if pair == "beside" else 0, 0)):
        towards(branch, "cycle", {"stAng": start, "spanAng": 360}, {"stAng": (360 - start) % 360, "spanAng": -360})
        branch.let(f"{unit}.w = w", f"sibSp = {pair_space if start and pair_space is not None else space} {unit}.w")
        sizes(branch, *(fonts or (unit,)))
        if link:
            branch.let(f"link.w = {reach or space} {unit}.w", "link.userA == diam")
        if spacer:
            branch.let(f"gap.w = {spacer} {unit}.w")
    flow = Flow(s, unit, ratio, 0, link, closed=True)
    flow.spacer = spacer
    return flow


def arrow(label="sibTrans2D1", *, thick=1.15, pad=.2, pace="auto", down=False, part=None):
    """A block arrow from one unit to the next. part: the shape of a unit of several that it touches."""
    def make(s):
        link = s.node("link", label).alg("conn", begPts=pace, endPts=pace, srcNode=part, dstNode=part).shape("conn").shows("self")
        link.let(f"w = {thick} h" if down else f"h = {thick} w", "connDist", f"begPad = {pad} connDist", f"endPad = {pad} connDist")
        return link
    return make


def wire(label="sibTrans1D1", *, route="stra", begin="noArr", end="arr", pad=0, start="auto", stop="auto", part=None):
    """A line from one unit to the next."""
    def make(s):
        link = s.node("link", label).alg("conn", dim="1D", connRout=route, begSty=begin, endSty=end, begPts=start, endPts=stop, srcNode=part, dstNode=part).shape("conn").shows("self")
        link.let("connDist", f"begPad = {pad} connDist", f"endPad = {pad} connDist")
        return link
    return make


def arc(label="sibTrans2D1", *, thin=False, begin="noArr", end="arr", pad=.1, thick=.65):
    """An arrow along the circle from one unit of a ring to the next."""
    def make(s):
        link = s.node("link", label).alg("conn", dim="1D" if thin else None, connRout="curve", begSty=begin, endSty=end, begPts="radial", endPts="radial").shape("conn").shows("self")
        for way, side in zip(("userA", "-1 userA"), link.when("var", "equ", "norm", arg="dir")):    # the ring's own circle, turned with it
            side.let("userA", f"diam = {way}", f"h = {thick} w", "connDist", f"begPad = {pad} connDist", f"endPad = {pad} connDist")
        return link
    return make


FULL = (0, 0, 1, 1)


def stage(s, most, place, ar=None, least=1):
    """An arrangement of its own for every number of points up to the most it takes. place gives the sizes for a number."""
    pick = s.choose()
    for n in range(least, most + 1):
        branch = pick.count(n) if n < most else pick.other()
        branch.alg("composite", ar=ar(n) if callable(ar) else ar)
        branch.let(*place(n))


def box(name, x, y, w, h):
    """The sizes of a named child in fractions of the frame."""
    return [f"{name}.l = {x:.4f} w", f"{name}.t = {y:.4f} h", f"{name}.w = {w:.4f} w", f"{name}.h = {h:.4f} h"]


def centered(name, x, y, w, h, square=False):
    return [f"{name}.cx = {x:.4f} w", f"{name}.cy = {y:.4f} h", f"{name}.w = {w:.4f} w", f"{name}.h = {h:.4f} {'w' if square else 'h'}"]


def points(s, most):
    """One loop for each of the first points."""
    for i in range(1, most + 1):
        yield i, s.each(st=i, cnt=1, name="point")


def lacking(s, n, **where):
    """The branch for diagrams with fewer than n points here."""
    return s.when("cnt", "lt", n, **(where or dict(axis="ch", ptType="node")))[0]


def upright(s, name, label, box, shows, preset="rect", *adjust, **options):
    """A narrow shape whose text runs upward: a shape turned by a quarter. Its box is the one that is seen."""
    return s.words(name, label, box, shows, preset, *adjust, rot=270, upright="none", **options)


def plate(s, name, label, box, room, shows, preset="rect", *adjust, frame=None, **options):
    """A shape whose text keeps to a part of it: Office joins a hidden shape with the same text to the one that is seen.
    frame: the node that holds the sizes, where s is a branch of it."""
    axis = {"self": "self", "kids": "des", "all": "desOrSelf"}[shows]
    if box is not None:
        (frame or s).place(name + "Plate", box); (frame or s).place(name, room)
    s.node(name + "Plate", label).alg("sp").shape(preset, *adjust).shows(axis, "node")
    return s.words(name, label, None, shows, "rect", hidden=True, **options)


def medallion(s, name, box, preset="ellipse", *adjust, frame=None, **options):
    """A place for a picture as wide as high, as large as its box allows."""
    (frame or s).place(name + "Box", box)
    square = s.node(name + "Box").alg("composite", ar=1).shape().shows()
    return square.photo(name, FULL, preset, *adjust, **options)
