"""Lists: points of equal rank, with their subpoints."""
from registry import recipe
from flows import *


@recipe("default")
def tiles(s):
    begin(s); sizes(s, "card")
    flow = grid(s, ratio=.6, gap=.08)
    flow.words("node1", "all", *LEAF)
    flow.close()


@recipe("vList2")
def bars(s):
    """Bars and texts of the height their words need."""
    begin(s)
    s.alg("lin", linDir="fromT", vertAlign="mid")
    s.let("head.w = w", "head.font == 65", "head.h = .62 head.font", "head.h ==", "body.w = w", "body.font == .8 head.font", "body.h = .3 head.font", "gap.h = .12 head.font")
    s.rule("font", 5, name="head")
    loop = s.each()
    loop.words("head", "node1", None, "self", *LEAF, align="l", margin=.25, grows=True, least=None)
    some, none = loop.when("cnt", "gte", 1, axis="ch", ptType="node")
    some.words("body", "revTx", None, "kids", align="l", anchor="t", margins=["lMarg = .06 w", "tMarg = .15 font", "bMarg = .25 font", "rMarg = .1 font"], grows=True, least=None)
    none.each("followSib", "sibTrans", cnt=1).node("gap").alg("sp").shape().shows()


@recipe("list1")
def tabs(s):
    """A frame per point, as high as its words need, its title on the line like a tab. The frame follows the tab and is
    drawn back over half of it, below it."""
    begin(s)
    s.alg("lin", linDir="fromT", vertAlign="mid")
    s.let("line.w = w", "line.h = .66 *tab.font", "*tab.font == 65", "pull.h = -.36 *tab.font", "body.w = w", "body.font == .85 *tab.font", "body.h = *tab.font", "gap.h = .24 *tab.font",
          "pullLone.h = -.41 *tab.font", "strip.w = w", "strip.h = .16 *tab.font", "gapLone.h = .49 *tab.font")
    s.rule("font", 5, name="tab", far=True)
    loop = s.each()
    line = loop.node("line").alg("composite").shape().shows()
    line.mark("canvas", None, FULL, None)
    line.words("tab", "node1", (.04, 0, .66, 1), "self", *LEAF, align="l", margin=.25, least=None)
    some, none = loop.kids()
    some.node("pull").alg("sp").shape().shows()
    some.words("body", "conFgAcc1", None, "kids", *SOFT, align="l", anchor="t", margins=["lMarg = .06 w", "rMarg = .4 font", "tMarg = 1.1 font", "bMarg = .4 font"], grows=True, least=None, zOrderOff=-2)
    some.each("followSib", "sibTrans", cnt=1).node("gap").alg("sp").shape().shows()
    none.node("pullLone").alg("sp").shape().shows()
    none.mark("strip", "conFgAcc1", None, *SOFT, zOrderOff=-2)
    none.each("followSib", "sibTrans", cnt=1).node("gapLone").alg("sp").shape().shows()


@recipe("vList5")
def keywords(s):
    begin(s); sizes(s, "key", "lone", "body<key*.9")
    flow = column(s, height=.3, gap=.1)
    card = flow.card(canvas=True)
    card.place("key", (0, 0, .34, 1)); card.place("body", (.34, .09, .66, .82)); card.place("lone", (0, 0, 1, 1))
    some, none = card.kids()
    some.words("body", "alignAccFollowNode1", None, "kids", "round1Rect", .14, align="l")
    some.words("key", "node1", None, "self", *LEAF)
    none.words("lone", "node1", None, "self", *LEAF)
    flow.close()


@recipe("vList3")
def round_photos(s):
    begin(s); sizes(s, "bar")
    flow = column(s, height=.2, gap=.16, width=.94)
    card = flow.card(canvas=True)
    card.let("barPlate.l = .5 h", "barPlate.r = w", "barPlate.t = .06 h", "barPlate.h = .88 h", "bar.l = 1.05 h", "bar.r = .97 w", "bar.t = .08 h", "bar.h = .84 h")
    card.let("photo.l = 0", "photo.t = 0", "photo.w = h", "photo.h = h")
    card.node("barPlate", "node1").alg("sp").shape(*PILL).shows("desOrSelf", "node")
    card.words("bar", "node1", None, "all", hidden=True, align="l", margin=.1)
    card.photo("photo", None, "ellipse")
    flow.close()


@recipe("vList4")
def photo_bars(s):
    begin(s); sizes(s, "bar")
    flow = column(s, height=.3, gap=.1)
    card = flow.card()
    plate(card, "bar", "node1", FULL, (.22, .02, .76, .96), "all", *LEAF, align="l", margin=.15)
    card.photo("photo", (.02, .1, .18, .8), *LEAF)
    flow.close()


@recipe("hList1")
def columns(s):
    """Heads and boxes below them; the more there is to say, the higher they may get."""
    begin(s); sizes(s, "head", "body<head*.9")
    flow = row(s, height=1, gap=.1)
    card = flow.card()
    pick = card.choose()
    for most, high in ((0, .4), (2, .7), (6, 1), (12, 1.4), (20, 1.9), (None, 2.6)):
        branch = pick.when("cnt", "lte", most, axis="par ch des", ptType="all node node") if most is not None else pick.other()
        branch.let(f"h <= {high} w"); branch.place("canvas", FULL)
        top = .28 / high if most != 0 else 1
        branch.place("head", (0, 0, 1, top)); branch.place("body", (0, top, 1, 1 - top) if most != 0 else FULL)
    card.node("canvas").alg("sp").shape().shows()
    card.words("head", "node1", None, "self", "round2SameRect", .2, 0, margin=.25)
    card.kids()[0].words("body", "alignAccFollowNode1", None, "kids", align="l", anchor="t", margin=.35)
    flow.close()


@recipe("hList2")
def upright_titles(s):
    begin(s); sizes(s, "title", "body<title*.8")
    flow = row(s, height=1, gap=.1)
    card = flow.card(canvas=True)
    card.place("photo", (0, 0, .24, .2)); card.place("title", (0, .22, .24, .78)); card.place("body", (.27, .22, .73, .78))
    card.words("body", "alignAccFollowNode1", None, "kids", "round1Rect", .08, align="l", anchor="t")
    upright(card, "title", "node1", None, "self", "rect", margins=TIGHT)
    card.photo("photo", None, *LEAF)
    flow.close()


@recipe("hList3")
def roof(s):
    begin(s); sizes(s, "roof", "*pillar<roof".replace("*", ""))
    s.alg("composite")
    s.let("roof.w = w", "roof.t = 0", "roof.h = .27 h", "hall.w = w", "hall.t = .3 h", "hall.h = .62 h", "floor.w = w", "floor.t = .95 h", "floor.h = .05 h")
    first = s.each(cnt=1)
    first.words("roof", "dkBgShp", None, "self", "round2SameRect", .3, 0)
    hall = first.node("hall"); across(hall); hall.shape().shows()
    hall.let("pillar.w = w", "pillar.h = h", "gap.w = .03 pillar.w")
    loop = hall.each()
    loop.words("pillar", "node1", None, "all", "rect")
    loop.each("followSib", "sibTrans", cnt=1).node("gap").alg("sp").shape().shows()
    first.mark("floor", "dkBgShp", None, "rect")


@recipe("hList6")
def trapezoids(s):
    begin(s); sizes(s, "wide")
    s.let("*narrow.font == *wide.font")
    flow = row(s, height=.92, gap=-.12)
    card = flow.card()
    card.place("wide", FULL); card.place("narrow", FULL)
    odd, even = card.when("posOdd", "equ", 1, axis="self", ptType="node")
    odd.words("wide", "node1", None, "all", "trapezoid", .16, margin=.2)
    even.words("narrow", "node1", None, "all", "flowChartManualOperation", margin=.2)
    flow.close()


@recipe("hList7")
def pillars(s):
    begin(s); sizes(s, "text")
    s.let("line.w = w", "line.h = h", "arrow.w = .94 w", "arrow.cx = .5 w", "arrow.t = .85 h", "arrow.h = .13 h")
    s.alg("composite")
    line = s.node("line"); line.shape().shows()
    flow = row(line, height=1, gap=.04)
    card = flow.card()
    plate(card, "text", "node1", FULL, (.03, .46, .94, .37), "all", *LEAF, margin=.1)
    medallion(card, "photo", (.07, .05, .86, .38))
    flow.close()
    s.mark("arrow", "fgShp", None, "leftRightArrow")


@recipe("hList9")
def stacks(s):
    begin(s); sizes(s, "title", "tile")
    flow = row(s, ratio=1.15, gap=.14)
    card = flow.card(canvas=True)
    card.place("title", "l = 0, t = 0, w = .44 w, h = .44 w"); card.place("stack", (.2, .2, .8, .8))
    stack = card.node("stack").alg("lin", linDir="fromT", vertAlign="t").shape().shows()
    stack.let("tile.w = w", "tile.h = .3 h", "gap2.h = .04 h")
    some, none = stack.when("cnt", "gte", 1, axis="ch", ptType="node")
    child = some.each()
    child.words("tile", "alignAccFollowNode1", None, "all", "rect", align="l", margins=["lMarg = .8 w", "rMarg = .1 font", "tMarg = .1 font", "bMarg = .1 font"])
    child.each("followSib", "sibTrans", cnt=1).node("gap2").alg("sp").shape().shows()
    none.node("bare", "alignAccFollowNode1").alg("sp").shape("rect").shows()
    stack.let("bare.w = w", "bare.h = .3 h")
    card.words("title", "node1", None, "self", "ellipse", margin=.05)
    flow.close()


@recipe("bList2")
def feet(s):
    begin(s); sizes(s, "body", "title")
    flow = grid(s, ratio=.8, gap=.1)
    card = flow.card(canvas=True)
    card.words("body", "bgAcc1", (0, 0, .92, .68), "kids", "round2SameRect", .1, 0, align="l", anchor="t")
    card.words("title", "node1", (0, .68, .92, .24), "self", "rect", align="l", margins=["lMarg = .3 font", "rMarg = 1 w", "tMarg = .1 font", "bMarg = .1 font"])
    card.place("photo", "l = .68 w, t = .6 h, w = .32 w, h = .32 w")
    card.photo("photo", None, "ellipse")
    flow.close()


@recipe("lProcess2")
def bands(s):
    begin(s); sizes(s, "titleHead", "titleLone", "tile<titleHead")
    flow = row(s, height=1, gap=.07)
    card = flow.card()
    card.mark("band", "bgShp", FULL, *SOFT)
    card.place("titleHead", (.03, .02, .94, .22)); card.place("titleLone", (.03, .1, .94, .8)); card.place("stack", (.08, .27, .84, .67))
    some, none = card.kids()
    some.words("titleHead", "revTx", None, "self")
    none.words("titleLone", "revTx", None, "self")
    stack = some.node("stack").alg("lin", linDir="fromT").shape().shows()
    stack.let("tile.w = w", "tile.h = h", "gap2.h = .12 tile.h")
    child = stack.each()
    child.words("tile", "node1", None, "all", *LEAF, margin=.2)
    child.each("followSib", "sibTrans", cnt=1).node("gap2").alg("sp").shape().shows()
    flow.close()


@recipe("BlockDescendingList")
def descending(s):
    begin(s)

    def place(n):
        out = ["*@node.font == 65"]
        for i in range(n):
            w = 1 / (n + (n - 1) * .04); high = 1 - (.5 * i / (n - 1) if n > 1 else 0)
            out += box(f"block{i+1}", i * w * 1.04, 1 - high, w, high)
        return out
    stage(s, 7, place)
    for i, point in points(s, 7):
        point.words(f"block{i}", "node1", None, "all", "round2SameRect", .12, 0, anchor="t", kids="ctr", margin=.4)


@recipe("AlternatingHexagons")
def hexagons(s):
    begin(s); sizes(s, "left")
    s.let("*right.font == *left.font")
    flow = column(s, height=.3, gap=-.44)
    card = flow.card(canvas=True)
    odd, even = card.when("posOdd", "equ", 1, axis="self", ptType="node")
    for name, side in (("tileLeft", -.46), ("tileRight", .46)):
        card.let(f"{name}.cx = .5 w", f"{name}.dx = {side} h", f"{name}.t = 0", f"{name}.h = h", f"{name}.w = 1.155 h")
    card.let("left.l = 0", "left.r = .5 w", "left.dr = -1.1 h", "left.t = .2 h", "left.h = .6 h", "right.l = .5 w", "right.dl = 1.1 h", "right.r = w", "right.t = .2 h", "right.h = .6 h")
    s.let("*tileLeft.font == 65", "*tileRight.font == *tileLeft.font")
    odd.words("tileLeft", "node1", None, "self", "hexagon", .2887, 1.1547, margin=.05)
    odd.words("left", "revTx", None, "kids", align="r", margin=.1)
    even.words("tileRight", "node1", None, "self", "hexagon", .2887, 1.1547, margin=.05)
    even.words("right", "revTx", None, "kids", align="l", margin=.1)
    flow.close()


@recipe("IconCircleLabelList")
def icons(s):
    begin(s); sizes(s, "label")
    flow = grid(s, ratio=1.1, gap=.2)
    card = flow.card(canvas=True)
    card.place("ring", "cx = .5 w, t = 0, w = .74 w, h = .74 w"); card.place("photo", "cx = .5 w, t = .175 h, w = .355 w, h = .355 w")
    card.mark("ring", "alignAccFollowNode1", None, "ellipse")
    card.photo("photo", None, "rect", label="node1")
    card.words("label", "revTx", (0, .72, 1, .28), "self", anchor="t", margin=.1)
    flow.close()


@recipe("VerticalActionList")
def actions(s):
    begin(s); sizes(s, "title", "lone", "body<title")
    flow = column(s, height=.3, gap=.12)
    card = flow.card(canvas=True)
    card.place("title", (0, 0, .24, 1)); card.place("body", (.255, 0, .745, 1)); card.place("lone", FULL)
    some, none = card.kids()
    some.words("title", "node1", None, "self", "rect")
    some.words("body", "bgAccFollowNode1", None, "kids", "rect", align="l")
    none.words("lone", "node1", None, "self", "rect")
    flow.close()


@recipe("SquareAccentList")
def squares(s):
    begin(s); sizes(s, "title", "entry<title", "lone")
    flow = row(s, height=1, gap=.1)
    card = flow.card(canvas=True)
    card.place("title", (0, 0, 1, .2)); card.place("rule", (0, .21, 1, .025)); card.place("rows", (0, .27, 1, .73))
    card.place("lone", (0, .3, 1, .24)); card.place("ruleLone", (0, .55, 1, .025))
    some, none = card.kids()
    some.words("title", "revTx", None, "self", align="l", anchor="b", margin=.1)
    some.mark("rule", "node1", None, "rect")
    none.words("lone", "revTx", None, "self", align="l", anchor="b", margin=.1)
    none.mark("ruleLone", "node1", None, "rect")
    rows = some.node("rows").alg("lin", linDir="fromT", vertAlign="t").shape().shows()
    rows.let("line.w = w", "line.h = .17 h")
    line = rows.each().node("line").alg("composite").shape().shows()
    line.let("square.l = 0", "square.cy = .5 h", "square.w = .3 h", "square.h = .3 h", "entry.l = .5 h", "entry.r = w", "entry.t = 0", "entry.h = h")
    line.mark("square", "solidFgAcc1", None, "rect")
    line.words("entry", "revTx", None, "all", align="l", margin=.05)
    flow.close()


@recipe("VerticalAccentList")
def slanted(s):
    begin(s); sizes(s, "title", "body<title")
    s.alg("lin", linDir="fromT")
    s.let("title.w = w", "title.h = .16 w", "strip.w = w", "strip.h = .3 title.h", "body.w = w", "body.h = 1.5 title.h", "space.h = .12 title.h", "gap.h = .24 title.h")
    loop = s.each()
    loop.words("title", "revTx", None, "self", align="l", anchor="b", margin=.1)
    strip = loop.node("strip").alg("composite").shape().shows()
    for i in range(7):
        strip.mark(f"mark{i}", "alignNode1", (.14 * i, 0, .16, 1), "parallelogram", 1.1)
    some, _ = loop.kids()
    some.node("space").alg("sp").shape().shows()
    some.words("body", "solidFgAcc1", None, "kids", "rect", align="l")
    loop.each("followSib", "sibTrans", cnt=1).node("gap").alg("sp").shape().shows()


@recipe("VerticalCircleList")
def bubbles(s):
    begin(s); sizes(s, "title", "entry<title")
    s.alg("lin", linDir="fromT")
    s.let("big.w = w", "big.h = .16 w", "small.w = w", "small.h = .62 big.h", "gap.h = .1 big.h")
    loop = s.each()
    big = loop.node("big").alg("composite").shape().shows()
    big.let("disc.l = 0", "disc.t = 0", "disc.w = h", "disc.h = h", "title.l = 1.15 h", "title.r = w", "title.t = 0", "title.h = h")
    big.mark("disc", "node1", None, "ellipse")
    big.words("title", "revTx", None, "self", align="l", margin=.05)
    child = loop.each()
    small = child.node("small").alg("composite").shape().shows()
    small.let("dot.l = 1.2 h", "dot.cy = .5 h", "dot.w = .6 h", "dot.h = .6 h", "entry.l = 2 h", "entry.r = w", "entry.t = .05 h", "entry.h = .9 h")
    small.mark("dot", "alignAccFollowNode1", None, "ellipse")
    small.words("entry", "revTx", None, "all", align="l", margin=.05)
    loop.each("followSib", "sibTrans", cnt=1).node("gap").alg("sp").shape().shows()


@recipe("VerticalCurvedList")
def curved(s):
    """The circles lie on an arc about a point far to the left."""
    import math
    begin(s)

    def place(n):
        out = ["*@node.font == 65"]; d = min(.8 / n, .3); reach = .72; back = 1.15
        for i in range(n):
            y = (i + .5) / n; dy = (y - .5) * 1.0; x = math.sqrt(back ** 2 - dy ** 2) - math.sqrt(back ** 2 - .25)
            out += [f"disc{i+1}.l = 0", f"disc{i+1}.dl = {x + .04:.4f} h", f"disc{i+1}.cy = {y:.4f} h", f"disc{i+1}.w = {d:.4f} h", f"disc{i+1}.h = {d:.4f} h"]
            for name in (f"bar{i+1}", f"bar{i+1}Plate"):
                pad = d * (.5 if name.endswith("Plate") else 1.1)
                out += [f"{name}.l = 0", f"{name}.dl = {x + .04 + pad:.4f} h", f"{name}.r = w", f"{name}.cy = {y:.4f} h", f"{name}.h = {d * .8:.4f} h"]
        return out
    stage(s, 7, place)
    for i, point in points(s, 7):
        point.node(f"bar{i}Plate", "node1").alg("sp").shape("rect").shows("desOrSelf", "node")
        point.words(f"bar{i}", "node1", None, "all", hidden=True, align="l", margin=.1)
        point.mark(f"disc{i}", "solidFgAcc1", None, "ellipse")


@recipe("LinedList")
def lined(s):
    begin(s); sizes(s, "topic", "entry<topic")
    flow = column(s, gap=0)
    card = flow.card(canvas=True)
    card.mark("rule", "alignNode1", (0, 0, 1, .012), "rect")
    card.place("topic", (0, .02, .27, .98)); card.place("lone", (0, .02, 1, .98)); card.place("entries", (.29, .03, .71, .95))
    s.let("*lone.font == 65")
    some, none = card.kids()
    some.words("topic", "revTx", None, "self", align="l", anchor="t", margin=.1)
    none.words("lone", "revTx", None, "self", align="l", margin=.1)
    entries = some.node("entries").alg("lin", linDir="fromT", vertAlign="t").shape().shows()
    entries.let("line.w = w", "line.h = h")
    child = entries.each()
    line = child.node("line").alg("composite").shape().shows()
    line.words("entry", "revTx", (0, 0, 1, .96), "all", align="l", margin=.1)
    line.mark("thin", "bgAccFollowNode1", (0, .97, 1, .012), "rect")
    flow.close()


@recipe("IncreasingCircleProcess", "PieProcess")
def dials(s, key):
    """Dials side by side, the i-th of n filled by i/n: an arrangement for every number of points."""
    import math
    begin(s)
    pie = key == "PieProcess"

    def place(n):
        w = 1 / (n + (n - 1) * .12); d = min(w * .8, .24); out = [f"*title1.font == 65", *(f"*title{i}.font == *title1.font" for i in range(2, n + 1)), "*body1.font == 40", *(f"*body{i}.font == *body1.font" for i in range(2, n + 1))]
        for i in range(n):
            x = i * w * 1.12
            for name in [f"dial{i+1}"] + [f"level{n}{i+1}"]:
                out += [f"{name}.cx = {x + w / 2:.4f} w", f"{name}.t = .08 h", f"{name}.w = {d:.4f} w", f"{name}.h = {d:.4f} w"]
            out += box(f"title{i+1}", x, .1 + d * 1.83, w, .16) + box(f"body{i+1}", x, .27 + d * 1.83, w, max(.1, .7 - d * 1.83))
        return out
    stage(s, 7, place, ar=WIDE)
    for i, point in points(s, 7):
        point.mark(f"dial{i}", "bgAcc1", None, "ellipse")
        pick = point.choose()
        for n in range(i, 8):
            branch = pick.when("cnt", "equ" if n < 7 else "gte", n, axis="par ch", ptType="all node")
            part = i / n
            if part >= 1:
                branch.mark(f"level{n}{i}", "node1", None, "ellipse")
            elif pie:
                branch.mark(f"level{n}{i}", "node1", None, "pie", 270, (270 + 360 * part) % 360)
            else:
                rise = math.degrees(math.asin(1 - 2 * part))
                branch.mark(f"level{n}{i}", "node1", None, "chord", rise, 180 - rise)
        point.words(f"title{i}", "revTx", None, "self", margin=.1)
        some, _ = point.when("cnt", "gte", 1, axis="ch", ptType="node")
        some.words(f"body{i}", "revTx", None, "kids", align="ctr", anchor="t", margin=.1)
