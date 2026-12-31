"""Points in time and ways with stations."""
from registry import recipe
from flows import *


def upon(s, gap, *parts, left=0, width=.94):
    """The units in a row that lies upon something drawn before. parts: the sizes of what was drawn."""
    s.alg("composite"); s.let(*parts, f"line.l = {left} w", f"line.w = {width} w", "line.h = h")
    line = s.node("line"); line.shape().shows()
    return row(line, gap=gap)


def in_turn(card):
    """The branches for the first, third … point and for the second, fourth …"""
    return card.when("posOdd", "equ", 1, axis="self", ptType="node")


@recipe("hProcess11")
def band(s):
    begin(s)
    s.mark("band", "bgShp", None, "rightArrow", .56, .5)
    flow = upon(s, -.3, "band.w = w", "band.h = .3 h", "band.cy = .5 h", "*above.font == 65", "*below.font == *above.font", left=.01, width=.92)
    card = flow.card(canvas=True)
    odd, even = in_turn(card)
    card.let("dot.cx = .5 w", "dot.cy = .5 h", "dot.w = .085 h", "dot.h = .085 h")
    for branch, name, y, anchor in ((odd, "above", 0, "b"), (even, "below", .64, "t")):
        card.place(name, (0, y, 1, .36))
        branch.words(name, "revTx", None, "all", anchor=anchor, kids="ctr", margin=.1)
    card.mark("dot", "node1", None, "ellipse")
    flow.close()


@recipe("BulletTimeline", "BulletTimelineInverted")
def milestones(s, key):
    """The dot stands on the axis or at the far end of the stem."""
    begin(s)
    s.mark("axis", "dkBgShp", None, "rightArrow", .3, 1.4)
    flow = upon(s, -.42, "axis.w = w", "axis.h = .06 h", "axis.cy = .5 h", "*above.font == 65", "*below.font == *above.font", width=.95)
    card = flow.card(canvas=True)
    far = key.endswith("Inverted")
    for branch, name, y, top, end, anchor in zip(in_turn(card), ("above", "below"), (0, .56), (.04, .5), (.045, .955), "tb"):
        card.place(name, f"l = .07 h, r = w, t = {y} h, h = .44 h")
        card.let(f"{name}Stem.l = .0215 h", f"{name}Stem.t = {top} h", f"{name}Stem.w = .012 h", f"{name}Stem.h = .46 h")
        card.let(f"{name}Dot.l = 0 h", f"{name}Dot.cy = {end if far else .5} h", f"{name}Dot.w = .055 h", f"{name}Dot.h = .055 h")
        branch.words(name, "revTx", None, "all", anchor=anchor, align="l", margin=.1)
        branch.mark(name + "Stem", "lnNode1", None, "rect")
        branch.mark(name + "Dot", "node1", None, "ellipse")
    flow.close()


@recipe("CircleAccentTimeline")
def rings(s):
    begin(s); sizes(s, "title", "event<title")
    across(s)
    s.let("period.w = w", "period.h = h", "moment.w = .8 period.w", "moment.h = h", "gap.w = .04 period.w", "gap2.w = .04 period.w")
    loop = s.each()
    period = loop.node("period").alg("composite", ar=.62).shape().shows()
    period.words("title", "revTx", (0, 0, 1, .34), "self", anchor="b", margin=.1)
    period.let("ring.cx = .5 w", "ring.cy = .52 h", "ring.w = .5 w", "ring.h = .5 w")
    period.mark("ring", "node0", None, "donut", .22)
    child = loop.each()
    child.node("gap").alg("sp").shape().shows()
    moment = child.node("moment").alg("composite", ar=.496).shape().shows()
    moment.let("dot.cx = .5 w", "dot.cy = .52 h", "dot.w = .24 w", "dot.h = .24 w")
    moment.mark("dot", "node1", None, "ellipse")
    moment.words("event", "revTx", (0, .62, 1, .38), "all", anchor="t", kids="ctr", margin=.1)
    loop.each("followSib", "sibTrans", cnt=1).node("gap2").alg("sp").shape().shows()


@recipe("AlternatingCircleProcess")
def chain(s):
    begin(s); s.let("*above.font == 65", "*below.font == *above.font", "*number.font == 65")
    flow = row(s, ratio=1.2, gap=-.45)
    card = flow.card(canvas=True)
    card.let("number.cx = .5 w", "number.cy = .5 h", "number.w = .56 w", "number.h = .56 w")
    for branch, name, y, anchor, pin in zip(in_turn(card), ("above", "below"), (0, .77), "bt", (.225, .724)):
        card.place(name, (0, y, 1, .23))
        card.let(f"{name}Pin.cx = .5 w", f"{name}Pin.t = {pin} h", f"{name}Pin.w = .012 w", f"{name}Pin.h = .051 h")
        branch.words(name, "revTx", None, "all", anchor=anchor, kids="ctr", margin=.1)
        branch.mark(name + "Pin", "alignNode1", None, "rect")
    card.words("number", "node1", None, "link", "ellipse", margin=.1)
    flow.close()


def thread(part, **options):
    """A plain line from one dot to the next."""
    return wire(end="noArr", part=part, **options)


@recipe("NumberedDotsHorizontal")
def numbers_across(s):
    begin(s); sizes(s, "number", "title", "body<title*.8")
    flow = row(s, ratio=1.05, gap=.06, link=thread("number"))
    card = flow.card(canvas=True)
    card.let("number.cx = .5 w", "number.cy = .43 h", "number.w = .27 h", "number.h = .27 h")
    card.words("title", "revTx", (0, 0, 1, .27), "self", anchor="b", margin=.1)
    card.words("number", "node1", None, "link", "ellipse", margin=.05)
    card.words("body", "revTx", (0, .6, 1, .4), "kids", "rect", anchor="t", bullets=2, align="ctr", margin=.1)
    flow.close()


@recipe("NumberedDotsVertical")
def numbers_down(s):
    begin(s); sizes(s, "number", "title", "lone", "body<title*.8")
    flow = column(s, height=.15, gap=.25, link=thread("number", start="bCtr", stop="tCtr"))
    card = flow.card(canvas=True)
    card.let("number.l = .02 w", "number.cy = .5 h", "number.w = h", "number.h = h")
    card.place("title", (.24, 0, .28, 1)); card.place("body", (.53, 0, .47, 1)); card.place("lone", (.24, 0, .76, 1))
    card.words("number", "node1", None, "link", "ellipse", margin=.05)
    some, none = card.kids()
    some.words("title", "revTx", None, "self", align="l")
    some.words("body", "revTx", None, "kids", align="l", bullets=2)
    none.words("lone", "revTx", None, "self", align="l")
    flow.close()


@recipe("SmallDotsHorizontal")
def dots_across(s):
    begin(s); sizes(s, "title", "body<title*.8")
    flow = row(s, ratio=1.05, gap=.06, link=thread("dot"))
    card = flow.card(canvas=True)
    card.let("dot.cx = .5 w", "dot.cy = .42 h", "dot.w = .085 h", "dot.h = .085 h")
    card.words("title", "revTx", (0, 0, 1, .35), "self", anchor="b", margin=.1)
    card.mark("dot", "node1", None, "ellipse")
    card.words("body", "revTx", (0, .49, 1, .51), "kids", anchor="t", bullets=2, align="ctr", margin=.1)
    flow.close()


@recipe("SmallDotsVertical")
def dots_down(s):
    begin(s); sizes(s, "title", "body<title")
    flow = column(s, gap=.08, link=thread("dot", start="bCtr", stop="tCtr"))
    card = flow.card(canvas=True)
    card.let("dot.cx = .4 w", "dot.cy = .5 h", "dot.w = .028 w", "dot.h = .028 w")
    card.words("title", "revTx", (0, 0, .36, 1), "self", align="r")
    card.mark("dot", "node1", None, "ellipse")
    card.words("body", "revTx", (.44, 0, .56, 1), "kids", align="l", bullets=2)
    flow.close()


@recipe("CircleArrowProcess")
def round_arrows(s):
    begin(s)

    def place(n):
        thick = .12; d = 1 / (1 + (n - 1) * (1 - thick)); out = ["*@node.font == 65"]
        for i in range(n):
            y = i * d * (1 - thick)
            for name in (f"ring{i+1}", f"arrow{i+1}"):
                out += [f"{name}.cx = .5 w", f"{name}.t = {y:.4f} h", f"{name}.w = {d:.4f} h", f"{name}.h = {d:.4f} h"]
            out += [f"title{i+1}.cx = .5 w", f"title{i+1}.cy = {y + d / 2:.4f} h", f"title{i+1}.w = {d * .7:.4f} h", f"title{i+1}.h = {d * .4:.4f} h"]
            out += [f"body{i+1}.l = .5 w", f"body{i+1}.dl = {d / 2 + .03:.4f} h", f"body{i+1}.cy = {y + d / 2:.4f} h", f"body{i+1}.w = .3 w", f"body{i+1}.h = {d * .84:.4f} h"]
        return out
    stage(s, 7, place)
    for i, point in points(s, 7):
        last, more = point.when("revPos", "equ", 1, axis="self", ptType="node")
        last.mark(f"ring{i}", "node1", None, "donut", .12)
        start = 190 if i == 1 else 270
        if i % 2:
            more.mark(f"arrow{i}", "node1", None, "circularArrow", .12, 16, 62, start, .15)
        else:
            more.mark(f"arrow{i}", "node1", None, "leftCircularArrow", .12, -16, 118, 270, .15)
        point.words(f"title{i}", "revTx", None, "self", margin=.05)
        some, _ = point.when("cnt", "gte", 1, axis="ch", ptType="node")
        some.words(f"body{i}", "revTx", None, "kids", align="l")


@recipe("NumberedLinearArrowProcess")
def numbered_way(s):
    begin(s); sizes(s, "number", "body")
    flow = row(s, ratio=1.15, gap=.08, link=wire(part="number"))
    card = flow.card(canvas=True)
    card.let("number.cx = .5 w", "number.cy = .15 h", "number.w = .3 h", "number.h = .3 h")
    card.words("number", "node1", None, "link", "ellipse", margin=.05)
    card.words("body", "fgAcc1", (0, .37, 1, .63), "all", *SOFT, align="l", anchor="t")
    flow.close()


@recipe("PhasedProcess")
def phases(s):
    begin(s)
    spots = ((-.055, -.13), (.06, .06), (.055, -.17), (-.06, .15))
    near = ((-.052, -.09), (.052, .082), (.052, -.09), (-.052, .082))    # as far apart that no words lie on others

    def place(n):
        out = ["*title1.font == 65", *(f"*title{i}.font == *title1.font" for i in range(2, n + 1))]
        out += [f"*part{i}1.font == 65" for i in range(1, n + 1)] + [f"*part{i}{j}.font == *part{i}1.font" for i in range(1, min(n, 2) + 1) for j in range(2, 5)]
        for i in range(n):
            x = (i + .5) / n if n < 3 else .15 + .35 * i
            out += box(f"title{i+1}", x - .14, .78, .28, .22)
            for j in range(4 if i < 2 else 1):
                dx, dy = (spots, near, ((0, 0),))[i][j]; d = (.105, .12, .25)[i]
                for name in ("part", "empty"):
                    out += centered(f"{name}{i+1}{j+1}", x + dx, .4 + dy * 1.1, d, d, True)
            if i < n - 1:
                step = 1 / n if n < 3 else .35
                out += centered(f"lead{i+1}", x + step / 2 + (.01 if i else -.005), .4, .04, .12, True)
        return out
    stage(s, 3, place, ar=WIDE)
    for i, point in points(s, 3):
        for j in range(4 if i < 3 else 1):
            label = "node1" if i != 2 else "vennNode1"
            some, none = point.when("cnt", "gte", j + 1, axis="ch", ptType="node")
            if i < 3:
                some.each(st=j + 1, cnt=1).words(f"part{i}{j+1}", label, None, "all", "ellipse", margin=.02)
            else:
                some.words(f"part{i}{j+1}", label, None, "kids", "ellipse", margin=.05, bullets=2, align="ctr")
            none.mark(f"empty{i}{j+1}", label, None, "ellipse")
        point.words(f"title{i}", "revTx", None, "self", anchor="t")
    for i, point in points(s, 2):
        point.each("followSib", "sibTrans", cnt=1).node(f"lead{i}", "sibTrans2D1").alg("sp").shape("chevron", .62).shows("self")


@recipe("RandomtoResultProcess")
def result(s):
    begin(s); sizes(s, "title", "body<title")

    def tip(behind):
        link = behind.node("link").alg("composite", ar=.069).shape().shows()
        link.place("tip", (0, .21, 1, .27))
        link.node("tip", "sibTrans2D1").alg("sp").shape("chevron", .62).shows("self")
    flow = row(s, ratio=1.45, gap=.1, link=tip); s.let("link.h = card.h")
    s.let("*start.font == *title.font", "*goal.font == *title.font")
    card = flow.card(canvas=True)
    first, rest = card.when("pos", "equ", 1, axis="self", ptType="node")
    last, between = rest.when("revPos", "equ", 1, axis="self", ptType="node")
    dots = ((.08, .12, .1), (.3, .03, .07), (.55, .06, .12), (.84, .14, .08), (.93, .4, .06), (.86, .62, .11), (.6, .74, .08), (.33, .7, .12), (.1, .6, .07), (.02, .38, .06))
    for i, (x, y, d) in enumerate(dots, 1):
        card.let(f"dot{i}.l = {x} w", f"dot{i}.t = {.1 + y * .6:.4f} h", f"dot{i}.w = {d} w", f"dot{i}.h = {d} w")
        first.mark(f"dot{i}", "node1", None, "ellipse")
    for name, w, h in (("ring", .84, 0), ("disc", .96, 0), ("start", .66, .28), ("title", .66, .28), ("goal", .7, .32)):
        card.let(f"{name}.cx = .5 w", f"{name}.cy = .345 h", f"{name}.w = {w} w", f"{name}.h = {h} h" if h else f"{name}.h = {w} w")
    first.words("start", "revTx", None, "self", margin=.05)
    between.mark("ring", "bgAcc1", None, "donut", .02)
    between.words("title", "revTx", None, "self", margin=.05)
    last.mark("disc", "node1", None, "ellipse")
    last.words("goal", "node1", None, "self", hidden=True, margin=.05)
    card.words("body", "revTx", (0, .72, 1, .28), "kids", align="ctr", anchor="t", bullets=2, margin=.05)
    flow.close()


@recipe("AscendingPictureAccentProcess")
def ascent(s):
    begin(s)

    def place(n):
        d = min(.42, 1 / (.78 * n + .22)) if n > 1 else .5; out = ["*@node.font == 65"]
        for i in range(n):
            y = (1 - d) * (n - 1 - i) / max(n - 1, 1) if n > 1 else .25; x = .03 + (.42 * i / (n - 1) if n > 1 else .1)
            out += [f"photo{i+1}.l = {x:.4f} w", f"photo{i+1}.t = {y:.4f} h", f"photo{i+1}.w = {d:.4f} h", f"photo{i+1}.h = {d:.4f} h"]
            out += [f"bar{i+1}.l = photo{i+1}.cx", f"bar{i+1}.t = {y + .2 * d:.4f} h", f"bar{i+1}.w = .29 w", f"bar{i+1}.h = {.6 * d:.4f} h"]
            out += [f"bar{i+1}Plate.l = photo{i+1}.cx", f"bar{i+1}Plate.t = {y + .2 * d:.4f} h", f"bar{i+1}Plate.w = .43 w", f"bar{i+1}Plate.h = {.6 * d:.4f} h", f"bar{i+1}.dl = {.52 * d:.4f} h"]
        return out
    stage(s, 7, place, ar=WIDE)
    for i, point in points(s, 7):
        point.node(f"bar{i}Plate", "node1").alg("sp").shape("homePlate", .3).shows("desOrSelf", "node")
        point.words(f"bar{i}", "node1", None, "all", hidden=True, align="l", margin=.1)
        point.photo(f"photo{i}", None, "ellipse")
