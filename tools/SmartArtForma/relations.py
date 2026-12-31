"""Relations of a few points, sets, targets, matrices and pyramids."""
from math import ceil, cos, hypot, pi, sin, sqrt

from registry import recipe
from flows import *

FAINT = "bgShp"         # places nobody has filled yet


def fonts(names, most=65, within=None):
    """One size for several nodes: the first leads, the others follow; within: at most that of any of those nodes. Each is
    bound to each, for PowerPoint hands a bound on only from the node whose own words made it shrink."""
    names = list(names); first, *others = names
    return [f"*{first}.font == {most}", *(f"*{other}.font == *{first}.font" for other in others),
            *(f"*{name}.font <= *{head}.font" for name in names for head in within or ())]


def slanted(name, x, y, length, thick, turn, ar):
    """The box of a bar turned by so many degrees about its middle (x, y): the bounds of the turned bar. Lengths by the
    height of a frame ar times as wide."""
    a = abs(turn) * pi / 180
    return centered(name, x, y, (length * cos(a) + thick * sin(a)) / ar, length * sin(a) + thick * cos(a))


def tilted_leaf(i):
    """The shape of four cards round a middle: their round corners point to it and away from it."""
    return LEAF if i in (1, 3) else ("round2DiagRect", 0, LEAF[1])


@recipe("cycle4")
def quarters(s):
    """Four quarters of a whole; what belongs to one of them stands on a card beside it."""
    begin(s)
    at = {1: (0, 0), 2: (1, 0), 3: (1, 1), 4: (0, 1)}
    for branch, wide in zip(s.kids(top=True), (True, False)):
        ar = 2 if wide else 1
        branch.alg("composite", ar=ar)
        side = .96 / ar; x0, y0 = .5 - side / 2, .02
        branch.let(*fonts([f"part{i}" for i in at]))
        for i, (right, low) in at.items():
            for name in (f"part{i}", f"free{i}"):
                branch.let(*box(name, x0 + right * side * .51, y0 + low * .96 * .51, side * .49, .96 * .49))
            if wide:
                y = y0 + low * .96 * .51 + .03; h = .96 * .49 - .06
                branch.let(*box(f"note{i}Plate", .5 + side * .25 if right else 0, y, .5 - side * .25, h),
                           *box(f"note{i}", .5 + side * .5 + .01 if right else 0, y, .49 - side * .5, h))
        if wide:
            branch.let(*fonts([f"note{i}" for i in at], within=[f"part{i}" for i in at]))
        branch.let(*centered("core", .5, .5, .24 / ar, .24), *centered("turn1", .5, .5, .2 / ar, .2), *centered("turn2", .5, .5, .2 / ar, .2))
    for i, point in points(s, 4):
        some, _ = point.when("cnt", "gte", 1, axis="ch", ptType="node")
        plate(some, f"note{i}", "bgAccFollowNode1", None, None, "kids", *SOFT, align="l", margin=.25)
    for i, point in points(s, 4):
        point.words(f"part{i}", "node1", None, "self", "round1Rect", .5, rot=(270, 0, 90, 180)[i - 1], margin=.15)
    for i in at:
        lacking(s, i).mark(f"free{i}", FAINT, None, "round1Rect", .5, rot=(270, 0, 90, 180)[i - 1])
    s.mark("core", "fgAcc1", None, "ellipse")
    s.mark("turn1", "sibTrans2D1", None, "circularArrow", .09, 14, 330, 195, .13)
    s.mark("turn2", "fgSibTrans2D1", None, "circularArrow", .09, 14, 150, 15, .13)


@recipe("arrow3")
def seesaw(s):
    """One side goes down and lifts the other."""
    begin(s)
    stage(s, 2, lambda n: [*fonts([f"text{i}" for i in range(1, n + 1)]), *box("text1", 0, .16, .25, .6), *(box("text2", .75, .04, .25, .6) if n > 1 else []),
                           *centered("push", .335, .42, .12, .52), *(centered("lift", .665, .32, .12, .52) if n > 1 else []),
                           *slanted("beam", .5, .765, 1.15, .035, 9, 2.2), *centered("foot", .5, .89, .1, .2)], ar=2.2)
    s.mark("foot", "bgShp", None, "triangle")
    s.mark("beam", "sibTrans2D1", None, "roundRect", .5, rot=351)
    for i, point in points(s, 2):
        point.mark("push" if i == 1 else "lift", "node1", None, "downArrow" if i == 1 else "upArrow", .5, .5)
        point.words(f"text{i}", "revTx", None, "all", margin=.1)


@recipe("arrow4")
def up_and_down(s):
    """Two cards one below the other, the arrow of the first points up and that of the second down."""
    begin(s)

    def place(n):
        y = [.27] if n == 1 else [.02, .52]
        out = fonts([f"text{i}" for i in range(1, n + 1)])
        for i in range(1, n + 1):
            left = i == 1
            out += box(f"card{i}", .09 if left else 0, y[i - 1], .91, .46) + box(f"text{i}", .2 if left else .02, y[i - 1], .78, .46) + box(f"way{i}", 0 if left else .81, y[i - 1] - .02, .19, .5)
        return out
    stage(s, 2, place, ar=1.9)
    for i, point in points(s, 2):
        point.mark(f"card{i}", "bgAccFollowNode1", None, *LEAF)
        point.mark(f"way{i}", "node1", None, "upArrow" if i == 1 else "downArrow", .5, .5)
        point.words(f"text{i}", "revTx", None, "all", margin=.2)


@recipe("arrow6")
def two_heads(s):
    begin(s)
    stage(s, 2, lambda n: [*fonts([f"side{i}" for i in range(1, n + 1)]), "band.w = w", "band.h = h", *box("side1", .12, .22, .365, .56), *(box("side2", .515, .22, .365, .56) if n > 1 else []),
                           *box("line", .498, .28, .004, .44)], ar=2.5)
    s.mark("band", "node1", None, "leftRightArrow", .62, .42)
    s.mark("line", "bgAcc1", None)
    for i, point in points(s, 2):
        point.words(f"side{i}", "node1", None, "all", hidden=True, margin=.15)


@recipe("balance1")
def scales(s):
    """A pair of scales: the title is the pan, the subpoints lie on it as weights, and the heavier side hangs lower."""
    begin(s)
    AR = 1.5; ARM = .3

    def place(tilt):
        out = [*fonts(["pan1", "pan2"], 40), *fonts([f"load{i}{k}" for i in (1, 2) for k in range(1, 5)], 30),
               *box("post", .49, .1, .02, .85), *box("base", .36, .94, .28, .06), *centered("knob", .5, .1, .06 / AR * 1.5, .09)]
        for i, x in ((1, .5 - ARM * cos(tilt * pi / 180)), (2, .5 + ARM * cos(tilt * pi / 180))):
            low = (1 if i == 1 else -1) * ARM * sin(tilt * pi / 180) * AR; top = .1 + low
            out += box(f"rope{i}", x - .17, top, .34, .62) + box(f"pan{i}", x - .185, top + .62, .37, .15)
            for k in range(1, 5):
                out += box(f"load{i}{k}", x - .115, top + .62 - .117 * k, .23, .112)
        return out
    first = s.choose()
    for a in range(5):
        side = first.when("cnt", "equ", a, axis="ch ch", ptType="node node", st="1 1", cnt="1 0") if a < 4 else first.other()
        second = side.choose()
        cases = ([(second.when("cnt", "lt", a, axis="ch ch", ptType="node node", st="2 1", cnt="1 0"), 7, "L")] if a else [])
        if a < 4:
            cases += [(second.when("cnt", "equ", a, axis="ch ch", ptType="node node", st="2 1", cnt="1 0"), 0, "M"), (second.other(), -7, "R")]
        else:
            cases += [(second.other(), 0, "M")]
        for branch, tilt, name in cases:
            branch.alg("composite", ar=AR); branch.let(*place(tilt), *slanted(f"beam{a}{name}", .5, .1, (2 * ARM + .02) * AR, .03, tilt, AR))
            branch.mark(f"beam{a}{name}", "sibTrans2D1", None, "roundRect", .5, rot=(360 - tilt) % 360)
    s.mark("post", "fgSibTrans2D1", None); s.mark("base", "bgSibTrans2D1", None, "round2SameRect", .5, 0); s.mark("knob", "node0", None, "ellipse")
    for i, point in points(s, 2):
        point.mark(f"rope{i}", "sibTrans1D1", None, "triangle")
        point.words(f"pan{i}", "node0", None, "self", "round2SameRect", 0, .5, margin=.1)
        for k in range(1, 5):
            point.each(st=k, cnt=1, name="load").words(f"load{i}{k}", "node1", None, "all", *SOFT, margin=.05)


@recipe("OpposingIdeas")
def opposing(s):
    """Two halves of a field; the arrows at its sides run against each other and carry the titles."""
    begin(s)
    for branch, long in zip(s.kids(top=True), (True, False)):
        branch.alg("composite", ar=2)
        branch.let(*box("field", .13, .08, .74, .84), *box("middle", .4985, .16, .003, .68))
        names = ("title", "body") if long else ("way", "word")
        for i in (1, 2):
            branch.let(*box(f"{names[0]}{i}", 0 if i == 1 else .885, 0, .115, 1), *box(f"{names[1]}{i}", .145 if i == 1 else .505, .1, .35, .8))
        branch.let(*(fonts(["title1", "title2"], 40) + fonts(["body1", "body2"]) if long else fonts(["word1", "word2"])))
    s.mark("field", "bgAccFollowNode1", None, *SOFT); s.mark("middle", "sibTrans2D1", None)
    for i, point in points(s, 2):
        long, short = point.when("cnt", "gte", 1, axis="root ch ch", ptType="all node node")
        turn = 270 if i == 1 else 90
        long.words(f"title{i}", "node1", None, "self", "rightArrow", .62, .6, rot=turn, upright="none", margin=.1)
        long.words(f"body{i}", "revTx", None, "kids", align="l")
        short.mark(f"way{i}", "node1", None, "rightArrow", .62, .6, rot=turn)
        short.words(f"word{i}", "revTx", None, "self")


@recipe("PlusandMinus")
def for_and_against(s):
    begin(s)
    for branch, long in zip(s.kids(top=True), (True, False)):
        branch.alg("composite", ar=1.7)
        branch.let(*fonts(["title1", "title2"]), *(fonts(["body1", "body2"], within=["title1", "title2"]) if long else []))
        for i, x in ((1, 0), (2, .51)):
            branch.let(*box(f"field{i}", x + .03, .12, .46, .88), *centered(f"round{i}", x + .075, .13, .15, .255), *centered(f"sign{i}", x + .075, .13, .11, .187))
            branch.let(*(box(f"title{i}", x + .16, .14, .32, .18) + box(f"body{i}", x + .05, .33, .42, .64) if long else box(f"title{i}", x + .05, .27, .42, .66)))
    for i, point in points(s, 2):
        point.mark(f"field{i}", "bgAccFollowNode1", None, *LEAF)
        point.mark(f"round{i}", "node1", None, "ellipse")
        point.mark(f"sign{i}", "fgAcc1", None, "mathPlus" if i == 1 else "mathMinus", .2)
        point.words(f"title{i}", "revTx", None, "self", margin=.1)
        some, _ = point.when("cnt", "gte", 1, axis="ch", ptType="node")
        some.words(f"body{i}", "revTx", None, "kids", align="l", margin=.1)


@recipe("ReverseList")
def change_places(s):
    begin(s)
    stage(s, 2, lambda n: [*fonts([f"card{i}" for i in range(1, n + 1)]), *(box("card1", .15, .1, .7, .8) if n == 1 else [
        *box("card1", 0, .19, .49, .62), *box("card2", .51, .19, .49, .62), *box("over", .2, 0, .6, .17), *box("under", .2, .83, .6, .17)])], ar=1.25)
    for i, point in points(s, 2):
        point.words(f"card{i}", "node1", None, "all", *tilted_leaf(i))
    both, _ = s.when("cnt", "gte", 2, axis="ch", ptType="node")
    both.mark("over", "sibTrans2D1", None, "curvedDownArrow", .28, .6, .4); both.mark("under", "sibTrans2D1", None, "curvedDownArrow", .28, .6, .4, rot=180)


@recipe("equation1")
def sum_in_a_row(s):
    begin(s); s.let("*@node.font == 65")
    towards(s, "lin", {"linDir": "fromL"}, {"linDir": "fromR"}, fallback="2D")
    s.let("part.w = w", "part.h = part.w", "result.w = part.w", "result.h = part.w", "plus.w = .36 part.w", "plus.h = .36 part.w", "equals.w = .36 part.w", "equals.h = .36 part.w")
    each = s.each()
    last, before = each.when("revPos", "equ", 1, axis="self", ptType="node")
    last.words("result", "node1", None, "all", *LEAF, margin=.1); before.words("part", "node1", None, "all", "ellipse", margin=.1)
    behind = each.each("followSib", "sibTrans", cnt=1)
    last, before = behind.when("cnt", "equ", 0, axis="followSib", ptType="sibTrans")
    last.mark("equals", "sibTrans2D1", None, "mathEqual"); before.mark("plus", "sibTrans2D1", None, "mathPlus")


@recipe("equation2")
def sum_in_a_column(s):
    """The parts below one another, their sum beside them, twice as large."""
    begin(s); AR = 1.8

    def place(n):
        k = n - 1; out = ["*result.font == 65", *(fonts([f"part{i}" for i in range(1, n)]) if k else [])]
        if not k:
            return out + centered("result", .5, .5, .9 / AR, .9)
        d = min(.56, .998 / (k + .42 * (k - 1))); step = 1.42 * d; big = .72
        left = (AR - max(d, .3) - big - .42) / 2 + max(d, .3) / 2
        for i in range(k):
            y = .5 + (i - (k - 1) / 2) * step
            out += centered(f"part{i+1}", left / AR, y, d / AR, d)
            if i < k - 1:
                out += centered(f"plus{i+1}", left / AR, y + step / 2, .4 * d / AR, .4 * d)
        x = left + max(d, .3) / 2
        return out + centered("way", (x + .21) / AR, .5, .28 / AR, .26) + centered("result", (x + .42 + big / 2) / AR, .5, big / AR, big)
    stage(s, 10, place, ar=AR)
    for i, point in points(s, 9):
        point.when("revPos", "gte", 2, axis="self", ptType="node")[0].words(f"part{i}", "node1", None, "all", "ellipse", margin=.08)
        if i < 9:
            point.when("revPos", "gte", 3, axis="self", ptType="node")[0].mark(f"plus{i}", "sibTrans2D1", None, "mathPlus")
    s.when("cnt", "gte", 2, axis="ch", ptType="node")[0].mark("way", "sibTrans2D1", None, "rightArrow", .5, .5)
    s.each(st=-1, cnt=1).words("result", "node1", None, "all", *LEAF, margin=.1)


@recipe("funnel1")
def funnel(s):
    """Up to three points fall into a funnel, the last one, at most the fourth, is what comes out of it."""
    begin(s); AR = 1.25
    spots = {0: [], 1: [(.5, .19, .37)], 2: [(.34, .185, .35), (.66, .205, .35)], 3: [(.23, .2, .31), (.5, .165, .31), (.77, .2, .31)]}

    def place(n):
        out = [f"*result{n}.font == 50", *box(f"result{n}", .13, .75, .74, .25), *box("cone", .08, .335, .84, .25), *box("neck", .42, .58, .16, .06), *box("drop", .435, .65, .13, .09)]
        if n > 1:
            out += fonts([f"ball{i}" for i in range(1, n)])
        for i, (x, y, d) in enumerate(spots[n - 1], 1):
            out += centered(f"ball{i}", x, y, d / AR, d)
        return out
    stage(s, 4, place, ar=AR)
    for i, point in points(s, 3):
        point.when("cnt", "gte", 1, axis="followSib", ptType="node")[0].words(f"ball{i}", "node1", None, "all", "ellipse", margin=.05)
    s.mark("cone", "trAlignAcc1", None, "trapezoid", 1.03, rot=180); s.mark("neck", "alignAcc1", None)
    s.mark("drop", "sibTrans2D1", None, "downArrow", .5, .5)
    pick = s.choose()
    for n in range(1, 5):
        branch = pick.count(n) if n < 4 else pick.other()
        branch.each(st=n, cnt=1).words(f"result{n}", "lnNode1", None, "all", *LEAF, margin=.1)


@recipe("gear1")
def gears(s):
    """Up to three wheels whose teeth meet, each with an arrow the way it turns."""
    begin(s)
    wheels = {1: [(.5, .5, .8)], 2: [(.0, .0, .62), (.5, -.2, .46)], 3: [(.0, .0, .62), (.52, -.17, .46), (-.1, -.485, .37)]}
    free = {1: [[(130, 230)]], 2: [], 3: []}

    def place(n, wide):
        ar = 2.1 if wide else 1.4
        spots = wheels[n]; rim = .07
        left = min(x - d / 2 - rim for x, y, d in spots); right = max(x + d / 2 + rim for x, y, d in spots)
        top = min(y - d / 2 - rim for x, y, d in spots); bottom = max(y + d / 2 + rim for x, y, d in spots)
        room = 1.35 if wide else 1.38
        k = min(room / (right - left), .99 / (bottom - top)); out = fonts([f"wheel{i}" for i in range(1, n + 1)])
        ox = ar / 2 - k * (left + right) / 2; oy = .5 - k * (top + bottom) / 2
        for i, (x, y, d) in enumerate(spots, 1):
            X, Y, D = ox + k * x, oy + k * y, k * d
            out += centered(f"wheel{i}", X / ar, Y, D / ar, D) + centered(f"turn{i}", X / ar, Y, (D + 2 * rim * k) / ar, D + 2 * rim * k)
            if wide:
                w, h = .62, .3
                cx, cy = {1: (X - D * .62 - .12, min(Y + D * .3, 1 - h / 2)), 2: (X + D * .75 + .2, Y + .02), 3: (X - D * .5 - .3, max(Y, h / 2))}[i] if n > 1 else (X + D * .6 + .2, Y)
                cx = min(max(cx, w / 2), ar - w / 2)
                out += box(f"note{i}", (cx - w / 2) / ar, cy - h / 2, w / ar, h)
        if wide:
            out += fonts([f"note{i}" for i in range(1, n + 1)], 30)
        return out
    for branch, wide in zip(s.kids(top=True), (True, False)):
        stage(branch, 3, lambda n: place(n, wide), ar=2.1 if wide else 1.4)
    for i, point in points(s, 3):
        point.mark(f"turn{i}", "sibTrans2D1", None, *((("circularArrow", .05, 9, 215, 100, .075), ("leftCircularArrow", .05, 9, 325, 80, .075), ("circularArrow", .06, 11, 40, 260, .085))[i - 1]))
        point.words(f"wheel{i}", "node1", None, "self", ("gear9", "gear6", "gear6")[i - 1], margin=.05)
    for i, point in points(s, 3):
        some, _ = point.when("cnt", "gte", 1, axis="ch", ptType="node")
        some.words(f"note{i}", "fgAcc1", None, "kids", *SOFT, align="l", margin=.15)


def alone(n, i, r, d):
    """The largest place for words in circle i of n round a middle (r from it, d wide) that no other circle covers."""
    middles = [(r * cos(2 * pi * k / n - pi / 2), r * sin(2 * pi * k / n - pi / 2)) for k in range(n)]
    cx, cy = middles[i]; best = (0, None)
    for step in range(41):
        x, y = (c * (1 + step / 40 * d / 2 / r) for c in (cx, cy))
        for ratio in (1, 1.2, 1.4, 1.6, 1.8, 2, 2.2):
            low, high = 0, d
            for _ in range(20):
                h = (low + high) / 2; w = ratio * h
                inside = hypot(abs(x - cx) + w / 2, abs(y - cy) + h / 2) <= d / 2
                free = all(hypot(max(abs(x - a) - w / 2, 0), max(abs(y - b) - h / 2, 0)) >= d / 2 for k, (a, b) in enumerate(middles) if k != i)
                low, high = (h, high) if inside and free else (low, h)
            # Words need width more than height.
            worth = (ratio * low) ** .6 * low ** .4
            if worth > best[0]:
                best = worth, (x - ratio * low / 2, y - low / 2, ratio * low, low)
    return best[1]


@recipe("venn1")
def sets(s):
    """Up to four sets carry their words themselves, more have them outside."""
    begin(s); MORE = 1.9

    def place(n):
        out = fonts([f"set{i}" for i in range(1, n + 1)])
        if n < 3:
            for i, x in enumerate([0] if n == 1 else [0, .4], 1):
                w = 1 if n == 1 else .6
                out += box(f"set{i}Plate", x, 0, w, 1) + (box(f"set{i}", .15, .15, .7, .7) if n == 1 else box(f"set{i}", .07 if i == 1 else .61, .2, .32, .6))
            return out
        if n < 5:
            r, d = .235, .53
            for i in range(n):
                a = 2 * pi * i / n - pi / 2; x, y, w, h = alone(n, i, r, d)
                out += centered(f"set{i+1}Plate", .5 + r * cos(a), .5 + r * sin(a), d, d) + box(f"set{i+1}", .5 + x, .5 + y, w, h)
            return out
        whole = .7; d = whole * .52; r = (whole - d) / 2; w, h = .46, .135
        for i in range(n):
            a = 2 * pi * i / n - pi / 2; t = 0
            out += centered(f"set{i+1}Plate", .5 + r * cos(a) / MORE, .5 + r * sin(a), d / MORE, d)
            # As near to the circles as the middle of the box can stand without touching them.
            while hypot(max(abs(t * cos(a)) - .36 * w, 0), max(abs(t * sin(a)) - h / 2, 0)) < whole / 2 + .008:
                t += .001
            out += centered(f"set{i+1}", .5 + t * cos(a) / MORE, min(max(.5 + t * sin(a), h / 2), 1 - h / 2), w / MORE, h)
        return out
    stage(s, 7, place, ar=lambda n: 1 / .6 if n == 2 else 1 if n < 5 else MORE)
    for i, point in points(s, 7):
        plate(point, f"set{i}", "vennNode1", None, None, "all", "ellipse", margin=.05)


@recipe("venn2")
def nested(s):
    """Circles that stand on the same point, each inside the one before; the words stand in the part that stays free."""
    begin(s)

    def place(n):
        step = min(.28, .72 / max(n - 1, 1)); out = fonts([f"text{i}" for i in range(1, n + 1)])
        for i in range(n):
            d = 1 - i * step
            out += [f"ring{i+1}.cx = .5 w", f"ring{i+1}.b = h", f"ring{i+1}.w = {d:.4f} w", f"ring{i+1}.h = {d:.4f} h"]
            if i == n - 1:
                out += centered(f"text{i+1}", .5, 1 - d / 2, d * .72, d * .6)
            else:
                lower = step * .3; wide = 2 * sqrt(lower * d - lower * lower)
                out += box(f"text{i+1}", .5 - wide / 2, i * step + lower * .8, wide, step - lower * .8)
        return out
    stage(s, 7, place, ar=1)
    for i, point in points(s, 7):
        point.mark(f"ring{i}", "node1", None, "ellipse")
        point.words(f"text{i}", "node1", None, "all", hidden=True, margin=.02, kids="ctr")


@recipe("venn3")
def chain_of_sets(s):
    begin(s); sizes(s, "words")
    flow = row(s, ratio=1, gap=-.2)
    unit = flow.card()
    plate(unit, "words", "vennNode1", (0, 0, 1, 1), (.215, .2, .57, .6), "all", "ellipse", margin=.03)
    flow.close()


@recipe("target1")
def rings(s):
    """The first point is the middle. A line leads from every ring to its words, level where the ring reaches that high."""
    begin(s); AR = 1.7; DOT = .026

    def place(n):
        out = fonts([f"note{i}" for i in range(1, n + 1)])
        for i in range(n):
            d = .96 * (i + 1) / n; middle = 0 if i == 0 else .96 * (i + .5) / n / 2; y = (i + .5) / n; up = y - .5
            if abs(up) < .96 * middle:
                x = sqrt(middle ** 2 - up ** 2)
            else:
                x, up = middle * cos(pi / 4), -middle * sin(pi / 4)
            out += centered(f"ring{i+1}", .5 / AR, .5, d / AR, d)
            out += centered(f"dot{i+1}", (.5 + x) / AR, .5 + up, DOT / AR, DOT)
            out += box(f"lead{i+1}", (.5 + x) / AR, y, (.63 - x) / AR, .5 + up - y) + box(f"note{i+1}", 1.14 / AR, y - .46 / n, 1 - 1.14 / AR, .92 / n)
        return out
    stage(s, 5, place, ar=AR)
    for i, point in points(s, 5):
        point.mark(f"ring{i}", "lnNode1", None, "ellipse", zOrderOff=-2 * (i - 1) if i > 1 else None)
    for i, point in points(s, 5):
        # The lines that do not run level rise: a line turned by a quarter.
        point.mark(f"lead{i}", "callout", None, "line", rot=90 if i < 3 else None)
        point.mark(f"dot{i}", "fgAcc1", None, "ellipse")
        point.words(f"note{i}", "revTx", None, "all", align="l", margin=.1)


@recipe("target2")
def frames(s):
    """Frames within frames; the subpoints of each stand at its side, those of the last one below its title."""
    begin(s); AR = 1.75; GAP = .025

    def place(n, wide):
        head = {1: .2, 2: .18, 3: .16}[n]; side = {1: 0, 2: .3, 3: .22}[n] if wide else 0
        x, y, w, h = 0, 0, 1, 1; out = fonts([f"head{i}" for i in range(1, n + 1)])
        if wide:
            out += fonts(["*item"], 40) if False else ["*item1.font == 50", "*item2.font == *item1.font", "*item3.font == *item1.font", "*item1.font <= *head1.font"]
        for i in range(1, n + 1):
            out += box(f"frame{i}", x, y, w, h)
            last = i == n; tall = h - GAP if last and not wide else head
            out += box(f"head{i}", x + GAP / 2, y + GAP / 2, w - GAP, tall)
            if wide:
                out += box(f"list{i}", x + GAP, y + head + GAP, w - 2 * GAP if last else side - GAP, h - head - 2.6 * GAP)
            x, y, w, h = x + (side + GAP if wide else GAP), y + head + GAP, w - (side if wide else 0) - 2 * GAP, h - head - 2.6 * GAP
        return out
    for branch, wide in zip(s.kids(top=True), (True, False)):
        stage(branch, 3, lambda n: place(n, wide), ar=AR)
    for i, point in points(s, 3):
        point.mark(f"frame{i}", "node1", None, *SOFT)
        point.words(f"head{i}", "node1", None, "self", hidden=True, align="l", margin=.15)
        some, _ = point.when("cnt", "gte", 1, axis="ch", ptType="node")
        stack = some.node(f"list{i}").alg("lin", linDir="fromT").shape().shows()
        stack.let(f"item{i}.w = w", f"item{i}.h = h", f"space{i}.h = .12 item{i}.h")
        each = stack.each()
        each.words(f"item{i}", "fgAcc1", None, "all", *SOFT, margin=.1)
        each.each("followSib", "sibTrans", cnt=1).node(f"space{i}").alg("sp").shape().shows()


@recipe("target3")
def rows_of_rings(s):
    """Circles that stand on the same point: a row with title and subpoints begins at the top of each."""
    begin(s); AR = 1.9

    def place(n, wide):
        out = fonts([f"head{i}" for i in range(1, n + 1)]) + (fonts([f"body{i}" for i in range(1, n + 1)], within=[f"head{i}" for i in range(1, n + 1)]) if wide else [])
        for i in range(n):
            d = (n - i) / n; y = i / n
            out += [f"ring{i+1}.cx = {.5 / AR:.4f} w", f"ring{i+1}.b = h", f"ring{i+1}.w = {d / AR:.4f} w", f"ring{i+1}.h = {d:.4f} h"]
            out += box(f"line{i+1}", .5 / AR, y, 1 - .5 / AR, .006)
            out += box(f"head{i+1}", 1.03 / AR, y + .01, (.36 if wide else 1) * (1 - 1.03 / AR), 1 / n - .02)
            if wide:
                x = 1.03 / AR + .37 * (1 - 1.03 / AR); out += box(f"body{i+1}", x, y + .01, 1 - x, 1 / n - .02)
        return out
    for branch, wide in zip(s.kids(top=True), (True, False)):
        stage(branch, 7, lambda n: place(n, wide), ar=AR)
    for i, point in points(s, 7):
        point.mark(f"line{i}", "alignNode1", None)
        point.mark(f"ring{i}", "node1", None, "ellipse")
    for i, point in points(s, 7):
        point.words(f"head{i}", "revTx", None, "self", align="l", margin=.1)
        some, _ = point.when("cnt", "gte", 1, axis="ch", ptType="node")
        some.words(f"body{i}", "revTx", None, "kids", align="l", margin=.1)


def four(s, name, x, y, w, h, gap_x, gap_y):
    """The places of four cards in two rows."""
    return [size for i in range(4) for size in box(f"{name}{i+1}", x + (i % 2) * (w + gap_x), y + (i // 2) * (h + gap_y), w, h)]


CORNERS = {1: LEAF, 2: ("round2DiagRect", 0, LEAF[1]), 3: ("round2DiagRect", 0, LEAF[1]), 4: LEAF}


@recipe("matrix1")
def fields(s):
    """The first point is the middle of its first four subpoints."""
    begin(s); s.alg("composite", ar=1.7)
    s.let(*(four(s, "field", 0, 0, .492, .486, .016, .028) + four(s, "free", 0, 0, .492, .486, .016, .028)), *fonts([f"field{i}" for i in range(1, 5)]), *centered("middle", .5, .5, .3, .24), "*middle.font == 50")
    first = s.each(cnt=1)
    for i in range(1, 5):
        first.each(st=i, cnt=1, name="point").words(f"field{i}", "node1", None, "all", *CORNERS[i], kidsanchor="mid")
    for i in range(1, 5):
        lacking(s, i, axis="ch ch", ptType="node node", st="1 1", cnt="1 0").mark(f"free{i}", FAINT, None, *CORNERS[i])
    first = s.each(cnt=1, name="middle")
    first.words("middle", "fgAcc1", None, "self", *SOFT, margin=.1)


def four_cards(s, x, y, w, h, gap_x, gap_y):
    s.let(*four(s, "card", x, y, w, h, gap_x, gap_y), *four(s, "free", x, y, w, h, gap_x, gap_y), *fonts([f"card{i}" for i in range(1, 5)]))
    for i, point in points(s, 4):
        point.words(f"card{i}", "node1", None, "all", *CORNERS[i], margin=.2)
    for i in range(1, 5):
        lacking(s, i).mark(f"free{i}", "bgAcc1", None, *CORNERS[i])


@recipe("matrix2")
def axes(s):
    begin(s); s.alg("composite", ar=1.6)
    s.mark("across", "sibTrans2D1", (0, .47, 1, .06), "leftRightArrow", .24, .7); s.mark("up", "fgSibTrans2D1", (.48125, 0, .0375, 1), "upDownArrow", .24, .7)
    four_cards(s, .06, .05, .405, .39, .07, .12)


@recipe("matrix3")
def diamond(s):
    begin(s); s.alg("composite", ar=1.45)
    s.mark("ground", "bgShp", FULL, "diamond")
    four_cards(s, .1, .12, .39, .37, .02, .02)


def layers(s, up):
    """Layers of a triangle; beside every one that has subpoints a card with them."""
    s.vars(dir=None, animLvl="lvl", resizeHandles="exact")
    way = "fromB" if up else "fromT"
    towards(s, "pyra", {"linDir": way, "txDir": "fromT", "pyraAcctPos": "aft"}, {"linDir": way, "txDir": "fromT", "pyraAcctPos": "bef"},
            pyraAcctTxMar="step", pyraAcctBkgdNode="note", pyraAcctTxNode="notetext", pyraLvlNode="level")
    s.shape().shows()
    some, none = s.kids(top=True)
    some.let("pyraAcctRatio = .36", "*words.font == 65", "*notetext.font == 65", "*notetext.font <= *words.font")
    none.let("pyraAcctRatio", "*words.font == 65")
    tier = s.each().node("tier").alg("composite", horzAlign="none").shape().shows()
    has, _ = tier.when("cnt", "gte", 1, axis="ch", ptType="node")
    has.node("note", "trAlignAcc1").alg("sp").shape("nonIsoscelesTrapezoid").shows("des", "node")
    has.words("notetext", "trAlignAcc1", None, "kids", "nonIsoscelesTrapezoid", hidden=True, align="l", margin=.15)
    # The words of the layer in the tip stand where it is wide enough.
    for branch, tip in zip(tier.when("pos" if up else "revPos", "equ", 1, axis="self", ptType="node"), (True, False)):
        branch.let(*(f"{name}.{size}" for name in ("note", "notetext", "level") for size in ("cx = 1", "cy = 1", "w = 1", "h = 1")), "words.cx = level.cx", "words.cy = level.cy",
                   *(("words.w = .62 level.w", "words.h = .5 level.h", f"words.dy = {'.16' if up else '-.16'} level.h") if tip else ("words.w = .7 level.w", "words.h = level.h")))
    tier.node("level", "node1").alg("sp").shape("trapezoid").shows("self")
    tier.words("words", "node1", None, "self", "rect", hidden=True, margin=.1)


@recipe("pyramid1", "pyramid3")
def pyramid(s, key):
    layers(s, key == "pyramid1")


@recipe("pyramid2")
def list_on_triangle(s):
    begin(s); s.alg("composite", ar=1.35)
    s.let(*fonts(["card"]))
    s.mark("ground", "bgShp", (0, 0, .8, 1), "triangle")
    stack = s.node("cards").alg("lin", linDir="fromT").shape().shows(); s.place("cards", (.36, .08, .64, .84))
    stack.let("card.w = w", "card.h = h", "gap.h = .14 card.h")
    each = stack.each()
    each.words("card", "node1", None, "all", *LEAF)
    each.each("followSib", "sibTrans", cnt=1).node("gap").alg("sp").shape().shows()


@recipe("pyramid4")
def small_triangles(s):
    """One, four, nine or sixteen triangles of the same size."""
    begin(s)
    pick = s.choose()
    for rows in (1, 2, 3, 4):
        branch = pick.when("cnt", "lte", rows * rows, axis="ch", ptType="node") if rows < 4 else pick.other()
        branch.alg("composite", ar=1.25)
        branch.let(*fonts([f"part{i}" for i in range(1, rows * rows + 1)]))
        for i in range(1, rows * rows + 1):
            r = ceil(sqrt(i)) - 1; at = i - r * r - 1
            for name in (f"part{i}", f"free{i}")[:2 if i > (rows - 1) ** 2 + 1 else 1]:
                branch.let(*box(name, .5 - (r + 1) / (2 * rows) + at / (2 * rows) + .004, r / rows + .004, 1 / rows - .008, 1 / rows - .008))
        for i in range(1, rows * rows + 1):
            if i > (rows - 1) ** 2 + 1:
                r = ceil(sqrt(i)) - 1; at = i - r * r - 1
                lacking(branch, i).mark(f"free{i}", FAINT, None, "triangle", rot=180 if at % 2 else None)
    for i, point in points(s, 16):
        r = ceil(sqrt(i)) - 1; at = i - r * r - 1
        point.words(f"part{i}", "node1", None, "all", "triangle", rot=180 if at % 2 else None, margin=.05)
