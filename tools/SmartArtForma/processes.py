"""Processes: one thing after the other."""
from registry import recipe
from flows import *


@recipe("process1")
def process1(s):
    begin(s); sizes(s, "step")
    flow = row(s, "step", ratio=.62, gap=.36, link=arrow())
    flow.words("node1", "all", *LEAF)
    flow.close()


@recipe("process2")
def process2(s):
    begin(s); sizes(s, "step")
    flow = column(s, "step", gap=.5, width=None, link=arrow(thick=1, down=True))
    flow.words("node1", "all", *LEAF).let("w = 1.8 h")
    flow.close()


@recipe("process3")
def process3(s):
    begin(s); sizes(s, "step", "details<step")
    flow = row(s, ratio=1.02, gap=.22, link=arrow(part="step"))
    card = flow.card()
    some, none = card.kids()
    some.place("step", (0, 0, .84, .4)); some.place("details", (.12, .3, .88, .7))
    none.place("step", (0, .3, 1, .4))
    some.words("details", "bgAcc1", None, "kids", *SOFT, align="l", anchor="mid")
    card.words("step", "node1", None, "self", *LEAF)
    flow.close()


@recipe("process4")
def process4(s):
    begin(s); sizes(s, "title", "cell<title")

    def triangle(behind):
        behind.node("link", "sibTrans2D1").alg("sp").shape("flowChartMerge").shows("self").let("w = 2.4 h")
    flow = column(s, "stage", gap=.2, link=triangle)
    stage_ = flow.card()
    has, none = stage_.when("cnt", "gte", 1, axis="ch", ptType="node")
    has.place("title", (0, 0, 1, .54)); has.place("cells", (0, .54, 1, .46))
    cells = has.node("cells"); across(cells); cells.shape().shows(); cells.let("cell.w = w", "cell.h = h")
    cells.each().words("cell", "alignAccFollowNode1", None, "all", "rect")
    none.place("title", FULL)
    stage_.words("title", "node1", None, "self", "round2SameRect", .22, 0)
    flow.close()


@recipe("process5")
def process5(s):
    begin(s); sizes(s, "step")
    flow = grid(s, "step", ratio=.6, gap=.36, turning=True, link=arrow())
    flow.words("node1", "all", *LEAF)
    flow.close()


@recipe("bProcess2")
def bprocess2(s):
    begin(s); sizes(s, "circle")

    def triangle(behind):
        link = behind.node("link", "sibTrans2D1").alg("conn", begPts="auto", endPts="auto", srcNode="circle", dstNode="circle").shape("triangle", rot=90).shows("self")
        link.let("w = h", "connDist", "begPad = .2 connDist", "endPad = .2 connDist")
    flow = grid(s, ratio=1, gap=.24, turning=True, down=True, link=triangle)
    s.let("link.h = .24 card.w")
    card = flow.card()
    first, rest = card.when("pos", "equ", 1, axis="self", ptType="node")
    last, between = rest.when("revPos", "equ", 1, axis="self", ptType="node")
    for branch, place in ((first, FULL), (last, FULL), (between, (.14, .14, .72, .72))):
        branch.place("circle", place); branch.place("canvas", FULL)
    card.node("canvas").alg("sp").shape().shows()
    card.words("circle", "node1", None, "all", "ellipse", margin=.05)
    flow.close()


@recipe("bProcess3")
def bprocess3(s):
    begin(s); sizes(s, "step")
    flow = grid(s, "step", ratio=.6, gap=.23, link=wire(route="bend", start="midR bCtr", stop="midL tCtr"))
    flow.words("node1", "all", *LEAF)
    flow.close()


@recipe("bProcess4")
def bprocess4(s):
    begin(s); sizes(s, "step")

    def bar(behind):
        link = behind.node("link", "bgSibTrans2D1").alg("conn", begPts="ctr", endPts="ctr", begSty="noArr", endSty="noArr").shape("conn", zOrderOff=-2).shows("self")
        link.let("begPad", "endPad")
    flow = grid(s, "step", ratio=.6, gap=.25, turning=True, down=True, link=bar)
    s.let("link.h = .12 step.w")
    flow.words("node1", "all", *LEAF)
    flow.close()


@recipe("chevron1")
def chevron1(s):
    begin(s); sizes(s, "title", "body<title*.8")
    flow = row(s, gap=-.1)
    card = flow.card()
    some, none = card.kids()
    some.let("title.w = w", "title.h = .4 w", "title.t = .1 h", "body.t = title.b", "body.l = .06 w", "body.w = .78 w", "body.h = .5 h")
    some.words("body", "revTx", None, "kids", align="l", anchor="t")
    none.let("title.w = w", "title.h = .4 w", "title.cy = .5 h")
    card.words("title", "node1", None, "self", "chevron", .3, margins=TIGHT)
    flow.close()


@recipe("chevron2")
def chevron2(s):
    begin(s); sizes(s, "title", "body<title")
    flow = column(s, gap=-.2)
    card = flow.card()
    some, none = card.kids()
    some.let("title.w = .82 h", "title.h = h", "body.l = .9 h", "body.r = w", "body.h = .7 h")
    some.words("body", "bgAcc1", None, "kids", *SOFT, align="l")
    none.let("title.w = .82 h", "title.h = h", "title.cx = .5 w")
    card.words("title", "alignNode1", None, "self", "chevron", .3, rot=90, margins=TIGHT)
    flow.close()


@recipe("hChevron3")
def hchevron3(s):
    begin(s); sizes(s, "step")
    s.let("first.w = w", "step.w = first.w", "gap.w = -.1 first.w", "@node.font == 65")
    towards(s, "lin", {"linDir": "fromL"}, {"linDir": "fromR"})
    loop = s.each()
    head, rest = loop.when("pos", "equ", 1, axis="self", ptType="node")
    head.words("first", "node1", None, "all", "homePlate", .3, margins=TIGHT).let("h = .42 w")
    rest.words("step", "node1", None, "all", "chevron", .3, margins=TIGHT).let("h = .42 w")
    loop.each("followSib", "sibTrans", cnt=1).node("gap").alg("sp").shape().shows()


@recipe("hProcess3")
def hprocess3(s):
    begin(s); s.alg("composite")
    some, none = s.when("cnt", "gte", 1, axis="ch ch", ptType="node node")
    line = ["line.l = .03 w", "line.w = .85 w", "*title.font == 65"]
    some.let("arrow.w = w", "arrow.h = .46 h", "line.t = .115 h", "line.h = .885 h", *line, "*body.font == 52", "*body.font <= .8 *title.font")
    none.let("arrow.w = w", "arrow.h = .6 h", "arrow.cy = .5 h", "line.cy = .5 h", "line.h = .3 h", *line)
    s.mark("arrow", "node1", None, "rightArrow", .5, .5)
    line = s.node("line"); line.shape().shows()
    flow = row(line, gap=.04)
    card = flow.card()
    some, none = card.kids()
    some.place("title", (0, 0, 1, .26)); some.place("body", (0, .38, 1, .62))
    some.words("body", "revTx", None, "kids", align="l", anchor="t")
    none.place("title", FULL)
    card.words("title", "node1", None, "self", hidden=True)
    flow.close()


@recipe("hProcess4")
def hprocess4(s):
    begin(s); sizes(s, "low", "lone")
    s.let("*high.font == *low.font", "*lowBody.font == 65", "*highBody.font == *lowBody.font")
    flow = row(s, ratio=1.05, gap=.3, link=arrow(part="canvas", thick=.9))
    card = flow.card(canvas=True)
    some, none = card.kids()
    for branch, name, y, room in zip(some.when("posOdd", "equ", 1, axis="self", ptType="node"), ("low", "high"), (.72, .02), (.17, .29)):
        plate(branch, name + "Body", "bgAcc1", (0, .15, 1, .7), (.03, room, .94, .54), "kids", *SOFT, align="l", margins=TIGHT, frame=card)
        card.place(name, (.12, y, .76, .26))
        branch.words(name, "node1", None, "self", "roundRect", .25)
    card.place("lone", (0, .28, 1, .44))
    none.words("lone", "node1", None, "self", "roundRect", .25)
    flow.close()


@recipe("hProcess6")
def hprocess6(s):
    begin(s); sizes(s, "title", "body<title")
    flow = row(s, ratio=.72, gap=.06)
    card = flow.card(canvas=True)
    plate(card, "body", "bgAccFollowNode1", (.17, .04, .83, .92), (.42, .2, .46, .6), "kids", "rightArrow", .7, .28, align="l", margins=TIGHT)
    card.words("title", "node1", "cx = .2 w, cy = .5 h, w = .4 w, h = .4 w", "self", "ellipse", margin=.05)
    flow.close()


@recipe("hProcess7")
def hprocess7(s):
    begin(s); sizes(s, "title", "body<title")

    def triangle(behind):
        behind.node("link", "sibTrans2D1").alg("sp").shape("triangle", rot=90).shows("self").let("h = 1.7 w")
    flow = row(s, ratio=1.1, gap=.1, link=triangle)
    card = flow.card()
    card.words("body", "alignAccFollowNode1", (.22, 0, .78, 1), "kids", "rect", align="l", anchor="t")
    upright(card, "title", "alignNode1", (0, 0, .22, 1), "self")
    flow.close()


@recipe("hProcess9")
def hprocess9(s):
    begin(s); s.alg("composite"); s.let("band.w = w", "band.h = h", "line.cx = .46 w", "line.cy = .5 h", "line.w = .9 w", "line.h = .44 h", "*step.font == 65")
    s.mark("band", "bgShp", None, "rightArrow", .7, .35)
    line = s.node("line"); line.shape().shows()
    flow = row(line, "step", gap=.08)
    flow.words("node1", "all", *LEAF)
    flow.close()


@recipe("hProcess10")
def hprocess10(s):
    begin(s); sizes(s, "text")
    flow = row(s, ratio=1.05, gap=.3, link=arrow(part="photo", thick=.62, pad=.28))
    card = flow.card()
    card.photo("photo", (0, 0, .82, .66), *SOFT, label="bgImgPlace1")
    card.words("text", "node1", (.18, .48, .82, .52), "all", *LEAF)
    flow.close()


@recipe("lProcess1")
def lprocess1(s):
    begin(s); sizes(s, "head", "link<head")
    across(s, nodeVertAlign="t")
    s.let("chain.w = w", "chain.h = h", "gap.w = .12 chain.w", "*head.w = chain.w", "*head.h = .21 chain.h", "*head.h ==", "*link.w = chain.w", "*link.h = .21 chain.h", "*link.h ==",
          "*down.w = .2 chain.w", "*down.h = .08 chain.h", "*down.h ==")
    loop = s.each()
    chain = loop.node("chain").alg("lin", linDir="fromT", vertAlign="t").shape().shows()
    chain.words("head", "node1", None, "self", *LEAF)
    child = chain.each()
    child.node("down", "sibTrans2D1").alg("sp").shape("flowChartMerge").shows()
    child.words("link", "alignAccFollowNode1", None, "all", *LEAF)
    loop.each("followSib", "sibTrans", cnt=1).node("gap").alg("sp").shape().shows()


@recipe("lProcess3")
def lprocess3(s):
    """A row of arrows per point. The rows' height goes by their number: Office fits the words of a row before a column
    of rows would shrink it."""
    begin(s)
    pick = s.choose()
    for n in (*range(1, 11), None):
        branch = pick.count(n) if n else pick.other()
        high = min(.3, 1 / (1.14 * (n or 11) - .14)); wide = min(.34, 1.6 * high)
        sizes(branch, "head", "link<head")
        branch.let("chain.w = w", f"chain.h = {high:.5g} h", f"gap.h = {.14 * high:.5g} h", "*head.h = chain.h", f"*head.w = {wide:.5g} chain.w", "*head.w ==", "*link.h = .84 chain.h",
                   f"*link.w = {.88 * wide:.5g} chain.w", "*link.w ==", f"*lap.w = {-.08 * high:.5g} chain.w", "*lap.w ==")
    towards(s, "lin", dict(nodeHorzAlign="l"), dict(nodeHorzAlign="r"), linDir="fromT")
    loop = s.each()
    chain = loop.node("chain")
    towards(chain, "lin", dict(linDir="fromL", horzAlign="l"), dict(linDir="fromR", horzAlign="r"))
    chain.shape().shows()
    chain.words("head", "node1", None, "self", "homePlate", .3, margins=TIGHT)
    child = chain.each()
    child.node("lap").alg("sp").shape().shows()
    child.words("link", "alignAccFollowNode1", None, "all", "chevron", .3, margins=TIGHT)
    loop.each("followSib", "sibTrans", cnt=1).node("gap").alg("sp").shape().shows()


@recipe("vProcess5")
def vprocess5(s):
    begin(s)

    def place(n):
        h = 1 / (n + .16 * (n - 1)); wide = 1 if n == 1 else .72; out = ["*@node.font == 65"]
        for i in range(n):
            x = i * (1 - wide) / max(n - 1, 1); y = i * 1.16 * h
            out += box(f"step{i+1}", x, y, wide, h)
            if i < n - 1:
                out += [f"turn{i+1}.cx = {x + wide - .02:.4f} w", f"turn{i+1}.cy = {y + 1.08 * h:.4f} h", f"turn{i+1}.w = {.42 * h:.4f} h", f"turn{i+1}.h = {.5 * h:.4f} h"]
        return out
    stage(s, 10, place)
    for i, point in points(s, 10):
        point.words(f"step{i}", "node1", None, "all", *SOFT, align="l", anchor="mid")
    for i, point in points(s, 9):
        point.each("followSib", "sibTrans", cnt=1).node(f"turn{i}", "fgSibTrans2D1").alg("sp").shape("downArrow", .5, .5).shows("self")


@recipe("arrow2")
def arrow2(s):
    begin(s)

    def place(n):
        out = [*box("arrow", 0, 0, 1, .8), "*@node.font == 65"]
        for i in range(n):
            t = (i + .6) / (n + .4); x, y, d = .05 + .8 * t, .70 - .56 * t, .035 + .02 * i
            out += centered(f"dot{i+1}", x, y, d, d, True) + box(f"note{i+1}", x + .01, y + .07, min(.3, .84 / n), .92 - y)
        return out
    stage(s, 5, place)
    s.mark("arrow", "bgShp", None, "swooshArrow", .25, .25)
    for i, point in points(s, 5):
        point.mark(f"dot{i}", "node1", None, "ellipse")
        point.words(f"note{i}", "revTx", None, "all", align="l", anchor="t", margin=.1)


@recipe("DescendingProcess")
def descending(s):
    begin(s)

    def place(n):
        out = ["arrow.cx = .5 w", "arrow.cy = .5 h", "arrow.w = .62 w", "arrow.h = .98 h", "*@node.font == 65"]
        for i in range(n):
            t = (i + .5) / n; x, y = .2 + .56 * t, .10 + .72 * t * t ** .5 + .02
            out += centered(f"dot{i+1}", x, y, .03, .03, True)
            h = min(.22, .9 / n * 1.6)
            out += box(f"note{i+1}", *((x + .03, max(y - h * .85, 0), .97 - x, h) if i % 2 == 0 else (0, min(y - h * .15, 1 - h), x - .03, h)))
        return out
    stage(s, 7, place)
    s.mark("arrow", "bgShp", None, "swooshArrow", .22, .25, rot=90)
    for i, point in points(s, 7):
        point.mark(f"dot{i}", "node1", None, "ellipse")
        point.words(f"note{i}", "revTx", None, "all", align="l" if i % 2 else "r", kids="l" if i % 2 else "r", margin=.1)


@recipe("StepUpProcess")
def stepup(s):
    begin(s)

    def place(n):
        rise = .62 / max(n - 1, 1) if n > 1 else 0; out = ["*@node.font == 65"]
        for i in range(n):
            top = .62 - i * rise if n > 1 else .3; w = 1 / max(n, 2)
            out += [*box(f"step{i+1}", i * w, top, w * .97, .34)[:3], f"step{i+1}.h = {.5 * w:.4f} w", f"step{i+1}.h <= .37 h"]
            out += box(f"note{i+1}", i * w + .08 * w, top + .015 + .064 / max(n, 2), w * .9, .35 - .064 / max(n, 2))
        return out
    stage(s, 10, place)
    for i, point in points(s, 10):
        point.mark(f"step{i}", "alignNode1", None, "halfFrame", .07, .07)
        point.words(f"note{i}", "revTx", None, "all", align="l", anchor="t", margin=.2)


@recipe("StepDownProcess")
def stepdown(s):
    begin(s)

    def place(n):
        h = 1 / (1 + .85 * (n - 1)) if n > 1 else .5; wide = .36 if n > 2 else .42; dx = (1 - wide - .27) / max(n - 1, 1); out = ["*@node.font == 65"]
        for i in range(n):
            x, y = i * dx, i * .85 * h + (.25 if n == 1 else 0)
            out += box(f"step{i+1}", x, y, wide, h * .74) + box(f"note{i+1}", x + wide + .01, y, .26, h * .74)
            if i < n - 1:
                side = min(.5 * h, .45 * dx * 1.8)
                out += [f"turn{i+1}.r = {x + dx - .008:.4f} w", f"turn{i+1}.t = {y + .80 * h:.4f} h", f"turn{i+1}.h = {side:.4f} h", f"turn{i+1}.w = {side:.4f} h"]
                out += [f"turn{i+1}.w <= {.9 * dx:.4f} w"]
        return out
    stage(s, 10, place)
    for i, point in points(s, 10):
        point.words(f"step{i}", "node1", None, "self", *LEAF)
        some, _ = point.when("cnt", "gte", 1, axis="ch", ptType="node")
        some.words(f"note{i}", "revTx", None, "kids", align="l")
        if i < 10:
            point.each("followSib", "sibTrans", cnt=1).node(f"turn{i}", "sibTrans2D1").alg("sp").shape("bentUpArrow", .3, .28, .34, rot=90).shows("self").let("h <= w")


@recipe("IncreasingArrowsProcess")
def increasing(s):
    begin(s)

    def place(n):
        out = ["*@node.font == 65"]; step = 1 / n; h = min(.24, .72 / n)
        for i in range(n):
            y = i * h * .82
            out += box(f"arrow{i+1}", i * step, y, 1 - i * step, h * 1.15) + [f"*body{i+1}.font <= arrow{i+1}.font"]
            out += box(f"frame{i+1}", i * step, y + h, step * .94, 1 - y - h) + box(f"body{i+1}", i * step, y + h * 1.15, step * .94, 1 - y - h * 1.15)    # its text begins below the arrow's head
        return out
    stage(s, 5, place)
    for i, point in points(s, 5):
        some, _ = point.when("cnt", "gte", 1, axis="ch", ptType="node")
        some.node(f"frame{i}", "bgAcc1").alg("sp").shape("round2SameRect", 0, .06).shows("des", "node")
        some.words(f"body{i}", "bgAcc1", None, "kids", hidden=True, align="l", anchor="t", margins=["lMarg = .3 font", "rMarg = .3 font", "tMarg = .1 font", "bMarg = .3 font"])
    for i, point in points(s, 5):
        point.words(f"arrow{i}", "node1", None, "self", "rightArrow", .62, .5, align="l")


@recipe("SubStepProcess")
def substep(s):
    begin(s); sizes(s, "stage", "step<stage")
    towards(s, "lin", {"linDir": "fromL"}, {"linDir": "fromR"}, fallback="2D")
    s.let("stage.w = w", "stage.h = stage.w", "step.w = .74 stage.w", "step.h = .37 stage.w", "gap.w = .05 stage.w", "gap2.w = .05 stage.w")
    loop = s.each(cnt=7)
    loop.words("stage", "node1", None, "self", "ellipse", margin=.05)
    child = loop.each()
    child.node("gap").alg("sp").shape().shows()
    child.words("step", "alignAccFollowNode1", None, "all", "homePlate", .3, margins=TIGHT)
    loop.each("followSib", "sibTrans", cnt=1).node("gap2").alg("sp").shape().shows()


@recipe("vList6")
def vlist6(s):
    begin(s); sizes(s, "key", "body<key")
    flow = column(s, "band", gap=.12)
    band = flow.card()
    plate(band, "body", "bgAccFollowNode1", (.3, 0, .7, 1), (.37, .12, .55, .76), "kids", "rightArrow", .76, .5, align="l")
    band.words("key", "node1", (0, 0, .36, 1), "self", *LEAF)
    flow.close()
