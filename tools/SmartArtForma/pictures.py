"""Pictures with their words, and people with their names."""
from registry import recipe
from flows import *


def gallery(s, ratio, gap=.1, rowgap=None):
    """Cards of one size in rows."""
    flow = grid(s, ratio=ratio, gap=gap, rowgap=rowgap)
    return flow, flow.card(canvas=True)


def either(card, branches, *places):
    """Sizes that depend on a choice: for every branch the boxes of the parts by their names."""
    for scope, boxes in zip(branches, places):
        scope.place("canvas", FULL)
        for name, box in boxes.items():
            scope.place(name, box)
    card.node("canvas").alg("sp").shape().shows()


def by_turns(card, odd, even):
    either(card, card.when("posOdd", "equ", 1, axis="self", ptType="node"), odd, even)


def captions(card, name, role, lone, *, align="ctr", anchor="mid"):
    """A name with what belongs to it, or the name alone where no point has anything to say about it."""
    card.place("name", name); card.place("role", role); card.place("lone", lone)
    some, none = card.kids()
    some.words("name", "revTx", None, "self", align=align, anchor="b", margin=.1)
    some.words("role", "revTx", None, "kids", align=align, anchor="t", bullets=2, margin=.1)
    none.words("lone", "revTx", None, "self", align=align, anchor=anchor, margin=.1)


def named(s):
    begin(s); sizes(s, "name", "lone", "role<name*.8")


# ---- people

@recipe("MeetTheTeam")
def round_portraits(s):
    named(s)
    flow, card = gallery(s, 1.3)
    card.photo("photo", "cx = .5 w, t = 0 h, w = .84 w, h = .84 w", "ellipse")
    captions(card, (0, .66, 1, .14), (0, .8, 1, .2), (0, .67, 1, .2), anchor="t")
    flow.close()


@recipe("MeetTheTeamCard")
def name_plates(s):
    named(s)
    flow, card = gallery(s, .3, .06)
    card.mark("plate", "bgAccFollowNode1", FULL, *LEAF)
    card.photo("photo", "l = .12 h, t = .12 h, w = .76 h, h = .76 h", "ellipse")
    captions(card, (.3, .08, .67, .44), (.3, .52, .67, .4), (.3, .1, .67, .8), align="l")
    flow.close()


@recipe("MeetTheTeamCardVertical")
def upright_plates(s):
    named(s)
    flow, card = gallery(s, 1.7, .08)
    card.mark("plate", "bgAccFollowNode1", FULL, *LEAF)
    captions(card, (.05, .08, .9, .18), (.05, .26, .9, .2), (.05, .1, .9, .34))
    card.photo("photo", "cx = .5 w, t = .48 h, w = .82 w, h = .82 w", "ellipse")
    flow.close()


@recipe("MeetTheTeamOval")
def tall_portraits(s):
    named(s)
    flow, card = gallery(s, 1.75)
    card.photo("photo", (.1, 0, .8, .73), *PILL)
    captions(card, (0, .75, 1, .11), (0, .86, 1, .14), (0, .75, 1, .16), anchor="t")
    flow.close()


@recipe("PictureStrips")
def strips(s):
    begin(s); sizes(s, "text")
    flow, card = gallery(s, .34, .07)
    plate(card, "text", "alignAcc1", (.05, .14, .95, .86), (.23, .17, .74, .8), "all", *LEAF, align="l", margin=.1)
    card.photo("photo", (0, 0, .2, .82), "rect")
    flow.close()


# ---- a main picture

@recipe("AccentedPicture")
def main_picture(s):
    begin(s); sizes(s, "title", "text")
    s.alg("composite", ar=1.75)
    s.place("main", (0, 0, .5, 1)); s.place("title", (0, .7, .4, .3)); s.place("side", (.42, .02, .58, .96))
    first = s.each(cnt=1)
    first.photo("main", None, *LEAF)
    first.words("title", "node1", None, "all", *LEAF, align="l", margin=.25)
    beside(s, .138, .69)


def beside(s, axis, wide, line=False):
    """The other points one below the other: small round pictures on an upright axis with their texts."""
    side = s.node("side").alg("lin", linDir="fromT").shape().shows()
    side.let("item.w = w", "item.h = .3 h", "gap.h = .14 item.h")
    loop = side.each(st=2)
    item = loop.node("item").alg("composite").shape().shows()
    item.place("canvas", FULL); item.node("canvas").alg("sp").shape().shows()
    if line:
        item.mark("line", "callout", f"l = 0 w, t = .5 h, w = {axis} w, h = 0 h", "line", zOrderOff=-999)
    item.photo("photo", f"cx = {axis} w, t = 0 h, w = h, h = h", "ellipse")
    item.words("text", "revTx", f"l = {axis} w, dl = .56 h, w = {wide} w, t = 0 h, h = h", "all", align="l", margin=.1)
    loop.each("followSib", "sibTrans", cnt=1).node("gap").alg("sp").shape().shows()


@recipe("CircularPictureCallout")
def round_main_picture(s):
    begin(s); sizes(s, "title", "text")
    s.alg("composite", ar=1.75)
    s.place("main", "l = 0 w, t = .07 h, w = .86 h, h = .86 h"); s.place("title", "cx = .43 h, w = .62 h, t = .62 h, h = .2 h"); s.place("side", (.245, .04, .755, .92))
    first = s.each(cnt=1)
    first.photo("main", None, "ellipse")
    first.words("title", "node1", None, "all", *LEAF, margin=.2)
    beside(s, .5, .38, line=True)


# ---- rows

@recipe("AlternatingPictureBlocks")
def blocks_by_turns(s):
    begin(s); sizes(s, "text")
    flow = column(s, height=.22, gap=.1, width=.9)
    card = flow.card()
    by_turns(card, {"photo": (0, 0, .28, 1), "text": (.3, 0, .7, 1)}, {"photo": (.72, 0, .28, 1), "text": (0, 0, .7, 1)})
    card.photo("photo", None, *LEAF)
    card.words("text", "node1", None, "all", *LEAF)
    flow.close()


@recipe("AlternatingPictureCircles")
def circles_by_turns(s):
    begin(s); sizes(s, "text")
    flow = column(s, height=.28, gap=.06, width=.9)
    card = flow.card()
    circle = "cx = .5 w, t = 0 h, w = h, h = h"
    by_turns(card, {"photo": (.12, .1, .38, .8), "text": circle}, {"photo": (.5, .1, .38, .8), "text": circle})
    card.photo("photo", None, "rect")
    card.words("text", "node1", None, "all", "ellipse", margin=.1)
    flow.close()


# ---- words upon and beside pictures

@recipe("BendingPictureBlocks")
def text_blocks(s):
    begin(s); sizes(s, "text")
    flow, card = gallery(s, .7)
    card.photo("photo", (.14, 0, .86, .86), "rect")
    card.words("text", "node1", (0, .46, .56, .54), "all", *LEAF, margin=.2)
    flow.close()


@recipe("BendingPictureCaption")
def lines_below(s):
    begin(s); sizes(s, "text")
    flow, card = gallery(s, .74)
    card.photo("photo", (0, 0, .94, .9), "rect")
    card.words("text", "node1", (.24, .74, .76, .26), "all", *LEAF, margin=.2)
    flow.close()


@recipe("BendingPictureCaptionList")
def speech_bubbles(s):
    begin(s); sizes(s, "text")
    flow, card = gallery(s, .9)
    card.photo("photo", (0, 0, 1, .7), "rect")
    card.words("text", "node1", (.05, .78, .9, .22), "all", "wedgeRoundRectCallout", -.25, -.8, .16667, margin=.2)
    flow.close()


@recipe("BendingPictureSemiTransparentText")
def behind_glass(s):
    begin(s); sizes(s, "text")
    flow, card = gallery(s, .7)
    card.photo("photo", FULL, "rect")
    card.words("text", "trBgShp", (0, .68, 1, .32), "all", "rect", margin=.2)
    flow.close()


@recipe("BubblePictureList")
def bubbles(s):
    begin(s); sizes(s, "text")
    flow = grid(s, ratio=.5, gap=.06)
    card = flow.card()
    def bubble(size, x, y):
        return {"photo": f"l = {x} w, t = {y} h, w = {size} h, h = {size} h", "drop": f"l = {x + .5 * size - .02:.4g} w, t = {y + .02:.4g} h, w = .2 h, h = .2 h",
                "text": (x + .5 * size + .08, y + .2 * size, .92 - x - .5 * size, .6 * size + .04)}
    pick = card.choose()
    either(card, (pick.when("pos", "equ", 1, axis="self", ptType="node"), pick.when("posOdd", "equ", 1, axis="self", ptType="node"), pick.other()), bubble(1, 0, 0), bubble(.76, .08, .1), bubble(.62, .14, .3))
    card.photo("photo", None, "ellipse")
    card.mark("drop", "node1", None, "ellipse")
    card.words("text", "revTx", None, "all", align="l", margin=.1)
    flow.close()


@recipe("CaptionedPictures")
def framed_pictures(s):
    named(s)
    flow, card = gallery(s, 1.2)
    card.mark("frame", "alignAcc1", FULL, *LEAF)
    card.photo("photo", (.07, .06, .86, .56), *LEAF)
    captions(card, (.06, .64, .88, .14), (.06, .78, .88, .18), (.06, .65, .88, .3))
    flow.close()


@recipe("FramedTextPicture")
def corners(s):
    begin(s); sizes(s, "text")
    flow, card = gallery(s, .5)
    card.photo("photo", (0, .08, .36, .84), "rect")
    card.mark("above", "node1", "l = .4 w, t = 0 h, w = .2 h, h = .2 h", "halfFrame", .16, .16)
    card.mark("below", "alignNode1", "r = w, b = h, w = .2 h, h = .2 h", "halfFrame", .16, .16, rot=180)
    card.words("text", "revTx", (.44, .06, .52, .88), "all", align="l", margin=.1)
    flow.close()


@recipe("HexagonCluster")
def beehive(s):
    """A column of two cells per point; the columns interlock."""
    begin(s); sizes(s, "text")
    flow = row(s, ratio=2.165, gap=-.25)
    card = flow.card()
    cell = lambda y: (.02, y + .008, .96, .384)
    by_turns(card, {"text": cell(0), "photo": cell(.4)}, {"text": cell(.6), "photo": cell(.2)})
    card.words("text", "node1", None, "all", "hexagon", .28868, 1.1547, margin=.05)
    card.photo("photo", None, "hexagon", .28868, 1.1547)
    flow.close()


@recipe("PictureAccentBlocks")
def climbing_pictures(s):
    begin(s); wide = 1.75

    def place(n):
        d = min(wide / (1.3 * n), 1 / (1 + .45 * (n - 1))); out = ["*@node.font == 65"]
        left = (wide - 1.3 * d * n) / 2; low = 1 - (1 - d * (1 + .45 * (n - 1))) / 2
        for i in range(n):
            x, y = left + 1.3 * d * i, low - d * (1 + .45 * i)
            out += box(f"text{i+1}", x / wide, y, .26 * d / wide, d) + box(f"photo{i+1}", (x + .27 * d) / wide, y, d / wide, d)
        return out
    stage(s, 10, place, ar=wide)
    for i, point in points(s, 10):
        upright(point, f"text{i}", "revTx", None, "all", align="l", margin=.05)
        point.photo(f"photo{i}", None, "rect")


@recipe("PictureAccentList")
def thumbnails(s):
    begin(s); sizes(s, "titleHead", "titleLone", "bar<titleHead")
    flow = row(s, height=1, gap=.08)
    card = flow.card(canvas=True)
    card.place("titleHead", (0, 0, 1, .2)); card.place("titleLone", (0, .3, 1, .4)); card.place("stack", (.04, .24, .96, .76))
    some, none = card.kids()
    some.words("titleHead", "node1", None, "self", *LEAF)
    none.words("titleLone", "node1", None, "self", *LEAF)
    stack = some.node("stack").alg("lin", linDir="fromT", vertAlign="t").shape().shows()
    stack.let("item.w = w", "item.h = .3 h", "gap2.h = .14 item.h")
    child = stack.each()
    item = child.node("item").alg("composite").shape().shows()
    item.photo("photo", (0, 0, .22, 1), *LEAF)
    item.words("bar", "alignAccFollowNode1", (.24, 0, .76, 1), "all", *LEAF, align="l", margin=.2)
    child.each("followSib", "sibTrans", cnt=1).node("gap2").alg("sp").shape().shows()
    flow.close()


@recipe("PictureGrid")
def contact_sheet(s):
    begin(s); sizes(s, "text")
    flow, card = gallery(s, 1.22)
    card.words("text", "revTx", (0, 0, 1, .17), "all", align="l", anchor="b", margin=.1)
    card.photo("photo", (0, .18, 1, .82), "rect")
    flow.close()


@recipe("PictureLineup")
def pictures_in_a_line(s):
    begin(s); sizes(s, "text")
    flow = row(s, height=.94, gap=.04)
    card = flow.card(canvas=True)
    card.photo("photo", (0, 0, 1, .5), "rect")
    card.mark("rule", "node1", (0, .54, .012, .46), "rect")
    card.words("text", "revTx", (.04, .53, .95, .47), "all", align="l", anchor="t", margin=.15)
    flow.close()


@recipe("pList1")
def pictures_with_captions(s):
    begin(s); sizes(s, "text")
    flow, card = gallery(s, .98)
    card.photo("photo", (0, 0, 1, .7), *LEAF)
    card.words("text", "revTx", (0, .72, 1, .28), "all", anchor="t", margin=.1)
    flow.close()


@recipe("pList2")
def pictures_over_cards(s):
    begin(s); sizes(s, "text")
    s.alg("composite")
    s.place("band", (0, 0, 1, .4)); s.place("cards", (.02, 0, .96, 1))
    s.mark("band", "bgShp", None, *SOFT)
    cards = s.node("cards")
    cards.shape().shows()
    flow = row(cards, height=1, gap=.08)
    card = flow.card(canvas=True)
    card.photo("photo", (.06, .05, .88, .3), *LEAF)
    card.words("text", "node1", (0, .43, 1, .57), "all", *LEAF, anchor="t", kids="l", margin=.35)
    flow.close()


@recipe("SnapshotPictureList")
def snapshots(s):
    named(s)
    flow, card = gallery(s, .5, .08)
    card.mark("shadow", "bgAccFollowNode1", (.03, .06, .5, .94), "rect")
    card.mark("paper", "solidFgAcc1", (0, 0, .5, .94), "rect")
    card.photo("photo", (.025, .05, .45, .68), "rect")
    captions(card, (.56, 0, .44, .36), (.56, .37, .44, .6), (.56, .05, .44, .84), align="l")
    flow.close()


@recipe("SpiralPicture")
def golden_section(s):
    begin(s); most = 5
    spiral = ((0, 0, .618, 1), (.618, 0, .382, .618), (.764, .618, .236, .382), (.618, .764, .146, .236), (.618, .618, .146, .146))
    rest = (FULL, (.618, 0, .382, 1), (.618, .618, .382, .382), (.618, .618, .146, .382), spiral[4])      # what the last picture fills

    def place(n):
        out = ["*@node.font == 65"]; high, step = .84, 1 / n
        for i, (x, y, w, h) in enumerate((*spiral[:n - 1], rest[n - 1])):
            out += box(f"photo{i+1}", x + .003, y * high, w - .006, h * high - .01)
            out += [f"spot{i+1}.l = {x + .012:.4f} w", f"spot{i+1}.t = {y * high + .018:.4f} h", f"spot{i+1}.w = .06 h", f"spot{i+1}.h = .06 h"]
            out += [f"key{i+1}.l = {i * step:.4f} w", f"key{i+1}.t = .9 h", f"key{i+1}.w = .06 h", f"key{i+1}.h = .06 h"]
            out += box(f"text{i+1}", i * step + .045, .86, step - .05, .14)
        return out
    stage(s, most, place, ar=1.62)
    for i, point in points(s, most):
        point.photo(f"photo{i}", None, "rect")
        point.mark(f"spot{i}", "node1", None, "ellipse")
        point.mark(f"key{i}", "alignNode1", None, "ellipse")
        point.words(f"text{i}", "revTx", None, "all", align="l", margin=.05)


@recipe("TitledPictureBlocks")
def titles_over_pictures(s):
    begin(s); sizes(s, "title", "body<title*.9")
    flow, card = gallery(s, .9)
    card.words("title", "node1", (0, 0, .86, .16), "self", "rect", align="l", margin=.25)
    card.photo("photo", (0, .18, .86, .82), "rect")
    card.place("body", (.52, .42, .48, .5))
    some, _ = card.when("cnt", "gte", 1, axis="ch", ptType="node")
    some.words("body", "solidFgAcc1", None, "kids", *LEAF, align="l", margin=.2)
    flow.close()


@recipe("TitlePictureLineup")
def title_picture_text(s):
    begin(s); sizes(s, "title", "body<title*.9")
    flow = row(s, height=.96, gap=.08)
    card = flow.card()
    either(card, card.kids(), {"title": (0, 0, 1, .14), "photo": (0, .16, 1, .42), "body": (0, .6, 1, .4)}, {"title": (0, 0, 1, .14), "photo": (0, .16, 1, .84), "body": (0, .16, 1, .84)})
    card.words("title", "node1", None, "self", *LEAF, margin=.2)
    card.photo("photo", None, "rect")
    card.kids()[0].words("body", "revTx", None, "kids", align="l", anchor="t", margin=.15)
    flow.close()
