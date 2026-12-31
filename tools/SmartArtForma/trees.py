"""Trees: who belongs to whom. A definition holds its top points, the points below them and, in charts of an organization,
the assistants, each once; every further level is the same loop again."""
from registry import recipe
from flows import *

SOLID = {1: "node0", 2: "node2", 3: "node3", 4: "node4", "A": "asst1"}
FRAMED = {1: "fgAcc0", 2: "fgAcc2", 3: "fgAcc3", 4: "fgAcc4", "A": "fgAcc1"}
LINE = {1: "parChTrans1D1", 2: "parChTrans1D2", 3: "parChTrans1D3", 4: "parChTrans1D4", "A": "parChTrans1D2"}

# How the children of a point can lie to it: in a row, on both sides of the line, or on one side of it.
BELOW = {"row": "tCtrCh", "both": "tCtrDes", "r": "tL", "l": "tR"}
BESIDE = {"row": "lCtrCh", "both": "lCtrDes", "r": "lT", "l": "lB"}


def by_depth(scope):
    """One branch for each level below the top, by the number its colors carry; the last takes all that lie deeper."""
    pick = scope.choose()
    for depth in (2, 3):
        yield depth, pick.when("depth", "equ", depth, axis="self")
    yield 4, pick.other()


def tree(s, **more):
    """What a diagram of levels keeps: its direction, and that its branches appear one after another."""
    s.vars(**more, chPref=1, dir=None, animOne="branch", animLvl="lvl", resizeHandles=None)
    s.shape().shows()


class Tree:
    """unit(scope, key) draws a point, sizes(key) gives the places of its shapes; the shape core + key takes the lines.
    ratio, gap, apart: height of a point, room between two levels and between two points, by the width of a point.
    bar: width and height of the top points where they differ from the others, for several of them and for a single one."""

    def __init__(self, s, unit, sizes, *, ratio=.5, gap=.32, apart=.14, org=False, side=False, route="bend", core="box", most=65, bar=None, more=()):
        self.unit, self.sizes, self.org, self.side, self.route, self.core = unit, sizes, org, side, route, core
        tree(s, orgChart=1 if org else None)
        self.lay(s, "row")
        for scope, first in zip(s.when("cnt", "gte", 2, axis="ch", ptType="node"), bar) if bar else [(s, (1, ratio))]:
            of = lambda share: f"{share / first[0]:.5g} *post1.w"
            scope.let(f"*post1.w = {first[0]} w", f"*post1.h = {of(first[1])}", f"sibSp = {of(apart)}", f"*@node.font == {most}")
            for key in (1, 2, "A") if org else (1, 2):
                if key != 1:
                    scope.let(f"*post{key}.w = {of(1)}", f"*post{key}.h = {of(ratio)}")
                scope.let(f"*limb{key}.sp = {of(gap)}", f"*twigs{key}.sibSp = sibSp", *([f"*limb{key}.alignOff = .25", f"*twigs{key}.secSibSp = sibSp", f"*aides{key}.sibSp = sibSp", f"*aides{key}.secSibSp = sibSp"] if org else []))
            scope.let(*more)
        self.limb(s.each(), 1)

    @classmethod
    def within(cls, s, unit, sizes, *, side, route="bend", core="box"):
        """The tree of the first point alone; its sizes are given elsewhere."""
        self = cls.__new__(cls)
        self.unit, self.sizes, self.org, self.side, self.route, self.core = unit, sizes, False, side, route, core
        self.lay(s, "row")
        s.shape().shows()
        self.limb(s.each(st=1, cnt=1), 1)

    def turned(self, scope, kind, normal, reverse, **params):
        if normal == reverse:
            scope.alg(kind, **normal, **params)
        else:
            towards(scope, kind, normal, reverse, **params)

    def lay(self, scope, mode):
        """The children of a point: how they follow one another."""
        if self.side:
            ways = {"row": ({"linDir": "fromT", "chAlign": "l"}, {"linDir": "fromT", "chAlign": "r"}),
                    "both": ({"linDir": "fromT", "chAlign": "t", "secLinDir": "fromL", "secChAlign": "l"}, {"linDir": "fromT", "chAlign": "t", "secLinDir": "fromR", "secChAlign": "r"}),
                    "r": ({"linDir": "fromL", "chAlign": "t"}, {"linDir": "fromR", "chAlign": "t"}), "l": ({"linDir": "fromL", "chAlign": "b"}, {"linDir": "fromR", "chAlign": "b"})}
        else:
            ways = {"row": ({"linDir": "fromL"}, {"linDir": "fromR"}), "both": ({"linDir": "fromL", "chAlign": "l", "secLinDir": "fromT", "secChAlign": "t"},) * 2,
                    "r": ({"linDir": "fromT", "chAlign": "l"},) * 2, "l": ({"linDir": "fromT", "chAlign": "r"},) * 2}
        self.turned(scope, "hierChild", *ways[mode])

    def modes(self, scope, top, child=False):
        """The branches for the ways the children of a point can lie, asked at the point itself or at a child of it. Left to
        itself a chart hangs the last points of its deeper branches to the side."""
        if not self.org:
            return [(scope, "row")]
        pick = scope.choose()
        ways = [(pick.when("var", "equ", value, arg="hierBranch"), mode) for value, mode in (("hang", "both"), ("l", "l"), ("r", "r"), ("std", "row"))]
        if not top and not self.side:
            deep = pick.when("maxDepth", "lte", 1, axis="par des" if child else "des", ptType="all node" if child else "node")
            ways += zip(deep.when("var", "equ", "norm", arg="dir"), ("r", "l"))
        return ways + [(pick.other(), "row")]

    def limb(self, loop, key):
        """A point with all that belongs to it."""
        limb = loop.node(f"limb{key}")
        if self.org:
            limb.vars(hierBranch="init")
        for branch, mode in self.modes(limb, key == 1):
            align = (BESIDE if self.side else BELOW)[mode]
            self.turned(branch, "hierRoot", {"hierAlign": align}, {"hierAlign": align.replace("l", "r", 1) if self.side else align})
        limb.shape().shows()
        post = limb.node(f"post{key}").alg("composite").shape().shows()
        depths = (2, 3, 4) if key == 2 else (key,)
        post.let(*(size for depth in depths for size in self.sizes(depth)))
        if self.org:
            for name, place in (("early", (0, 0, 1, .3) if self.side else (0, 0, .2, 1)), ("late", (0, .7, 1, .3) if self.side else (.8, 0, .2, 1))):
                post.place(f"{name}{key}", place)
                post.node(f"{name}{key}").alg("sp").shape("rect", hideGeom=1).shows()
        if key == 2:
            for depth, branch in by_depth(post):
                self.unit(branch, depth)
        else:
            self.unit(post, key)
        below = limb.node(f"twigs{key}")
        for branch, mode in self.modes(below, key == 1):
            self.lay(branch, mode)
        below.shape().shows()
        if key == 1:
            loop = below.each(kind="nonAsst" if self.org else "node", name="branch")
            for depth, branch in by_depth(loop):
                self.stem(branch, f"stem{depth}", LINE[depth], depth)
            self.limb(loop, 2)
        else:
            below.again("branch1")
        if self.org:
            aides = limb.node(f"aides{key}")
            self.turned(aides, "hierChild", {"linDir": "fromT", "chAlign": "t", "secLinDir": "fromL", "secChAlign": "l"} if self.side else {"linDir": "fromL", "chAlign": "l", "secLinDir": "fromT", "secChAlign": "t"},
                        {"linDir": "fromT", "chAlign": "t", "secLinDir": "fromR", "secChAlign": "r"} if self.side else {"linDir": "fromL", "chAlign": "l", "secLinDir": "fromT", "secChAlign": "t"})
            aides.shape().shows()
            if key == 1:
                loop = aides.each(kind="asst", name="aide")
                for depth, branch in by_depth(loop):
                    self.stem(branch, f"tie{depth}", LINE[depth], depth, aide=True)
                self.limb(loop, "A")
            else:
                aides.again("aide1")

    def stem(self, scope, name, label, depth, aide=False):
        """The line from a point to one of its children."""
        line = scope.each("precedSib", "parTrans", st=-1, cnt=1).node(name, label)
        # The parent as (branch, the key of its shape, the key of its place in the definition).
        parents, rest = [], line
        if depth > 2 and self.org:
            aided, rest = line.when("cnt", "gte", 1, axis="par", ptType="asst")
            parents.append((aided, "A", "A"))
        if depth == 4:
            parents += [(branch, parent, 2) for branch, parent in zip(rest.when("depth", "equ", 4, axis="self"), (3, 4))]
        else:
            parents.append((rest, depth - 1, min(depth - 1, 2)))
        for scope, parent, place in parents:
            for branch, mode in [(scope, "both")] if aide else self.modes(scope, depth == 2, child=True):
                source = {"r": f"early{place}", "l": f"late{place}"}.get(mode, f"{self.core}{parent}")
                if self.side:
                    ends = {"row": "midL", "both": "tCtr bCtr", "r": "tCtr", "l": "bCtr"}[mode]
                    ways = [dict(begPts="midR", endPts=ends), dict(begPts="midL", endPts=ends.replace("midL", "midR"))]
                else:
                    ways = [dict(begPts="bCtr", endPts={"row": "tCtr", "both": "midL midR", "r": "midL", "l": "midR"}[mode])] * 2
                self.turned(branch, "conn", *ways, dim="1D", connRout=self.route, bendPt="def" if self.route == "bend" else None, endSty="noArr",
                            srcNode=source, dstNode=f"{self.core}{'A' if aide else depth}")
        line.shape("conn").shows("self").let("begPad", "endPad")


@recipe("orgChart1")
def reporting_lines(s):
    Tree(s, lambda scope, key: scope.words(f"box{key}", SOLID[key], None, "self", *LEAF, margin=.15), lambda key: box(f"box{key}", 0, 0, 1, 1), org=True, gap=.24)


@recipe("hierarchy1")
def doubled_cards(s):
    def unit(scope, key):
        scope.mark(f"back{key}", FRAMED[key], None, *LEAF)
        scope.words(f"box{key}", SOLID[key], None, "self", *LEAF, margin=.15)
    Tree(s, unit, lambda key: box(f"back{key}", .08, .14, .92, .86) + box(f"box{key}", 0, 0, .92, .86), ratio=.58)


@recipe("hierarchy2")
def branching_to_the_right(s):
    Tree(s, lambda scope, key: scope.words(f"box{key}", SOLID[key], None, "self", *LEAF, margin=.15), lambda key: box(f"box{key}", 0, 0, 1, 1), side=True, gap=.4, apart=.08, route="stra")


@recipe("HorizontalOrganizationChart")
def reporting_lines_to_the_right(s):
    Tree(s, lambda scope, key: scope.words(f"box{key}", SOLID[key], None, "self", *LEAF, margin=.15), lambda key: box(f"box{key}", 0, 0, 1, 1), org=True, side=True, ratio=.36, gap=.24, apart=.12)


@recipe("NameandTitleOrganizationalChart")
def reporting_lines_with_roles(s):
    def unit(scope, key):
        scope.mark(f"core{key}", None, None, hideGeom=1)
        scope.words(f"box{key}", SOLID[key], None, "self", *LEAF, margin=.15)
        scope.words(f"role{key}", FRAMED[key], None, "link", *PILL, margin=.1)
    Tree(s, unit, lambda key: box(f"core{key}", 0, 0, 1, 1) + box(f"box{key}", 0, 0, 1, .8) + box(f"role{key}", .1, .66, .8, .34), org=True, core="core", ratio=.56, gap=.24,
         more=["*@sibTrans.font == 40", "*role1.font <= .7 *box1.font"])


@recipe("HalfCircleOrganizationChart")
def reporting_lines_with_arcs(s):
    def unit(scope, key):
        scope.mark(f"core{key}", None, None, hideGeom=1)
        scope.mark(f"above{key}", LINE[key], None, "arc", -150, -30)
        scope.mark(f"below{key}", LINE[key], None, "arc", 30, 150)
        scope.words(f"box{key}", "revTx", None, "self", margin=.05)
    Tree(s, unit, lambda key: box(f"core{key}", 0, 0, 1, 1) + box(f"above{key}", 0, 0, 1, 1) + box(f"below{key}", 0, 0, 1, 1) + box(f"box{key}", .03, .16, .94, .68), org=True, core="core", gap=.24)


@recipe("HorizontalMultiLevelHierarchy")
def tree_at_the_margin(s):
    def unit(scope, key):
        if key == 1:
            upright(scope, "box1", SOLID[1], None, "self", *LEAF, margin=.15)
        else:
            scope.words(f"box{key}", SOLID[key], None, "self", *LEAF, margin=.15)
    Tree(s, unit, lambda key: box(f"box{key}", 0, 0, 1, 1), side=True, ratio=.36, gap=.24, apart=.1, bar=((.3, .8), (.3, 1.3)))


@recipe("CirclePictureHierarchy")
def family_tree_with_portraits(s):
    def unit(scope, key):
        scope.photo(f"face{key}", None, "ellipse", label=SOLID[key])
        scope.words(f"box{key}", "revTx", None, "self", align="l", margin=.05)
    Tree(s, unit, lambda key: box(f"face{key}", 0, 0, .42, 1) + box(f"box{key}", .45, .08, .55, .84), ratio=.42, gap=.22, apart=.1, core="face")


@recipe("hierarchy3")
def heads_with_hanging_cards(s):
    tree(s)
    towards(s, "hierChild", {"linDir": "fromL"}, {"linDir": "fromR"})
    s.let("*post.w = w", "*post.h = .44 *post.w", "sibSp = .2 *post.w", "*limb.sp = .12 *post.w", "*limb.alignOff = .16", "*twigs.sibSp = .1 *post.w",
          "*leaf.w = .84 *post.w", "*leaf.h = .44 *post.w", "*head.font == 65", "*leaf.font == 55", "*leaf.font <= .85 *head.font")
    limb = s.each().node("limb")
    towards(limb, "hierRoot", {"hierAlign": "tL"}, {"hierAlign": "tR"})
    limb.shape().shows()
    post = limb.node("post").alg("composite").shape().shows()
    post.words("head", "node1", FULL, "self", *LEAF, margin=.15)
    straight, turned = post.when("var", "equ", "norm", arg="dir")
    for scope, name, x in ((straight, "early", 0), (turned, "late", .84)):
        post.place(name, (x, 0, .16, 1))
        scope.node(name).alg("sp").shape("rect", hideGeom=1).shows()
    twigs = limb.node("twigs")
    towards(twigs, "hierChild", {"linDir": "fromT", "chAlign": "l"}, {"linDir": "fromT", "chAlign": "r"})
    twigs.shape().shows()
    loop = twigs.each()
    stem = loop.each("precedSib", "parTrans", st=-1, cnt=1).node("stem", "parChTrans1D1")
    for scope, foot, side in zip(stem.when("var", "equ", "norm", arg="dir"), ("early", "late"), ("midL", "midR")):
        scope.alg("conn", dim="1D", connRout="bend", begPts="bCtr", endPts=side, endSty="noArr", srcNode=foot, dstNode="leaf")
    stem.shape("conn").shows("self").let("begPad", "endPad")
    loop.words("leaf", "bgAcc1", None, "all", *LEAF, margin=.2)


@recipe("hierarchy4")
def table_of_levels(s):
    tree(s)
    across(s, nodeVertAlign="t")
    pick, space = s.choose(), .03
    for levels in range(1, 8):
        branch = pick.when("maxDepth", "equ", levels, axis="des", ptType="node") if levels < 7 else pick.other()
        for key, gap in ((1, .1), (2, .05), (3, .05), (4, .05)):
            branch.let(f"*head{key}.w = w", f"*head{key}.h = {(1 - space * (levels - 1)) / levels:.5g} h", f"*gap{key}.w = {gap} w", f"*head{key}.font == 65", *(f"*head{key}.font <= *head{above}.font" for above in range(1, key)))
        for key in (1, 2):
            branch.let(f"*row{key}.w = w", f"*under{key}.h = {space} h")

    def cards(loop, key):
        """A card with the row of what stands below it, which may push it wider."""
        stack = loop.node(f"col{key}").alg("lin", linDir="fromT").shape().shows()
        for depth, scope in by_depth(stack) if key == 2 else [(1, stack)]:
            stack.let(f"head{depth}.w >= row{key}.w")
            scope.words(f"head{depth}", SOLID[depth], None, "self", *LEAF, margin=.2)
        stack.when("cnt", "gte", 1, axis="ch", ptType="node")[0].node(f"under{key}").alg("sp").shape().shows()
        line = stack.node(f"row{key}")
        across(line, nodeVertAlign="t")
        line.shape().shows().rule("w", "INF")
        behind = loop.each("followSib", "sibTrans", cnt=1)
        if key == 1:
            behind.node("gap1").alg("sp").shape().shows()
        else:
            for depth, scope in by_depth(behind):
                scope.node(f"gap{depth}").alg("sp").shape().shows()
        return line
    below = cards(s.each(), 1).each(name="branch")
    cards(below, 2).again("branch1")


def banded(s, side):
    """The first point as a tree over bands named by the other points, a level on every band. Sizes that depend on two
    numbers go through a table: one number fills its line in, the other one takes its column (userA, userB …)."""
    tree(s)
    s.alg("composite")
    title, room = (.17, .8) if side else (.2, .78)
    core, gap = .74, .26          # of a band's pitch: a point and the space to the next level
    long, high = ("w", "h") if side else ("h", "w")
    most, columns = 7, ["user" + c for c in "ABCDEFGHIJKLMNOPQRSTU"]
    counts, levels = (1, 2, 3, 4, 5, 6, 7, 8, 10, 12, 15, 19, 24, 30), range(1, most + 1)
    by_count, by_level = dict(zip(counts, columns)), dict(zip(levels, columns[len(counts):]))
    first = dict(axis="ch desOrSelf", ptType="node node", st="1 1", cnt="1 0")

    # As many bands as there are names or levels, whichever are more.
    pick = s.choose()
    for n in reversed(levels):
        for branch in (pick.count(n + 1, "gte" if n == most else "equ"), pick.when("maxDepth", "gte" if n == most else "equ", n, **first)) if n > 1 else (pick.other(),):
            pitch = 1 / n
            branch.let(*(f"{name}.{size}" for name in ("bands", "grove") for size in ("l = 0 w", "t = 0 h", "w = w", "h = h")), f"*band.{long} = {pitch * .95:.5g} {long}", f"*space.{long} = {pitch * .05:.5g} {long}", f"*band.{high} = {high}",
                       *(f"grove.{by_level[k]} = {pitch * (k - gap):.5g} {long}" for k in range(1, n + 1)), f"*tree.userY = {pitch * core:.5g} {long}",
                       *(f"*{node}{key}.{size}" for key in (1, 2) for node, size in (("post", f"{long} = {pitch * core:.5g} {long}"), ("limb", f"sp = {pitch * gap:.5g} {long}"))), "*label.font == 40")
    bands = s.node("bands")
    if side:
        towards(bands, "lin", {"linDir": "fromL", "horzAlign": "l"}, {"linDir": "fromR", "horzAlign": "r"})
    else:
        bands.alg("lin", linDir="fromT", vertAlign="t")
    bands.shape().shows()
    loop = bands.each(st=2)
    band = loop.node("band").alg("composite").shape().shows()
    for scope, edge in zip(band.when("var", "equ", "norm", arg="dir"), (0, 1 - title * .95)):
        scope.place("labelPlate", FULL); scope.place("label", (0, 0, 1, title * .95) if side else (edge, 0, title * .95, 1))
    plate(band, "label", "bgShp", None, None, "all", *SOFT, margin=.2)
    loop.each("followSib", "sibTrans", cnt=1).node("space").alg("sp").shape().shows()

    # The tree begins where the bands do and leaves room for their names, if there are any.
    grove = s.node("grove")
    for scope, named in zip(grove.when("cnt", "gte", 2, axis="ch", ptType="node"), (True, False)):
        if side:
            towards(scope, "lin", {"linDir": "fromL", "horzAlign": "l"}, {"linDir": "fromR", "horzAlign": "r"}, vertAlign="b" if named else "mid")
        elif named:
            towards(scope, "lin", {"horzAlign": "r"}, {"horzAlign": "l"}, linDir="fromT", vertAlign="t")
        else:
            scope.alg("lin", linDir="fromT", vertAlign="t")
    grove.shape().shows()
    pick = grove.choose()
    for level in levels:
        branch = pick.when("maxDepth", "equ", level, **first) if level < most else pick.other()
        names = [f"box{key}" for key in range(1, min(level, 4) + 1)]
        branch.let(by_level[level], f"plot.{long} = {by_level[level]}", f"plot.{high} = {room} {high}", *(f"*tree.{column} = {room / max(1, count - level + 1):.5g} {high}" for count, column in by_count.items()),
                   *(f"*{name}.font == 65" for name in names), *(f"*{one}.font <= *{other}.font" for one in names for other in names if one != other))
    plot = grove.node("plot").alg("composite").shape().shows()
    plot.place("canvas", FULL); plot.place("tree", FULL)
    plot.node("canvas").alg("sp").shape().shows()       # counts as full, however little the tree fills
    wood = plot.node("tree")
    pick = wood.choose()
    for count, column in by_count.items():
        branch = pick.when("cnt", "lte", count, **first) if count != counts[-1] else pick.other()
        branch.let(column, "userY")
        for key in (1, 2):
            branch.let(f"*post{key}.{high} = .86 {column}", f"*post{key}.{high} <= {.55 if side else 2.2} userY", f"*twigs{key}.sibSp = .14 {column}")
    Tree.within(wood, lambda scope, key: scope.words(f"box{key}", SOLID[key], None, "self", *LEAF, margin=.15), lambda key: box(f"box{key}", 0, 0, 1, 1), side=side)


recipe("hierarchy5")(lambda s: banded(s, True))
recipe("hierarchy6")(lambda s: banded(s, False))
