"""The construction kit of the Forma layouts: SmartArt layout definitions (dgm:layoutDef) that Office lays out as meant.

Office passes over a definition it dislikes without a word and draws its plain block list, or nothing at all. The kit keeps
the rules measured in PowerPoint and Word, so that a recipe cannot break them:
  - every name in a file is used once (layout nodes, loops, choices and their branches);
  - a layout node has one constraint list: sizes stand in the node itself, or in every branch of a choice;
  - a shape that holds nothing has the algorithm "sp" (an empty "composite" makes the whole diagram vanish);
  - a node that shows no text says so with an empty presOf.

Sizes are written as short sentences, see Scope.let: "card.h = .6 card.w", "*title.font == 65", "lMarg = .3 font".
"""
import re
import xml.etree.ElementTree as ET

D = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

PROPERTY = {"font": "primFontSz", "font2": "secFontSz", "cx": "ctrX", "cy": "ctrY", "dl": "lOff", "dt": "tOff",
            "dw": "wOff", "dh": "hOff", "dx": "ctrXOff", "dy": "ctrYOff", "dr": "rOff", "db": "bOff"}
KINDS = set("""alignOff b begMarg begPad bendDist bMarg bOff connDist ctrX ctrXOff ctrY ctrYOff diam endMarg endPad h hArH hOff
l lMarg lOff primFontSz pyraAcctRatio r rMarg rOff secFontSz secSibSp sibSp sp stemThick t tMarg tOff w wArH wOff""".split()) | {"user" + c for c in "ABCDEFGHIJKLMNOPQRSTUVWXYZ"}
SENTENCE = re.compile(r"^(?P<far>\*?)(?:(?P<name>@?\w+)\.)?(?P<type>\w+)\s*(?P<op><=|>=|==|=|$)\s*(?P<number>-?[\d.]+(?:e-?\d+)?)?\s*"
                      r"(?:(?P<reffar>\*?)(?:(?P<refname>@?\w+)\.)?(?P<ref>[a-zA-Z]\w*))?$")


def text(value):
    return format(value, ".5g") if isinstance(value, float) else str(value)


def target(name, kind, value):
    return {kind: value[1:]} if value.startswith("@") else {name: value}


class Scope:
    """A place in the definition where nodes, loops, choices and sizes can stand: a layout node, a loop or a branch."""

    def __init__(self, book, element, owner=None):
        self.book, self.element, self.owner = book, element, owner or self

    def add(self, kind, **attributes):
        return ET.SubElement(self.element, D + kind, {k: text(v) for k, v in attributes.items() if v is not None})

    # ---- structure

    def node(self, name, label=None, **attributes):
        self.book.claim(name)
        return Scope(self.book, self.add("layoutNode", name=name, styleLbl=label, **attributes))

    def each(self, axis="ch", kind="node", *, name="each", **attributes):
        """A loop over the points an axis selects."""
        return Scope(self.book, self.add("forEach", name=self.book.fresh(name), axis=axis, ptType=kind, **attributes), self.owner)

    def again(self, name):
        """The body of the loop of that name once more, for the points here (trees)."""
        self.add("forEach", name=self.book.fresh("again"), ref=name)

    def choose(self):
        return Choice(self.book, self.add("choose", name=self.book.fresh("pick")), self.owner)

    def when(self, func, op, val, **attributes):
        """A choice of two: the branch where the condition holds and the other one."""
        choice = self.choose()
        return choice.when(func, op, val, **attributes), choice.other()

    def kids(self, top=False):
        """The branch for diagrams in which any point here has subpoints, and the one for those without any. top: asked
        where the diagram begins, not at one of its points."""
        if top:
            return self.when("cnt", "gte", 1, axis="ch ch", ptType="node node")
        return self.when("cnt", "gte", 1, axis="par ch ch", ptType="all node node")

    # ---- what a node is

    def alg(self, kind, **params):
        algorithm = self.add("alg", type=kind)
        for key, value in params.items():
            if value is not None:
                ET.SubElement(algorithm, D + "param", type=key, val=text(value))
        return self

    def shape(self, preset=None, *adjust, **attributes):
        element = self.add("shape", type=preset, **attributes)
        if adjust:
            values = ET.SubElement(element, D + "adjLst")
            for i, value in adjust if isinstance(adjust[0], tuple) else enumerate(adjust, 1):
                ET.SubElement(values, D + "adj", idx=text(i), val=text(value))
        return self

    def shows(self, axis=None, kind="node", **attributes):
        self.add("presOf", **({"axis": axis, "ptType": kind} if axis else {}), **attributes)
        return self

    def vars(self, **values):
        listing = self.add("varLst")
        for key, value in values.items():
            ET.SubElement(listing, D + key, {} if value is None else {"val": text(value)})
        return self

    # ---- sizes

    def let(self, *sentences):
        """Sizes in words: "part.w = .4 h" is the width of the child node "part", 0.4 of this node's height; "*part" means
        the nodes of that name at any depth, "@node" those of points of that kind; "==" makes equal, "<=" and ">=" are bounds. A lone name asks for a value the algorithm gives ("connDist")."""
        listing = self.element.find(D + "constrLst")
        if listing is None:
            listing = self.add("constrLst")
        for sentence in sentences:
            if not isinstance(sentence, str):
                self.let(*sentence)
                continue
            match = SENTENCE.match(sentence.strip())
            if not match:
                raise ValueError("not a size: " + sentence)
            part = match.groupdict()
            attributes = {"type": PROPERTY.get(part["type"], part["type"])}
            if part["name"]:
                attributes |= {"for": "des" if part["far"] else "ch", **target("forName", "ptType", part["name"])}
            if part["ref"]:
                attributes["refType"] = PROPERTY.get(part["ref"], part["ref"])
                if part["refname"]:
                    attributes |= {"refFor": "des" if part["reffar"] else "ch", **target("refForName", "refPtType", part["refname"])}
            if part["op"] not in ("=", ""):
                attributes["op"] = {"==": "equ", "<=": "lte", ">=": "gte"}[part["op"]]
            if part["number"] is not None:
                attributes["fact" if part["ref"] else "val"] = text(float(part["number"]))
            if not {attributes["type"], attributes.get("refType", "w")} <= KINDS:
                raise ValueError("no such size: " + sentence)
            ET.SubElement(listing, D + "constr", attributes)
        return self

    def rule(self, kind, val=None, fact=None, most=None, name=None, far=False):
        listing = self.element.find(D + "ruleLst")
        if listing is None:
            listing = self.add("ruleLst")
        target = {"for": "des" if far else "ch", "forName": name} if name else {}
        ET.SubElement(listing, D + "rule", {"type": PROPERTY.get(kind, kind), **target, "val": "NaN" if val is None else text(val),
                                            "fact": "NaN" if fact is None else text(fact), "max": "NaN" if most is None else text(most)})
        return self

    # ---- ready parts of a composite

    def place(self, name, box):
        """The box of a child node: (x, y, w, h) in fractions of this node, or sentences without the node's name."""
        if isinstance(box, tuple):
            x, y, w, h = box
            box = [f"l = {x:.5g} w", f"t = {y:.5g} h", f"w = {w:.5g} w", f"h = {h:.5g} h"]
        elif isinstance(box, str):
            box = [s.strip() for s in box.split(",")]
        self.let(*(f"{name}.{s}" for s in box))

    def mark(self, name, label, box, preset="rect", *adjust, **attributes):
        """A shape without text."""
        if box is not None:
            self.place(name, box)
        part = self.node(name, label)
        part.alg("sp").shape(preset, *adjust, **attributes).shows()
        return part

    def photo(self, name, box, preset="roundRect", *adjust, label="fgImgPlace1", **attributes):
        """A place for a picture."""
        return self.mark(name, label, box, preset, *adjust, blipPhldr=1, **attributes)

    def words(self, name, label, box, shows="all", preset="rect", *adjust, align="ctr", anchor="mid", kids="l", bullets=None,
              margin=.3, hidden=False, least=5, grows=False, upright=None, kidsanchor=None, margins=None, **attributes):
        """A shape with text: of the point ("self"), of its subpoints ("kids"), of both ("all") or of the transition after
        it ("link"). The size of the text is set where the diagram begins (Scope.sizes) and shrinks until it fits. grows: the
        shape first gets higher with its text, as far as there is room."""
        if box is not None:
            self.place(name, box)
        part = self.node(name, label)
        level = bullets if bullets is not None else {"all": 2, "kids": 1}.get(shows, 2)
        part.vars(bulletEnabled=1)
        part.alg("tx", parTxLTRAlign=align, shpTxLTRAlignCh=kids if shows == "all" else None, txAnchorVert=anchor,
                 txAnchorVertCh=kidsanchor or anchor, stBulletLvl=level if shows in ("all", "kids") else None, autoTxRot=upright)
        part.shape(preset, *adjust, hideGeom=1 if hidden else None, **attributes)
        SHOWN[shows](part)
        if margins:
            part.let(*margins)
        elif margin is not None:
            part.let(*(f"{side}Marg = {margin} font" for side in "lrtb"))
        if grows:
            part.rule("h", "INF")
        if least:
            part.rule("font", least)
        return part


SHOWN = {
    "self": lambda part: part.shows("self", "node"),
    "kids": lambda part: part.shows("des", "node"),
    "all": lambda part: part.shows("desOrSelf", "node"),
    "link": lambda part: part.shows("followSib", "sibTrans", hideLastTrans=0, cnt=1),
    "itself": lambda part: part.shows("self"),
}


class Choice:
    def __init__(self, book, element, owner):
        self.book, self.element, self.owner = book, element, owner

    def when(self, func, op, val, **attributes):
        branch = ET.SubElement(self.element, D + "if", {k: text(v) for k, v in dict(name=self.book.fresh("when"), **attributes, func=func, op=op, val=val).items() if v is not None})
        return Scope(self.book, branch, self.owner)

    def count(self, n, op="equ", axis="ch", kind="node", **attributes):
        return self.when("cnt", op, n, axis=axis, ptType=kind, **attributes)

    def other(self):
        return Scope(self.book, ET.SubElement(self.element, D + "else", name=self.book.fresh("else")), self.owner)


class Book:
    """The names used in one definition."""

    def __init__(self):
        self.names, self.counts = set(), {}

    def claim(self, name):
        if name in self.names:
            raise ValueError("name used twice: " + name)
        self.names.add(name)
        return name

    def fresh(self, stem):
        while True:
            self.counts[stem] = self.counts.get(stem, 0) + 1
            name = f"{stem}{self.counts[stem]}"
            if name not in self.names:
                return self.claim(name)
