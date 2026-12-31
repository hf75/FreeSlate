"""The 38 palettes (dgm:colorsDef). All colors are the document's: a theme color, "darker 25 %" for faces that carry
white letters, "lighter 80 %" for quiet ones. Where the letters on a face are left open the quick style decides: white,
or black where it makes the faces pale."""
import xml.etree.ElementTree as ET
from kit import A, D

LEVELS = range(5)


def color(name, *changes):
    """A theme color with its changes: ("lumMod", 75000) …"""
    return name, changes


def darker(name, percent, *more):
    return color(name, ("lumMod", 100000 - percent * 1000), *more)


def lighter(name, percent, *more):
    return color(name, ("lumMod", 100000 - percent * 1000), ("lumOff", percent * 1000), *more)


def clear(value, percent):
    """The color, only so much of it covering."""
    return color(value[0], *value[1], ("alpha", percent * 1000))


WHITE, BLACK, INK = color("lt1"), color("dk1"), color("tx1")


class Palette:
    """Faces for the roles of shapes; the labels of shapes follow in roles()."""

    def __init__(self, titles, main, *, levels=None, outline=False, method="repeat", quiet=None, faces=None):
        self.titles, self.main, self.outline, self.method = titles, main, outline, method
        self.levels = levels or main[:1]               # from the root down, for trees
        self.quiet = quiet or main                     # theme colors behind tints, lines and pictures
        self.faces = faces or main

    def roles(self):
        names = list(dict.fromkeys(c[0] for c in self.quiet))
        tint = lambda percent, *more: [lighter(n, percent, *more) if n not in ("dk1", "dk2") else color(n, ("lumMod", 100000 - percent * 1000), ("lumOff", percent * 1000), *more) for n in names]
        first = names[0]
        strong = self.faces
        letters, face, edge = ([BLACK], [WHITE], strong) if self.outline else ([], strong, [WHITE])
        same = lambda fill, line, text: (fill, line, text)
        result = {
            "node1": same(face, edge, letters),
            "alignNode1": same(face, strong, letters),
            "lnNode1": same(face, edge, letters),
            "vennNode1": same([clear(c, 45) for c in (tint(40) if self.outline else strong)], edge, [INK]),
            "callout": same(strong, tint(40), [INK]),
            "dkBgShp": same([strong[0]], [strong[0]], [WHITE]),
            "bgShp": same([lighter(first, 85)], [lighter(first, 85)], [BLACK]),
            "trBgShp": same([lighter(first, 60, ("alpha", 55000))], [lighter(first, 60)], [BLACK]),
            "fgShp": same([lighter(first, 60)], [WHITE], [BLACK]),
            "revTx": same([clear(WHITE, 0)], [clear(BLACK, 0)], [INK]),
        }
        for label in ("fgImgPlace1", "alignImgPlace1", "bgImgPlace1"):
            result[label] = same(tint(70), [WHITE], [BLACK])
        for label in ("sibTrans2D1", "fgSibTrans2D1", "bgSibTrans2D1"):
            result[label] = same(tint(40), tint(40), [BLACK])
        result["sibTrans1D1"] = same(strong, strong, [INK])
        for label in ("fgAcc1", "conFgAcc1", "alignAcc1", "bgAcc1"):
            result[label] = same([clear(WHITE, 90)], strong, [BLACK])
        for label in ("solidFgAcc1", "solidAlignAcc1", "solidBgAcc1"):
            result[label] = same([WHITE], strong, [BLACK])
        result["trAlignAcc1"] = same([clear(WHITE, 45)], strong, [BLACK])
        for label in ("fgAccFollowNode1", "alignAccFollowNode1", "bgAccFollowNode1"):
            result[label] = same(tint(80), tint(80), [BLACK])
        for depth in LEVELS:
            # The root is node0, its children are node2 and their assistants asst1.
            level = lambda n: [self.levels[min(max(n, 0), len(self.levels) - 1)]]
            deep = level(depth - 1)
            if depth != 1:
                result[f"node{depth}"] = same([WHITE] if self.outline else deep, deep if self.outline else [WHITE], letters)
                result[f"fgAcc{depth}"] = same([clear(WHITE, 90)], deep, [BLACK])
            helper = level(depth)
            result[f"asst{depth}"] = same([WHITE], helper, [BLACK]) if self.outline else same([lighter(helper[0][0], 60)], [WHITE], [BLACK])
            if depth:
                line = [self.levels[min(depth - 1, len(self.levels) - 1)]]
                result[f"parChTrans1D{depth}"] = same(line, line, [INK])
                result[f"parChTrans2D{depth}"] = same([lighter(line[0][0], 40)], [lighter(line[0][0], 40)], [BLACK])
        return result


def accent(n):
    return f"accent{n}"


def palettes():
    result = {
        "accent0_1": Palette(("Schwarze Konturen", "Black outlines"), [color("dk1")], outline=True, quiet=[color("dk1")]),
        "accent0_2": Palette(("Dunkle Konturen", "Dark outlines"), [color("dk2")], outline=True, quiet=[color("dk2")]),
        "accent0_3": Palette(("Dunkle Flächen", "Dark faces"), [color("dk2")], quiet=[color("dk2")]),
    }
    for n in range(1, 7):
        a = accent(n)
        steps = [darker(a, 50), darker(a, 35), darker(a, 25), darker(a, 10)]
        names = lambda de, en: (f"{de}, Akzent {n}", f"{en}, accent {n}")
        result |= {
            f"{a}_1": Palette(names("Konturen", "Outlines"), [darker(a, 25)], outline=True, levels=steps),
            f"{a}_2": Palette(names("Flächen", "Faces"), [darker(a, 25)], levels=steps),
            f"{a}_3": Palette(names("Von dunkel nach hell", "From dark to light"), [darker(a, 50), darker(a, 10)], method="span", levels=steps),
            f"{a}_4": Palette(names("Dunkel, hell, dunkel", "Dark, light, dark"), [darker(a, 50), darker(a, 10), darker(a, 50)], method="span", levels=steps),
            f"{a}_5": Palette(names("Durchscheinend", "Translucent"), [clear(darker(a, 25), 95), clear(darker(a, 25), 75)], method="span", levels=steps, quiet=[color(a)]),
        }
    every = [darker(accent(n), 25) for n in range(1, 7)]
    result["colorful1"] = Palette(("Bunt, alle Akzente", "Colorful, all accents"), every, levels=every)
    for n in range(2, 6):
        a, b = accent(n), accent(n + 1)
        result[f"colorful{n}"] = Palette((f"Zweifarbig, Akzente {n} und {n+1}", f"Two colors, accents {n} and {n+1}"),
                                         [darker(a, 25), darker(b, 25)], levels=[darker(a, 25), darker(b, 25), darker(a, 50), darker(b, 50)])
    return result


def write(urn, key, palette, category, order, labels):
    root = ET.Element(D + "colorsDef", uniqueId=urn + "colors/" + key)
    for lang, title in zip(("de-DE", "en-US"), palette.titles):
        ET.SubElement(root, D + "title", lang=lang, val=title)
    ET.SubElement(root, D + "desc", val="")
    ET.SubElement(ET.SubElement(root, D + "catLst"), D + "cat", type=category, pri=str(order))
    roles = palette.roles()
    for label in labels:
        fill, line, letters = roles[label]
        part = ET.SubElement(root, D + "styleLbl", name=label)
        for kind, colors in (("fillClrLst", fill), ("linClrLst", line), ("txFillClrLst", letters)):
            if not colors:
                continue
            listing = ET.SubElement(part, D + kind, meth=palette.method if colors is palette.main else "repeat")
            for name, changes in colors:
                value = ET.SubElement(listing, A + "schemeClr", val=name)
                for change, amount in changes:
                    ET.SubElement(value, A + change, val=str(amount))
    return root
