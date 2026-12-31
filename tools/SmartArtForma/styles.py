"""The 14 quick styles (dgm:styleDef): which line, fill and effect of the document's theme the shapes take, and the relief."""
import xml.etree.ElementTree as ET
from typing import NamedTuple
from kit import A, D

# The labels Office gives shapes; a palette or style without one of them would leave shapes without colors.
LABELS = sorted([f"{kind}{n}" for kind in ("node", "asst", "fgAcc") for n in range(5)] + [f"parChTrans{d}{n}" for d in ("1D", "2D") for n in range(1, 5)]
                + "lnNode1 alignNode1 vennNode1 callout revTx bgShp dkBgShp trBgShp fgShp fgImgPlace1 alignImgPlace1 bgImgPlace1 sibTrans1D1 sibTrans2D1 fgSibTrans2D1 bgSibTrans2D1".split()
                + "alignAcc1 trAlignAcc1 bgAcc1 conFgAcc1 solidFgAcc1 solidAlignAcc1 solidBgAcc1 fgAccFollowNode1 alignAccFollowNode1 bgAccFollowNode1".split())


class Finish(NamedTuple):
    titles: tuple
    line: int            # of the main shapes: 0 none, 1 to 3 the theme's lines
    fill: int
    effect: int
    material: str = ""
    light: str = ""
    bevel: str = ""
    edge: float = 0      # width of the relief's edge, in points
    depth: float = 0     # how far the shapes stand out, in points
    camera: str = "orthographicFront"
    letters: str = "lt1" # on the main shapes: black where the theme's fill makes them pale


FINISHES = {
    "simple1": Finish(("Papier", "Paper"), 2, 1, 0),
    "simple2": Finish(("Feder", "Pen"), 3, 1, 0),
    "simple3": Finish(("Seide", "Silk"), 1, 2, 1, letters="dk1"),
    "simple4": Finish(("Lichtkante", "Rim light"), 1, 3, 2),
    "simple5": Finish(("Plakat", "Poster"), 3, 3, 3),
    "3d1": Finish(("Lack", "Lacquer"), 0, 3, 1, "plastic", "balanced", "convex", 1.5, 1),
    "3d2": Finish(("Gravur", "Engraving"), 1, 1, 0, "matte", "twoPt", "relaxedInset", 2, .5),
    "3d3": Finish(("Siebdruck", "Screen print"), 3, 1, 0, "flat", "flat", "angle", 1, 1.5, "obliqueBottomRight"),
    "3d4": Finish(("Kreide", "Chalk"), 1, 1, 1, "powder", "soft", "softRound", 2.25, .85),
    "3d5": Finish(("Klinker", "Clinker"), 1, 1, 2, "warmMatte", "morning", "hardEdge", .8, 3, "obliqueBottom"),
    "3d6": Finish(("Karton", "Cardstock"), 1, 1, 0, "matte", "flat", "slope", .6, 1.35, "obliqueRight"),
    "3d7": Finish(("Titan", "Titanium"), 1, 3, 1, "softmetal", "chilly", "coolSlant", 1.7, 1.4),
    "3d8": Finish(("Bernstein", "Amber"), 0, 3, 2, "warmMatte", "sunset", "circle", 1.9, 1.3),
    "3d9": Finish(("Relief", "Relief"), 1, 1, 3, "softEdge", "brightRoom", "angle", 1.25, 3.9, "obliqueTopLeft"),
}


def write(urn, key, category, order):
    finish = FINISHES[key]
    root = ET.Element(D + "styleDef", uniqueId=urn + "quickstyle/" + key)
    for lang, title in zip(("de-DE", "en-US"), finish.titles):
        ET.SubElement(root, D + "title", lang=lang, val=title)
    ET.SubElement(root, D + "desc", val="")
    ET.SubElement(ET.SubElement(root, D + "catLst"), D + "cat", type=category, pri=str(order))
    ET.SubElement(ET.SubElement(root, D + "scene3d"), A + "camera", prst="orthographicFront")
    ET.SubElement(root.find(D + "scene3d"), A + "lightRig", rig="threePt", dir="t")
    for label in LABELS:
        part = ET.SubElement(root, D + "styleLbl", name=label)
        main = label.startswith(("node", "asst", "alignNode", "lnNode"))
        flat = "1D" in label or label in ("revTx", "callout") or "Shp" in label or "ImgPlace" in label
        relief = finish.material and not flat
        if relief:
            scene = ET.SubElement(part, D + "scene3d")
            ET.SubElement(scene, A + "camera", prst=finish.camera)
            ET.SubElement(scene, A + "lightRig", rig=finish.light, dir="t")
            shape = ET.SubElement(part, D + "sp3d", extrusionH=str(round(12700 * finish.depth)), prstMaterial=finish.material)
            edge = str(round(12700 * finish.edge)); ET.SubElement(shape, A + "bevelT", w=edge, h=edge, prst=finish.bevel)
        # Outlined shapes, lines and connectors keep a line whatever the style does with the faces.
        line = 0 if label == "revTx" else 1 if "1D" in label or label == "callout" else 2 if "Acc" in label and "Follow" not in label else 0 if "Shp" in label or "Trans2D" in label else max(finish.line, 1) if main and finish.line else finish.line
        fill = 0 if label == "revTx" or "1D" in label else finish.fill if main or label == "vennNode1" or "Trans2D" in label else 1
        effect = finish.effect if main else 0
        refs = ET.SubElement(part, D + "style")
        for kind, index in (("lnRef", line), ("fillRef", fill), ("effectRef", effect)):
            ET.SubElement(ET.SubElement(refs, A + kind, idx=str(index)), A + "scrgbClr", r="0", g="0", b="0")
        ET.SubElement(ET.SubElement(refs, A + "fontRef", idx="minor"), A + "schemeClr", val=finish.letters if main else "tx1")
    return root
