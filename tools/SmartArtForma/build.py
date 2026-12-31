"""Makes the SmartArt definitions FreeSlate gives its own diagrams.

    python build.py                       writes src/FreeSlate/Resources/smartArtDefs.bin
    python build.py <folder> [modules]    writes them as files, <folder>/{layout,colors,quickstyle}/<key>.xml, to look at
                                          them (of the layouts only those of the named modules)
"""
import importlib, pathlib, struct, sys, zlib
import xml.etree.ElementTree as ET
from kit import A, Book, D, Scope
from registry import RECIPES
import catalog, lint, palettes, styles

URN = "urn:freeslate.app/forma/"
MODULES = "processes,timelines,lists,cards,circles,relations,trees,pictures"
NUMBERS = "{http://schemas.microsoft.com/office/drawing/2016/11/diagram}"
for prefix, name in (("dgm", D), ("a", A), ("dgm1611", NUMBERS)):
    ET.register_namespace(prefix, name[1:-1])


def model(parent, name, tree):
    """Points without words of their own: Office shows its placeholder, in the language it speaks."""
    data = ET.SubElement(ET.SubElement(parent, D + name), D + "dataModel")
    points, links = ET.SubElement(data, D + "ptLst"), ET.SubElement(data, D + "cxnLst")
    ET.SubElement(points, D + "pt", modelId="0", type="doc")
    count = 0

    def add(parent, branch):
        nonlocal count
        for order, under in enumerate(branch):
            count += 1
            me = str(count)
            ET.SubElement(ET.SubElement(points, D + "pt", modelId=me), D + "prSet", phldr="1")
            ET.SubElement(links, D + "cxn", modelId=str(1000 + count), srcId=parent, destId=me, srcOrd=str(order), destOrd="0")
            add(me, under)
    add("0", tree)
    ET.SubElement(data, D + "bg"); ET.SubElement(data, D + "whole")


def numbers(root, leading):
    """Has Office number the points itself: into the transitions behind them ([MS-ODRAWXML] 2.28)."""
    extension = ET.SubElement(ET.SubElement(root, D + "extLst"), A + "ext", uri="{4F341089-5ED1-44EC-B178-C955D00A3D55}")
    level = ET.SubElement(ET.SubElement(extension, NUMBERS + "autoBuNodeInfoLst"), NUMBERS + "autoBuNodeInfo", lvl="1", ptType="sibTrans")
    ET.SubElement(ET.SubElement(level, NUMBERS + "buPr", prefix="", leadZeros=str(int(leading))), A + "buAutoNum", type="arabicPlain")


def layout(key):
    sample, german, english, german_text, english_text = catalog.ENTRIES[key]
    root = ET.Element(D + "layoutDef", uniqueId=f"{URN}layout/{key}")
    for lang, title in (("de-DE", german), ("en-US", english)):
        ET.SubElement(root, D + "title", lang=lang, val=title)
    for lang, title in (("de-DE", german_text), ("en-US", english_text)):
        ET.SubElement(root, D + "desc", lang=lang, val=title)
    ET.SubElement(ET.SubElement(root, D + "catLst"), D + "cat", type=catalog.CATEGORY[key], pri=str(1000 * (1 + list(catalog.CATEGORY).index(key))))
    tree = catalog.sample(sample)
    for name in ("sampData", "styleData", "clrData"):
        model(root, name, tree)
    RECIPES[key](Scope(Book(), root).node("diagram"))
    if key in catalog.NUMBERED:
        numbers(root, key in catalog.LEADING)
    return root


def definitions(modules=MODULES):
    """The definitions of the three kinds by their keys, the layouts in the order of the catalog."""
    for module in modules.split(","):
        importlib.import_module(module)
    colors = {k: palettes.write(URN, k, p, "mainScheme" if k[6] == "0" else k[:7] if k[0] == "a" else "colorful", 1000 * i, styles.LABELS) for i, (k, p) in enumerate(palettes.palettes().items(), 1)}
    finish = {k: styles.write(URN, k, "3D" if k[0] == "3" else "simple", 1000 * i) for i, k in enumerate(styles.FINISHES, 1)}
    return {"layout": {k: layout(k) for k in catalog.CATEGORY if k in RECIPES}, "colors": colors, "quickstyle": finish}


def packed(made):
    """The container Pptx/SmartArt/Library.cs reads: for every definition its key, id and category and its XML."""
    raw = bytearray(struct.pack("<3H", *map(len, made.values())))
    for key, root in (entry for kind in made.values() for entry in kind.items()):
        xml = ET.tostring(root, encoding="UTF-8", xml_declaration=True)
        fields = [v.encode() for v in (key, root.get("uniqueId"), root.find(f"{D}catLst/{D}cat").get("type"))]
        raw += bytes(map(len, fields)) + b"".join(fields) + struct.pack("<I", len(xml)) + xml
    deflate = zlib.compressobj(9, zlib.DEFLATED, -15)
    return struct.pack("<4sHI", b"FSSA", 1, len(raw)) + deflate.compress(bytes(raw)) + deflate.flush()


if __name__ == "__main__":
    made = definitions(*sys.argv[2:3])
    faults = [f for key, root in made["layout"].items() for f in lint.check(key, root)]
    if len(sys.argv) > 1:
        for kind, roots in made.items():
            folder = pathlib.Path(sys.argv[1], kind); folder.mkdir(parents=True, exist_ok=True)
            for key, root in roots.items():
                ET.indent(root, " ")
                (folder / f"{key}.xml").write_bytes(ET.tostring(root, encoding="UTF-8", xml_declaration=True))
    elif not faults and set(made["layout"]) == set(catalog.ENTRIES):
        target = pathlib.Path(__file__).resolve().parents[2] / "src/FreeSlate/Resources/smartArtDefs.bin"
        target.write_bytes(packed(made))
        print(target.name, target.stat().st_size, "bytes")
    else:
        faults += [f"{key}: no recipe" for key in catalog.ENTRIES if key not in made["layout"]]
    print("\n".join([", ".join(f"{len(roots)} {kind}" for kind, roots in made.items()), *faults[:40]]))
    sys.exit(bool(faults))
