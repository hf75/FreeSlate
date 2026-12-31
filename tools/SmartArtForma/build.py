"""Makes the SmartArt definitions FreeSlate gives its own diagrams.

    python build.py                       writes src/FreeSlate/Resources/smartArtDefs.bin
    python build.py <folder> [modules]    writes them as files, <folder>/{layout,colors,quickstyle}/<key>.xml, to look at
                                          them (of the layouts only those of the named modules)
"""
import importlib, pathlib, struct, sys, zlib
import xml.etree.ElementTree as ET
from kit import A, Book, D, Scope
from registry import RECIPES
import catalog, lint, office, palettes, styles

URN = "urn:freeslate.app/forma/"
MODULES = "processes,timelines,lists,cards,circles,relations,trees,pictures"
LIMITS = catalog.limits()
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
            ET.SubElement(ET.SubElement(points, D + "pt", modelId=me, **({"type": "asst"} if under == "aide" else {})), D + "prSet", phldr="1")
            ET.SubElement(links, D + "cxn", modelId=str(1000 + count), srcId=parent, destId=me, srcOrd=str(order), destOrd="0")
            add(me, [] if under == "aide" else under)
    add("0", tree)
    ET.SubElement(data, D + "bg"); ET.SubElement(data, D + "whole")


def numbers(root, leading):
    """Has Office number the points itself: into the transitions behind them ([MS-ODRAWXML] 2.28)."""
    extension = ET.SubElement(ET.SubElement(root, D + "extLst"), A + "ext", uri="{4F341089-5ED1-44EC-B178-C955D00A3D55}")
    level = ET.SubElement(ET.SubElement(extension, NUMBERS + "autoBuNodeInfoLst"), NUMBERS + "autoBuNodeInfo", lvl="1", ptType="sibTrans")
    ET.SubElement(ET.SubElement(level, NUMBERS + "buPr", prefix="", leadZeros=str(int(leading))), A + "buAutoNum", type="arabicPlain")


def limits(root, levels):
    """Tells Office how many points go below each: in the variables of the diagram and of the nodes that show a point."""
    def tell(node, level):
        most, wished = levels[min(level, 2)] if min(level, 2) < len(levels) else (None, None)
        if most is None and wished is None:
            return
        listing = node.find(D + "varLst")
        if listing is None:
            listing = ET.SubElement(node, D + "varLst")
        at = int(listing.find(D + "orgChart") is not None)
        for name, value in (("chPref", wished), ("chMax", most)):
            if value is not None:
                listing.insert(at, ET.Element(D + name, val=str(value)))

    def visit(element, node, level, kind):
        for child in element:
            if child.tag == D + "layoutNode":
                visit(child, child, level, kind)
            elif child.tag == D + "forEach" and child.get("axis"):
                steps = child.get("axis").split()
                visit(child, node, level + steps.count("ch") - steps.count("par"), child.get("ptType", "all").split()[-1])
            else:
                if child.tag == D + "presOf" and (child.get("axis") or "").split()[:1] == ["self"] and level > 0 and kind in ("node", "nonAsst", "asst") and node not in told:
                    told.append(node); tell(node, level)
                visit(child, node, level, kind)
    top, told = root.find(D + "layoutNode"), []
    tell(top, 0); visit(top, top, 0, "doc")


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
    if key in LIMITS:
        limits(root, LIMITS[key])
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
    """The container Pptx/SmartArt/Library.cs reads: in the order of Office's lists for every definition its key, its id, the
    one of Office's, its category and its XML."""
    raw = bytearray(struct.pack("<3H", *map(len, made.values())))
    for (kind, roots), order in zip(made.items(), (office.LAYOUTS, office.COLORS, office.STYLES)):
        for key, root in sorted(roots.items(), key=lambda entry: order.index(entry[0])):
            xml = ET.tostring(root, encoding="UTF-8", xml_declaration=True)
            fields = [v.encode() for v in (key, root.get("uniqueId"), office.id_of(kind, key), root.find(f"{D}catLst/{D}cat").get("type"))]
            raw += bytes(map(len, fields)) + b"".join(fields) + struct.pack("<I", len(xml)) + xml
    deflate = zlib.compressobj(9, zlib.DEFLATED, -15)
    return struct.pack("<4sHI", b"FSSA", 2, len(raw)) + deflate.compress(bytes(raw)) + deflate.flush()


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
