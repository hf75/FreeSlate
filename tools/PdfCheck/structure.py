"""The structure of tagged PDF files, held against the rules of ISO 32000 (14.7, 14.8) and ISO 14289-1 a program can check."""
from collections import defaultdict
from io import BytesIO
import re

import pypdf
from pypdf.generic import ArrayObject, ContentStream, DictionaryObject, IndirectObject

KIDS = {"L": {"LI", "Caption", "L"}, "LI": {"Lbl", "LBody"}, "Table": {"TR", "THead", "TBody", "TFoot", "Caption"}, "THead": {"TR"}, "TBody": {"TR"}, "TFoot": {"TR"},
        "TR": {"TH", "TD"}, "TOC": {"TOCI", "TOC", "Caption"}}
PARENTS = {"LI": {"L"}, "Lbl": {"LI", "TOCI", "Note"}, "LBody": {"LI"}, "TR": {"Table", "THead", "TBody", "TFoot"}, "THead": {"Table"}, "TBody": {"Table"}, "TH": {"TR"},
           "TD": {"TR"}, "TOCI": {"TOC"}}
DRAWS = {b"Tj", b"TJ", b"'", b'"', b"f", b"f*", b"F", b"S", b"s", b"B", b"B*", b"b", b"b*", b"sh", b"Do", b"INLINE IMAGE"}


class Element:
    """An element: its role, its entries, and its kids, elements and texts of marked content."""

    def __init__(self, role, entries):
        self.role, self.entries, self.kids, self.links = role, entries, [], 0

    def attributes(self):
        given = self.entries.get("/A")
        given = given.get_object() if given is not None else []
        return {k: v for one in (given if isinstance(given, list) else [given]) for k, v in one.get_object().items() if k != "/O"}

    def __iter__(self):
        yield self
        for kid in self.kids:
            if isinstance(kid, Element):
                yield from kid

    def find(self, *roles):
        return [e for e in self if e.role in roles]

    def text(self):
        return "".join(k if isinstance(k, str) else k.text() for k in self.kids)

    def __str__(self):
        """Role(kids), texts in quotes one after the other; what holds only text without brackets."""
        texts, said = "", []
        for kid in [*self.kids, None]:
            if isinstance(kid, str):
                texts += kid
                continue
            if texts:
                said.append(f"'{texts.strip()}'")
                texts = ""
            if kid is not None:
                said.append(str(kid))
        return self.role + (said[0] if len(said) == 1 and said[0][0] == "'" else f"({' '.join(said)})" if said else "")


def decoder(font):
    """What the codes of a font say."""
    said, width = {}, 2 if font.get("/Subtype") == "/Type0" else 1
    if "/ToUnicode" in font:
        text = font["/ToUnicode"].get_object().get_data().decode("latin-1")
        read = lambda h: bytes.fromhex(h).decode("utf-16-be", "replace")
        for block in re.findall(r"beginbfchar(.*?)endbfchar", text, re.S):
            said.update((int(a, 16), read(b)) for a, b in re.findall(r"<(\w+)>\s*<(\w*)>", block))
        for block in re.findall(r"beginbfrange(.*?)endbfrange", text, re.S):
            for a, b, c in re.findall(r"<(\w+)>\s*<(\w+)>\s*<(\w+)>", block):
                said.update((k, read(c)[:-1] + chr(ord(read(c)[-1]) + k - int(a, 16))) for k in range(int(a, 16), int(b, 16) + 1))
            for a, _, c in re.findall(r"<(\w+)>\s*<(\w+)>\s*\[([^\]]*)\]", block):
                said.update((int(a, 16) + k, read(h)) for k, h in enumerate(re.findall(r"<(\w*)>", c)))
    return lambda raw: "".join(said.get(int.from_bytes(raw[i:i + width], "big"), "" if width == 2 else chr(raw[i])) for i in range(0, len(raw), width))


def spoken(form, reader):
    """All that a form shows, whatever its marks say."""
    text, font, resources = "", None, form["/Resources"].get_object() if "/Resources" in form else {}
    for operands, operator in ContentStream(form, reader).operations:
        if operator == b"Tf":
            font = decoder(resources["/Font"].get_object()[operands[0]].get_object())
        elif operator in (b"Tj", b"TJ"):
            text += "".join(font(part.original_bytes) for part in (operands[0] if operator == b"TJ" else operands) if not isinstance(part, (int, float)))
        elif operator == b"Do" and resources["/XObject"].get_object()[operands[0]].get_object()["/Subtype"] == "/Form":
            text += spoken(resources["/XObject"].get_object()[operands[0]].get_object(), reader)
    return text


def marked(page, reader, forms=None):
    """The texts of the marked content of a page, or of a form that has some of its own, by its numbers; everything that draws is marked,
    and nothing twice. The forms are those that the page draws, by the numbers of their objects."""
    texts, stack, depth, font, fonts = defaultdict(str), [], 0, None, {}
    resources = page["/Resources"].get_object() if "/Resources" in page else {}
    content = page if hasattr(page, "get_data") else page.get("/Contents")
    if content is None:
        return texts
    for operands, operator in ContentStream(content, reader).operations:
        inside = [m for _, m, _, _ in stack if m is not None]
        if operator in (b"BDC", b"BMC"):
            given = operands[1] if operator == b"BDC" else {}
            # Some programs name properties that are nowhere.
            given = given if isinstance(given, DictionaryObject) or given == {} else resources.get("/Properties", DictionaryObject()).get_object().get(given, DictionaryObject()).get_object()
            number = given.get("/MCID")
            if number is not None:
                assert not inside, "marked content within marked content"
                assert number not in texts, "a number of marked content twice"
                texts[number] = ""
            else:
                assert operands[0] != "/Artifact" or not inside, "an artifact within content"
            stack.append((operands[0], number, depth, operands[0] == "/Span" and "/ActualText" in given))
            if stack[-1][3] and (inside or number is not None):
                texts[number if number is not None else inside[-1]] += str(given["/ActualText"])
        elif operator == b"EMC":
            _, number, begun, _ = stack.pop()
            assert number is None or begun == depth, "a mark that crosses the graphics state"
        elif operator in (b"q", b"Q"):
            depth += 1 if operator == b"q" else -1
        elif operator == b"Tf":
            font = operands[0]
        elif operator in DRAWS:
            drawn = resources["/XObject"].get_object()[operands[0]].get_object() if operator == b"Do" else {}
            if "/StructParents" in drawn:
                assert not inside and not any(tag == "/Artifact" for tag, *_ in stack), "a form with content of its own within content"
                key = drawn.indirect_reference.idnum
                assert forms is not None and key not in forms, "a form with content of its own drawn twice"
                forms[key] = None
                forms[key] = marked(drawn, reader, forms)
                continue
            if drawn.get("/Subtype") == "/Form" and not inside and not any(tag == "/Artifact" for tag, *_ in stack):
                # Everything in it belongs to the forms that it draws.
                assert not marked(drawn, reader, forms), "content of a form that no element knows"
                continue
            assert any(number is not None or tag == "/Artifact" for tag, number, *_ in stack), f"{operator} that no mark says anything of"
            if drawn.get("/Subtype") == "/Form" and inside:
                texts[inside[-1]] += spoken(drawn, reader)
            if operator in (b"Tj", b"TJ") and inside and not any(said for *_, said in stack):
                if font not in fonts:
                    fonts[font] = decoder(resources["/Font"].get_object()[font].get_object())
                for part in operands[0] if operator == b"TJ" else [operands[0]]:
                    if not isinstance(part, (int, float)):
                        texts[inside[-1]] += fonts[font](part.original_bytes if hasattr(part, "original_bytes") else bytes(part))
    assert not stack, "a mark without an end"
    return texts


def structure(data):
    """The document's element of a tagged file, everything about it checked, and what its catalog and its metadata say."""
    reader = pypdf.PdfReader(BytesIO(data), strict=True)
    root = reader.trailer["/Root"]
    assert root["/MarkInfo"]["/Marked"].value is True
    top, parents = root["/StructTreeRoot"], {}

    def numbers(node):
        for kid in node.get("/Kids", ()):
            numbers(kid.get_object())
        given = node.get("/Nums", ())
        parents.update((int(given[i]), given[i + 1]) for i in range(0, len(given), 2))

    if "/ParentTree" in top:
        numbers(top["/ParentTree"])
    pages = {p.indirect_reference.idnum: i for i, p in enumerate(reader.pages)}
    forms, used, annotated, names = {}, set(), set(), set()
    texts = [marked(p, reader, forms) for p in reader.pages]

    def owner(key, index=None):
        found = parents[int(key)]
        found = found.get_object()[index] if index is not None else found
        return found.idnum

    def read(reference, parent, holder, page):
        entries = reference.get_object()
        made = Element(str(entries["/S"])[1:], entries)
        if holder is not None:
            assert entries.raw_get("/P").idnum == holder, "another parent"
            assert made.role in KIDS.get(parent, {made.role}) and parent in PARENTS.get(made.role, {parent}), f"{made.role} within {parent}"
        page = entries.raw_get("/Pg").idnum if "/Pg" in entries else page
        if made.role == "Note":
            assert entries["/ID"] not in names, "a name twice"
            names.add(entries["/ID"])
        kids = entries.raw_get("/K") if "/K" in entries else ArrayObject()
        kids = kids.get_object() if isinstance(kids, IndirectObject) and isinstance(kids.get_object(), ArrayObject) else kids
        for kid in kids if isinstance(kids, ArrayObject) else [kids]:
            said = kid.get_object() if isinstance(kid, IndirectObject) else kid
            if not isinstance(said, int) and "/Stm" in said:
                at, number = said.raw_get("/Stm").idnum, int(said["/MCID"])
                assert ("form", at, number) not in used, "content twice"
                used.add(("form", at, number))
                assert owner(said["/Stm"]["/StructParents"], number) == reference.idnum, "content of another element"
                made.kids.append(forms[at][number])
            elif isinstance(said, int) or said.get("/Type") == "/MCR":
                at, number = (page, int(said)) if isinstance(said, int) else (said.raw_get("/Pg").idnum, int(said["/MCID"]))
                assert (at, number) not in used, "content twice"
                used.add((at, number))
                assert owner(reader.pages[pages[at]]["/StructParents"], number) == reference.idnum, "content of another element"
                made.kids.append(texts[pages[at]][number])
            elif said.get("/Type") == "/OBJR":
                note = said["/Obj"]
                assert owner(note["/StructParent"]) == reference.idnum and (note["/Subtype"] != "/Link" or note["/Contents"]), "a link without its element or its words"
                annotated.add(said.raw_get("/Obj").idnum)
                made.links += 1
            else:
                made.kids.append(read(kid, made.role, reference.idnum, page))
        return made

    first = top.raw_get("/K")
    first = first.get_object()[0] if isinstance(first.get_object(), ArrayObject) else first
    document = read(first, None, None, None)
    assert document.role == "Document"
    assert used == {(p.indirect_reference.idnum, n) for p, t in zip(reader.pages, texts) for n in t} | {("form", f, n) for f, t in forms.items() for n in t}, "content without an element"
    unseen = {"/Popup", "/PrinterMark", "/TrapNet", "/Watermark"}
    assert annotated == {a.idnum for p in reader.pages for a in p.get("/Annots", ()) if a.get_object().get("/Subtype") not in unseen}, "an annotation without an element"
    assert all(p.get("/Tabs") == "/S" for p in reader.pages if "/Annots" in p), "another order of the tabulator"
    for table in document.find("Table"):
        rows = [row for part in table.kids for row in ([part] if part.role == "TR" else part.kids) if row.role == "TR"]
        taken = defaultdict(int)
        for y, row in enumerate(rows):
            x = 0
            for cell in row.kids:
                given = cell.attributes()
                assert cell.role == "TD" or "/Scope" in given, "a head that says not of what"
                while taken[x, y]:
                    x += 1
                for down in range(int(given.get("/RowSpan", 1))):
                    for across in range(int(given.get("/ColSpan", 1))):
                        taken[x + across, y + down] += 1
        filled = {k for k, v in taken.items() if v}
        assert all(v <= 1 for v in taken.values()) and (not filled or len(filled) == (max(x for x, _ in filled) + 1) * len(rows)), "a table with holes"
    metadata = root["/Metadata"].get_object().get_data().decode() if "/Metadata" in root else ""
    if "pdfuaid:part" in metadata:
        level = 0
        for heading in document.find(*(f"H{i}" for i in range(1, 7))):
            assert int(heading.role[1]) <= level + 1, "a level left out"
            level = int(heading.role[1])
        assert all("/Alt" in e.entries for e in document.find("Figure", "Formula")) and root["/Lang"] and reader.metadata["/Title"]
        assert root["/ViewerPreferences"]["/DisplayDocTitle"].value is True
    return document, root, metadata
