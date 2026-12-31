"""A small document in which every page is referred to in many ways, and a short description of such documents."""
from io import BytesIO
import re

import pypdf

import test_pdf as core
from test_form_save import FONT
from test_validation import base


def build(parts, modern=False):
    """A file of named objects. The catalog comes first, and @name stands for a reference."""
    numbers = {name: number for number, name in enumerate(parts, 1)}

    def fill(value):
        return re.sub(rb"@(\w+)", lambda m: b"%d 0 R" % numbers[m[1].decode()], value)
    return base(b"", {numbers[name]: fill(value) for name, value in parts.items()}, modern)


def words(text, extra=b""):
    return core.stream(b"/P << /MCID 0 >> BDC BT /F 12 Tf 20 50 Td (%s) Tj ET EMC" % text + extra)


def atlas(modern=False, title=b"", catalog=b"", pages=None, comments=False, **more):
    """Four pages: links, bookmarks, names, an article, fields, tags, labels and inherited entries lead to them.
    More entries of the catalog and of the pages and other or more objects can be given."""
    annotations = {
        "first": ["link1", "link2", "link3", "name1", "yes"], "second": ["name2", "only"], "third": ["link4", "no"], "fourth": ["button"]}
    remarks = {}
    if comments:
        annotations["third"] += ["note", "reply"]
        remarks = dict(note=b"/Subtype /Text /AP << /N @look >> /M (D:20250101120000Z) /T (Ann) /Popup @popup /NM (n1)",
                       reply=b"/Subtype /Text /AP << /N @look >> /M (D:20250101120000Z) /T (Bob) /IRT @note /NM (n2)")
        more = dict(popup=b"<< /Type /Annot /Subtype /Popup /Rect [150 60 190 90] /Parent @note >>") | more
    links = dict(link1=b"/Dest [@second /Fit]", link3=b"/Dest /Third", link4=b"/A << /S /GoTo /D (two) >>",
                 link2=b"/A << /S /GoTo /D (four) /Next << /S /URI /URI (http://example.org/) >> >>")
    widgets = dict(
        name1=b"/Parent @name /AP << /N @look >>", name2=b"/Parent @name /AP << /N @look >>",
        yes=b"/Parent @choice /AS /Off /AP << /N << /Yes @look /Off @look >> >>",
        no=b"/Parent @choice /AS /No /AP << /N << /No @look /Off @look >> >>",
        only=b"/FT /Tx /T (only) /TU (only) /V (one) /AP << /N @look >>"
             b" /AA << /C << /S /JavaScript /JS (event.value = this.getField\\('name'\\).value;) >> >>",
        button=b"/FT /Btn /Ff 65536 /T (button) /TU (button) /MK << /CA (x) >> /AP << /N @look >>"
               b" /A << /S /ResetForm /Fields [(only) @name] >>")
    order = ["first", "second", "third", "fourth"]
    key = 4
    elements, entries, notes = {}, [], {}
    for page in order:
        kids = []
        for name in annotations[page]:
            role = b"/Link" if name in links else b"/Annot" if name in remarks else b"/Form"
            elements["e_" + name] = b"<< /Type /StructElem /S %s /P @s_%s /Pg @%s /Alt (%s) /K << /Type /OBJR /Obj @%s >> >>" % (
                role, page.encode(), page.encode(), name.encode(), name.encode())
            entries.append(b"%d @e_%s" % (key, name.encode()))
            kids.append(b"@e_" + name.encode())
            at = len(notes) * 10 % 90
            notes[name] = (b"<< /Type /Annot /Rect [%d 5 %d 13] /StructParent %d /P @%s /F 4 /Contents (%s) " % (
                at, at + 8, key, page.encode(), name.encode()) +
                (b"/Subtype /Link " + links[name] if name in links else remarks.get(name) or b"/Subtype /Widget " + widgets[name]) + b" >>")
            key += 1
        elements["s_" + page] = b"<< /Type /StructElem /S /Sect /P @document /K [@p_%s %s] >>" % (page.encode(), b" ".join(kids))
        elements["p_" + page] = b"<< /Type /StructElem /S /P /P @s_%s /Pg @%s /K 0 >>" % (page.encode(), page.encode())

    def page(name, parent, extra=b""):
        shown = annotations[name] + (["popup"] if "note" in annotations[name] else [])
        return b"<< /Type /Page /Parent @%s /Contents @w_%s /StructParents %d /Tabs /S /Annots [%s]%s >>" % (
            parent, name.encode(), order.index(name), b" ".join(b"@" + n.encode() for n in shown), extra + (pages or {}).get(name, b""))

    parts = dict(
        catalog=b"<< /Type /Catalog /Pages @pages /Outlines @outlines /StructTreeRoot @tree /MarkInfo << /Marked true >> /Lang (en)"
                b" /OpenAction [@second /Fit] /Names << /Dests << /Names [(four) [@fourth /XYZ 0 90 0] (two) << /D [@second /Fit] >>] >> >>"
                b" /Dests @places /Threads @threads /AcroForm @form /PageMode /UseOutlines"
                b" /PageLabels << /Nums [0 << /S /r >> 2 << /S /D /P (A-) >>] >> /ViewerPreferences << /PrintPageRange [1 2 4 4] >>" + catalog + b" >>",
        pages=b"<< /Type /Pages /Count 4 /MediaBox [0 0 200 100] /Kids [@front @third @back] >>",
        front=b"<< /Type /Pages /Parent @pages /Count 2 /Rotate 90 /Resources @resources /Kids [@first @second] >>",
        back=b"<< /Type /Pages /Parent @pages /Count 1 /CropBox [10 10 190 90] /Resources @resources /Kids [@fourth] >>",
        first=page("first", b"front", b" /B [@bead1]"), second=page("second", b"front", b" /B [@bead2]"),
        third=page("third", b"pages", b" /Resources @resources /B [@bead3]"), fourth=page("fourth", b"back"),
        resources=b"<< /Font << /F @font >> >>", font=FONT,
        w_first=words(title + b"first page"), w_second=words(title + b"second page"),
        w_third=words(title + b"third page"), w_fourth=words(title + b"fourth page"),
        look=core.stream(b"0 0 1 rg 0 0 8 8 re f", b"/Type /XObject /Subtype /Form /BBox [0 0 8 8] /Resources << >>"),
        outlines=b"<< /Type /Outlines /First @one /Last @web /Count 5 >>",
        one=b"<< /Title (One) /Parent @outlines /Next @four /First @two /Last @three /Count 2 /Dest [@first /Fit] >>",
        two=b"<< /Title (Two) /Parent @one /Next @three /A << /S /GoTo /D (two) >> >>",
        three=b"<< /Title (Three) /Parent @one /Prev @two /Dest /Third /C [1 0 0] >>",
        four=b"<< /Title (Four) /Parent @outlines /Prev @one /Next @web /Dest (four) >>",
        places=b"<< /Third [@third /Fit] >>",
        web=b"<< /Title (Web) /Parent @outlines /Prev @four /A << /S /URI /URI (http://example.org/) >> >>",
        threads=b"[@article]", article=b"<< /Type /Thread /F @bead1 /I << /Title (Story) >> >>",
        bead1=b"<< /Type /Bead /T @article /N @bead2 /V @bead3 /P @first /R [0 0 9 9] >>",
        bead2=b"<< /Type /Bead /N @bead3 /V @bead1 /P @second /R [0 0 9 9] >>",
        bead3=b"<< /Type /Bead /N @bead1 /V @bead2 /P @third /R [0 0 9 9] >>",
        form=b"<< /Fields [@name @choice @only @button] /CO [@only] /DA (/F 10 Tf 0 g) /DR << /Font << /F @font >> >> >>",
        name=b"<< /FT /Tx /T (name) /TU (name) /V (Ann) /Kids [@name1 @name2] >>",
        choice=b"<< /FT /Btn /Ff 49152 /T (choice) /TU (choice) /V /No /Kids [@yes @no] >>",
        **notes,
        tree=b"<< /Type /StructTreeRoot /K @document /ParentTreeNextKey %d /ParentTree << /Nums [%s %s] >> >>" % (
            key, b" ".join(b"%d [@p_%s]" % (i, n.encode()) for i, n in enumerate(order)), b" ".join(entries)),
        document=b"<< /Type /StructElem /S /Document /P @tree /K [%s] >>" % b" ".join(b"@s_" + n.encode() for n in order),
        **elements)
    parts.update(more)
    return build(parts, modern)


class Facts:
    """What a file says about its pages, as plain values. Pages are one-based."""

    def __init__(self, data, password=None):
        self.data, self.password = data, password
        self.reader = pypdf.PdfReader(BytesIO(data), strict=True, password=password)
        self.root = self.reader.root_object
        self.numbers = {p.indirect_reference.idnum: i for i, p in enumerate(self.reader.pages, 1)}

    def page(self, raw):
        return self.numbers.get(raw.idnum, "gone") if isinstance(raw, pypdf.generic.IndirectObject) else raw

    def pages(self):
        return [p.extract_text() for p in self.reader.pages]

    def views(self):
        """Rotation and visible area of every page. pypdf hands inherited entries on to the next branch, so the tree is read here."""
        found = []

        def walk(node, given):
            given = given | {k: node[k] for k in ("/Rotate", "/MediaBox", "/CropBox") if k in node}
            if node["/Type"] == "/Page":
                found.append((int(given.get("/Rotate", 0)) % 360, [float(x) for x in given.get("/CropBox", given["/MediaBox"])]))
            for kid in node.get("/Kids", []):
                assert kid.get_object()["/Parent"] == node
                walk(kid.get_object(), given)
        reader = pypdf.PdfReader(BytesIO(self.data), password=self.password)
        walk(reader.root_object["/Pages"], {})
        return found

    def labels(self):
        return list(self.reader.page_labels)

    def names(self):
        found = {}

        def walk(node):
            for kid in node.get("/Kids", []):
                walk(kid.get_object())
            pairs = node.get("/Names", [])
            for key, value in zip(pairs[::2], pairs[1::2]):
                found[str(key)] = self.place(value)
        directory = self.root.get("/Names", {})
        if "/Dests" in directory:
            walk(directory["/Dests"])
        for key, value in self.root.get("/Dests", {}).items():
            found[key] = self.place(value)
        return found

    def place(self, value):
        value = value.get_object()
        if isinstance(value, pypdf.generic.DictionaryObject):
            value = value["/D"]
        if isinstance(value, pypdf.generic.ArrayObject):
            return self.page(value.raw_get(0) if hasattr(value, "raw_get") else list.__getitem__(value, 0))
        return self.names()[str(value)]

    def action(self, value):
        """Every action of a sequence: a page, an address or the kind."""
        value = value.get_object()
        kind = value["/S"]
        first = self.place(value["/D"]) if kind == "/GoTo" else str(value["/URI"]) if kind == "/URI" else str(kind)
        following = value.get("/Next")
        if following is None:
            return [first]
        following = following.get_object()
        return [first] + [a for item in (following if isinstance(following, list) else [following]) for a in self.action(item)]

    def target(self, item):
        return [self.place(item["/Dest"])] if "/Dest" in item else self.action(item["/A"]) if "/A" in item else None

    def links(self):
        return [[self.target(a.get_object()) for a in p.get("/Annots", []) if a.get_object()["/Subtype"] == "/Link"]
                for p in self.reader.pages]

    def outline(self):
        def below(raw):
            node, last, count, items = raw.get_object(), None, 0, []
            at = node.get("/First")
            while at is not None:
                item = at.get_object()
                assert (item.get("/Prev"), item.raw_get("/Parent")) == (last, raw)
                kids, shown = below(at)
                assert abs(item.get("/Count", 0)) == shown
                items.append([str(item["/Title"]), *(self.target(item) or [None]), *kids])
                count += 1 + (shown if item.get("/Count", 0) > 0 else 0)
                last, at = at, item.get("/Next")
            assert node.get("/Last") == last
            return items, count
        if "/Outlines" not in self.root:
            return None
        items, count = below(self.root.raw_get("/Outlines"))
        assert self.root["/Outlines"].get("/Count", 0) in (0, count)
        return items

    def fields(self):
        """Value and pages of every field."""
        where = {a.idnum: i for i, p in enumerate(self.reader.pages, 1) for a in p.get("/Annots", [])}
        found = {}

        def walk(raw, prefix, value):
            node = raw.get_object()
            name = prefix + str(node["/T"]) if "/T" in node else prefix
            value = node.get("/V", value)
            kids = node.get("/Kids")
            if kids is None:
                pages = found.setdefault(name, (None if value is None else str(value), []))[1]
                pages.append(where.get(raw.idnum))
                return
            for kid in kids:
                assert kid.get_object().raw_get("/Parent") == raw
                walk(kid, name + "." if "/T" in kid.get_object() else name, value)
        for raw in self.root.get("/AcroForm", {}).get("/Fields", []):
            assert "/Parent" not in raw.get_object()
            walk(raw, "", None)
        return found

    def article(self):
        found = []
        for raw in self.root.get("/Threads", []):
            first = at = raw.get_object().raw_get("/F")
            pages = []
            while True:
                bead = at.get_object()
                assert bead["/N"]["/V"] == bead
                pages.append(self.page(bead.raw_get("/P")))
                at = bead.raw_get("/N")
                if at == first:
                    break
            found.append(pages)
        return found

    def tags(self):
        """The tree by roles. Content is the number of its page, an annotation what its contents say."""
        if "/StructTreeRoot" not in self.root:
            return None
        root = self.root["/StructTreeRoot"]
        entries = {}

        def collect(node):
            for kid in node.get("/Kids", []):
                collect(kid.get_object())
            pairs = node.get("/Nums", [])
            entries.update(zip(pairs[::2], pairs[1::2]))
        collect(root["/ParentTree"])

        def show(raw, parent, page):
            item = raw.get_object()
            if isinstance(item, int):
                holder = self.reader.pages[page - 1]
                assert entries[holder["/StructParents"]].get_object()[item].idnum == parent.idnum
                return page
            page = self.page(item.raw_get("/Pg")) if "/Pg" in item else page
            if item.get("/Type") == "/OBJR":
                shown = item["/Obj"]
                assert entries[shown["/StructParent"]].idnum == parent.idnum
                return str(shown.get("/Contents"))
            if item.get("/Type") == "/MCR":
                return page
            assert parent is None or item.raw_get("/P").idnum == parent.idnum
            kids = item.get("/K", [])
            return [str(item["/S"])[1:], *(show(k, raw, page) for k in (kids if isinstance(kids, list) else [item.raw_get("/K")]))]
        kids = root["/K"]
        shown = [show(k, None, None) for k in (kids if isinstance(kids, list) else [root.raw_get("/K")])]
        assert root["/ParentTreeNextKey"] > max(entries, default=-1)
        return shown[0] if len(shown) == 1 else shown

    def opening(self):
        return self.place(self.root["/OpenAction"]) if "/OpenAction" in self.root else None

    def comments(self):
        """What the notes on each page say. An answer comes with what it answers."""
        def said(note):
            note = note.get_object()
            return [str(note["/Contents"]), *([str(note["/IRT"]["/Contents"])] if "/IRT" in note else [])]
        return [[said(a) for a in p.get("/Annots", []) if a.get_object()["/Subtype"] == "/Text"] for p in self.reader.pages]

    def printed(self):
        return [int(n) for n in self.root.get("/ViewerPreferences", {}).get("/PrintPageRange", [])]
