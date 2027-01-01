"""The rules of ISO 19005-2 and -3 that a program can check, read with pypdf and fontTools, apart from the code that makes the files."""
import re
import sys
from io import BytesIO
from xml.etree import ElementTree

import pypdf
from fontTools import agl
from fontTools.cffLib import CFFFontSet
from fontTools.ttLib import TTFont
from pypdf.generic import ArrayObject, BooleanObject, ByteStringObject, ContentStream, DictionaryObject, IndirectObject, NameObject, StreamObject, TextStringObject

OPERATORS = set(b"b B b* B* BDC BMC BT BX c cm CS cs d d0 d1 Do DP EMC ET EX f F f* G g gs h i j J K k l m M MP n q Q re RG rg ri s S SC sc SCN scn sh T* Tc Td TD Tf Tj TJ TL Tm Tr Ts Tw Tz v w W W* y ' \"".split()) | {b"INLINE IMAGE"}
FILTERS = {"/ASCIIHexDecode", "/ASCII85Decode", "/FlateDecode", "/RunLengthDecode", "/CCITTFaxDecode", "/JBIG2Decode", "/DCTDecode", "/JPXDecode"}
INTENTS = {"/RelativeColorimetric", "/AbsoluteColorimetric", "/Perceptual", "/Saturation"}
BLENDS = {"/" + n for n in "Normal Compatible Multiply Screen Overlay Darken Lighten ColorDodge ColorBurn HardLight SoftLight Difference Exclusion Hue Saturation Color Luminosity".split()}
NOTES = {"/" + n for n in "Text Link FreeText Line Square Circle Polygon PolyLine Highlight Underline Squiggly StrikeOut Stamp Caret Ink Popup FileAttachment Widget PrinterMark TrapNet Watermark Redact".split()}
ACTIONS = {"/GoTo", "/GoToR", "/GoToE", "/Thread", "/URI", "/Named", "/SubmitForm"}
COUNTS = {"/DeviceGray": 1, "/DeviceRGB": 3, "/DeviceCMYK": 4, "/G": 1, "/RGB": 3, "/CMYK": 4}
RDF = "{http://www.w3.org/1999/02/22-rdf-syntax-ns#}"
FAMILIAR = {
    "http://purl.org/dc/elements/1.1/": "contributor coverage creator date description format identifier language publisher relation rights source subject title type",
    "http://ns.adobe.com/xap/1.0/": "Advisory BaseURL CreateDate CreatorTool Identifier Label MetadataDate ModifyDate Nickname Rating Thumbnails",
    "http://ns.adobe.com/pdf/1.3/": "Keywords PDFVersion Producer", "http://ns.adobe.com/xap/1.0/rights/": "Certificate Marked Owner UsageTerms WebStatement",
    "http://ns.adobe.com/xap/1.0/mm/": "DerivedFrom DocumentID History InstanceID ManagedFrom Manager ManageTo ManageUI ManagerVariant RenditionClass RenditionParams VersionID Versions",
    "http://www.aiim.org/pdfa/ns/id/": "part conformance amd corr"}


def plain(value):
    value = value.get_object() if isinstance(value, IndirectObject) else value
    return value.value if isinstance(value, BooleanObject) else value


class Archive:
    def __init__(self, data):
        self.data, self.found = data, {}
        self.reader = pypdf.PdfReader(BytesIO(data))
        self.root = self.reader.trailer["/Root"]
        self.seen, self.fonts, self.meant, self.inks, self.part, self.level = set(), {}, None, {}, None, None

    def wrong(self, text):
        self.found[text] = self.found.get(text, 0) + 1

    def check(self):
        self.file()
        self.metadata()
        self.intent()
        self.objects()
        self.catalog()
        for number, page in enumerate(self.reader.pages):
            self.page(page)
        for font, codes in self.fonts.values():
            self.font(font, codes)
        return sorted(self.found)

    def file(self):
        if not re.match(rb"%PDF-1\.[0-7]\r?\n%[\x80-\xff]{4}", self.data):
            self.wrong("header")
        if "/Encrypt" in self.reader.trailer or len(self.reader.trailer.get("/ID", [])) != 2:
            self.wrong("trailer")
        if not self.data.rstrip(b"\r\n").endswith(b"%%EOF"):
            self.wrong("data behind the end")

    def metadata(self):
        raw = plain(self.root.get("/Metadata"))
        text = raw.get_data() if raw is not None else b""
        if re.search(rb"<\?xpacket[^>]*(bytes|encoding)=", text):
            self.wrong("packet with a length or an encoding")
        try:
            tree = ElementTree.fromstring(text.decode("utf-8-sig").strip())
        except ElementTree.ParseError:
            return self.wrong("no metadata")
        known = {(s, n) for s, names in FAMILIAR.items() for n in names.split()}
        schema, prop = "{http://www.aiim.org/pdfa/ns/schema#}", "{http://www.aiim.org/pdfa/ns/property#}"
        for item in tree.iter(schema + "namespaceURI"):
            parents = {c: p for p in tree.iter() for c in p}
            for name in parents[item].iter(prop + "name"):
                known.add((item.text, name.text))
        for description in tree.iter(RDF + "Description"):
            for element in description:
                space, name = element.tag[1:].split("}")
                if space.startswith("http://www.aiim.org/pdfa/ns/extension"):
                    continue
                if (space, name) not in known:
                    self.wrong(f"property {space}{name} without a description")
                if space == "http://www.aiim.org/pdfa/ns/id/":
                    if name == "part":
                        self.part = element.text
                    if name == "conformance":
                        self.level = element.text
        if self.part not in ("2", "3") or self.level not in ("A", "B", "U"):
            self.wrong("the file does not say what it is")

    def intent(self):
        intents = [plain(i) for i in plain(self.root.get("/OutputIntents", []))]
        mine = [i for i in intents if i.get("/S") == "/GTS_PDFA1"]
        if len(mine) != 1 or len({i.raw_get("/DestOutputProfile").idnum for i in intents if "/DestOutputProfile" in i}) != 1:
            return self.wrong("output intent")
        profile = mine[0]["/DestOutputProfile"]
        data = profile.get_data()
        self.meant = {b"GRAY": 1, b"RGB ": 3, b"CMYK": 4}.get(data[16:20])
        if data[12:16] not in (b"prtr", b"mntr") or data[8] > 4 or data[36:40] != b"acsp" or profile["/N"] != self.meant:
            self.wrong("profile of the output intent")

    def objects(self):
        stack, seen = [self.reader.trailer.raw_get("/Root")], set()
        while stack:
            value = stack.pop()
            if isinstance(value, IndirectObject):
                if (value.idnum, value.generation) in seen:
                    continue
                seen.add((value.idnum, value.generation))
                value = value.get_object()
            if isinstance(value, DictionaryObject):
                if isinstance(value, StreamObject):
                    if value.keys() & {"/F", "/FFilter", "/FDecodeParms"} and not isinstance(value, pypdf.generic.EncodedStreamObject) or "/F" in value and value.get("/Type") != "/Filespec":
                        self.wrong("stream in another file")
                    names = plain(value.get("/Filter", []))
                    for name in names if isinstance(names, list) else [names]:
                        if plain(name) not in FILTERS:
                            self.wrong(f"filter {plain(name)}")
                if value.get("/Type") == "/Action" or "/S" in value and value.get("/S") in ("/JavaScript", "/Launch", "/Sound", "/Movie", "/ResetForm", "/ImportData", "/Hide", "/SetOCGState", "/Rendition", "/Trans", "/GoTo3DView"):
                    if value.get("/S") not in ACTIONS or value.get("/S") == "/Named" and value.get("/N") not in ("/NextPage", "/PrevPage", "/FirstPage", "/LastPage"):
                        self.wrong(f"action {value.get('/S')}")
                if "/EF" in value:
                    if not {"/F", "/UF"} <= value.keys() or self.part == "3" and "/AFRelationship" not in value:
                        self.wrong("attached file without its names")
                for name in list(value.keys()):
                    if len(name) > 128:
                        self.wrong("name too long")
                    if name != "/Parent":
                        stack.append(value.raw_get(name))
            elif isinstance(value, ArrayObject):
                stack.extend(value)
            elif isinstance(value, (TextStringObject, ByteStringObject)) and len(value) > 32767:
                self.wrong("string too long")

    def catalog(self):
        for key in ("/AA", "/Requirements", "/NeedsRendering"):
            if key in self.root:
                self.wrong(f"catalog {key}")
        names = plain(self.root.get("/Names", {}))
        for key in ("/JavaScript", "/AlternatePresentations"):
            if key in names:
                self.wrong(f"names {key}")
        form = plain(self.root.get("/AcroForm", {}))
        if "/XFA" in form or plain(form.get("/NeedAppearances")):
            self.wrong("form")
        layers = plain(self.root.get("/OCProperties"))
        if layers:
            groups = {g.idnum for g in plain(layers["/OCGs"])}
            choices = [plain(layers["/D"])] + [plain(c) for c in plain(layers.get("/Configs", []))]
            if len({str(c.get("/Name", "")) for c in choices}) != len(choices) or any(not c.get("/Name") for c in choices):
                self.wrong("layers without a name")
            for choice in choices:
                if "/AS" in choice:
                    self.wrong("layers that change")
                if "/Order" in choice:
                    listed = set()

                    def collect(items):
                        for item in items:
                            if isinstance(item, IndirectObject) and isinstance(plain(item), DictionaryObject):
                                listed.add(item.idnum)
                            elif isinstance(plain(item), ArrayObject):
                                collect(plain(item))
                    collect(plain(choice["/Order"]))
                    if groups - listed:
                        self.wrong("layers that are not listed")

    def page(self, page):
        for key in ("/AA", "/PresSteps"):
            if key in page:
                self.wrong(f"page {key}")
        for key in ("/MediaBox", "/CropBox"):
            x, y, r, t = (float(v) for v in page.get(key, page.mediabox))
            if not all(3 <= v <= 14400 for v in (abs(r - x), abs(t - y))):
                self.wrong("size of a page")
        self.group(page)
        contents = page.get_contents()
        if "/Resources" not in page:
            self.wrong("page without resources")
        if contents is not None:
            self.program(contents, plain(page.get("/Resources", DictionaryObject())), (None, 0), set())
        for note in plain(page.get("/Annots", [])):
            self.note(plain(note))

    def note(self, note):
        kind = note.get("/Subtype")
        if kind not in NOTES:
            return self.wrong(f"annotation {kind}")
        if kind == "/Popup":
            return
        if note.get("/F", 0) & 4 == 0 or note.get("/F", 0) & (1 | 2 | 32 | 256):
            self.wrong("flags of an annotation")
        x, y, r, t = (float(v) for v in note["/Rect"])
        looks = plain(note.get("/AP"))
        if looks is None:
            if kind != "/Link" and x != r and y != t:
                self.wrong(f"annotation {kind} without a look")
        elif set(looks) != {"/N"}:
            self.wrong("annotation with several looks")
        else:
            normal, parent, button = plain(looks["/N"]), note, None
            while button is None and parent is not None:
                button, parent = parent.get("/FT"), plain(parent.get("/Parent"))
            states = not isinstance(normal, StreamObject)
            if states != (kind == "/Widget" and button == "/Btn"):
                self.wrong("states of a look")
            for look in normal.values() if states else [normal]:
                self.form(plain(look), (None, 0), set())
        if kind == "/Widget" and ("/A" in note or "/AA" in note):
            self.wrong("field with an action")

    def group(self, owner):
        group = plain(owner.get("/Group"))
        if group and "/CS" in group:
            self.space(group["/CS"], {})

    def space(self, raw, resources, depth=0):
        value = plain(raw)
        if isinstance(value, NameObject):
            if value in COUNTS:
                count = COUNTS[value]
                name = {1: "/DefaultGray", 3: "/DefaultRGB", 4: "/DefaultCMYK"}[count]
                if count not in (1, self.meant) and name not in plain(resources.get("/ColorSpace", {})):
                    self.wrong(f"color space {value}")
            return
        if not isinstance(value, ArrayObject) or depth > 8:
            return
        kind = plain(value[0])
        if kind == "/ICCBased":
            profile = plain(value[1])
            data = profile.get_data()
            if data[36:40] != b"acsp" or data[8] > 4 or {b"GRAY": 1, b"RGB ": 3, b"Lab ": 3, b"CMYK": 4}.get(data[16:20]) != profile["/N"]:
                self.wrong("profile of a color space")
        elif kind in ("/Indexed", "/I", "/Pattern") and len(value) > 1:
            self.space(value[1], resources, depth + 1)
        elif kind in ("/Separation", "/DeviceN"):
            self.space(value[2], resources, depth + 1)
            if kind == "/Separation":
                mine = repr((plain(value[2]), self.content(value[3])))
                if value[1] not in ("/All", "/None") and self.inks.setdefault(value[1], mine) != mine:
                    self.wrong("ink with two colors")
            else:
                more = plain(value[4]) if len(value) > 4 else {}
                own = set(plain(more.get("/Colorants", {}))) | set(plain(plain(more.get("/Process", {})).get("/Components", [])))
                if set(plain(value[1])) - own - {"/None", "/All", "/Cyan", "/Magenta", "/Yellow", "/Black"}:
                    self.wrong("ink that says nothing about itself")

    @staticmethod
    def content(value):
        value = plain(value)
        return (sorted((k, str(plain(v))) for k, v in value.items() if k != "/Length"), value.get_data() if isinstance(value, StreamObject) else None)

    def form(self, form, state, inside):
        if "/Ref" in form or "/OPI" in form or "/PS" in form or form.get("/Subtype2") == "/PS":
            self.wrong("form with a forbidden entry")
        if "/Resources" not in form:
            self.wrong("form without resources")
        self.group(form)
        if id(form) in inside or len(inside) > 28:
            return
        key = (id(form), id(state[0]), state[1])
        if key in self.seen:
            return
        self.seen.add(key)
        self.program(form, plain(form.get("/Resources", DictionaryObject())), state, inside | {id(form)})

    def image(self, image, resources):
        if "/Alternates" in image or "/OPI" in image or plain(image.get("/Interpolate")) or image.get("/Intent", "/Perceptual") not in INTENTS:
            self.wrong("picture with a forbidden entry")
        if "/ColorSpace" in image:
            self.space(image["/ColorSpace"], resources)
        if isinstance(plain(image.get("/SMask")), StreamObject):
            self.image(plain(image["/SMask"]), resources)

    def settings(self, settings, state, inside):
        if "/TR" in settings or settings.get("/TR2", "/Default") != "/Default" or "/HTP" in settings or settings.get("/HT", "/Default") != "/Default" and plain(settings["/HT"]).get("/HalftoneType") not in (1, 5):
            self.wrong("settings of a printer")
        if settings.get("/RI", "/Perceptual") not in INTENTS or settings.get("/BM", "/Normal") not in BLENDS:
            self.wrong("rendering intent or blend mode")
        mask = plain(settings.get("/SMask"))
        if isinstance(mask, DictionaryObject):
            self.form(plain(mask["/G"]), (None, 0), inside)

    def program(self, program, resources, state, inside):
        names = lambda category: plain(resources.get(category, {}))
        states, most = [], 0
        for operands, name in ContentStream(program, self.reader).operations:
            if name not in OPERATORS:
                self.wrong(f"operator {name.decode('latin-1')}")
            last = operands[-1] if isinstance(operands, list) and operands else None
            if name == b"q":
                states.append(state)
                most = max(most, len(states))
            elif name == b"Q" and states:
                state = states.pop()
            elif name in (b"g", b"G", b"rg", b"RG", b"k", b"K"):
                self.space(NameObject({b"g": "/DeviceGray", b"rg": "/DeviceRGB", b"k": "/DeviceCMYK"}[name.lower()]), resources)
            elif name in (b"cs", b"CS"):
                self.space(names("/ColorSpace").get(last, last), resources)
            elif name == b"ri" and last not in INTENTS:
                self.wrong("rendering intent")
            elif name == b"gs":
                found = plain(names("/ExtGState").get(last))
                if found is None:
                    self.wrong("name of settings")
                else:
                    self.settings(found, state, inside)
            elif name == b"Do":
                found = plain(names("/XObject").get(last))
                if found is None or found.get("/Subtype") not in ("/Form", "/Image"):
                    self.wrong("name of a drawing")
                elif found["/Subtype"] == "/Form":
                    self.form(found, state, inside)
                else:
                    self.image(found, resources)
            elif name == b"sh":
                self.space(plain(names("/Shading")[last])["/ColorSpace"], resources)
            elif name in (b"scn", b"SCN") and isinstance(last, NameObject):
                found = plain(names("/Pattern").get(last))
                if found is None:
                    self.wrong("name of a pattern")
                elif isinstance(found, StreamObject):
                    self.form(found, (None, 0), inside)
                else:
                    self.space(plain(found["/Shading"])["/ColorSpace"], resources)
            elif name == b"INLINE IMAGE":
                settings = operands["settings"]
                if plain(settings.get("/I")) or plain(settings.get("/Interpolate")) or any(f in str(settings.get("/F", settings.get("/Filter", ""))) for f in ("LZW", "Crypt")):
                    self.wrong("picture within a program")
                space = settings.get("/CS", settings.get("/ColorSpace"))
                if space is not None:
                    self.space(names("/ColorSpace").get(space, space) if isinstance(space, NameObject) else space, resources)
            elif name == b"Tf":
                found = names("/Font").raw_get(operands[0]) if operands[0] in names("/Font") else None
                if found is None:
                    self.wrong("name of a font")
                state = (plain(found), state[1])
            elif name == b"Tr":
                state = (state[0], int(last))
            elif name in (b"Tj", b"'", b'"', b"TJ") and state[0] is not None:
                codes = self.fonts.setdefault(id(state[0]), (state[0], {}))[1]
                for part in last if name == b"TJ" else [last]:
                    if isinstance(part, (TextStringObject, ByteStringObject)):
                        data = part.original_bytes
                        size = 2 if state[0]["/Subtype"] == "/Type0" and str(state[0]["/Encoding"]).startswith("/Identity") else 1
                        for i in range(0, len(data) - size + 1, size):
                            code = int.from_bytes(data[i:i + size], "big")
                            codes[code] = codes.get(code, False) or state[1] != 3
                        if state[0]["/Subtype"] == "/Type3":
                            own = plain(state[0].get("/Resources"))
                            if own is None:
                                self.wrong("letters without resources")
                            for letter in plain(state[0]["/CharProcs"]).values():
                                key = (id(plain(letter)), 3)
                                if key not in self.seen:
                                    self.seen.add(key)
                                    self.program(plain(letter), own or {}, state, inside | {id(state[0])})
        if most > 28:
            self.wrong("too many settings at a time")

    def font(self, font, codes):
        name, kind = str(font.get("/BaseFont", "")), font["/Subtype"]
        shown = {c for c, seen in codes.items() if seen}
        composite = kind == "/Type0"
        metrics = plain(plain(font["/DescendantFonts"])[0]) if composite else font
        descriptor = plain(metrics.get("/FontDescriptor", {}))
        if font.get("/Type") != "/Font":
            self.wrong("font without a type")
        if not composite and kind != "/Type3" and shown and not {"/FirstChar", "/LastChar", "/Widths"} <= font.keys():
            self.wrong(f"font {name} without widths")
        self.meaning(font, name, codes, composite)
        if kind == "/Type3":
            named, code = {}, 0
            for item in plain(plain(font["/Encoding"]).get("/Differences", [])):
                if isinstance(item, NameObject):
                    named[code] = item
                    code += 1
                else:
                    code = int(item)
            if any(named.get(c) not in plain(font["/CharProcs"]) for c in codes):
                self.wrong("letter without a program")
            return
        if not shown:
            return
        program = plain(next((descriptor[k] for k in ("/FontFile2", "/FontFile3", "/FontFile") if k in descriptor), None))
        if program is None:
            return self.wrong(f"font {name} is missing")
        if "/CIDSet" in descriptor or "/CharSet" in descriptor:
            self.wrong("list of letters")
        data = program.get_data()
        if "/FontFile" in descriptor:
            return
        bare = "/FontFile3" in descriptor and data[:4] != b"OTTO" and data[:4] not in (b"\0\1\0\0", b"true")
        if "/FontFile3" in descriptor and program.get("/Subtype") != ("/OpenType" if not bare else "/CIDFontType0C" if composite else "/Type1C"):
            self.wrong("kind of a program")
        if composite and not str(font["/Encoding"]).startswith("/Identity"):
            return
        if bare:
            fonts = CFFFontSet()
            fonts.decompile(BytesIO(data), None)
            top = fonts[0]
            letters, scale = top.CharStrings, top.FontMatrix[0] * 1000 if hasattr(top, "FontMatrix") else 1
            order = top.charset
            if composite:
                glyph = lambda c: (f"cid{c:05d}" if hasattr(top, "ROS") else order[c] if c < len(order) else ".notdef")
            else:
                return self.named(font, name, shown, letters, scale)

            def width(g):
                letter = letters[g]
                letter.decompile()
                from fontTools.pens.basePen import NullPen
                letter.draw(NullPen())
                return letter.width * scale
        else:
            face = TTFont(BytesIO(data), lazy=True)
            order, units = range(face["maxp"].numGlyphs), face["head"].unitsPerEm
            # Some fonts leave out the end of this table, which says nothing about widths.
            advances, long = face.reader["hmtx"], int.from_bytes(face.reader["hhea"][34:36], "big")
            if composite:
                table = metrics.get("/CIDToGIDMap")
                if table is None and metrics["/Subtype"] == "/CIDFontType2":
                    self.wrong("no map to the glyphs")
                table = plain(table)
                places = table.get_data() if isinstance(table, StreamObject) else None
                number = lambda c: c if places is None else int.from_bytes(places[2 * c:2 * c + 2], "big")
            else:
                flags, encoding, tables = descriptor.get("/Flags", 0), plain(font.get("/Encoding")), {(t.platformID, t.platEncID): t for t in face["cmap"].tables}
                if flags & 4:
                    if encoding is not None or len(tables) != 1 and (3, 0) not in tables:
                        self.wrong(f"symbolic font {name} with an encoding")
                    table = tables.get((3, 0)) or next(iter(tables.values()))
                    numbers = {name: i for i, name in enumerate(face.getGlyphOrder())}
                    number = lambda c: next((numbers[table.cmap[k]] for k in (0xf000 + c, c, 0xf100 + c) if k in table.cmap), 0)
                else:
                    base = encoding if isinstance(encoding, NameObject) else (encoding or {}).get("/BaseEncoding")
                    if base not in ("/WinAnsiEncoding", "/MacRomanEncoding"):
                        return self.wrong(f"font {name} without a usual encoding")
                    if isinstance(encoding, DictionaryObject) and "/Differences" in encoding and ((3, 1) not in tables or any(isinstance(d, NameObject) and not agl.toUnicode(d[1:]) for d in plain(encoding["/Differences"]))):
                        self.wrong(f"font {name} with names that nobody knows")
                    return
            glyph = number
            width = lambda g: int.from_bytes(advances[4 * min(g, long - 1):][:2], "big") * 1000 / units
        said = self.widths(font, metrics, composite)
        for code in shown:
            g = glyph(code)
            if g not in (letters if bare else order) or g == order[0]:
                self.wrong(f"font {name} shows a letter that it does not have")
            elif abs(width(g) - said(code)) > 1.01:
                self.wrong(f"font {name} has other widths")

    @staticmethod
    def widths(font, metrics, composite):
        if not composite:
            first, values, missing = font["/FirstChar"], plain(font["/Widths"]), plain(metrics.get("/FontDescriptor", {})).get("/MissingWidth", 0)
            return lambda c: float(plain(values[c - first])) if 0 <= c - first < len(values) else float(missing)
        known, items, i = {}, [plain(v) for v in plain(metrics.get("/W", []))], 0
        while i + 1 < len(items):
            if isinstance(items[i + 1], list):
                known.update((int(items[i]) + k, float(plain(v))) for k, v in enumerate(items[i + 1]))
                i += 2
            else:
                known.update((c, float(items[i + 2])) for c in range(int(items[i]), int(items[i + 1]) + 1))
                i += 3
        return lambda c: known.get(c, float(metrics.get("/DW", 1000)))

    def named(self, font, name, shown, letters, scale):
        encoding = plain(font.get("/Encoding"))
        if not isinstance(encoding, DictionaryObject):
            return
        code = 0
        for item in plain(encoding.get("/Differences", [])):
            if isinstance(item, NameObject):
                if code in shown and (item[1:] not in letters or item == "/.notdef"):
                    self.wrong(f"font {name} shows a letter that it does not have")
                code += 1
            else:
                code = int(item)

    def meaning(self, font, name, codes, composite):
        if self.level == "B" or not codes:
            return
        known = plain(font.get("/ToUnicode"))
        if known is None:
            encoding = plain(font.get("/Encoding"))
            base = encoding if isinstance(encoding, NameObject) else (encoding or {}).get("/BaseEncoding")
            if composite and str(encoding).startswith("/Identity") or not composite and base not in ("/WinAnsiEncoding", "/MacRomanEncoding") and not (isinstance(encoding, DictionaryObject) and "/Differences" in encoding):
                self.wrong(f"font {name} does not say what its letters mean")
            return
        text, found = known.get_data().decode("latin-1"), {}
        for block in re.findall(r"beginbfchar(.*?)endbfchar", text, re.S):
            for code, value in re.findall(r"<([0-9A-Fa-f ]+)>\s*<([0-9A-Fa-f ]*)>", block):
                found[int(code.replace(" ", ""), 16)] = value.replace(" ", "")
        for block in re.findall(r"beginbfrange(.*?)endbfrange", text, re.S):
            for first, last, value in re.findall(r"<([0-9A-Fa-f ]+)>\s*<([0-9A-Fa-f ]+)>\s*(<[0-9A-Fa-f ]*>|\[.*?\])", block, re.S):
                values = re.findall(r"<([0-9A-Fa-f ]*)>", value)
                for i in range(int(last.replace(" ", ""), 16) - int(first.replace(" ", ""), 16) + 1):
                    at = values[i] if value[0] == "[" and i < len(values) else f"{int(values[0].replace(' ', ''), 16) + i:0{len(values[0].replace(' ', ''))}X}" if value[0] == "<" else ""
                    found[int(first.replace(" ", ""), 16) + i] = at.replace(" ", "")
        if composite and not str(font["/Encoding"]).startswith("/Identity"):
            return
        for code in codes:
            value = found.get(code, "")
            if not value or any(value[i:i + 4].upper() in ("0000", "FEFF", "FFFE") for i in range(0, len(value), 4)):
                self.wrong(f"font {name} has letters without a meaning")


def problems(data):
    """What keeps a file from being what it says. Each thing once."""
    return Archive(data).check()


if __name__ == "__main__":
    for path in sys.argv[1:]:
        with open(path, "rb") as file:
            print(path, *problems(file.read()), sep="\n  ")
