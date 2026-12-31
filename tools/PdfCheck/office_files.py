"""The smallest Word, PowerPoint and Excel files that hold what a test needs."""
from io import BytesIO
import zipfile

HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006"
MAIN = "http://schemas.openxmlformats.org/drawingml/2006/main"
W = f'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="{OFFICE}"'
P = f'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="{MAIN}" xmlns:r="{OFFICE}"'
X = f'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="{OFFICE}"'
WORDS = "application/vnd.openxmlformats-officedocument.wordprocessingml."
SLIDES = "application/vnd.openxmlformats-officedocument.presentationml."
SHEETS = "application/vnd.openxmlformats-officedocument.spreadsheetml."


def relations(items):
    """Relationships from (id, kind, target); a kind with ! in front leads out of the file."""
    text = "".join(f'<Relationship Id="{i}" Type="{OFFICE}/{kind.lstrip("!")}" Target="{target}"'
                   f'{" TargetMode=" + chr(34) + "External" + chr(34) if kind[0] == "!" else ""}/>' for i, kind, target in items)
    return f'{HEAD}<Relationships xmlns="{PACKAGE}/relationships">{text}</Relationships>'


def package(main, parts, links):
    """A file of parts {name: (type, xml)} with the relationships {name: [(id, kind, target)]} of each."""
    types = "".join(f'<Override PartName="/{name}" ContentType="{kind}+xml"/>' for name, (kind, _) in parts.items())
    result = BytesIO()
    with zipfile.ZipFile(result, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", f'{HEAD}<Types xmlns="{PACKAGE}/content-types"><Default Extension="rels" '
                         f'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>{types}</Types>')
        archive.writestr("_rels/.rels", relations([("rId1", "officeDocument", main)]))
        for name, (_, xml) in parts.items():
            archive.writestr(name, HEAD + xml)
            if name in links:
                folder, _, last = name.rpartition("/")
                archive.writestr(f"{folder}/_rels/{last}.rels", relations(links[name]))
    return result.getvalue()


def run(text, properties=""):
    return f'<w:r>{f"<w:rPr>{properties}</w:rPr>" if properties else ""}<w:t xml:space="preserve">{text}</w:t></w:r>'


def paragraph(content, properties=""):
    return f'<w:p>{f"<w:pPr>{properties}</w:pPr>" if properties else ""}{content}</w:p>'


def field(code, result):
    """A field as Word saves it, with the result it had."""
    mark = lambda kind: f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>'
    return f'{mark("begin")}<w:r><w:instrText xml:space="preserve"> {code} </w:instrText></w:r>{mark("separate")}{run(result)}{mark("end")}'


def note(number, kind="footnote", properties='<w:vertAlign w:val="superscript"/>'):
    """The mark of a note in the text."""
    return f'<w:r><w:rPr>{properties}</w:rPr><w:{kind}Reference w:id="{number}"/></w:r>'


def word(body, addresses=(), footer=None, page='<w:pgSz w:w="12240" w:h="15840"/>', notes=None):
    """A text of paragraphs. Its relationships L0, L1 and so on lead to the addresses. Notes are {"footnote": [paragraphs of 1, of 2, ...]}."""
    links = [(f"L{i}", "!hyperlink", a) for i, a in enumerate(addresses)]
    headings = "".join(f'<w:style w:type="paragraph" w:styleId="H{i}"><w:name w:val="heading {i}"/><w:pPr><w:outlineLvl w:val="{i - 1}"/></w:pPr></w:style>'
                       for i in range(1, 10))
    styles = (f'<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>'
              f'</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="N"><w:name w:val="Normal"/></w:style>{headings}</w:styles>')
    end = '<w:footerReference w:type="default" r:id="F"/>' if footer else ""
    document = (f'<w:document {W}><w:body>{body}<w:sectPr>{end}{page}<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
                f'w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>')
    parts = {"word/document.xml": (WORDS + "document.main", document), "word/styles.xml": (WORDS + "styles", styles)}
    owned = {"word/document.xml": [("S", "styles", "styles.xml"), *links]}
    if footer:
        parts["word/footer1.xml"] = (WORDS + "footer", f'<w:ftr {W}>{footer}</w:ftr>')
        owned["word/document.xml"].append(("F", "footer", "footer1.xml"))
        owned["word/footer1.xml"] = links
    for kind, texts in (notes or {}).items():
        lines = "".join(f'<w:{kind} w:type="{name}" w:id="{i}">{paragraph(f"<w:r><w:{name}/></w:r>")}</w:{kind}>'
                        for i, name in ((-1, "separator"), (0, "continuationSeparator")))
        texts = "".join(f'<w:{kind} w:id="{i}">{text}</w:{kind}>' for i, text in enumerate(texts, 1))
        parts[f"word/{kind}s.xml"] = (WORDS + kind + "s", f'<w:{kind}s {W}>{lines}{texts}</w:{kind}s>')
        owned["word/document.xml"].append((kind, kind + "s", kind + "s.xml"))
    return package("word/document.xml", parts, owned)


def shape(number, x, y, width, height, text="", kind="", link="", turn=0):
    """A shape at a place in points; the text is runs of DrawingML or plain words."""
    runs = text if text.startswith("<") else f'<a:r><a:rPr lang="en-US" sz="1800"/><a:t>{text}</a:t></a:r>' if text else ""
    place = "".join(f'{n}="{round(v * 12700)}" ' for n, v in (("x", x), ("y", y)))
    size = "".join(f'{n}="{round(v * 12700)}" ' for n, v in (("cx", width), ("cy", height)))
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{number}" name="S{number}">{link}</p:cNvPr><p:cNvSpPr/><p:nvPr>{f"<p:ph {kind}/>" if kind else ""}</p:nvPr></p:nvSpPr>'
            f'<p:spPr><a:xfrm rot="{turn * 60000}"><a:off {place}/><a:ext {size}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p>{runs}</a:p></p:txBody></p:sp>')


def tree(content):
    return ('<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            f'{content}</p:spTree></p:cSld>')


def deck(slides, addresses=(), hidden=()):
    """Slides of shapes, 720 by 540 points. L0 and so on lead to the addresses, S1 and so on to the slides."""
    colors = "".join(f'<a:{n}><a:srgbClr val="{v}"/></a:{n}>' for n, v in zip(
        ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"),
        ("000000", "FFFFFF", "444444", "EEEEEE", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72")))
    font = '<a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/>'
    fill, line = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>', '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
    effect = '<a:effectStyle><a:effectLst/></a:effectStyle>'
    theme = (f'<a:theme xmlns:a="{MAIN}" name="T"><a:themeElements><a:clrScheme name="C">{colors}</a:clrScheme><a:fontScheme name="F"><a:majorFont>{font}</a:majorFont>'
             f'<a:minorFont>{font}</a:minorFont></a:fontScheme><a:fmtScheme name="M"><a:fillStyleLst>{fill * 3}</a:fillStyleLst><a:lnStyleLst>{line * 3}</a:lnStyleLst>'
             f'<a:effectStyleLst>{effect * 3}</a:effectStyleLst><a:bgFillStyleLst>{fill * 3}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>')
    colormap = ('<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" '
                'accent6="accent6" hlink="hlink" folHlink="folHlink"/>')
    numbers = range(1, len(slides) + 1)
    listed = "".join(f'<p:sldId id="{255 + i}" r:id="S{i}"/>' for i in numbers)
    parts = {
        "ppt/presentation.xml": (SLIDES + "presentation.main", f'<p:presentation {P}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="M"/></p:sldMasterIdLst>'
                                 f'<p:sldIdLst>{listed}</p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>'),
        "ppt/slideMasters/slideMaster1.xml": (SLIDES + "slideMaster", f'<p:sldMaster {P}>{tree("")}{colormap}<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="L"/>'
                                              '</p:sldLayoutIdLst></p:sldMaster>'),
        "ppt/slideLayouts/slideLayout1.xml": (SLIDES + "slideLayout", f'<p:sldLayout {P}>{tree("")}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'),
        "ppt/theme/theme1.xml": ("application/vnd.openxmlformats-officedocument.theme", theme)}
    links = {"ppt/presentation.xml": [("M", "slideMaster", "slideMasters/slideMaster1.xml"), *((f"S{i}", "slide", f"slides/slide{i}.xml") for i in numbers)],
             "ppt/slideMasters/slideMaster1.xml": [("L", "slideLayout", "../slideLayouts/slideLayout1.xml"), ("T", "theme", "../theme/theme1.xml")],
             "ppt/slideLayouts/slideLayout1.xml": [("M", "slideMaster", "../slideMasters/slideMaster1.xml")]}
    for i, content in zip(numbers, slides):
        name = f"ppt/slides/slide{i}.xml"
        parts[name] = (SLIDES + "slide", f'<p:sld {P}{" show=" + chr(34) + "0" + chr(34) if i in hidden else ""}>{tree(content)}'
                       '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>')
        links[name] = [("Y", "slideLayout", "../slideLayouts/slideLayout1.xml"), *((f"S{k}", "slide", f"slide{k}.xml") for k in numbers if k != i),
                       *((f"L{k}", "!hyperlink", a) for k, a in enumerate(addresses))]
    return package("ppt/presentation.xml", parts, links)


def book(sheets, addresses=(), names=()):
    """Sheets from (name, content): what stands in the worksheet element. L0 and so on lead to the addresses. Names are
    (name, index of its sheet or None, reference)."""
    listed = "".join(f'<sheet name="{name}" sheetId="{i}" r:id="S{i}"/>' for i, (name, _) in enumerate(sheets, 1))
    styles = (f'<styleSheet {X}><fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill>'
              '<fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>'
              '<cellXfs count="1"><xf/></cellXfs></styleSheet>')
    defined = "".join(f'<definedName name="{name}"{f" localSheetId={chr(34)}{sheet}{chr(34)}" if sheet is not None else ""}>{refers}</definedName>'
                      for name, sheet, refers in names)
    defined = f"<definedNames>{defined}</definedNames>" if defined else ""
    parts = {"xl/workbook.xml": (SHEETS + "sheet.main", f'<workbook {X}><sheets>{listed}</sheets>{defined}</workbook>'), "xl/styles.xml": (SHEETS + "styles", styles)}
    links = {"xl/workbook.xml": [("Y", "styles", "styles.xml"), *((f"S{i}", "worksheet", f"worksheets/sheet{i}.xml") for i in range(1, len(sheets) + 1))]}
    for i, (_, content) in enumerate(sheets, 1):
        parts[f"xl/worksheets/sheet{i}.xml"] = (SHEETS + "worksheet", f'<worksheet {X}>{content}</worksheet>')
        links[f"xl/worksheets/sheet{i}.xml"] = [(f"L{k}", "!hyperlink", a) for k, a in enumerate(addresses)]
    return package("xl/workbook.xml", parts, links)


def open_document(kind, body, styles="", pictures=()):
    """A file of OpenDocument: text, graphics or presentation, with the content of its body, its automatic styles and pictures (name, PNG)."""
    names = " ".join(f'xmlns:{p}="urn:oasis:names:tc:opendocument:xmlns:{n}:1.0"' for p, n in (
        ("office", "office"), ("text", "text"), ("draw", "drawing"), ("style", "style"), ("presentation", "presentation"), ("table", "table"), ("manifest", "manifest")))
    names += ' xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"'
    word = {"graphics": "drawing"}.get(kind, kind)
    result = BytesIO()
    with zipfile.ZipFile(result, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("mimetype", f"application/vnd.oasis.opendocument.{kind}", zipfile.ZIP_STORED)
        archive.writestr("content.xml", f'{HEAD}<office:document-content {names} office:version="1.3"><office:automatic-styles>{styles}</office:automatic-styles>'
                         f'<office:body><office:{word}>{body}</office:{word}></office:body></office:document-content>')
        for name, data in pictures:
            archive.writestr(name, data)
        listed = "".join(f'<manifest:file-entry manifest:full-path="{n}" manifest:media-type="{t}"/>' for n, t in (
            ("/", f"application/vnd.oasis.opendocument.{kind}"), ("content.xml", "text/xml"), *((n, "image/png") for n, _ in pictures)))
        archive.writestr("META-INF/manifest.xml", f'{HEAD}<manifest:manifest {names} manifest:version="1.3">{listed}</manifest:manifest>')
    return result.getvalue()


def rows(cells):
    """The sheetData of cells {"B2": "text" or ("formula", "the text it gave")}."""
    lines = {}
    for name, value in cells.items():
        row = int(name.lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ"))
        kind, inner = ("inlineStr", f'<is><t xml:space="preserve">{value}</t></is>') if isinstance(value, str) else ("str", f"<f>{value[0]}</f><v>{value[1]}</v>")
        lines.setdefault(row, []).append(f'<c r="{name}" t="{kind}">{inner}</c>')
    return "<sheetData>" + "".join(f'<row r="{r}">{"".join(c)}</row>' for r, c in sorted(lines.items())) + "</sheetData>"
