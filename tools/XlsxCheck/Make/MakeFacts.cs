using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx;

namespace XlsxCheck.Make;

/// <summary>
/// What a saved workbook says beyond the default, in lines both sides write alike: for each sheet its view, columns,
/// rows, cells with their formats written out, and every other section of its markup, with its notes and drawings; the
/// workbook's names, protection, views and named styles. What a writer may leave out because it is the default is left out,
/// and so are the ids Excel gives for its revisions.
/// </summary>
public static class MakeFacts
{
    const string OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

    /// <summary>Attributes that say what is so without them, by element.</summary>
    static readonly HashSet<string> Defaults =
    [
        "sheetView.workbookViewId=0", "sheetView.tabSelected=1", "sheetView.tabSelected=0", "sheetView.zoomScale=100", "sheetView.zoomScaleNormal=100", "sheetView.view=normal",
        "selection.activeCell=A1", "selection.sqref=A1", "selection.pane=topLeft", "pane.state=split", "pane.activePane=topLeft",
        "pageSetup.orientation=default", "pageSetup.scale=100", "pageSetup.firstPageNumber=1", "pageSetup.fitToWidth=1", "pageSetup.fitToHeight=1", "pageSetup.copies=1", "pageSetup.usePrinterDefaults=1",
        "pageSetup.horizontalDpi=600", "pageSetup.verticalDpi=600", "pageSetup.paperSize=1",
        // What Excel takes from the printer of the computer it runs on, or writes where it could not ask it.
        "pageSetup.orientation=portrait", "pageSetup.paperSize=9", "pageSetup.paperSize=0", "pageSetup.copies=0", "pageSetup.scale=0", "pageSetup.usePrinterDefaults=0", "pageSetup.horizontalDpi=0", "pageSetup.verticalDpi=0",
        "headerFooter.scaleWithDoc=1", "headerFooter.alignWithMargins=1", "headerFooter.differentFirst=0", "headerFooter.differentOddEven=0",
        "dataValidation.type=none", "dataValidation.operator=between", "dataValidation.errorStyle=stop", "dataValidation.imeMode=noControl", "dataValidation.allowBlank=0", "dataValidation.showDropDown=0", "dataValidation.showInputMessage=0", "dataValidation.showErrorMessage=0",
        "cfRule.stopIfTrue=0", "cfRule.aboveAverage=1", "cfRule.percent=0", "cfRule.bottom=0", "cfRule.equalAverage=0", "cfvo.gte=1", "dataBar.showValue=1", "iconSet.showValue=1", "iconSet.reverse=0", "iconSet.percent=1",
        "outlinePr.summaryBelow=1", "outlinePr.summaryRight=1", "outlinePr.applyStyles=0", "outlinePr.showOutlineSymbols=1", "pageSetUpPr.autoPageBreaks=1", "pageSetUpPr.fitToPage=0",
        "sheetProtection.sheet=1", "border.diagonalUp=0", "border.diagonalDown=0", "xf.applyFont=1",
        "workbookProtection.lockStructure=0", "workbookProtection.lockWindows=0",
    ];

    /// <summary>Elements that say nothing by themselves.</summary>
    static readonly HashSet<string> Empty = ["sheetPr", "pane", "outlinePr", "pageSetUpPr", "pageSetup", "headerFooter", "selection", "extLst", "ext", "xfrm", "picLocks", "graphicFrameLocks", "grpSpLocks", "cNvPicPr", "cNvGraphicFramePr"];

    /// <summary>The attributes no two writers give alike and that change nothing; startLabels says of a consolidation what leftLabels says, which alone Excel writes.</summary>
    static readonly HashSet<string> Ignored = ["uid", "dyDescent", "count", "uniqueCount", "rId", "shapeId", "codeName", "Ignorable", "startLabels"];

    /// <param name="heights">Whether the heights of rows that go by their content are told too: they hang on the fonts of the computer.</param>
    public static List<string> Read(byte[] file, bool heights = false)
    {
        using var zip = new ZipArchive(new MemoryStream(file, false), ZipArchiveMode.Read);
        var facts = new List<string>();
        const string main = "xl/workbook.xml";
        var book = Xml(zip, main)!;
        var styles = Relations(zip, main).Values.FirstOrDefault(r => r.Type.EndsWith("/styles", StringComparison.Ordinal)).Target is { } stylesPart ? Xml(zip, stylesPart) : null;
        var formats = new Formats(styles);
        foreach (var element in book.Elements())
        {
            switch (element.Name.LocalName)
            {
                case "sheets":
                    var number = 0;
                    foreach (var sheet in element.Elements())
                        facts.Add($"sheet {++number} {(string?)sheet.Attribute("name")}{((string?)sheet.Attribute("state") is { } state and not "visible" ? " " + state : "")}");
                    break;
                case "definedNames":
                    // The names of custom views are told with them (ToolWords), those of newer charts with the charts (NewerCharts).
                    foreach (var name in element.Elements().Where(n => (string?)n.Attribute("name") is var said && !NewerCharts.Hidden(said) && said?.Contains("_.wvu.", StringComparison.Ordinal) != true))
                        facts.Add("name " + Canonical(name));
                    break;
                case "bookViews":
                    foreach (var view in element.Elements())
                    {
                        foreach (var key in new[] { "activeTab", "firstSheet", "showSheetTabs", "tabRatio", "showHorizontalScroll", "showVerticalScroll" })
                        {
                            if ((string?)view.Attribute(key) is { } value && $"{key}={value}" is not ("activeTab=0" or "firstSheet=0" or "showSheetTabs=1" or "tabRatio=600" or "showHorizontalScroll=1" or "showVerticalScroll=1"))
                                facts.Add($"bookview {key}={value}");
                        }
                    }
                    break;
                case "workbookProtection":
                    if (Canonical(element) is { Length: > 22 } protection)
                        facts.Add(protection);
                    break;
            }
        }
        facts.AddRange(formats.Named());
        var relations = Relations(zip, main);
        if (relations.Values.FirstOrDefault(r => r.Type.EndsWith("/theme", StringComparison.Ordinal)).Target is { } themePart && Xml(zip, themePart) is { } theme)
            facts.AddRange(Theme(theme));
        facts.AddRange(Properties(zip));
        foreach (var sheet in book.Elements().Where(e => e.Name.LocalName == "sheets").Elements())
        {
            var name = (string?)sheet.Attribute("name") ?? "";
            if ((string?)sheet.Attribute(XName.Get("id", OfficeRelationships)) is { } id && relations.TryGetValue(id, out var relation) && Xml(zip, relation.Target) is { } root)
                facts.AddRange(Sheet(zip, relation.Target, root, formats, heights).Select(f => $"{name}: {f}"));
        }
        foreach (var words in Extensions.Words)
            facts.AddRange(words.Facts(zip));
        // One of Excel's own styles that no cell has says nothing.
        facts.RemoveAll(f => f.StartsWith("style [", StringComparison.Ordinal) && f[..(f.IndexOf(']') + 1)] is var used && !used.Contains("custom", StringComparison.Ordinal) && !facts.Exists(other => !ReferenceEquals(other, f) && other.EndsWith(used, StringComparison.Ordinal)));
        return facts;
    }

    /// <summary>The colors and fonts of the theme that are others than a new workbook's.</summary>
    static IEnumerable<string> Theme(XElement theme)
    {
        string[] usual = ["000000", "FFFFFF", "44546A", "E7E6E6", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"];
        var colors = theme.Descendants().FirstOrDefault(e => e.Name.LocalName == "clrScheme")?.Elements().ToList() ?? [];
        for (var i = 0; i < Math.Min(colors.Count, usual.Length); i++)
        {
            var color = colors[i].Elements().First();
            if (((string?)color.Attribute("lastClr") ?? (string?)color.Attribute("val")) is { } value && value != usual[i])
                yield return $"theme {colors[i].Name.LocalName}={value}";
        }
        foreach (var (name, font) in new[] { ("majorFont", "Calibri Light"), ("minorFont", "Calibri") })
        {
            if (theme.Descendants().FirstOrDefault(e => e.Name.LocalName == name)?.Elements().FirstOrDefault(e => e.Name.LocalName == "latin") is { } latin && (string?)latin.Attribute("typeface") is { } face && face != font)
                yield return $"theme {name}={face}";
        }
    }

    /// <summary>The properties a script gives, not those Excel adds by itself, like the name of its user.</summary>
    static IEnumerable<string> Properties(ZipArchive zip)
    {
        foreach (var (part, names) in new[]
                 {
                     ("docProps/core.xml", new[] { "title", "subject", "keywords", "description", "category", "contentStatus" }), ("docProps/app.xml", ["Manager", "Company"]),
                 })
        {
            foreach (var element in (zip.GetEntry(part) == null ? null : Xml(zip, part))?.Elements() ?? [])
            {
                if (names.Contains(element.Name.LocalName) && element.Value.Length > 0)
                    yield return $"property {element.Name.LocalName}={element.Value}";
            }
        }
        foreach (var property in (zip.GetEntry("docProps/custom.xml") == null ? null : Xml(zip, "docProps/custom.xml"))?.Elements() ?? [])
            yield return $"own property {(string?)property.Attribute("name")} {property.Elements().First().Name.LocalName}={property.Value}";
    }

    static List<string> Sheet(ZipArchive zip, string part, XElement root, Formats formats, bool heights)
    {
        var facts = new List<string>();
        var relations = Relations(zip, part);
        foreach (var element in root.Elements())
        {
            switch (element.Name.LocalName)
            {
                // What the scripts of ToolWords are about is told there.
                case "dimension" or "scenarios" or "customSheetViews":
                    break;
                // The font of pronunciations nobody gave, which Excel notes where a query wrote texts.
                case "phoneticPr" when (string?)element.Attribute("type") == "noConversion":
                    break;
                case "sheetProtection":
                    facts.Add(Canonical(element));
                    break;
                case "sheetPr" or "printOptions" or "pageSetup" or "headerFooter" or "autoFilter" or "sortState" or "phoneticPr":
                    if (Canonical(element) is var said && said != $"<{element.Name.LocalName}/>" && said.Length > 0)
                        facts.Add(said);
                    break;
                case "pageMargins":
                    if (Canonical(element) is var margins && margins != "<pageMargins bottom=0.75 footer=0.3 header=0.3 left=0.7 right=0.7 top=0.75/>")
                        facts.Add(margins);
                    break;
                case "sheetViews":
                    foreach (var view in element.Elements().Where(e => e.Name.LocalName == "sheetView"))
                    {
                        if (Canonical(view) is var shown && shown != "<sheetView/>")
                            facts.Add(shown);
                    }
                    break;
                case "sheetFormatPr":
                    foreach (var key in new[] { "defaultRowHeight", "defaultColWidth", "customHeight", "zeroHeight", "outlineLevelRow", "outlineLevelCol" })
                    {
                        if ((string?)element.Attribute(key) is not { } value || value == "0" || key == "defaultRowHeight" && element.Attribute("customHeight") == null || key == "defaultColWidth" && value == "9.140625")
                            continue;
                        facts.Add($"default {key}={Rounded(value)}");
                    }
                    break;
                case "cols":
                    Columns(facts, element, formats);
                    break;
                case "sheetData":
                    // A blank cell of the default format says something where its row or column has another one, a row without anything where all others are hidden.
                    var styled = root.Elements().Where(e => e.Name.LocalName == "cols").Elements().Where(c => formats.Of((string?)c.Attribute("style")).Length > 0)
                        .Select(c => (First: int.Parse((string?)c.Attribute("min") ?? "1", Invariant), Last: int.Parse((string?)c.Attribute("max") ?? "1", Invariant))).ToList();
                    var usual = root.Elements().Where(e => e.Name.LocalName == "sheetFormatPr").Select(e => double.TryParse((string?)e.Attribute("defaultRowHeight"), NumberStyles.Float, Invariant, out var row) ? row : 15).FirstOrDefault(15);
                    var zero = root.Elements().Where(e => e.Name.LocalName == "sheetFormatPr").Any(e => (string?)e.Attribute("zeroHeight") is "1");
                    foreach (var row in element.Elements())
                        Row(facts, row, formats, styled, zero, heights ? usual : double.NaN);
                    break;
                case "ignoredErrors":
                    facts.AddRange(IgnoredErrors(element));
                    break;
                case "mergeCells" or "conditionalFormatting" or "dataValidations" or "rowBreaks" or "colBreaks" or "protectedRanges" or "tableParts":
                    var tag = element.Name.LocalName;
                    if (tag == "tableParts")
                        break;
                    foreach (var child in element.Elements())
                    {
                        var where = tag == "conditionalFormatting" ? $"cf {Sorted((string?)element.Attribute("sqref"))}{((string?)element.Attribute("pivot") is "1" ? " pivot" : "")} " : "";
                        facts.Add(where + Canonical(child, formats));
                    }
                    break;
                case "hyperlinks":
                    foreach (var link in element.Elements())
                    {
                        var target = (string?)link.Attribute(XName.Get("id", OfficeRelationships)) is { } id && relations.TryGetValue(id, out var leads) ? $" => {leads.Raw}" : "";
                        facts.Add(Canonical(link) + target);
                    }
                    break;
                case "drawing" when relations.TryGetValue((string?)element.Attribute(XName.Get("id", OfficeRelationships)) ?? "", out var drawing):
                    Drawing(facts, zip, drawing.Target);
                    break;
                case "legacyDrawing" or "legacyDrawingHF":
                    break;
                case "extLst":
                    foreach (var extension in element.Elements())
                    {
                        foreach (var child in extension.Elements())
                        {
                            foreach (var item in child.Elements())
                                facts.Add($"x14 {Canonical(item, formats)}");
                        }
                    }
                    break;
                default:
                    facts.Add(Canonical(element));
                    break;
            }
        }
        foreach (var relation in relations.Values.OrderBy(r => r.Type, StringComparer.Ordinal))
        {
            if (relation.Type.EndsWith("/comments", StringComparison.Ordinal) && Xml(zip, relation.Target) is { } comments)
            {
                foreach (var comment in comments.Descendants().Where(e => e.Name.LocalName == "comment"))
                    facts.Add($"note {(string?)comment.Attribute("ref")} {string.Concat(comment.Descendants().Where(e => e.Name.LocalName is "t" or "rPr").Select(e => e.Name.LocalName == "t" ? $"'{e.Value.Replace("\n", "\\n")}'" : Canonical(e)))}");
            }
            else if (relation.Type.EndsWith("/vmlDrawing", StringComparison.Ordinal))
                Shapes(facts, zip, relation.Target);
        }
        return facts;
    }

    /// <summary>The notes' boxes: where they stand, how large they are and whether they show.</summary>
    static void Shapes(List<string> facts, ZipArchive zip, string part)
    {
        using var stream = Entry(zip, part)?.Open();
        if (stream == null)
            return;
        using var reader = new StreamReader(stream);
        XElement root;
        try { root = XDocument.Parse(reader.ReadToEnd().Replace("<br>", "<br/>")).Root!; }
        catch (System.Xml.XmlException) { return; }
        foreach (var shape in root.Elements().Where(e => e.Name.LocalName == "shape"))
        {
            var data = shape.Elements().FirstOrDefault(e => e.Name.LocalName == "ClientData");
            if (data == null || (string?)data.Attribute("ObjectType") != "Note")
                continue;
            string Part(string local) => data.Elements().FirstOrDefault(e => e.Name.LocalName == local)?.Value.Trim() ?? "";
            var fill = (string?)shape.Attribute("fillcolor");
            facts.Add($"box {new CellRef(int.Parse(Part("Row"), Invariant), int.Parse(Part("Column"), Invariant))} at {Part("Anchor").Replace(" ", "").Replace("\n", "").Replace("\r", "")}"
                      + (data.Elements().Any(e => e.Name.LocalName == "Visible") ? " visible" : "") + (fill?.Contains("info", StringComparison.OrdinalIgnoreCase) == true || fill is null or "#ffffe1" ? "" : " fill " + fill));
        }
    }

    static void Drawing(List<string> facts, ZipArchive zip, string part)
    {
        if (Xml(zip, part) is not { } root)
            return;
        var relations = Relations(zip, part);
        Plain(root);
        foreach (var anchor in root.Elements())
        {
            // Which numbers objects get, and which number their names end in, says nothing; the name itself does.
            foreach (var named in anchor.Descendants().Where(e => e.Name.LocalName == "cNvPr"))
            {
                named.Attribute("id")?.Remove();
                if ((string?)named.Attribute("name") is { } name && name.LastIndexOf(' ') is > 0 and var cut && int.TryParse(name.AsSpan(cut + 1), out _))
                    named.SetAttributeValue("name", name[..cut]);
            }
            foreach (var one in anchor.Descendants().Where(e => e.Name.LocalName is "stCxn" or "endCxn").ToList())
                one.Remove();
            facts.Add("drawing " + Canonical(anchor));
            foreach (var used in anchor.Descendants().SelectMany(e => e.Attributes().Where(a => a.Name.NamespaceName == OfficeRelationships)))
            {
                if (!relations.TryGetValue(used.Value, out var relation))
                    continue;
                if (relation.Type.EndsWith("/chart", StringComparison.Ordinal) && Xml(zip, relation.Target) is { } chart)
                {
                    // Of a chart that shows a table without a sheet: what it shows (questions/make/58).
                    if (Cube.ModelPivotWords.Plotted(chart) is { } shown)
                    {
                        facts.AddRange(shown);
                        continue;
                    }
                    Plain(chart);
                    // The numbers of its style and of its colors, where they are not those a new chart of its kind has. Excel does not keep them of surfaces.
                    foreach (var beside in Relations(zip, relation.Target).Values.Where(r => r.Type.EndsWith("/chartStyle", StringComparison.Ordinal) || r.Type.EndsWith("/chartColorStyle", StringComparison.Ordinal))
                                 .Where(_ => !chart.Descendants().Any(e => e.Name.LocalName is "surfaceChart" or "surface3DChart")))
                    {
                        if ((string?)Xml(zip, beside.Target)?.Attribute("id") is { } id && !Usual.Contains(id))
                            facts.Add($"chart {beside.Type[(beside.Type.LastIndexOf('/') + 1)..]} {id}");
                    }
                    // The axes are numbered at random: here in the order they are named.
                    var axes = new Dictionary<string, string>(StringComparer.Ordinal);
                    foreach (var axis in chart.Descendants().Where(e => e.Name.LocalName is "axId" or "crossAx").Select(e => e.Attribute("val")).OfType<XAttribute>())
                        axis.Value = axes.TryGetValue(axis.Value, out var known) ? known : axes[axis.Value] = "#" + (axes.Count + 1).ToString(Invariant);
                    foreach (var child in chart.Elements())
                    {
                        if (child.Name.LocalName == "chart")
                        {
                            foreach (var inner in child.Elements())
                            {
                                if (inner.Name.LocalName == "plotArea")
                                    facts.AddRange(inner.Elements().Select(e => "plot " + Canonical(e)));
                                else
                                    facts.Add("chart " + Canonical(inner));
                            }
                        }
                        else if (child.Name.LocalName is not ("AlternateContent" or "date1904" or "lang" or "printSettings" or "roundedCorners"))
                            facts.Add("chart " + Canonical(child));
                    }
                    // What stands in it, told by parts of its width and its height; not the note in the chart that older programs get in place of one of a newer kind.
                    foreach (var inside in Relations(zip, relation.Target).Values.Where(r => r.Type.EndsWith("/chartUserShapes", StringComparison.Ordinal) && !used.Parent!.Ancestors().Any(a => a.Name.LocalName == "Fallback")))
                        Drawing(facts, zip, inside.Target);
                }
                else
                    facts.Add($"  {used.Name.LocalName} => {(relation.External ? relation.Raw : Path.GetExtension(relation.Target))}");
            }
        }
    }

    /// <summary>The styles charts of all kinds begin with, and their colors.</summary>
    static readonly HashSet<string> Usual = ["10", "201", "216", "227", "240", "251", "262", "269", "276", "286", "297", "307", "317", "322", "332", "333", "342", "366", "381", "395", "406", "410", "419", "494"];

    /// <summary>Leaves out what Excel writes beside a drawing's own words: extensions, and the languages of texts.</summary>
    static void Plain(XElement root)
    {
        root.Descendants().Where(e => e.Name.LocalName == "extLst").ToList().ForEach(e => e.Remove());
        root.Descendants().Attributes("lang").ToList().ForEach(a => a.Remove());
        root.Descendants().Attributes("altLang").ToList().ForEach(a => a.Remove());
        // Whether a dialog keeps the shape of an object: Excel says so of pictures the user puts in, not of those a program does.
        root.Descendants().Attributes("noChangeAspect").ToList().ForEach(a => a.Remove());
        root.Descendants().Where(e => e.Name.LocalName == "spLocks" && e.Attributes().All(a => a.IsNamespaceDeclaration)).ToList().ForEach(e => e.Remove());
        // Where a shape stands in a chart its anchor says; beside it Excel keeps the place and the size that were asked for, though they lead over the edge.
        foreach (var one in root.Elements().Where(e => e.Name.LocalName is "relSizeAnchor" or "absSizeAnchor").Elements().Where(e => e.Name.LocalName is not "grpSp"))
            one.Elements().Where(e => e.Name.LocalName == "spPr").Elements().Where(e => e.Name.LocalName == "xfrm").Elements().Remove();
        // The fields in the labels of a chart are numbered at random, and what stands in them until they are filled is in the program's language.
        foreach (var field in root.Descendants().Where(e => e.Name.LocalName == "fld" && e.Elements().Any(t => t.Name.LocalName == "t" && t.Value.StartsWith('['))).ToList())
        {
            field.Attribute("id")?.Remove();
            field.Elements().First(e => e.Name.LocalName == "t").Value = "";
        }
        // The look of an axis that does not show: Excel forgets it, the engine keeps it for the day it shows again.
        root.Descendants().Where(e => e.Name.LocalName is "spPr" or "txPr" && e.Parent!.Elements().Any(d => d.Name.LocalName == "delete" && (string?)d.Attribute("val") == "1")).ToList().ForEach(e => e.Remove());
        // Places are in units of which 12700 are a point: one or two of them off is the same place.
        foreach (var element in root.Descendants().Where(e => e.Name.LocalName is "colOff" or "rowOff" && !e.HasElements).ToList())
            element.Value = Near(element.Value);
        foreach (var part in root.Descendants().Where(e => e.Name.LocalName is "x" or "y" && e.Parent!.Name.LocalName is "from" or "to" && !e.HasElements).ToList())
            part.Value = double.TryParse(part.Value, NumberStyles.Float, Invariant, out var value) ? Math.Round(value, 4).ToString(Invariant) : part.Value;
        foreach (var attribute in root.Descendants().Where(e => e.Name.LocalName is "off" or "ext").SelectMany(e => e.Attributes()).Where(a => a.Name.LocalName is "x" or "y" or "cx" or "cy").ToList())
            attribute.Value = Near(attribute.Value);
        static string Near(string text) => long.TryParse(text, NumberStyles.Integer, Invariant, out var value) ? ((long)Math.Round(value / 50.0) * 50).ToString(Invariant) : text;
    }

    static void Columns(List<string> facts, XElement columns, Formats formats)
    {
        var runs = new List<(int Min, int Max, string Shape)>();
        foreach (var col in columns.Elements())
        {
            var (min, max) = (int.Parse((string?)col.Attribute("min") ?? "1", Invariant), int.Parse((string?)col.Attribute("max") ?? "1", Invariant));
            var shape = new StringBuilder();
            foreach (var key in new[] { "width", "customWidth", "bestFit", "hidden", "outlineLevel", "collapsed" })
            {
                if ((string?)col.Attribute(key) is { } value && value is not ("0" or "false") && !(key == "width" && col.Attribute("customWidth") == null && col.Attribute("hidden") == null && col.Attribute("bestFit") == null))
                    shape.Append(' ').Append(key).Append('=').Append(Rounded(value));
            }
            if (formats.Of((string?)col.Attribute("style")) is { Length: > 0 } format)
                shape.Append(' ').Append(format);
            if (shape.Length == 0)
                continue;
            if (runs.Count > 0 && runs[^1].Max + 1 == min && runs[^1].Shape == shape.ToString())
                runs[^1] = (runs[^1].Min, max, runs[^1].Shape);
            else
                runs.Add((min, max, shape.ToString()));
        }
        facts.AddRange(runs.Select(r => $"cols {CellRef.ColumnName(r.Min - 1)}:{CellRef.ColumnName(r.Max - 1)}{r.Shape}"));
    }

    static void Row(List<string> facts, XElement row, Formats formats, List<(int First, int Last)> styled, bool zero, double usual)
    {
        var number = (string?)row.Attribute("r");
        var shape = new StringBuilder();
        foreach (var key in new[] { "ht", "customHeight", "hidden", "collapsed" })
        {
            if ((string?)row.Attribute(key) is not { } value || value is "0" or "false")
                continue;
            // A height Excel worked out itself says nothing but where a script asks for it; one that was given counts as the pixels it comes to.
            if (!double.IsNaN(usual) && key == "ht" && (string?)row.Attribute("customHeight") is not "1" && double.TryParse(value, NumberStyles.Float, Invariant, out var fitted) && fitted != usual)
                shape.Append(" fitted=").Append(Math.Round(fitted * 4 / 3, MidpointRounding.AwayFromZero).ToString(Invariant));
            if (key == "ht" && (string?)row.Attribute("customHeight") is "1" && double.TryParse(value, NumberStyles.Float, Invariant, out var points))
                shape.Append(" px=").Append(Math.Round(points * 4 / 3, MidpointRounding.AwayFromZero).ToString(Invariant));
            else if (key is not ("ht" or "customHeight"))
                shape.Append(' ').Append(key);
        }
        if ((string?)row.Attribute("outlineLevel") is { } outline and not "0")
            shape.Append(" level=").Append(outline);
        // A row of the default format says something only where a column has another.
        if ((string?)row.Attribute("customFormat") is "1" && formats.Of((string?)row.Attribute("s")) is var format && (format.Length > 0 || styled.Count > 0))
            shape.Append(" format ").Append(format);
        if (shape.Length > 0 || zero)
            facts.Add($"row {number}{shape}");
        var own = (string?)row.Attribute("customFormat") is "1";
        foreach (var cell in row.Elements())
        {
            var formula = cell.Elements().FirstOrDefault(e => e.Name.LocalName == "f")?.Value;
            var value = formula == null ? cell.Elements().FirstOrDefault(e => e.Name.LocalName is "v" or "is") : null;
            var look = formats.Of((string?)cell.Attribute("s"));
            if (formula == null && value == null && look.Length == 0 && !own && !styled.Exists(s => CellRef.TryParse((string?)cell.Attribute("r"), out var at) && at.Column + 1 >= s.First && at.Column + 1 <= s.Last))
                continue;
            facts.Add($"cell {(string?)cell.Attribute("r")}{(formula != null ? " formula" : value != null ? " filled" : "")}{(look.Length > 0 ? " " + look : "")}");
        }
    }

    static string Rounded(string number) =>
        double.TryParse(number, NumberStyles.Float, Invariant, out var value) ? Math.Round(value, 6).ToString(Invariant) : number;

    /// <summary>
    /// The cells some checks are ignored for, as few rectangles row by row whatever rectangles the file has them in
    /// (Excel leaves A1 A2:A3 as it came to be), and none for which nothing is ignored, which Excel lists too.
    /// </summary>
    static IEnumerable<string> IgnoredErrors(XElement element)
    {
        foreach (var checks in element.Elements().GroupBy(e => string.Concat(e.Attributes().Where(a => a.Name.LocalName != "sqref" && a.Value is "1" or "true").Select(a => $"{a.Name.LocalName}=1 ").Order(StringComparer.Ordinal))))
        {
            var areas = checks.SelectMany(e => RangeRef.TryParseList((string?)e.Attribute("sqref") ?? "", out var list) ? list : []).ToList();
            if (checks.Key.Length == 0 || areas.Count == 0)
                continue;
            var cuts = areas.SelectMany(a => new[] { a.Row, a.LastRow + 1 }).Distinct().Order().ToList();
            var (open, done) = (new List<RangeRef>(), new List<RangeRef>());
            for (var i = 0; i < cuts.Count; i++)
            {
                var across = new List<(int First, int Last)>();
                foreach (var area in areas.Where(a => a.Row <= cuts[i] && a.LastRow >= cuts[i]).OrderBy(a => a.Column))
                {
                    if (across.Count > 0 && area.Column <= across[^1].Last + 1)
                        across[^1] = (across[^1].First, Math.Max(across[^1].Last, area.LastColumn));
                    else
                        across.Add((area.Column, area.LastColumn));
                }
                // What reaches as far across as above goes on, the rest ends.
                var next = new List<RangeRef>();
                foreach (var (first, last) in across)
                {
                    var at = open.FindIndex(o => o.Column == first && o.LastColumn == last);
                    next.Add(new RangeRef(at < 0 ? cuts[i] : open[at].Row, first, cuts[i + 1] - 1, last));
                    if (at >= 0)
                        open.RemoveAt(at);
                }
                done.AddRange(open);
                open = next;
            }
            yield return $"ignored {checks.Key}{string.Join(' ', done.OrderBy(d => d.Row).ThenBy(d => d.Column).Select(d => d.ToMarkup()))}";
        }
    }

    static string Sorted(string? sqref) => string.Join(" ", (sqref ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries).Order(StringComparer.Ordinal));

    /// <summary>The formats of cells written out: what each says otherwise than the first, the default.</summary>
    internal sealed class Formats
    {
        readonly List<string[]> cells = [];
        readonly List<string[]> bases = [];
        readonly List<string> differential = [];
        readonly Dictionary<string, string> names = [];

        public Formats(XElement? root)
        {
            if (root == null)
                return;
            List<XElement> List(string parent) => root.Elements().Where(e => e.Name.LocalName == parent).Elements().ToList();
            var codes = List("numFmts").ToDictionary(e => (string?)e.Attribute("numFmtId") ?? "", e => (string?)e.Attribute("formatCode") ?? "");
            var (fonts, fills, borders) = (List("fonts"), List("fills"), List("borders"));
            foreach (var style in List("cellStyles"))
                names[(string?)style.Attribute("xfId") ?? ""] = (string?)style.Attribute("builtinId") == null ? (string?)style.Attribute("name") ?? "" : ((string?)style.Attribute("builtinId") is { } builtin ? $"[{builtin}{((string?)style.Attribute("iLevel") is { } level ? "." + level : "")}{((string?)style.Attribute("customBuiltin") is "1" ? " custom" : "")}]" : "");
            string Of(List<XElement> list, XElement xf, string id) => int.TryParse((string?)xf.Attribute(id), out var i) && i >= 0 && i < list.Count ? Canonical(list[i]) : "";
            string[] Parts(XElement xf, bool cell)
            {
                var id = (string?)xf.Attribute("numFmtId") ?? "0";
                return
                [
                    codes.TryGetValue(id, out var code) ? $"number '{code}'" : $"number {id}",
                    Of(fonts, xf, "fontId"), Of(fills, xf, "fillId"), Of(borders, xf, "borderId"),
                    string.Concat(xf.Elements().Where(e => e.Name.LocalName != "extLst").Select(e => Canonical(e))),
                    (string?)xf.Attribute("quotePrefix") is "1" ? "quoted" : "",
                    cell ? "style " + names.GetValueOrDefault((string?)xf.Attribute("xfId") ?? "0", "?") : "",
                ];
            }
            bases.AddRange(List("cellStyleXfs").Select(xf => Parts(xf, false)));
            cells.AddRange(List("cellXfs").Select(xf => Parts(xf, true)));
            foreach (var dxf in List("dxfs"))
                differential.Add(string.Concat(dxf.Elements().Select(e => Canonical(e))));
        }

        /// <summary>What a cell's format says otherwise than the default one.</summary>
        public string Of(string? index)
        {
            var i = int.TryParse(index, out var n) ? n : 0;
            return i < 0 || i >= cells.Count || i == 0 ? "" : Said(cells[i], cells[0]);
        }

        static string Said(string[] parts, string[] standard) =>
            string.Join(" ", parts.Select((part, p) => p switch
            {
                _ when part == standard[p] => null,
                1 => Font(part, standard[p]),
                3 => part.Replace("<left/>", "").Replace("<right/>", "").Replace("<top/>", "").Replace("<bottom/>", "").Replace("<diagonal/>", "").Replace("<color indexed=64/>", "").Replace("<color auto=1/>", ""),
                _ => part.Length == 0 ? "-" : part.Replace("<bgColor indexed=64/>", ""),
            }).Where(p => p != null));

        /// <summary>A font by what it says otherwise than the default one: what it has and that has not, and what it lacks with a minus sign in front.</summary>
        static string Font(string font, string standard)
        {
            static List<string> Pieces(string text) => text.Replace("<font>", "").Replace("</font>", "").Split("/>", StringSplitOptions.RemoveEmptyEntries).ToList();
            var (mine, others) = (Pieces(font), Pieces(standard));
            static string Tag(string piece) => piece.Split(' ')[0];
            return "font" + string.Concat(mine.Where(p => !others.Contains(p)).Select(p => p + "/>")) + string.Concat(others.Where(p => !mine.Exists(m => Tag(m) == Tag(p))).Select(p => $"-{Tag(p)[1..]}"));
        }

        public string Differential(string? index) => int.TryParse(index, out var i) && i >= 0 && i < differential.Count ? "{" + differential[i] + "}" : index ?? "";

        /// <summary>The named styles the workbook has beside Normal, with what they say otherwise than it.</summary>
        public IEnumerable<string> Named()
        {
            foreach (var (id, name) in names)
            {
                if (int.TryParse(id, out var i) && i > 0 && i < bases.Count)
                    yield return $"style {name}: {Said(bases[i], bases[0])}";
            }
        }
    }

    /// <summary>What an element says (see <see cref="Canonical"/>), for the facts other files add.</summary>
    internal static string Said(XElement element) => Canonical(element);

    /// <summary>An element as what it says: attributes by name without the defaults, elements without anything to say left out.</summary>
    internal static string Canonical(XElement element) => Canonical(element, null);

    static string Canonical(XElement element, Formats? formats)
    {
        var tag = element.Name.LocalName;
        if (tag == "AlternateContent" && element.Elements().FirstOrDefault(e => e.Name.LocalName == "Choice")?.Elements().FirstOrDefault() is { } choice)
            return Canonical(choice, formats);
        var text = new StringBuilder("<").Append(tag);
        foreach (var attribute in element.Attributes().Where(a => !a.IsNamespaceDeclaration && !Ignored.Contains(a.Name.LocalName) && a.Name.NamespaceName != OfficeRelationships).OrderBy(a => a.Name.LocalName, StringComparer.Ordinal))
        {
            var (key, value) = (attribute.Name.LocalName, attribute.Value);
            value = value is "true" ? "1" : value is "false" ? "0" : value;
            if (key == "rgb")
                value = value.ToUpperInvariant();
            if (key is "sqref")
                value = Sorted(value);
            if (key == "dxfId" && formats != null)
            {
                text.Append(" look=").Append(formats.Differential(value));
                continue;
            }
            if (key.EndsWith("hashValue", StringComparison.OrdinalIgnoreCase) || key.EndsWith("saltValue", StringComparison.OrdinalIgnoreCase) || key.EndsWith("password", StringComparison.OrdinalIgnoreCase))
                value = "*";
            if (tag is "pageMargins" or "color" or "tabColor" or "fgColor" or "bgColor" or "pane")
                value = Rounded(value);
            // The numbers of a conditional format's number formats are no numbers of the workbook's.
            if (Defaults.Contains($"{tag}.{key}={value}") || tag == "numFmt" && key == "numFmtId")
                continue;
            // An id two parts are tied together by is another one every time.
            if (key == "id" && Guid.TryParse(value, out _))
                value = "{id}";
            if (value.Length > 200)
                value = $"{value[..60]}... ({value.Length.ToString(Invariant)})";
            text.Append(' ').Append(key).Append('=').Append(value.Contains(' ') || value.Length == 0 ? $"\"{value}\"" : value);
        }
        var inner = new StringBuilder();
        // The panes of a window in any order.
        foreach (var node in tag == "sheetView" ? element.Nodes().OrderBy(n => n is XElement { Name.LocalName: "selection" } selection ? (string?)selection.Attribute("pane") ?? "" : "", StringComparer.Ordinal) : element.Nodes())
        {
            // What of a pivot table is selected is a matter of Excel's window alone.
            if (node is XElement { Name.LocalName: "pivotSelection" })
                continue;
            if (node is XElement child)
            {
                var said = Canonical(child, formats);
                if (!(Empty.Contains(child.Name.LocalName) && said == $"<{child.Name.LocalName}/>"))
                    inner.Append(said);
            }
            else if (node is XText { Value: var words } && (element.HasElements == false || words.Trim().Length > 0))
                inner.Append(Guid.TryParse(words, out _) ? "{id}" : words.Replace("\r", "").Replace("\n", "\\n"));
        }
        return inner.Length == 0 ? text.Append("/>").ToString() : text.Append('>').Append(inner).Append("</").Append(tag).Append('>').ToString();
    }

    internal readonly record struct Relation(string Type, string Target, string Raw, bool External);

    internal static Dictionary<string, Relation> Relations(ZipArchive zip, string part)
    {
        var folder = part[..(part.LastIndexOf('/') + 1)];
        var result = new Dictionary<string, Relation>(StringComparer.Ordinal);
        if (Xml(zip, $"{folder}_rels/{part[folder.Length..]}.rels") is not { } root)
            return result;
        foreach (var relation in root.Elements())
        {
            var target = (string?)relation.Attribute("Target") ?? "";
            var external = (string?)relation.Attribute("TargetMode") == "External";
            var path = external ? target : target.StartsWith('/') ? target[1..] : new Uri(new Uri("http://p/" + folder), target).AbsolutePath[1..];
            result[(string?)relation.Attribute("Id") ?? ""] = new Relation((string?)relation.Attribute("Type") ?? "", Uri.UnescapeDataString(path), target, external);
        }
        return result;
    }

    static ZipArchiveEntry? Entry(ZipArchive zip, string part) =>
        zip.GetEntry(part) ?? zip.Entries.FirstOrDefault(e => string.Equals(e.FullName, part, StringComparison.OrdinalIgnoreCase));

    /// <summary>The sheets of a saved workbook with their names, for words that tell more of them.</summary>
    internal static IEnumerable<(string Name, XElement Root)> Sheets(ZipArchive zip)
    {
        var relations = Relations(zip, "xl/workbook.xml");
        foreach (var sheet in Xml(zip, "xl/workbook.xml")!.Elements().Where(e => e.Name.LocalName == "sheets").Elements())
        {
            if (relations.TryGetValue((string?)sheet.Attribute(XName.Get("id", OfficeRelationships)) ?? "", out var relation) && Xml(zip, relation.Target) is { } root)
                yield return ((string?)sheet.Attribute("name") ?? "", root);
        }
    }

    internal static XElement? Xml(ZipArchive zip, string part)
    {
        if (Entry(zip, part) is not { } entry)
            return null;
        using var stream = entry.Open();
        return XDocument.Load(stream, LoadOptions.PreserveWhitespace).Root;
    }
}
