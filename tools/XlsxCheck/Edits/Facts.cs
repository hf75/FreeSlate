using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx;

namespace XlsxCheck.Edits;

/// <summary>
/// What a saved workbook says about the things an edit of cells moves, grows, shrinks or loses, read from its markup:
/// for each kind and sheet a list of items, written the same way whoever saved the file. The kinds:
/// sheets (names and states in order), names (defined names with their scope and formula), merge, cf and cfx
/// (conditional formats and those of the extensions: ranges, type, formulas), dv and dvx (validations), link
/// (hyperlinks: cell and place), filter (the autofilter and its sort), cols (widths, formats), rows (heights in
/// pixels, formats), styled (the cells with a format), breaks, ignored (ignored errors), spark (sparklines), table
/// (range, filter, formulas), anchor (where drawings sit), chart (the formulas of charts), comment and note (notes and
/// their shapes), pivot (the sources of pivot caches). Texts of cells are not among them: a table's columns are named
/// by their number. What Excel leaves out where it is the default (a validation's "between", a shape's "twoCell") is
/// read as the default, and a height as the pixels it comes to (Excel writes 24.95 for 25 points).
/// </summary>
public static partial class Facts
{
    /// <summary>
    /// A formula without the folders of the books its external references name, which Excel shows (and which may name
    /// the folder the copy was opened from, or folders of the machine a workbook was made on): '[Book.xlsx]Sheet'!A1
    /// for 'C:\Folder\[Book.xlsx]Sheet'!A1.
    /// </summary>
    public static string Pathless(string formula) =>
        formula.Contains('\\') || formula.Contains('/') ? QuotedPrefix().Replace(formula, m =>
        {
            var inner = m.Groups[1].Value;
            var cut = inner.LastIndexOfAny(['\\', '/']);
            return cut < 0 ? m.Value : "'" + inner[(cut + 1)..] + "'!";
        }) : formula;

    [System.Text.RegularExpressions.GeneratedRegex("'((?:[^']|'')*)'!")]
    private static partial System.Text.RegularExpressions.Regex QuotedPrefix();

    /// <summary>The cells a reference to a deleted sheet named, which Excel shows behind #REF! but does not keep (#REF!A1).</summary>
    [System.Text.RegularExpressions.GeneratedRegex(@"(?<=#REF!)(?:\$?[A-Z]{1,3}\$?[0-9]+(?::\$?[A-Z]{1,3}\$?[0-9]+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?[0-9]+:\$?[0-9]+)(?![A-Za-z0-9_(])")]
    private static partial System.Text.RegularExpressions.Regex LostSheet();

    public static SortedDictionary<string, List<string>> Read(byte[] bytes)
    {
        var facts = new SortedDictionary<string, List<string>>(StringComparer.Ordinal);
        using var package = OpcPackage.Open(bytes);
        var workbook = package.FirstRelationship("/", "officeDocument")?.Target ?? throw new InvalidDataException("no workbook part");
        var root = package.ReadXml(workbook).Root!;
        var sheets = new List<(string Name, string? Part)>();
        foreach (var sheet in Children(root, "sheets").SelectMany(s => Children(s, "sheet")))
        {
            var id = sheet.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value;
            var relation = id == null ? null : package.Relationship(workbook, id);
            sheets.Add(((string?)sheet.Attribute("name") ?? "", relation is { External: false } && package.Exists(relation.Target) && relation.Is("worksheet") ? relation.Target : null));
            Add(facts, "sheets", "", $"{sheets.Count}|{sheets[^1].Name}|{(string?)sheet.Attribute("state") ?? "visible"}");
        }
        foreach (var name in Children(root, "definedNames").SelectMany(s => Children(s, "definedName")))
        {
            var scope = (string?)name.Attribute("localSheetId") is { } local && int.TryParse(local, out var index) && index >= 0 && index < sheets.Count ? sheets[index].Name : "";
            Add(facts, "names", "", $"{(string?)name.Attribute("name")}|{scope}|{Formula(name.Value)}{((string?)name.Attribute("hidden") is "1" or "true" ? "|hidden" : "")}");
        }
        var formats = Formats(package, workbook);
        foreach (var (name, part) in sheets)
        {
            if (part != null)
                Sheet(facts, package, name, part, formats);
        }
        // The sources of pivot caches.
        foreach (var relation in package.Relationships(workbook).Where(r => r.Is("pivotCacheDefinition") && !r.External && package.Exists(r.Target)))
        {
            var cache = package.ReadXml(relation.Target).Root!;
            foreach (var source in cache.Descendants().Where(e => e.Name.LocalName == "worksheetSource"))
                Add(facts, "pivot", "", $"{(string?)source.Attribute("ref")}|{(string?)source.Attribute("sheet")}|{(string?)source.Attribute("name")}");
        }
        return facts;
    }

    static void Sheet(SortedDictionary<string, List<string>> facts, OpcPackage package, string sheet, string part, string[] formats)
    {
        var root = package.ReadXml(part).Root!;
        foreach (var element in root.Elements())
        {
            switch (element.Name.LocalName)
            {
                case "mergeCells":
                    foreach (var merge in Children(element, "mergeCell"))
                        Add(facts, "merge", sheet, (string?)merge.Attribute("ref") ?? "");
                    break;
                case "conditionalFormatting":
                    foreach (var rule in Children(element, "cfRule"))
                        Add(facts, "cf", sheet, $"{Sqref((string?)element.Attribute("sqref"))}|{(string?)rule.Attribute("type")}|{(string?)rule.Attribute("operator")}|{string.Join("|", Children(rule, "formula").Select(f => Formula(f.Value)))}");
                    break;
                case "dataValidations":
                    foreach (var validation in Children(element, "dataValidation"))
                        Add(facts, "dv", sheet, $"{Sqref((string?)validation.Attribute("sqref"))}|{(string?)validation.Attribute("type")}|{(string?)validation.Attribute("operator") ?? "between"}|{Formula(Children(validation, "formula1").FirstOrDefault()?.Value)}|{Formula(Children(validation, "formula2").FirstOrDefault()?.Value)}");
                    break;
                case "hyperlinks":
                    foreach (var link in Children(element, "hyperlink"))
                        Add(facts, "link", sheet, $"{(string?)link.Attribute("ref")}|{Formula((string?)link.Attribute("location"))}|{(link.Attributes().Any(a => a.Name.LocalName == "id") ? "external" : "")}");
                    break;
                case "autoFilter":
                    Add(facts, "filter", sheet, $"filter {(string?)element.Attribute("ref")}");
                    foreach (var sort in Children(element, "sortState"))
                        Add(facts, "filter", sheet, $"sort {(string?)sort.Attribute("ref")}");
                    break;
                case "sortState":
                    Add(facts, "filter", sheet, $"sort {(string?)element.Attribute("ref")}");
                    break;
                case "cols":
                    Columns(facts, sheet, element, formats);
                    break;
                case "sheetData":
                    foreach (var row in Children(element, "row"))
                    {
                        // Heights in pixels, as Excel shows them: it writes 24.95 for the 25 points a file gave.
                        var shape = string.Join(" ", new[] { "ht", "customHeight", "hidden", "s", "customFormat", "outlineLevel", "collapsed" }
                            .Where(a => row.Attribute(a) is { } value && value.Value is not ("0" or "false") && !(a == "ht" && row.Attribute("customHeight") is null))
                            .Select(a => a == "ht" && double.TryParse((string?)row.Attribute(a), NumberStyles.Float, CultureInfo.InvariantCulture, out var points)
                                ? $"px={Math.Round(points * 4 / 3, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture)}"
                                : a == "s" ? $"s={Format(formats, (string?)row.Attribute(a))}" : $"{a}={(string?)row.Attribute(a)}"));
                        if (shape.Length > 0)
                            Add(facts, "rows", sheet, $"{(string?)row.Attribute("r")}|{shape}");
                        // The cells given a format of their own.
                        foreach (var cell in Children(row, "c"))
                        {
                            if ((string?)cell.Attribute("s") is { } style && Format(formats, style) is var format && format != Format(formats, "0"))
                                Add(facts, "styled", sheet, $"{(string?)cell.Attribute("r")}|{format}");
                        }
                    }
                    break;
                case "rowBreaks" or "colBreaks":
                    foreach (var brk in Children(element, "brk"))
                        Add(facts, "breaks", sheet, $"{element.Name.LocalName} {(string?)brk.Attribute("id")}{((string?)brk.Attribute("man") is "1" or "true" ? " manual" : "")}");
                    break;
                case "ignoredErrors":
                    foreach (var ignored in Children(element, "ignoredError"))
                        Add(facts, "ignored", sheet, $"{Sqref((string?)ignored.Attribute("sqref"))}|{string.Join(" ", ignored.Attributes().Where(a => a.Name.LocalName != "sqref").Select(a => a.Name.LocalName))}");
                    break;
                case "extLst":
                    Extensions(facts, sheet, element);
                    break;
            }
        }
        foreach (var relation in package.Relationships(part))
        {
            if (relation.External || !package.Exists(relation.Target))
                continue;
            if (relation.Is("table"))
                Table(facts, package, sheet, relation.Target);
            else if (relation.Is("drawing"))
                Drawing(facts, package, sheet, relation.Target);
            else if (relation.Is("comments"))
            {
                foreach (var comment in package.ReadXml(relation.Target).Root!.Descendants().Where(e => e.Name.LocalName == "comment"))
                    Add(facts, "comment", sheet, (string?)comment.Attribute("ref") ?? "");
            }
            else if (relation.Is("vmlDrawing"))
                Notes(facts, package, sheet, relation.Target);
            else if (relation.Type.EndsWith("/threadedComment", StringComparison.Ordinal))
            {
                foreach (var comment in package.ReadXml(relation.Target).Root!.Elements().Where(e => e.Name.LocalName == "threadedComment"))
                    Add(facts, "thread", sheet, (string?)comment.Attribute("ref") ?? "");
            }
        }
    }

    /// <summary>The columns' runs with what they are given, neighbours alike joined into one, as Excel and others may split them otherwise.</summary>
    static void Columns(SortedDictionary<string, List<string>> facts, string sheet, XElement cols, string[] formats)
    {
        var runs = new List<(int Min, int Max, string Shape)>();
        foreach (var col in Children(cols, "col"))
        {
            var min = (int?)col.Attribute("min") ?? 1;
            var max = (int?)col.Attribute("max") ?? min;
            var shape = string.Join(" ", new[] { "width", "customWidth", "hidden", "style", "outlineLevel", "collapsed", "bestFit" }
                .Where(a => col.Attribute(a) is { } value && value.Value is not ("0" or "false") && !(a == "width" && col.Attribute("customWidth") is null))
                .Select(a => a == "style" ? $"style={Format(formats, (string?)col.Attribute(a))}" : $"{a}={(string?)col.Attribute(a)}"));
            if (shape.Length == 0)
                continue;
            if (runs.Count > 0 && runs[^1].Max + 1 == min && runs[^1].Shape == shape)
                runs[^1] = (runs[^1].Min, max, shape);
            else
                runs.Add((min, max, shape));
        }
        foreach (var (min, max, shape) in runs)
            Add(facts, "cols", sheet, $"{CellRef.ColumnName(min - 1)}:{CellRef.ColumnName(Math.Min(max, Grid.Columns) - 1)}|{shape}");
    }

    /// <summary>
    /// The cell formats of the workbook by their index, each as a short hash of what it is (number format, font, fill,
    /// border, alignment, protection, cell style): Excel numbers them anew when it saves, leaving out those no cell
    /// uses, so that the index alone says nothing.
    /// </summary>
    static string[] Formats(OpcPackage package, string workbook)
    {
        var part = package.FirstRelationship(workbook, "styles")?.Target;
        if (part == null || !package.Exists(part))
            return [];
        var root = package.ReadXml(part).Root!;
        List<XElement> List(string parent, string child) => Children(root, parent).SelectMany(e => Children(e, child)).ToList();
        var codes = List("numFmts", "numFmt").GroupBy(e => (string?)e.Attribute("numFmtId") ?? "").ToDictionary(g => g.Key, g => (string?)g.First().Attribute("formatCode") ?? "");
        var (fonts, fills, borders, parents) = (List("fonts", "font"), List("fills", "fill"), List("borders", "border"), List("cellStyleXfs", "xf"));
        var styles = List("cellStyles", "cellStyle").GroupBy(e => (string?)e.Attribute("xfId") ?? "").ToDictionary(g => g.Key, g => (string?)g.First().Attribute("name") ?? "");
        string Of(List<XElement> list, string? index) => int.TryParse(index, out var i) && i >= 0 && i < list.Count ? Canonical(list[i]) : "";
        string Xf(XElement xf, bool cell)
        {
            var id = (string?)xf.Attribute("numFmtId") ?? "0";
            var text = new StringBuilder(codes.TryGetValue(id, out var code) ? "f:" + code : "b:" + id).Append('\n')
                .Append(Of(fonts, (string?)xf.Attribute("fontId"))).Append('\n')
                .Append(Of(fills, (string?)xf.Attribute("fillId"))).Append('\n')
                .Append(Of(borders, (string?)xf.Attribute("borderId"))).Append('\n');
            foreach (var child in xf.Elements())
                text.Append(Canonical(child));
            foreach (var flag in new[] { "quotePrefix", "pivotButton" })
            {
                if ((string?)xf.Attribute(flag) is "1" or "true")
                    text.Append(' ').Append(flag);
            }
            if (cell)
            {
                var parent = (string?)xf.Attribute("xfId") ?? "0";
                text.Append('\n').Append(styles.TryGetValue(parent, out var name) ? "style:" + name
                    : int.TryParse(parent, out var p) && p >= 0 && p < parents.Count ? Xf(parents[p], false) : "");
            }
            return text.ToString();
        }
        return List("cellXfs", "xf").Select(xf => Hash([Xf(xf, true)])[..6]).ToArray();
    }

    /// <summary>A cell format by what it is; the index itself where the workbook has no such format.</summary>
    static string Format(string[] formats, string? index) =>
        int.TryParse(index, NumberStyles.Integer, CultureInfo.InvariantCulture, out var i) && i >= 0 && i < formats.Length ? formats[i] : index ?? "";

    /// <summary>An element as what it says: its name, its attributes by name (colors in capitals), and its children.</summary>
    static string Canonical(XElement element)
    {
        var text = new StringBuilder("<").Append(element.Name.LocalName);
        foreach (var attribute in element.Attributes().Where(a => !a.IsNamespaceDeclaration).OrderBy(a => a.Name.LocalName, StringComparer.Ordinal))
            text.Append(' ').Append(attribute.Name.LocalName).Append('=').Append(attribute.Name.LocalName == "rgb" ? attribute.Value.ToUpperInvariant() : attribute.Value);
        text.Append('>');
        foreach (var child in element.Elements())
            text.Append(Canonical(child));
        return text.Append("</>").ToString();
    }

    static void Extensions(SortedDictionary<string, List<string>> facts, string sheet, XElement list)
    {
        foreach (var element in list.Descendants())
        {
            switch (element.Name.LocalName)
            {
                case "conditionalFormatting" when element.Name.NamespaceName.Contains("2009", StringComparison.Ordinal):
                    var sqref = Sqref(element.Elements().FirstOrDefault(e => e.Name.LocalName == "sqref")?.Value);
                    foreach (var rule in Children(element, "cfRule"))
                        Add(facts, "cfx", sheet, $"{sqref}|{(string?)rule.Attribute("type")}|{(string?)rule.Attribute("operator")}|{string.Join("|", rule.Descendants().Where(e => e.Name.LocalName == "f").Select(f => Formula(f.Value)))}");
                    break;
                case "dataValidation" when element.Name.NamespaceName.Contains("2009", StringComparison.Ordinal):
                    Add(facts, "dvx", sheet, $"{Sqref(element.Elements().FirstOrDefault(e => e.Name.LocalName == "sqref")?.Value)}|{(string?)element.Attribute("type")}|{(string?)element.Attribute("operator")}|"
                                             + string.Join("|", element.Elements().Where(e => e.Name.LocalName is "formula1" or "formula2").Select(f => Formula(f.Value))));
                    break;
                case "sparkline":
                    Add(facts, "spark", sheet, $"{Formula(element.Elements().FirstOrDefault(e => e.Name.LocalName == "f")?.Value)}|{element.Elements().FirstOrDefault(e => e.Name.LocalName == "sqref")?.Value}");
                    break;
            }
        }
    }

    static void Table(SortedDictionary<string, List<string>> facts, OpcPackage package, string sheet, string part)
    {
        var table = package.ReadXml(part).Root!;
        var item = new StringBuilder($"{(string?)table.Attribute("displayName") ?? (string?)table.Attribute("name")} {(string?)table.Attribute("ref")}");
        foreach (var filter in Children(table, "autoFilter"))
        {
            item.Append(" filter ").Append((string?)filter.Attribute("ref"));
            foreach (var sort in Children(filter, "sortState"))
                item.Append(" sort ").Append((string?)sort.Attribute("ref"));
        }
        foreach (var sort in Children(table, "sortState"))
            item.Append(" sort ").Append((string?)sort.Attribute("ref"));
        if ((string?)table.Attribute("totalsRowCount") is { } totals)
            item.Append(" totals ").Append(totals);
        var column = 0;
        foreach (var tableColumn in Children(table, "tableColumns").SelectMany(c => Children(c, "tableColumn")))
        {
            column++;
            foreach (var formula in tableColumn.Elements().Where(e => e.Name.LocalName is "calculatedColumnFormula" or "totalsRowFormula"))
                item.Append($" [{column}] {formula.Name.LocalName[..5]} {Formula(formula.Value)}");
        }
        Add(facts, "table", sheet, item.ToString());
        // What the table says beside its cells: its headers, whether it had totals, its style, its columns with their totals.
        var said = new StringBuilder($"{(string?)table.Attribute("displayName")} headers {(string?)table.Attribute("headerRowCount") ?? "1"} shown {(string?)table.Attribute("totalsRowShown") ?? "1"} "
                                     + $"insert {(string?)table.Attribute("insertRow") ?? "0"} style {(string?)Children(table, "tableStyleInfo").FirstOrDefault()?.Attribute("name")}");
        foreach (var tableColumn in Children(table, "tableColumns").SelectMany(c => Children(c, "tableColumn")))
            said.Append(CultureInfo.InvariantCulture, $" | {(string?)tableColumn.Attribute("name")}").Append((string?)tableColumn.Attribute("totalsRowFunction") is { } function ? " " + function : "")
                .Append((string?)tableColumn.Attribute("totalsRowLabel") is { } text ? " \"" + text + "\"" : "");
        Add(facts, "columns", sheet, said.ToString());
    }

    static void Drawing(SortedDictionary<string, List<string>> facts, OpcPackage package, string sheet, string part)
    {
        var drawing = package.ReadXml(part).Root!;
        foreach (var anchor in drawing.Elements())
        {
            var kind = anchor.Name.LocalName;
            if (kind is not ("twoCellAnchor" or "oneCellAnchor" or "absoluteAnchor"))
                continue;
            var name = anchor.Descendants().FirstOrDefault(e => e.Name.LocalName == "cNvPr")?.Attribute("name")?.Value ?? "";
            var item = new StringBuilder($"{name}|{kind} {(string?)anchor.Attribute("editAs") ?? (kind == "twoCellAnchor" ? "twoCell" : "")}");
            foreach (var corner in anchor.Elements().Where(e => e.Name.LocalName is "from" or "to"))
            {
                string Part(string local) => corner.Elements().FirstOrDefault(e => e.Name.LocalName == local)?.Value ?? "";
                item.Append($"|{corner.Name.LocalName} {Part("col")},{Part("colOff")},{Part("row")},{Part("rowOff")}");
            }
            Add(facts, "anchor", sheet, item.ToString());
            // The formulas of a chart the anchor holds.
            foreach (var chart in anchor.Descendants().Where(e => e.Name.LocalName == "chart"))
            {
                var id = chart.Attributes().FirstOrDefault(a => a.Name.LocalName == "id")?.Value;
                if (id != null && package.Relationship(part, id) is { External: false } relation && package.Exists(relation.Target))
                {
                    var root = package.ReadXml(relation.Target).Root!;
                    // Names whose cells were deleted stand aside in an extension once Excel has calculated, which it has not in the
                    // workbooks held against ours: in their old place they say the same.
                    foreach (var aside in root.Descendants().Where(e => e.Name.LocalName is "filteredSeriesTitle" or "filteredCategoryTitle").ToList())
                    {
                        var series = aside.Ancestors().First(e => e.Name.LocalName == "ser");
                        aside.Remove();
                        if (aside.Name.LocalName == "filteredCategoryTitle" && series.Elements().FirstOrDefault(e => e.Name.LocalName is "val" or "yVal") is { } values)
                            values.AddBeforeSelf(aside);
                        else
                            series.AddFirst(aside);
                    }
                    var formulas = root.Descendants().Where(e => e.Name.LocalName == "f" || e.Name.LocalName == "sqref" && e.Parent!.Name.LocalName == "formulaRef").Select(f => Formula(f.Value));
                    Add(facts, "chart", sheet, $"{name}|{string.Join("|", formulas)}");
                }
            }
        }
    }

    static void Notes(SortedDictionary<string, List<string>> facts, OpcPackage package, string sheet, string part)
    {
        XElement root;
        try
        {
            root = XDocument.Parse(Encoding.UTF8.GetString(package.ReadBytes(part)).Replace("<br>", "<br/>")).Root!;
        }
        catch (System.Xml.XmlException)
        {
            return;
        }
        foreach (var data in root.Descendants().Where(e => e.Name.LocalName == "ClientData" && (string?)e.Attribute("ObjectType") == "Note"))
        {
            string Part(string local) => data.Elements().FirstOrDefault(e => e.Name.LocalName == local)?.Value.Trim() ?? "";
            Add(facts, "note", sheet, $"{Part("Row")},{Part("Column")}|{Part("Anchor").Replace(" ", "")}");
        }
    }

    static IEnumerable<XElement> Children(XElement element, string local) => element.Elements().Where(e => e.Name.LocalName == local);

    static void Add(SortedDictionary<string, List<string>> facts, string kind, string sheet, string item)
    {
        var key = kind + "\t" + sheet;
        if (!facts.TryGetValue(key, out var list))
            facts[key] = list = [];
        list.Add(item);
    }

    /// <summary>A list of ranges in a fixed order: Excel and others may write them in another.</summary>
    static string Sqref(string? sqref) =>
        sqref == null ? "" : string.Join(" ", sqref.Split(' ', StringSplitOptions.RemoveEmptyEntries).Order(StringComparer.Ordinal));

    /// <summary>
    /// A formula as both sides write it: without the equals sign, the prefixes of newer functions and the case of
    /// names, and a reference to a deleted sheet as #REF! alone, as Excel saves it (it shows =#REF!A1+May!A1 and
    /// saves #REF!+May!A1).
    /// </summary>
    public static string Formula(string? text)
    {
        if (string.IsNullOrEmpty(text))
            return "";
        if (text.StartsWith('='))
            text = text[1..];
        text = text.Replace("_xlfn.", "", StringComparison.OrdinalIgnoreCase).Replace("_xlws.", "", StringComparison.OrdinalIgnoreCase);
        var result = new StringBuilder(text.Length);
        var quoted = false;
        foreach (var c in text)
        {
            if (c == '"')
                quoted = !quoted;
            result.Append(quoted ? c : char.ToUpperInvariant(c));
        }
        var formula = Pathless(result.ToString());
        return formula.Contains("#REF!", StringComparison.Ordinal) ? LostSheet().Replace(formula, "") : formula;
    }

    /// <summary>Lists of more items than the answers keep are kept as their number and a hash.</summary>
    public const int Largest = 120;

    public static string Hash(IEnumerable<string> items)
    {
        var bytes = SHA256.HashData(Encoding.UTF8.GetBytes(string.Join("\n", items)));
        return Convert.ToHexString(bytes, 0, 8);
    }

    public static string Count(int count) => count.ToString(CultureInfo.InvariantCulture);
}
