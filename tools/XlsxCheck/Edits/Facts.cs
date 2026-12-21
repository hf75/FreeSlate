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
public static class Facts
{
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
        foreach (var (name, part) in sheets)
        {
            if (part != null)
                Sheet(facts, package, name, part);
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

    static void Sheet(SortedDictionary<string, List<string>> facts, OpcPackage package, string sheet, string part)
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
                    Columns(facts, sheet, element);
                    break;
                case "sheetData":
                    foreach (var row in Children(element, "row"))
                    {
                        // Heights in pixels, as Excel shows them: it writes 24.95 for the 25 points a file gave.
                        var shape = string.Join(" ", new[] { "ht", "customHeight", "hidden", "s", "customFormat", "outlineLevel", "collapsed" }
                            .Where(a => row.Attribute(a) is { } value && value.Value is not ("0" or "false") && !(a == "ht" && row.Attribute("customHeight") is null))
                            .Select(a => a == "ht" && double.TryParse((string?)row.Attribute(a), NumberStyles.Float, CultureInfo.InvariantCulture, out var points)
                                ? $"px={Math.Round(points * 4 / 3, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture)}"
                                : $"{a}={(string?)row.Attribute(a)}"));
                        if (shape.Length > 0)
                            Add(facts, "rows", sheet, $"{(string?)row.Attribute("r")}|{shape}");
                        // The cells given a format of their own.
                        foreach (var cell in Children(row, "c"))
                        {
                            if ((string?)cell.Attribute("s") is { } style and not "0")
                                Add(facts, "styled", sheet, $"{(string?)cell.Attribute("r")}|{style}");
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
    static void Columns(SortedDictionary<string, List<string>> facts, string sheet, XElement cols)
    {
        var runs = new List<(int Min, int Max, string Shape)>();
        foreach (var col in Children(cols, "col"))
        {
            var min = (int?)col.Attribute("min") ?? 1;
            var max = (int?)col.Attribute("max") ?? min;
            var shape = string.Join(" ", new[] { "width", "customWidth", "hidden", "style", "outlineLevel", "collapsed", "bestFit" }
                .Where(a => col.Attribute(a) is { } value && value.Value is not ("0" or "false") && !(a == "width" && col.Attribute("customWidth") is null))
                .Select(a => $"{a}={(string?)col.Attribute(a)}"));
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
                    var formulas = package.ReadXml(relation.Target).Root!.Descendants().Where(e => e.Name.LocalName == "f").Select(f => Formula(f.Value));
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

    /// <summary>A formula as both sides write it: without the equals sign, the prefixes of newer functions and the case of names.</summary>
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
        return result.ToString();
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
