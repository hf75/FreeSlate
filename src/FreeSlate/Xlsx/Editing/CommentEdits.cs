using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Notes and threaded comments after an edit that moves cells (measured against Excel 16): each goes where its cell
/// goes and goes with it; the box of a note moves with its cell.
/// </summary>
static partial class CommentEdits
{
    public static void Rewrite(CellEdit edit)
    {
        var sheet = edit.Sheet;
        if (sheet.Part == null)
            return;
        var package = sheet.Workbook.Package;
        foreach (var relationship in package.Relationships(sheet.Part).ToList())
        {
            if (relationship.External || !package.Exists(relationship.Target))
                continue;
            if (relationship.Is("comments"))
                Comments(edit, relationship.Target, "comment");
            else if (relationship.Type.EndsWith("/threadedComment", StringComparison.Ordinal))
                Comments(edit, relationship.Target, "threadedComment");
            else if (relationship.Is("vmlDrawing"))
                Notes(edit, relationship.Target);
        }
    }

    /// <summary>The comments of a part by their cells: each moves with its cell, or goes with it (a thread with its replies).</summary>
    static void Comments(CellEdit edit, string part, string element)
    {
        var package = edit.Sheet.Workbook.Package;
        var document = package.ReadXml(part);
        var changed = false;
        var gone = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var comment in document.Root!.Descendants().Where(e => e.Name.LocalName == element).ToList())
        {
            if ((string?)comment.Attribute("ref") is not { } text || !CellRef.TryParse(text, out var cell))
                continue;
            var (sheet, row, column) = (edit.Sheet, cell.Row, cell.Column);
            if (!edit.Place(ref sheet, ref row, ref column) || !ReferenceEquals(sheet, edit.Sheet))
            {
                if ((string?)comment.Attribute("id") is { } id)
                    gone.Add(id);
                comment.Remove();
                changed = true;
            }
            else if (row != cell.Row || column != cell.Column)
            {
                comment.SetAttributeValue("ref", new CellRef(row, column).ToString());
                changed = true;
            }
        }
        // Replies go with the thread they answer.
        if (gone.Count > 0)
            document.Root.Descendants().Where(e => e.Name.LocalName == element && (string?)e.Attribute("parentId") is { } parent && gone.Contains(parent)).Remove();
        if (changed)
            package.Replace(part, PackageParts.Bytes(document));
    }

    [GeneratedRegex(@"<v:shape\b.*?</v:shape>", RegexOptions.Singleline | RegexOptions.IgnoreCase)]
    private static partial Regex Shape();

    [GeneratedRegex(@"<x:(Row|Column|Anchor)>([^<]*)</x:\1>", RegexOptions.IgnoreCase)]
    private static partial Regex Field();

    /// <summary>
    /// The shapes of notes in a VML part, written as Excel writes them (not always well-formed XML): each note's cell
    /// (x:Row, x:Column) moves with the cell, and its box (x:Anchor: left column, offset, top row, offset, right column,
    /// offset, bottom row, offset) moves with it; a note whose cell is gone goes.
    /// </summary>
    static void Notes(CellEdit edit, string part)
    {
        var package = edit.Sheet.Workbook.Package;
        var text = Encoding.UTF8.GetString(package.ReadBytes(part));
        var changed = false;
        var result = Shape().Replace(text, shape =>
        {
            var value = shape.Value;
            if (value.IndexOf("ObjectType=\"Note\"", StringComparison.OrdinalIgnoreCase) < 0)
                return value;
            var fields = Field().Matches(value).ToDictionary(m => m.Groups[1].Value.ToLowerInvariant(), m => m.Groups[2].Value);
            if (!fields.TryGetValue("row", out var rowText) || !fields.TryGetValue("column", out var columnText)
                || !int.TryParse(rowText.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var r)
                || !int.TryParse(columnText.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var c))
                return value;
            var (sheet, row, column) = (edit.Sheet, r, c);
            if (!edit.Place(ref sheet, ref row, ref column) || !ReferenceEquals(sheet, edit.Sheet))
            {
                changed = true;
                return "";
            }
            if (row == r && column == c)
                return value;
            var moved = Field().Replace(value, field =>
            {
                var name = field.Groups[1].Value.ToLowerInvariant();
                var tag = field.Groups[1].Value;
                return name switch
                {
                    "row" => $"<x:{tag}>{row.ToString(CultureInfo.InvariantCulture)}</x:{tag}>",
                    "column" => $"<x:{tag}>{column.ToString(CultureInfo.InvariantCulture)}</x:{tag}>",
                    _ => $"<x:{tag}>{Anchor(field.Groups[2].Value, row - r, column - c)}</x:{tag}>",
                };
            });
            changed |= moved != value;
            return moved;
        });
        if (changed)
            package.Replace(part, Encoding.UTF8.GetBytes(result));
    }

    /// <summary>
    /// A note's box moved by as many rows and columns as its cell (measured: the box keeps its place beside the
    /// cell, neither growing with rows put in under it nor shrinking with rows taken out there).
    /// </summary>
    static string Anchor(string anchor, int rows, int columns)
    {
        var parts = anchor.Split(',');
        if (parts.Length != 8)
            return anchor;
        var values = new int[8];
        for (var i = 0; i < 8; i++)
        {
            if (!int.TryParse(parts[i].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out values[i]))
                return anchor;
        }
        values[0] = Math.Clamp(values[0] + columns, 0, Grid.Columns - 1);
        values[4] = Math.Clamp(values[4] + columns, 0, Grid.Columns - 1);
        values[2] = Math.Clamp(values[2] + rows, 0, Grid.Rows - 1);
        values[6] = Math.Clamp(values[6] + rows, 0, Grid.Rows - 1);
        var changed = false;
        for (var i = 0; i < 8; i++)
            changed |= parts[i].Trim() != values[i].ToString(CultureInfo.InvariantCulture);
        if (!changed)
            return anchor;
        // As written: the numbers with the blanks that stood before them.
        var written = new StringBuilder();
        for (var i = 0; i < 8; i++)
        {
            if (i > 0)
                written.Append(',');
            var blank = parts[i].Length - parts[i].TrimStart().Length;
            written.Append(parts[i], 0, blank).Append(values[i].ToString(CultureInfo.InvariantCulture));
        }
        return written.ToString();
    }
}

/// <summary>The formulas of the workbook's charts: their series, categories, titles and labels name cells that move.</summary>
static class ChartEdits
{
    public static void Rewrite(Workbook book, ReferenceRewriter rewriter)
    {
        var package = book.Package;
        foreach (var part in package.PartNames.ToList())
        {
            if (!part.StartsWith("/xl/charts/chart", StringComparison.OrdinalIgnoreCase) || !part.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                continue;
            XDocument document;
            try
            {
                document = package.ReadXml(part);
            }
            catch (System.Xml.XmlException)
            {
                continue;
            }
            var changed = false;
            foreach (var formula in document.Root!.Descendants().Where(e => e.Name.LocalName == "f" && !e.HasElements))
            {
                if (FormulaParser.TryParse(formula.Value, 0, 0) is { } parsed && rewriter.Fixed(parsed, null) is { } rewritten)
                {
                    formula.Value = FormulaWriter.Write(rewritten, 0, 0);
                    changed = true;
                }
            }
            if (changed)
                package.Replace(part, PackageParts.Bytes(document));
        }
    }
}

/// <summary>The sources of pivot caches and the places of pivot tables on the edited sheet.</summary>
static class PivotEdits
{
    public static void Rewrite(LineEdit edit)
    {
        var sheet = edit.Sheet;
        var book = sheet.Workbook;
        var package = book.Package;
        foreach (var part in package.PartNames.ToList())
        {
            if (!part.StartsWith("/xl/pivotCache/pivotCacheDefinition", StringComparison.OrdinalIgnoreCase))
                continue;
            var document = package.ReadXml(part);
            var changed = false;
            foreach (var source in document.Root!.Descendants().Where(e => e.Name.LocalName == "worksheetSource"))
            {
                if (!string.Equals((string?)source.Attribute("sheet"), sheet.Name, StringComparison.OrdinalIgnoreCase)
                    || (string?)source.Attribute("ref") is not { } text || !RangeRef.TryParse(text, out var range))
                    continue;
                var (named, area) = (sheet, range);
                if (edit.Map(ref named, ref area, false) == Fate.Moved)
                {
                    source.SetAttributeValue("ref", area.ToMarkup());
                    changed = true;
                }
            }
            if (changed)
                package.Replace(part, PackageParts.Bytes(document));
        }
        if (sheet.Part == null)
            return;
        foreach (var relationship in package.Relationships(sheet.Part).Where(r => r.Is("pivotTable") && !r.External && package.Exists(r.Target)).ToList())
        {
            var document = package.ReadXml(relationship.Target);
            var location = document.Root!.Elements().FirstOrDefault(e => e.Name.LocalName == "location");
            if ((string?)location?.Attribute("ref") is not { } text || !RangeRef.TryParse(text, out var range))
                continue;
            var (named, area) = (sheet, range);
            if (edit.Map(ref named, ref area, false) == Fate.Moved)
            {
                location!.SetAttributeValue("ref", area.ToMarkup());
                package.Replace(relationship.Target, PackageParts.Bytes(document));
            }
        }
    }
}
