using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// What gives the layout the items and the values of a table whose cache keeps no records, because a data model or a
/// server calculates them (<see cref="Workbook.PivotAnswers"/>). A table of records needs none: its layout groups the
/// records and sums them up itself. All else, the lines with their totals, the table's place, its labels and formats, is
/// the same for both.
/// </summary>
abstract class PivotAnswers
{
    /// <summary>
    /// The items of a field that show inside an item of the fields around it, by their places among the field's items in
    /// the table's definition, in the order they are shown.
    /// </summary>
    /// <param name="rows">Whether the field stands on the rows, else on the columns.</param>
    /// <param name="around">The item around them (its parents are those around it); the axis's root for the outermost field.</param>
    /// <param name="field">The field, by its place among the table's.</param>
    public abstract IEnumerable<int> Items(bool rows, PivotLayout.Node around, int field);

    /// <summary>The value of a data field where a row and a column of the table meet, as the data field shows it; empty where there is none.</summary>
    public abstract CellValue Value(PivotLayout layout, PivotLayout.Line row, PivotLayout.Line column, int data);

    /// <summary>The value of a data field where two items meet, as it is before it is shown as a share or a difference.</summary>
    public virtual CellValue Plain(PivotLayout.Node row, PivotLayout.Node column, int data) => default;

    /// <summary>The number format of a cell whose data field has none of its own; null for none.</summary>
    public virtual int? Format(PivotLayout.Node row, PivotLayout.Node column, int data) => null;

    /// <summary>The format of a data field in the words of what calculates it ("#,0.00"), which a table without a sheet keeps with its values; null where it says none.</summary>
    public virtual string? ServerFormat(int data) => null;

    /// <summary>
    /// The place among the fields of an axis of the one whose items show inside an item: a member of a hierarchy that is closed has the next
    /// hierarchy's inside it, not those of its own next level. The number of the fields where nothing shows inside.
    /// </summary>
    /// <param name="level">The first place that may be.</param>
    public virtual int Next(bool rows, PivotLayout.Node around, List<int> fields, int level) => level;

    /// <summary>Whether there is a total of an item, or of all of an axis by its root.</summary>
    public virtual bool Total(bool rows, PivotLayout.Node node) => true;

    /// <summary>Whether an item shows nothing inside it though there are fields; null where the definition says so.</summary>
    public virtual bool? Closed(bool rows, PivotLayout.Node node) => null;
}

/// <summary>
/// The items and values that a table without a sheet keeps in its part as they were when the workbook was saved: the items
/// of its lines (rowItems, colItems), and in pivotTableData (MS-XLSX 2.6.133) a value for each line of the rows and each
/// of the columns.
/// </summary>
sealed class KeptAnswers : PivotAnswers
{
    static readonly XNamespace X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";

    const string Extension = "{44433962-1CF7-4059-B4EE-95C3D5FFCF73}";

    /// <summary>The extension with the formats the values name by their places.</summary>
    const string Formats = "{C510F80B-63DE-4267-81D5-13C33094786E}";

    /// <summary>An item of an axis with the items inside it, in the order of the lines.</summary>
    sealed class Item
    {
        public readonly List<int> Order = [];
        public readonly Dictionary<int, Item> Inside = [];
    }

    readonly Item rows, columns;
    readonly Dictionary<(int Row, int Column), CellValue> values = [];
    readonly int rowCount, columnCount;
    Dictionary<PivotLayout.Line, int>? places;

    public KeptAnswers(PivotTable table)
    {
        var (root, main, definition) = (table.Root, table.Main, table.Definition);
        rows = Read(root.Element(main + "rowItems"), main, definition.RowFields, out rowCount);
        columns = Read(root.Element(main + "colItems"), main, definition.ColumnFields, out columnCount);
        var row = 0;
        foreach (var line in root.Element(main + "extLst")?.Descendants(X15 + "pivotTableData").FirstOrDefault()?.Elements(X15 + "pivotRow") ?? [])
        {
            // A row may say its place, and a cell its column; those that do not follow the ones before them.
            row = PivotMarkup.Int(line, "r") ?? row;
            var column = 0;
            foreach (var cell in line.Elements(X15 + "c"))
            {
                column = PivotMarkup.Int(cell, "i") ?? column;
                values[(row, column)] = Value(cell, table.Workbook.Date1904);
                column++;
            }
            row++;
        }
    }

    static Item Read(XElement? lines, XNamespace main, List<int> fields, out int count)
    {
        var root = new Item();
        var path = new List<int>();
        count = 0;
        foreach (var line in lines?.Elements(main + "i") ?? [])
        {
            count++;
            if ((string?)line.Attribute("t") is not (null or "data"))
                continue;
            var repeat = Math.Clamp(PivotMarkup.Int(line, "r") ?? 0, 0, path.Count);
            path.RemoveRange(repeat, path.Count - repeat);
            path.AddRange(line.Elements(main + "x").Take(fields.Count - repeat).Select(x => PivotMarkup.Int(x, "v") ?? 0));
            var at = root;
            for (var level = 0; level < path.Count; level++)
            {
                // The data fields are no items of a field.
                if (fields[level] < 0)
                    continue;
                if (!at.Inside.TryGetValue(path[level], out var inside))
                {
                    at.Order.Add(path[level]);
                    at.Inside[path[level]] = inside = new Item();
                }
                at = inside;
            }
        }
        return root;
    }

    static CellValue Value(XElement cell, bool date1904)
    {
        var text = PivotMarkup.Decode((string?)cell.Element(X15 + "v")) ?? "";
        return (string?)cell.Attribute("t") switch
        {
            null or "n" => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : default(CellValue),
            "b" => text is "1" or "true",
            // Without a word it is a value the model does not have.
            "e" when text.Length == 0 => default,
            "e" => CellErrors.TryParse(text, out var error) ? error : CellError.NotAvailable,
            "d" => PivotValue.ParseDate(text, date1904) is { } serial ? serial : text,
            "str" => text,
            _ => default,
        };
    }

    public override IEnumerable<int> Items(bool rows, PivotLayout.Node around, int field)
    {
        var path = new List<int>();
        for (var node = around; node.Parent != null; node = node.Parent)
            path.Add(node.Place);
        var at = rows ? this.rows : columns;
        for (var i = path.Count - 1; i >= 0; i--)
        {
            if (!at.Inside.TryGetValue(path[i], out var inside))
                return [];
            at = inside;
        }
        return at.Order;
    }

    public override CellValue Value(PivotLayout layout, PivotLayout.Line row, PivotLayout.Line column, int data)
    {
        // Only where the lines are those the file has.
        if (layout.Rows.Lines.Count != rowCount || layout.Columns.Lines.Count != columnCount)
            return default;
        if (places == null)
        {
            places = new Dictionary<PivotLayout.Line, int>(ReferenceEqualityComparer.Instance);
            foreach (var lines in new[] { layout.Rows.Lines, layout.Columns.Lines })
            {
                for (var i = 0; i < lines.Count; i++)
                    places[lines[i]] = i;
            }
        }
        return values.TryGetValue((places[row], places[column]), out var value) ? value : default;
    }

    /// <summary>Writes the values of a table without a sheet into its definition.</summary>
    /// <param name="table">The table.</param>
    /// <param name="given">The values, row by row, of all its lines.</param>
    /// <param name="formats">The formats of the values as what calculated them says them; null for those without any.</param>
    public static void Write(PivotTable table, CellValue[,] given, string?[,] formats)
    {
        var (root, main) = (table.Root, table.Main);
        var list = PivotMarkup.Child(root, "extLst", PivotMarkup.TableOrder);
        var extension = list.Elements(main + "ext").FirstOrDefault(e => (string?)e.Attribute("uri") == Extension);
        list.Elements(main + "ext").Where(e => (string?)e.Attribute("uri") == Formats).Remove();
        // Without values the table keeps none (measured: a field on the rows alone).
        if (given.Length == 0)
        {
            extension?.Remove();
            return;
        }
        if (extension == null)
        {
            extension = new XElement(main + "ext", new XAttribute("uri", Extension), new XAttribute(XNamespace.Xmlns + "x15", X15.NamespaceName));
            if (list.Elements(main + "ext").FirstOrDefault(e => (string?)e.Attribute("uri") == "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}") is { } settings)
                settings.AddAfterSelf(extension);
            else
                list.Add(extension);
        }
        var said = formats.Cast<string?>().OfType<string>().Distinct().ToList();
        if (said.Count > 0)
            extension.AddBeforeSelf(new XElement(main + "ext", new XAttribute("uri", Formats), new XAttribute(XNamespace.Xmlns + "x15", X15.NamespaceName),
                new XElement(X15 + "pivotTableServerFormats", new XAttribute("count", said.Count), said.Select(f => new XElement(X15 + "serverFormat", new XAttribute("format", f))))));
        // The table names its cache by the number the cache's own extension gives.
        var number = (string?)extension.Element(X15 + "pivotTableData")?.Attribute("cacheId")
            ?? (string?)table.Cache.Root.Descendants(PivotDefinition.X14 + "pivotCacheDefinition").FirstOrDefault()?.Attribute("pivotCacheId") ?? "0";
        var (rowCount, columnCount) = (given.GetLength(0), given.GetLength(1));
        var data = new XElement(X15 + "pivotTableData", new XAttribute("rowCount", rowCount), new XAttribute("columnCount", columnCount), new XAttribute("cacheId", number));
        for (var i = 0; i < rowCount; i++)
        {
            var row = new XElement(X15 + "pivotRow", new XAttribute("count", columnCount));
            for (var j = 0; j < columnCount; j++)
            {
                var value = given[i, j];
                var (type, text) = value.Kind switch
                {
                    ValueKind.Number => (null, value.Number.ToString("R", CultureInfo.InvariantCulture)),
                    ValueKind.Logical => ("b", value.Logical ? "1" : "0"),
                    ValueKind.Error => ("e", CellErrors.Text(value.Error)),
                    ValueKind.Text => ("str", PivotMarkup.Encode(value.Text)),
                    // Where the model has no value the cell says so as an error without a word, where nothing was asked it is blank (measured: make 58, "a chart of the kind Bar", "fields without a value").
                    _ => (formats[i, j] != null ? "e" : "bl", ""),
                };
                row.Add(new XElement(X15 + "c", type == null ? null : new XAttribute("t", type), new XElement(X15 + "v", text),
                    formats[i, j] is { } own ? new XElement(X15 + "x", new XAttribute("in", said.IndexOf(own))) : null));
            }
            data.Add(row);
        }
        extension.ReplaceNodes(data);
    }
}
