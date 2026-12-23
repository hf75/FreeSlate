using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Queries;

/// <summary>A column of a table filled from outside: which of the source's columns fills it.</summary>
/// <param name="Id">The number by which the table's part names it.</param>
/// <param name="Name">The source's name of the column; null for one of the user's own and for the numbers of the rows.</param>
/// <param name="Column">The number the table's column has in the table's part.</param>
/// <param name="Numbers">Whether it holds the numbers of the rows.</param>
sealed record QueryField(int Id, string? Name, int Column, bool Numbers = false)
{
    /// <summary>Whether one of the source's columns fills it.</summary>
    public bool Bound => Name != null;

    /// <summary>Whether a refresh writes it.</summary>
    public bool Filled => Bound || Numbers;

    /// <summary>Whether it holds formulas beside a plain range, which go on beside new rows.</summary>
    public bool Formulas { get; init; }
}

/// <summary>What a query table's part says of the table's columns.</summary>
sealed class QueryFields
{
    public List<QueryField> List { get; init; } = [];

    /// <summary>The number the next column gets.</summary>
    public int Next { get; init; } = 1;

    /// <summary>Whether the last refresh put the names of the columns above the rows.</summary>
    public bool Headers { get; init; } = true;

    /// <summary>The source's columns the user has taken out now; the part lists them with those of before.</summary>
    public List<string> Deleted { get; init; } = [];

    static int Number(XElement? element, string attribute, int missing) => int.TryParse((string?)element?.Attribute(attribute), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : missing;

    public static QueryFields Read(QueryTable owner)
    {
        var refresh = owner.Now.Elements().FirstOrDefault(e => e.Name.LocalName == "queryTableRefresh");
        var made = new QueryFields { Next = Math.Max(1, Number(refresh, "nextId", 1)), Headers = (string?)refresh?.Attribute("headersInLastRefresh") is not ("0" or "false") };
        foreach (var field in refresh?.Elements().FirstOrDefault(e => e.Name.LocalName == "queryTableFields")?.Elements() ?? [])
        {
            var numbers = (string?)field.Attribute("rowNumbers") is "1" or "true";
            var bound = !numbers && (string?)field.Attribute("dataBound") is not ("0" or "false");
            made.List.Add(new QueryField(Number(field, "id", 0), bound ? XString.Decode((string?)field.Attribute("name") ?? "") : null, Number(field, "tableColumnId", 0), numbers) { Formulas = (string?)field.Attribute("fillFormulas") is "1" or "true" });
        }
        return made;
    }

    /// <summary>The field that fills a column of the table; null for one the part does not know, which is the user's own.</summary>
    public QueryField? Of(TableColumn column) => List.Find(f => f.Column == column.Id);

    /// <summary>The columns of a table from the first a refresh writes to the last, by their places in it; all where the part names none.</summary>
    public (int First, int Last) Written(Table table)
    {
        var columns = table.Columns;
        var (first, last) = (0, columns.Count - 1);
        if (!columns.Any(c => Of(c) is { Filled: true }))
            return (first, last);
        while (Of(columns[first]) is not { Filled: true })
            first++;
        while (Of(columns[last]) is not { Filled: true })
            last--;
        return (first, last);
    }

    /// <summary>
    /// The cells of a table that are filled, which its hidden name holds: from the first column that is to the last (measured:
    /// C to F of a table whose first column is the user's own), headers and data without the totals.
    /// </summary>
    public RangeRef Filled(Table table)
    {
        var (range, (first, last)) = (table.Range, Written(table));
        return range with { LastRow = range.LastRow - table.TotalsRows, Column = range.Column + first, LastColumn = range.Column + last };
    }

    /// <summary>
    /// Writes the fields into the part of the query table, in the order of the table's columns, with how many of them at
    /// either end are the user's own.
    /// </summary>
    public void Write(QueryTable owner) => owner.Change(root =>
    {
        var main = root.Name.Namespace;
        var refresh = root.Element(main + "queryTableRefresh");
        if (refresh == null)
            root.AddFirst(refresh = new XElement(main + "queryTableRefresh"));
        refresh.SetAttributeValue("nextId", Next);
        // Only tables tell how many of the columns at either end are the user's own.
        var (left, right) = owner.Table == null ? (0, 0) : (List.TakeWhile(f => !f.Filled).Count(), List.AsEnumerable().Reverse().TakeWhile(f => !f.Filled).Count());
        refresh.SetAttributeValue("unboundColumnsLeft", left == 0 || left == List.Count ? null : left);
        refresh.SetAttributeValue("unboundColumnsRight", right == 0 || left == List.Count ? null : right);
        var fields = new XElement(main + "queryTableFields", new XAttribute("count", List.Count),
            List.Select(f => new XElement(main + "queryTableField", new XAttribute("id", f.Id), f.Bound ? new XAttribute("name", RangeTables.Markup(f.Name!)) : null,
                f.Filled ? null : new XAttribute("dataBound", "0"), f.Numbers ? new XAttribute("rowNumbers", "1") : null, f.Formulas ? new XAttribute("fillFormulas", "1") : null, f.Column == 0 ? null : new XAttribute("tableColumnId", f.Column))));
        if (refresh.Element(main + "queryTableFields") is { } old)
            old.ReplaceWith(fields);
        else
            refresh.AddFirst(fields);
        if (Deleted.Count == 0)
            return;
        var deleted = refresh.Element(main + "queryTableDeletedFields");
        if (deleted == null)
            refresh.Element(main + "queryTableFields")!.AddAfterSelf(deleted = new XElement(main + "queryTableDeletedFields"));
        deleted.Add(Deleted.Select(name => new XElement(main + "deletedField", new XAttribute("name", RangeTables.Markup(name)))));
        deleted.SetAttributeValue("count", deleted.Elements().Count());
    });

    /// <summary>Makes a table that was filled from outside an ordinary one (measured with ListObject.Unlink).</summary>
    public static void Unlink(Table table)
    {
        var book = table.Sheet.Workbook;
        var document = book.Package.ReadXml(table.Part);
        var root = document.Root!;
        root.SetAttributeValue("tableType", null);
        foreach (var column in root.Descendants().Where(e => e.Name.LocalName == "tableColumn"))
        {
            column.SetAttributeValue("uniqueName", null);
            column.SetAttributeValue("queryTableFieldId", null);
        }
        book.Package.Replace(table.Part, PackageParts.Bytes(document));
        book.TablesChanged();
    }
}
