using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Queries;

/// <summary>A column of a table filled from outside: which of the source's columns fills it.</summary>
/// <param name="Id">The number by which the table's part names it.</param>
/// <param name="Name">The source's name of the column; null for one of the user's own.</param>
/// <param name="Column">The number the table's column has in the table's part.</param>
sealed record QueryField(int Id, string? Name, int Column)
{
    public bool Bound => Name != null;
}

/// <summary>What a query table's part says of the table's columns.</summary>
sealed class QueryFields
{
    public List<QueryField> List { get; } = [];

    /// <summary>The number the next column gets.</summary>
    public int Next { get; private init; } = 1;

    static int Number(XElement? element, string attribute, int missing) => int.TryParse((string?)element?.Attribute(attribute), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : missing;

    public static QueryFields Read(QueryTable owner)
    {
        var refresh = owner.Now.Elements().FirstOrDefault(e => e.Name.LocalName == "queryTableRefresh");
        var made = new QueryFields { Next = Number(refresh, "nextId", 1) };
        foreach (var field in refresh?.Elements().FirstOrDefault(e => e.Name.LocalName == "queryTableFields")?.Elements() ?? [])
        {
            var bound = (string?)field.Attribute("dataBound") is not ("0" or "false");
            made.List.Add(new QueryField(Number(field, "id", 0), bound ? XString.Decode((string?)field.Attribute("name") ?? "") : null, Number(field, "tableColumnId", 0)));
        }
        return made;
    }

    /// <summary>The field that fills a column of the table; null for one the part does not know, which is the user's own.</summary>
    public QueryField? Of(TableColumn column) => List.Find(f => f.Column == column.Id);

    /// <summary>The cells of a table that are filled: from its first column to the last that is, headers and data without the totals.</summary>
    public RangeRef Filled(Table table)
    {
        var (range, columns) = (table.Range, table.Columns);
        var last = columns.Count - 1;
        while (last > 0 && Of(columns[last]) is not { Bound: true })
            last--;
        return range with { LastRow = range.LastRow - table.TotalsRows, LastColumn = range.Column + (List.Count == 0 ? columns.Count - 1 : last) };
    }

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
