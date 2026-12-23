using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// The places of a workbook that are filled from outside, by the parts that describe them: one a table names (Excel since
/// 2007) or one the sheet names itself, whose cells a defined name of the sheet holds (ExternalData_1).
/// </summary>
sealed partial class QueryTables(Workbook book)
{
    internal const string RelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable",
        ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml";

    readonly Dictionary<string, QueryTable> known = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The package's changes, the list of sheets and the tables when the parts were looked for: looked for again only once those changed.</summary>
    (object? Changes, int Sheets, Tables? Tables) seen = (null, -1, null);

    QueryTable[] list = [];

    public QueryTable[] All
    {
        get
        {
            var package = book.Package;
            if (seen.Changes is { } changes && ReferenceEquals(changes, package.Changes) && seen.Sheets == book.SheetsVersion && ReferenceEquals(seen.Tables, book.Tables))
                return list;
            var made = new List<QueryTable>();
            var gone = new HashSet<QueryTable>(known.Values);
            foreach (var sheet in book.Sheets)
            {
                if (sheet.Part is not { } part)
                    continue;
                Find(part, sheet, null);
                foreach (var table in book.Tables.Where(t => ReferenceEquals(t.Sheet, sheet)))
                    Find(table.Part, sheet, table);
            }
            foreach (var one in gone)
                one.Gone();
            seen = (package.Changes, book.SheetsVersion, book.Tables);
            return list = [.. made];

            void Find(string source, Worksheet sheet, Table? table)
            {
                foreach (var relationship in package.Relationships(source))
                {
                    if (relationship.External || !relationship.Is("queryTable") || !package.Exists(relationship.Target))
                        continue;
                    if (!known.TryGetValue(relationship.Target, out var one))
                        known.Add(relationship.Target, one = new QueryTable(book, relationship.Target));
                    gone.Remove(one);
                    one.Load(sheet, table);
                    made.Add(one);
                }
            }
        }
    }

    /// <summary>The name of the cells of a query table: its own, with a line below in place of every sign no name has (measured: "all_(pre)_certs" is all__pre__certs, "50000 Sales" _50000_Sales).</summary>
    public string CellsName(string name)
    {
        var made = string.Concat(name.Select(c => char.IsLetterOrDigit(c) || c is '_' or '.' or '\\' or '?' ? c : '_'));
        return made.Length > 0 && FormulaParser.IsName(made, book.Culture) ? made : "_" + made;
    }

    /// <summary>A name for a new query table, as Excel numbers them on a sheet: its word for data from outside in the workbook's language.</summary>
    public static string FreeName(Worksheet sheet)
    {
        var book = sheet.Workbook;
        var word = book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "ExterneDaten_" : "ExternalData_";
        var taken = book.QueryTableParts.All.Where(q => ReferenceEquals(q.Sheet, sheet)).Select(q => q.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
        for (var n = 1; ; n++)
        {
            var name = word + n.ToString(CultureInfo.InvariantCulture);
            if (!taken.Contains(name) && !book.Names.Any(d => ReferenceEquals(d.Sheet, sheet) && string.Equals(d.Name, name, StringComparison.OrdinalIgnoreCase)))
                return name;
        }
    }

    /// <summary>Makes the part of a new query table, named by its table's part or by its sheet's.</summary>
    /// <param name="pane">Whether it is one of a query, as Excel's own list of queries makes them, whose cells take no formats of the old kind.</param>
    public QueryTable Add(string source, string name, WorkbookConnection connection, bool headers, bool pane)
    {
        var main = XNamespace.Get("http://schemas.openxmlformats.org/spreadsheetml/2006/main");
        var root = new XElement(main + "queryTable", new XAttribute("name", XString.Encode(name)), headers ? null : new XAttribute("headers", "0"), new XAttribute("connectionId", connection.Id),
            new XAttribute("autoFormatId", "16"), new XAttribute("applyNumberFormats", "0"), new XAttribute("applyBorderFormats", "0"), new XAttribute("applyFontFormats", pane ? "0" : "1"),
            new XAttribute("applyPatternFormats", pane ? "0" : "1"), new XAttribute("applyAlignmentFormats", "0"), new XAttribute("applyWidthHeightFormats", "0"));
        var part = SheetParts.Free(book.Package, "/xl/queryTables/queryTable", ".xml");
        SheetParts.Add(book.Package, source, part, PackageParts.Bytes(new XDocument(root)), RelationshipType, ContentType);
        return All.First(q => string.Equals(q.Part, part, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Takes a query table's part away; its cells stay as they are.</summary>
    public void Remove(QueryTable one)
    {
        var source = one.Table?.Part ?? one.Sheet.Part!;
        if (book.Package.Relationships(source).FirstOrDefault(r => r.Is("queryTable") && string.Equals(r.Target, one.Part, StringComparison.OrdinalIgnoreCase)) is { } relationship)
            PackageEdits.Remove(book.Package, source, relationship);
    }
}
