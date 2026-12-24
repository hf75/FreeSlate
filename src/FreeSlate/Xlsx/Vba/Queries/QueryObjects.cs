using FreeSlate.Vba;
using FreeSlate.Xlsx.Queries;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Queries: the queries of a workbook (Power Query).</summary>
sealed class QueriesObject(Workbook book) : BookPart(book)
{
    // Measured: a name that is not there and a number that is none have errors of their own, which no other collection has.
    const int NoSuchName = -2147319765, NoSuchPlace = -2147352565;

    public static readonly VbaType Described = VbaType.Of<QueriesObject>("Queries", t =>
    {
        t.Collection("WorkbookQuery", o => o.Book.Queries.Count, (o, index) =>
            ArgumentReading.Place(index, o.Book.Queries.Count, i => o.Book.Queries[i].Name) is >= 0 and var at ? new QueryObject(o.Book.Queries[at])
                : throw new VbaException(index.IsText ? NoSuchName : NoSuchPlace, "The queries have no item of that name or number."), index: "NameOrIndex");
        t.Method("Add(Name As String, Formula As String, [Description]) As WorkbookQuery", (o, a) =>
        {
            // One without a name is taken too (measured); which name it gets there was not asked, here it is the one the editor of queries begins with.
            var name = a[0].ToText() is { Length: > 0 } given ? given : o.FreeName();
            // The language tells x from X, Excel's Add does not (measured).
            return o.Book.Queries[name] != null ? throw DrawingErrors.Bad() : new QueryObject(o.Book.Queries.Add(name, a[1].ToText(), a.Text(2)));
        });
        t.Property("FastCombine As Boolean", o => o.Book.Queries.IgnorePrivacy, (o, value) => o.Book.Queries.IgnorePrivacy = value.ToBoolean());
        t.Inherits(Shared);
    });

    string FreeName()
    {
        var word = Book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "Abfrage" : "Query";
        return Enumerable.Range(1, Book.Queries.Count + 1).Select(n => word + n.ToString(System.Globalization.CultureInfo.InvariantCulture)).First(name => Book.Queries[name] == null);
    }

    public override VbaType Type => Described;
}

/// <summary>WorkbookQuery: a query, a formula in the language M.</summary>
sealed class QueryObject(Query query) : BookPart(query.Workbook)
{
    public static readonly VbaType Described = VbaType.Of<QueryObject>("WorkbookQuery", t =>
    {
        t.Property("Name As String", o => o.Query.Name, (o, value) => o.Query.Name = value.ToText());
        t.Default("Name");
        t.Property("Formula As String", o => o.Query.Formula, (o, value) => o.Query.Formula = value.ToText());
        t.Property("Description As String", o => o.Query.Description, (o, value) => o.Query.Description = value.ToText());
        t.Method("Refresh", (o, _) => o.Through is { Count: > 0 } through ? HostSource.RefreshAsync(o.Excel, o.Book, async () =>
        {
            var results = new List<RefreshResult>();
            foreach (var connection in through)
                results.AddRange(await connection.RefreshAsync());
            return results;
        }) : throw ExcelErrors.Failed());
        t.Method("Delete([DeleteConnection])", (o, a) =>
        {
            var through = o.Through;
            o.Query.Delete();
            if (!a.Flag(0, false))
                return;
            foreach (var connection in through)
                connection.Delete();
        });
        t.Inherits(Shared);
    });

    Query Query => query.Exists ? query : throw ExcelErrors.Deleted();

    /// <summary>The connections the query's tables are filled through.</summary>
    List<WorkbookConnection> Through => [.. Book.Connections.Where(c => c.Query?.Name == Query.Name)];

    public override VbaType Type => Described;

    public override object Identity => query;
}
