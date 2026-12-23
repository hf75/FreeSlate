using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// The types of what fetches data from outside the workbook, and what sheets and workbooks have of them.

static partial class ExcelLibrary
{
    static partial void AddQueries(VbaLibrary l)
    {
        foreach (var type in new[]
        {
            QueryTableObject.Described, QueryTablesObject.Described, QueryParametersObject.Described, QueryParameterObject.Described, ConnectionObject.Described, ConnectionsObject.Described, ConnectionRangesObject.Described,
            QueriesObject.Described, QueryObject.Described,
        }.Concat(ConnectionPartObject.Described.Values))
        {
            l.Add(type);
        }
    }
}

sealed partial class WorksheetObject
{
    static partial void AddQueries(VbaTypeBuilder<WorksheetObject> t) => t.Get("QueryTables As QueryTables", o => new QueryTablesObject(o.Sheet));
}

sealed partial class WorkbookObject
{
    static partial void AddQueries(VbaTypeBuilder<WorkbookObject> t)
    {
        t.Get("Connections As Connections", o => new ConnectionsObject(o.Book));
        t.Get("Queries As Queries", o => new QueriesObject(o.Book));
        // Everything is fetched before the macro goes on; what a source refuses is an error of the macro after all others were filled (decided without measuring).
        t.Method("RefreshAll", (o, _) => HostSource.RefreshAsync(o.Excel, o.Book, () => o.Book.RefreshAsync()));
    }
}
