using FreeSlate.Xlsx.Queries;

namespace FreeSlate;

// What fetches data from outside the workbook: its queries (Power Query) and its connections.
public sealed partial class Workbook
{
    WorkbookQueries? queries;

    /// <summary>The workbook's queries (Power Query, "Get and Transform Data"): formulas that fetch tables and bring them into shape.</summary>
    public WorkbookQueries Queries => queries ??= new WorkbookQueries(this);

    WorkbookConnections? connections;

    /// <summary>The workbook's connections to databases, files, pages and services, and those of its queries and data model.</summary>
    public WorkbookConnections Connections => connections ??= new WorkbookConnections(this);
}
