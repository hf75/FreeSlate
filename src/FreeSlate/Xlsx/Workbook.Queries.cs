using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Queries;

namespace FreeSlate;

// What fetches data from outside the workbook: its queries (Power Query) and its connections.
public sealed partial class Workbook
{
    WorkbookQueries? queries;

    /// <summary>The workbook's queries (Power Query, "Get and Transform Data"): formulas that fetch tables and bring them into shape.</summary>
    public WorkbookQueries Queries => queries ??= new WorkbookQueries(this);

    CustomXmlParts? customXml;

    /// <summary>The XML of their own that programs keep in the workbook: documents nobody sees in it, each with a number it is known by.</summary>
    public CustomXmlParts CustomXml => customXml ??= new CustomXmlParts(this);

    WorkbookConnections? connections;

    /// <summary>The workbook's connections to databases, files, pages and services, and those of its queries and data model.</summary>
    public WorkbookConnections Connections => connections ??= new WorkbookConnections(this);

    QueryTables? queryTables;

    /// <summary>The places of the sheets that are filled from outside, by the parts that describe them.</summary>
    internal QueryTables QueryTableParts => queryTables ??= new QueryTables(this);

    /// <summary>
    /// Does several things as one: where any of them is refused, the workbook is as it was before the first, and what a user
    /// undoes is all of them.
    /// </summary>
    internal void AllOrNothing(Action edit)
    {
        foreach (var sheet in sheets)
            sheet.Load();
        var journal = Keep();
        var (step, edited, before) = (journal.Step, journal.Edited, Take(null));
        var changes = new List<Change>();
        journal.Step = changes;
        journal.Next();
        try
        {
            edit();
        }
        catch
        {
            journal.Step = null;
            journal.Revert(changes);
            Restore(before);
            (journal.Step, journal.Edited) = (step, edited);
            journal.Next();
            throw;
        }
        step?.AddRange(changes);
        journal.Step = step;
        journal.Next();
    }
}
