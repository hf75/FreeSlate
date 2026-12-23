using FreeSlate.Xlsx.Queries;

namespace FreeSlate.Xlsx;

// What fills a table from outside the workbook.
public sealed partial class Table
{
    /// <summary>What fills the table from outside, a query or another connection; null for one whose rows stand for themselves.</summary>
    public QueryTable? QueryTable => Sheet.Workbook.QueryTableParts.All.FirstOrDefault(q => q.Table?.Part == Part);
}
