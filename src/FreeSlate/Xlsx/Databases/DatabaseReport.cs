using FreeSlate.Fonts;
using FreeSlate.Odf;

namespace FreeSlate.Xlsx.Databases;

/// <summary>
/// A report of a database: a document its author designed for the rows of a table, a query or a statement, with sections for the beginning and the end of
/// the report, of its pages and of groups of rows, and for each row. Opened it is a text or a workbook of its own with the rows as the database has them now.
/// </summary>
public sealed class DatabaseReport
{
    readonly Database database;
    readonly OdfComponent said;
    bool? isSheet;

    internal DatabaseReport(Database database, OdfComponent said) => (this.database, this.said) = (database, said);

    /// <summary>The report's name; behind those of the folders it lies in, each with a slash after it: "Sales/By region".</summary>
    public string Name => said.Name;

    /// <summary>What the report is titled in the list of the reports; null for its name.</summary>
    public string? Title => said.Title;

    /// <summary>What its author says of it; null for nothing.</summary>
    public string? Description => said.Description;

    /// <summary>Whether its author wants a workbook made of it, and not a text.</summary>
    public bool IsSheet => isSheet ??= database.Package(p => OdfReport.IsSheetIn(p, said.Folder));

    /// <summary>
    /// The report as a text, as LibreOffice's report builder makes it: each section a table, the headers and footers of the pages in those of the text, page
    /// breaks where the report asks for them, values in the formats of their fields and in the language of the workbook (<see cref="Workbook.Culture"/>), charts
    /// with the rows they ask for themselves. It stands for itself: changes of it are none of the database.
    /// </summary>
    /// <param name="fonts">The fonts it is laid out with; null for those of the computer.</param>
    /// <exception cref="InvalidDataException">The report is damaged.</exception>
    /// <exception cref="FormatException">The table or query it asks is not there, or its statement can not be worked out.</exception>
    public WordDocument OpenText(FontLocator? fonts = null) => database.Text(Written(isSheet: false), fonts);

    /// <summary>
    /// The report as a workbook of one sheet: the rows of its sections one below the other, with numbers, days and times as values. The header of its pages stands
    /// once at the beginning and their footer once at the end, without the numbers of pages.
    /// </summary>
    /// <param name="fonts">The fonts it is laid out with; null for those of the computer.</param>
    /// <exception cref="InvalidDataException">The report is damaged.</exception>
    /// <exception cref="FormatException">The table or query it asks is not there, or its statement can not be worked out.</exception>
    public Workbook OpenSheet(FontLocator? fonts = null) => database.Sheet(Written(isSheet: true), fonts);

    /// <summary>The report as a file of OpenDocument.</summary>
    internal byte[] Written(bool isSheet)
    {
        var report = database.Package(p => OdfReport.Read(p, said.Folder));
        var culture = database.Book.Culture;
        var title = report.Title ?? Name[(Name.LastIndexOf('/') + 1)..];
        var run = OdfReportRun.Of(report, Rows(report), culture, title, isPaged: !isSheet);
        var charts = new Charts(database);
        return isSheet ? OdfReportWriter.ToSheet(report, run, culture, title, charts.Rows) : OdfReportWriter.ToText(report, run, culture, title, charts.Rows);
    }

    /// <summary>
    /// Asks for the rows of the charts in a report, each time one is printed. The tables are read once, and so is a chart whose statement asks nothing of the place
    /// where it stands.
    /// </summary>
    sealed class Charts(Database database)
    {
        readonly Func<List<Database.Source>> sources = database.Kept();
        readonly OdfAsking work = database.Asking(null);
        readonly Dictionary<OdfReportChart, DatabaseRows?> known = [];

        /// <returns>
        /// Null for a chart that is not shown: its table or query is not there, its statement can not be worked out or asks for something nobody gives, or what ties
        /// it to the report is neither a column nor a parameter of it (measured).
        /// </returns>
        public DatabaseRows? Rows(OdfReportChart chart, IReadOnlyList<(string Name, object? Value)> links)
        {
            if (chart.Command.Length == 0 || !database.IsEmbedded)
                return new([], []);
            var ties = new DatabaseLinks(database, links, sources, work);
            try
            {
                if (!known.TryGetValue(chart, out var rows))
                {
                    rows = ties.Rows(chart.Command, chart.IsStatement, chart.Filter, null);
                    if (ties.IsMissing)
                        rows = null;
                    if (ties.Asked.Count == 0)
                        known[chart] = rows;
                }
                return rows == null || links.Any(l => rows.Find(l.Name) < 0 && !ties.Asked.Contains(l.Name)) ? null : ties.Like(rows);
            }
            catch (FormatException)
            {
                return null;
            }
        }
    }

    /// <summary>The rows it prints: those of its table, query or statement its filter lets through, in the order of its groups.</summary>
    DatabaseRows Rows(OdfReport report)
    {
        if (report.Command.Length == 0)
            return new([], []);
        var asking = database.Asking(null);
        try
        {
            string Orders(DatabaseRows rows) =>
                string.Join(',', report.Groups.Where(g => g.Sort != null).Select(g => (Column: OdfReport.Column(g.Sort!), g.IsDescending)).Where(o => rows.Find(o.Column) >= 0).Select(o => OdfStatement.NameText(o.Column) + (o.IsDescending ? " DESC" : "")));
            return database.Rows(report.Command, report.IsStatement, report.Filter, Orders, asking) ?? throw new FormatException($"The report asks \"{report.Command}\", which the database does not have.");
        }
        catch (FormatException) when (!database.IsEmbedded)
        {
            // Of a database elsewhere there is nothing to ask.
            return new([], []);
        }
    }
}
