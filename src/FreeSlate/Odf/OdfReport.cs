using System.Globalization;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>A value a report works out from row to row: a sum, a number, the part of a field its groups go by (rpt:function).</summary>
/// <param name="Name">What expressions call it.</param>
/// <param name="Formula">What it is for each further row; naming itself it means its value for the row before.</param>
/// <param name="First">What it is for the first row of the report or the group it belongs to; null where the formula says that too.</param>
/// <param name="IsAhead">Whether it has the value of the last row from the first one on.</param>
/// <param name="IsEarly">Whether it divides the number of rows LibreOffice counts beside it, with the row itself added.</param>
sealed record OdfReportFunction(string Name, OdfReportFormula? Formula, OdfReportFormula? First, bool IsAhead, bool IsEarly);

/// <summary>What one cell of a report shows: a text, a field or expression, a picture.</summary>
sealed class OdfReportItem
{
    /// <summary>Its place among those of the section.</summary>
    public required int Index { get; init; }

    /// <summary>The text of a label; null for what is worked out.</summary>
    public string? Text { get; init; }

    public OdfReportFormula? Formula { get; init; }

    public bool IsPicture { get; init; }

    /// <summary>How a picture is put into its cell: "isotropic" fits into it, "anisotropic" fills it, others keep their size.</summary>
    public string? Scale { get; init; }

    /// <summary>The chart it is; null for others.</summary>
    public OdfReportChart? Chart { get; init; }

    /// <summary>What has to hold for it to be printed; null where nothing has to.</summary>
    public XElement? Condition { get; init; }

    public OdfReportFormula? When { get; init; }

    /// <summary>Whether it is left out where it is as in the row before.</summary>
    public bool IsOnce { get; init; }

    /// <summary>The looks it has where conditions hold, the first of them: names of cell styles.</summary>
    public List<(OdfReportFormula? When, string Style)> Looks { get; } = [];
}

/// <summary>A cell of a section's table.</summary>
sealed class OdfReportCell
{
    public string? Style { get; init; }

    /// <summary>How many columns and rows it spans.</summary>
    public int Across { get; init; } = 1;
    public int Down { get; init; } = 1;

    /// <summary>Whether another cell spans it.</summary>
    public bool IsCovered { get; init; }

    public List<OdfReportItem> Items { get; } = [];

    /// <summary>The shapes that hang on it, lines and boxes, and charts, each of which is an item of its section as well.</summary>
    public List<(XElement Shape, OdfReportItem? Chart)> Shapes { get; } = [];
}

sealed record OdfReportRow(string? Style, List<OdfReportCell> Cells);

/// <summary>A section of a report: a table that is printed as often as its place asks for.</summary>
sealed class OdfReportSection
{
    /// <summary>The name its author gave the table.</summary>
    public required string Name { get; init; }

    public string? Style { get; init; }

    /// <summary>Whether it is printed at all.</summary>
    public bool IsShown { get; init; } = true;

    /// <summary>Whether a page begins with it, and whether one begins behind it.</summary>
    public bool Before { get; init; }
    public bool After { get; init; }

    /// <summary>A header of a group: whether every page of the group begins with it.</summary>
    public bool IsRepeated { get; init; }

    /// <summary>A header or footer of the pages: whether the pages of the report's header and those of its footer have it.</summary>
    public bool WithHeader { get; init; } = true;
    public bool WithFooter { get; init; } = true;

    /// <summary>Whether a condition says if it is printed, and which.</summary>
    public bool IsConditional { get; init; }
    public OdfReportFormula? When { get; init; }

    /// <summary>The styles of the columns.</summary>
    public List<string?> Columns { get; } = [];

    public List<OdfReportRow> Rows { get; } = [];

    /// <summary>What its cells show, by <see cref="OdfReportItem.Index"/>.</summary>
    public List<OdfReportItem> Items { get; } = [];

    public bool HasChart => Items.Exists(i => i.Chart != null);
}

/// <summary>What keeps together on a page.</summary>
enum OdfReportKeep { Nothing, WholeGroup, FirstDetail }

/// <summary>A group of a report: rows that are alike in something, with a header before and a footer behind them.</summary>
sealed class OdfReportGroup
{
    /// <summary>The column the rows are put into order by; null for none, which makes all rows one group.</summary>
    public string? Sort { get; init; }

    public bool IsDescending { get; init; }

    /// <summary>The field or function whose change begins the next group; null where nothing does.</summary>
    public string? Watched { get; init; }

    public OdfReportKeep Keep { get; init; }

    /// <summary>Whether the numbers of the pages were to begin anew, of which LibreOffice makes that the first group begins a page (measured).</summary>
    public bool IsNumbered { get; init; }

    public OdfReportSection? Header { get; set; }
    public OdfReportSection? Footer { get; set; }
    public List<OdfReportFunction> Functions { get; } = [];
}

/// <summary>
/// A report of a database as its author designed it (office:report): sections with labels, fields and pictures for the beginning and the end of the
/// report, of its pages and its groups, and for every row, each a table; the functions it works out; and where its rows come from. The markup is that of
/// LibreOffice's report builder, which no standard describes: what it means was measured there.
/// </summary>
sealed class OdfReport
{
    static readonly XNamespace Rpt = OdfNs.Report;

    /// <summary>The most columns, rows and cells of a section, and groups within each other.</summary>
    const int MaxColumns = 1024, MaxRows = 10_000, MaxCells = 200_000, MaxGroups = 64;

    /// <summary>What names the table, the query or the statement the rows come from.</summary>
    public string Command { get; private init; } = "";

    /// <summary>Whether that is a statement.</summary>
    public bool IsStatement { get; private init; }

    /// <summary>What has to hold for a row to be printed; null for nothing.</summary>
    public string? Filter { get; private init; }

    public string? Title { get; private init; }

    /// <summary>Whether its author wants a spreadsheet of it.</summary>
    public bool IsSheet { get; private init; }

    public List<OdfReportFunction> Functions { get; } = [];
    public List<OdfReportGroup> Groups { get; } = [];
    public OdfReportSection? Header { get; private set; }
    public OdfReportSection? Footer { get; private set; }
    public OdfReportSection? PageHeader { get; private set; }
    public OdfReportSection? PageFooter { get; private set; }
    public OdfReportSection? Detail { get; private set; }

    /// <summary>The content of the report's document (office:document-content), and its styles (office:document-styles), where it has them.</summary>
    public required XElement Content { get; init; }
    public XElement? Styles { get; private init; }

    /// <summary>Whether a document is one of the report builder's.</summary>
    public static bool Is(XElement? content) => content?.Element(OdfNs.Office + "body")?.Element(OdfNs.Office + "report") != null;

    /// <summary>What kind of document a report becomes, by what its content says.</summary>
    static bool Sheet(XElement? report) => (string?)report?.Attribute(OdfNs.Office + "mimetype") is { } type && type.Contains("spreadsheet", StringComparison.Ordinal);

    /// <summary>Reads the report that lies in a folder of a database file.</summary>
    /// <exception cref="InvalidDataException">There is none, or it is damaged.</exception>
    public static OdfReport Read(OdfPackage package, string? folder)
    {
        XElement? content = null, styles = null;
        try
        {
            content = folder != null && package.TryRead(folder + "content.xml") is { Length: > 0 } bytes ? OdfPackage.Xml(bytes).Root : null;
            styles = folder != null ? package.Beside(folder + "styles.xml") : null;
        }
        catch (XmlException e)
        {
            throw new InvalidDataException("The report is damaged.", e);
        }
        if (content?.Element(OdfNs.Office + "body")?.Element(OdfNs.Office + "report") is not { } said)
            throw new InvalidDataException("The file has no such report.");
        string? Text(string name) => (string?)said.Attribute(Rpt + name) is { Length: > 0 } text ? text : null;
        var report = new OdfReport
        {
            Content = content, Styles = styles, Command = Text("command") ?? "", IsStatement = Text("command-type") is not ("table" or "query"), Filter = Text("filter"), IsSheet = Sheet(said),
            Title = (string?)said.Attribute(OdfNs.Office + "caption") is { Length: > 0 } title ? title : null,
        };
        report.Within(said, null, 0);
        foreach (var section in report.Groups.SelectMany(g => new[] { g.Header, g.Footer }).Concat([report.Header, report.Footer, report.PageHeader, report.PageFooter, report.Detail]))
        {
            foreach (var item in section?.Items ?? [])
                item.Chart?.Read(package, folder!);
        }
        return report;
    }

    /// <summary>Whether the report in a folder is meant to become a spreadsheet; false for one that can not be read.</summary>
    public static bool IsSheetIn(OdfPackage package, string? folder) => folder != null && Sheet(package.Beside(folder + "content.xml")?.Element(OdfNs.Office + "body")?.Element(OdfNs.Office + "report"));

    /// <summary>Reads the sections and functions of the report itself or of a group.</summary>
    void Within(XElement holder, OdfReportGroup? group, int depth)
    {
        foreach (var e in holder.Elements())
        {
            if (e.Name.Namespace != Rpt)
                continue;
            switch (e.Name.LocalName)
            {
                case "function":
                    if ((string?)e.Attribute(Rpt + "name") is { Length: > 0 } name)
                    {
                        (group?.Functions ?? Functions).Add(new(name, OdfReportFormula.Parse((string?)e.Attribute(Rpt + "formula")), OdfReportFormula.Parse((string?)e.Attribute(Rpt + "initial-formula")),
                            (string?)e.Attribute(Rpt + "pre-evaluated") == "true", name.StartsWith("INT_INT_count_", StringComparison.Ordinal) && ((string?)e.Attribute(Rpt + "formula"))?.Contains("+ 1", StringComparison.Ordinal) == true));
                    }
                    break;
                case "report-header":
                    Header ??= Section(e);
                    break;
                case "report-footer":
                    Footer ??= Section(e);
                    break;
                case "page-header":
                    PageHeader ??= Section(e);
                    break;
                case "page-footer":
                    PageFooter ??= Section(e);
                    break;
                case "detail":
                    Detail ??= Section(e);
                    break;
                case "group-header" when group != null:
                    group.Header ??= Section(e);
                    break;
                case "group-footer" when group != null:
                    group.Footer ??= Section(e);
                    break;
                // Groups lie within each other: a second one beside the first has no rows of its own.
                case "group" when depth < MaxGroups && Groups.Count == depth:
                    var sort = (string?)e.Attribute(Rpt + "sort-expression") is { Length: > 0 } by ? by : null;
                    var inner = new OdfReportGroup
                    {
                        Sort = sort, IsDescending = (string?)e.Attribute(Rpt + "sort-ascending") != "true",
                        Watched = sort == null ? null : OdfReportFormula.Parse((string?)e.Attribute(Rpt + "group-expression"))?.Watched ?? Column(sort),
                        Keep = (string?)e.Attribute(Rpt + "keep-together") switch { "whole-group" => OdfReportKeep.WholeGroup, "with-first-detail" => OdfReportKeep.FirstDetail, _ => OdfReportKeep.Nothing },
                        IsNumbered = (string?)e.Attribute(Rpt + "reset-page-number") == "true",
                    };
                    Groups.Add(inner);
                    Within(e, inner, depth + 1);
                    break;
            }
        }
    }

    /// <summary>The name of a column an order names: as it stands, or as an expression of one field.</summary>
    public static string Column(string sort) => sort.Contains('[', StringComparison.Ordinal) && OdfReportFormula.Parse(sort)?.Field is { } field ? field : sort;

    static OdfReportSection? Section(XElement e)
    {
        if (e.Element(OdfNs.Table + "table") is not { } table)
            return null;
        string? Text(string name) => (string?)(table.Attribute(Rpt + name) ?? e.Attribute(Rpt + name));
        var (page, option, condition) = (Text("force-new-page"), Text("page-print-option"), table.Element(Rpt + "conditional-print-expression") ?? e.Element(Rpt + "conditional-print-expression"));
        var section = new OdfReportSection
        {
            Name = (string?)table.Attribute(OdfNs.Table + "name") is { Length: > 0 } name ? name : e.Name.LocalName, Style = (string?)table.Attribute(OdfNs.Table + "style-name"), IsShown = Text("visible") != "false",
            Before = page is "before-section" or "before-after-section", After = page is "after-section" or "before-after-section", IsRepeated = Text("repeat-section") == "true",
            WithHeader = option is not ("not-with-report-header" or "not-with-report-header-nor-footer"), WithFooter = option is not ("not-with-report-footer" or "not-with-report-header-nor-footer"),
            IsConditional = condition != null, When = OdfReportFormula.Parse((string?)condition?.Attribute(Rpt + "formula")),
        };
        static int Count(XElement e, string name) => int.TryParse((string?)e.Attribute(OdfNs.Table + name), NumberStyles.None, CultureInfo.InvariantCulture, out var count) && count > 0 ? count : 1;
        foreach (var column in table.Descendants(OdfNs.Table + "table-column"))
        {
            for (var left = Count(column, "number-columns-repeated"); left > 0 && section.Columns.Count < MaxColumns; left--)
                section.Columns.Add((string?)column.Attribute(OdfNs.Table + "style-name"));
        }
        var cells = 0;
        foreach (var row in table.Descendants(OdfNs.Table + "table-row"))
        {
            for (var left = Count(row, "number-rows-repeated"); left > 0 && section.Rows.Count < MaxRows; left--)
            {
                var made = new OdfReportRow((string?)row.Attribute(OdfNs.Table + "style-name"), []);
                foreach (var cell in row.Elements().Where(c => c.Name.Namespace == OdfNs.Table && c.Name.LocalName is "table-cell" or "covered-table-cell"))
                {
                    for (var again = Count(cell, "number-columns-repeated"); again > 0 && made.Cells.Count < MaxColumns; again--)
                    {
                        if (++cells > MaxCells)
                            throw new InvalidDataException("The report has more cells than a report may have.");
                        made.Cells.Add(Cell(cell, section, Count(cell, "number-columns-spanned"), Count(cell, "number-rows-spanned")));
                    }
                }
                section.Rows.Add(made);
            }
        }
        return section;
    }

    static OdfReportCell Cell(XElement cell, OdfReportSection section, int across, int down)
    {
        var made = new OdfReportCell { Style = (string?)cell.Attribute(OdfNs.Table + "style-name"), Across = Math.Min(across, MaxColumns), Down = Math.Min(down, MaxRows), IsCovered = cell.Name.LocalName == "covered-table-cell" };
        foreach (var e in cell.Elements().SelectMany(p => p.Name == OdfNs.Text + "p" ? p.Elements() : [p]))
        {
            if (e.Name.Namespace == OdfNs.Draw)
            {
                Hang(e, null);
                continue;
            }
            if (e.Name.Namespace != Rpt || e.Name.LocalName is not ("fixed-content" or "formatted-text" or "image" or "sub-document"))
                continue;
            if (e.Name.LocalName == "sub-document")
            {
                foreach (var shape in e.Elements().Where(s => s.Name.Namespace == OdfNs.Draw))
                    Hang(shape, e);
                continue;
            }
            var said = e.Element(Rpt + "report-element");
            var condition = said?.Element(Rpt + "conditional-print-expression");
            var item = new OdfReportItem
            {
                Index = section.Items.Count, IsPicture = e.Name.LocalName == "image", Scale = (string?)e.Attribute(Rpt + "scale"),
                Text = e.Name.LocalName == "fixed-content" ? string.Join('\n', e.Elements(OdfNs.Text + "p").Select(Words)) : null,
                Formula = e.Name.LocalName != "fixed-content" ? OdfReportFormula.Parse((string?)e.Attribute(Rpt + "formula")) : null,
                Condition = condition, When = OdfReportFormula.Parse((string?)condition?.Attribute(Rpt + "formula")), IsOnce = (string?)said?.Attribute(Rpt + "print-repeated-values") == "false",
            };
            foreach (var look in said?.Elements(Rpt + "format-condition") ?? [])
            {
                if ((string?)look.Attribute(Rpt + "enabled") != "false" && (string?)look.Attribute(Rpt + "style-name") is { Length: > 0 } style)
                    item.Looks.Add((OdfReportFormula.Parse((string?)look.Attribute(Rpt + "formula")), style));
            }
            section.Items.Add(item);
            made.Items.Add(item);
        }
        // A text that stands in the cell as it is counts as a label (measured).
        if (made.Items.Count == 0 && made.Shapes.Count == 0 && string.Join('\n', cell.Elements(OdfNs.Text + "p").Select(Words)) is var bare && !string.IsNullOrWhiteSpace(bare))
        {
            var item = new OdfReportItem { Index = section.Items.Count, Text = bare };
            section.Items.Add(item);
            made.Items.Add(item);
        }
        return made;

        void Hang(XElement shape, XElement? holder)
        {
            // A chart is printed whatever a condition says (measured).
            var item = OdfReportChart.Of(shape, holder) is { } chart ? new OdfReportItem { Index = section.Items.Count, Chart = chart } : null;
            if (item != null)
                section.Items.Add(item);
            made.Shapes.Add((shape, item));
        }
    }

    /// <summary>
    /// The text of a label, whose lines may be parted by line ends as they stand in the file. Blanks in a row are one, and none at the beginning. The numbers of
    /// pages stand in labels as fields: the report designer makes that of a formula which does nothing but put them beside words.
    /// </summary>
    static string Words(XElement paragraph)
    {
        static bool IsPage(XElement? e) => e?.Name == OdfNs.Text + "page-number" || e?.Name == OdfNs.Text + "page-count";
        var made = new System.Text.StringBuilder();
        var isBlank = true;
        foreach (var node in paragraph.DescendantNodes())
        {
            // What a number was when the report was stored is not the page's.
            if (IsPage(node.Parent))
                continue;
            if (node is XText text)
            {
                foreach (var c in text.Value)
                {
                    if (c is not (' ' or '\t'))
                        made.Append(c);
                    else if (!isBlank)
                        made.Append(' ');
                    isBlank = c is ' ' or '\t' or '\n';
                }
            }
            else if (node is XElement e && e.Name.Namespace == OdfNs.Text)
            {
                made.Append(e.Name.LocalName switch
                {
                    "line-break" => "\n", "tab" => "\t", "page-number" => OdfReportFormula.PageNumber.ToString(), "page-count" => OdfReportFormula.PageCount.ToString(), "s" => new string(' ', Math.Clamp((int?)OdfUnits.Whole((string?)e.Attribute(OdfNs.Text + "c")) ?? 1, 1, 1000)), _ => "",
                });
                isBlank = false;
            }
        }
        return made.ToString();
    }
}
