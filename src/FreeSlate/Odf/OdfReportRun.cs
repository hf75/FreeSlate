using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Databases;

namespace FreeSlate.Odf;

/// <summary>A section of a report as it is printed at one place.</summary>
sealed class OdfReportPrint(OdfReportSection section, object?[] values, string?[]? looks)
{
    public OdfReportSection Section => section;

    /// <summary>What its cells show, by the places of their items: a text, a number, a day, a picture's bytes, of a chart what its rows have to be like; null for nothing.</summary>
    public object?[] Values => values;

    /// <summary>The styles conditions give its cells instead of their own; null for none.</summary>
    public string?[]? Looks => looks;

    /// <summary>The page that begins with it; null where it goes on on the one before it.</summary>
    public OdfReportPage? Page { get; set; }

    /// <summary>The rows without anything between them have the same number: they are one table.</summary>
    public int Stretch { get; set; }

    /// <summary>Whether what follows has to stand on the page it ends on, and whether it may not be parted itself.</summary>
    public bool KeepsNext { get; set; }
    public bool KeepsWhole { get; set; }
}

/// <summary>What the pages of a report have at their top and bottom from one place on.</summary>
/// <param name="Header">The header of the pages; null for none.</param>
/// <param name="Repeated">The headers of groups that stand on each of their pages, those of the outer groups first.</param>
/// <param name="Footer">The footer of the pages; null for none.</param>
sealed record OdfReportPage(OdfReportPrint? Header, IReadOnlyList<OdfReportPrint> Repeated, OdfReportPrint? Footer);

/// <summary>
/// Prints a report: goes through its rows in the order of its groups, works its functions out and fills its sections. How LibreOffice's report builder
/// does it was measured: the first row of a report or a group gives its functions their first values, each further row the others, those of the inner
/// groups before those of the outer ones; a group ends where its value would be another for the next row.
/// </summary>
sealed class OdfReportRun
{
    /// <summary>The most a report prints.</summary>
    const int MaxValues = 3_000_000;

    enum Place { ReportHeader, Within, ReportFooter }

    /// <summary>The functions of the report or of one of its groups, with their values where it stands.</summary>
    sealed class Scope(List<OdfReportFunction> functions)
    {
        public readonly HashSet<string> Names = [.. functions.Select(f => f.Name)];

        /// <summary>In the order they are worked out in for the first row, and for the others.</summary>
        public readonly List<OdfReportFunction> Rising = [.. functions.DistinctBy(f => f.Name).OrderBy(f => f.Name, StringComparer.Ordinal)];
        public readonly List<OdfReportFunction> Falling = [.. functions.DistinctBy(f => f.Name).OrderByDescending(Rank, StringComparer.Ordinal)];

        public Dictionary<string, object?> Values = new(StringComparer.Ordinal);
        public bool IsOpen;

        /// <summary>The last values of the functions that have them from the beginning on, for each time the group came.</summary>
        public readonly List<Dictionary<string, object?>> Last = [];
        public Dictionary<string, object?>? Ahead;
        public int Times;

        /// <summary>
        /// LibreOffice counts rows for groups of so many of them by a pair of functions. The one that divides looks at the other before that goes on, where
        /// it adds the row itself (measured: the groups have as many rows as they should either way).
        /// </summary>
        static string Rank(OdfReportFunction function) => function.IsEarly ? function.Name[4..] + "\uFFFF" : function.Name;
    }

    readonly OdfReport report;
    readonly DatabaseRows rows;
    readonly Dictionary<string, int> columns = new(StringComparer.Ordinal);
    readonly Scope[] scopes;
    readonly OdfReportState state;
    readonly bool isPaged;
    readonly object?[] watched;
    readonly Dictionary<OdfReportItem, object?> shown = [];

    /// <summary>The row it stands at; -1 for none.</summary>
    int row = -1;

    /// <summary>What was known of the row before.</summary>
    Dictionary<string, object?>[] before = [];
    int rowBefore = -1;

    /// <summary>The groups that end before each row, as going through all of them once has shown; null while that is not needed or not done.</summary>
    int[]? ends;
    bool isPrinting;

    // The page it is at.
    OdfReportPage? page;
    Place pagePlace;
    bool pageHasHeader, pageHasFooter, isBreaking, isNumbered, isLeading;
    readonly OdfReportPrint?[] repeated;
    int stretch, printed;

    public List<OdfReportPrint> Prints { get; } = [];

    /// <summary>The header and footer of the pages as they are at the first row, for a report without pages.</summary>
    public OdfReportPrint? Top { get; private set; }
    public OdfReportPrint? Bottom { get; private set; }

    OdfReportRun(OdfReport report, DatabaseRows rows, Culture culture, string title, bool isPaged)
    {
        (this.report, this.rows, this.isPaged) = (report, rows, isPaged);
        for (var i = 0; i < rows.Columns.Count; i++)
            columns.TryAdd(rows.Columns[i].Name, i);
        scopes = [new Scope(report.Functions), .. report.Groups.Select(g => new Scope(g.Functions))];
        watched = new object?[report.Groups.Count];
        repeated = new OdfReportPrint?[report.Groups.Count];
        state = new OdfReportState { Field = Field, Changed = Changed, Culture = culture, Title = title };
    }

    /// <summary>Prints a report.</summary>
    /// <param name="rows">Its rows, in the order of its groups.</param>
    /// <param name="isPaged">Whether it is printed on pages, or into a sheet.</param>
    /// <exception cref="InvalidDataException">It prints more than a document holds.</exception>
    public static OdfReportRun Of(OdfReport report, DatabaseRows rows, Culture culture, string title, bool isPaged)
    {
        var run = new OdfReportRun(report, rows, culture, title, isPaged);
        if (run.scopes.Any(s => s.Rising.Exists(f => f.IsAhead)))
        {
            // What is known from the beginning on is found out by going through all rows once before.
            run.ends = new int[rows.Rows.Count];
            run.Go();
            foreach (var scope in run.scopes)
                (scope.Times, scope.IsOpen) = (0, false);
        }
        run.isPrinting = true;
        run.Go();
        return run;
    }

    // ---------------------------------------------------------------- values

    /// <summary>The value of a column of the rows; of a function where none has the name.</summary>
    object? Field(string name)
    {
        for (var i = columns.ContainsKey(name) ? -1 : scopes.Length - 1; i >= 0; i--)
        {
            if (scopes[i].IsOpen && scopes[i].Names.Contains(name))
                return scopes[i].Ahead is { } ahead && ahead.TryGetValue(name, out var last) ? last : scopes[i].Values.GetValueOrDefault(name);
        }
        return Column(name, row);
    }

    bool Has(string name) => columns.ContainsKey(name) || scopes.Any(s => s.IsOpen && s.Names.Contains(name));

    object? Column(string name, int at) => at >= 0 && columns.TryGetValue(name, out var column) ? rows.Rows[at][column] : null;

    bool Changed(string name)
    {
        if (before.Length == 0)
            return true;
        for (var i = columns.ContainsKey(name) ? -1 : scopes.Length - 1; i >= 0; i--)
        {
            if (scopes[i].IsOpen && scopes[i].Names.Contains(name))
                return !before[i].TryGetValue(name, out var old) || !Same(old, scopes[i].Values.GetValueOrDefault(name));
        }
        return !Same(Column(name, rowBefore), Column(name, row));
    }

    static bool Same(object? one, object? other) => (one, other) switch
    {
        (null, null) => true, (null, _) or (_, null) => false,
        (string a, string b) => string.Equals(a, b, StringComparison.Ordinal),
        (decimal or double, decimal or double) => one is decimal x && other is decimal y ? x == y : Convert.ToDouble(one, null) == Convert.ToDouble(other, null),
        (byte[] a, byte[] b) => a.AsSpan().SequenceEqual(b), _ => one.Equals(other),
    };

    void Open(Scope scope)
    {
        scope.Values = new(StringComparer.Ordinal);
        scope.IsOpen = true;
        scope.Ahead = isPrinting && scope.Times < scope.Last.Count ? scope.Last[scope.Times] : null;
        scope.Times++;
        foreach (var function in scope.Rising)
            scope.Values[function.Name] = (function.First ?? function.Formula)?.Value(state);
    }

    void Close(Scope scope)
    {
        if (!isPrinting && ends != null)
            scope.Last.Add(scope.Rising.Where(f => f.IsAhead).ToDictionary(f => f.Name, f => scope.Values.GetValueOrDefault(f.Name), StringComparer.Ordinal));
        (scope.IsOpen, scope.Ahead) = (false, null);
    }

    /// <summary>Goes on to a row with the functions of the report and of the groups that go on: the inner ones first.</summary>
    void Advance(int to, int groups)
    {
        before = Array.ConvertAll(scopes, s => new Dictionary<string, object?>(s.Values, StringComparer.Ordinal));
        (rowBefore, row) = (row, to);
        for (var i = groups; i >= 0; i--)
        {
            foreach (var function in scopes[i].Falling)
                scopes[i].Values[function.Name] = function.Formula?.Value(state);
        }
    }

    // ---------------------------------------------------------------- rows

    void Go()
    {
        var (count, groups) = (rows.Rows.Count, report.Groups.Count);
        (row, rowBefore, before) = (count > 0 ? 0 : -1, -1, []);
        Open(scopes[0]);
        if (isPrinting && !isPaged)
            (Top, Bottom) = (report.PageHeader?.WithHeader == true ? Filled(report.PageHeader) : null, report.PageFooter?.WithHeader == true ? Filled(report.PageFooter) : null);
        Print(report.Header, Place.ReportHeader);
        for (var g = 0; g < groups; g++)
            Begin(g);
        // Without rows the groups have their headers and footers all the same (measured).
        if (count > 0)
            Print(report.Detail, Place.Within, isRow: true);
        for (var r = 1; r < count; r++)
        {
            Look();
            var old = Array.ConvertAll(scopes, s => s.Values);
            foreach (var scope in scopes)
                scope.Values = new(scope.Values, StringComparer.Ordinal);
            Advance(r, groups);
            var ended = isPrinting && ends != null ? ends[r] : Ended();
            if (!isPrinting && ends != null)
                ends[r] = ended;
            if (ended < groups)
            {
                // The groups that end do so with what the row before has left.
                for (var i = 0; i < scopes.Length; i++)
                    scopes[i].Values = old[i];
                row = r - 1;
                for (var g = groups - 1; g >= ended; g--)
                    End(g);
                Advance(r, ended);
                for (var g = ended; g < groups; g++)
                    Begin(g);
            }
            Print(report.Detail, Place.Within, isRow: true);
        }
        for (var g = groups - 1; g >= 0; g--)
            End(g);
        Print(report.Footer, Place.ReportFooter);
        Close(scopes[0]);
    }

    /// <summary>Notes what the groups go by for the row it stands at.</summary>
    void Look()
    {
        for (var g = 0; g < watched.Length; g++)
            watched[g] = report.Groups[g].Watched is { } name ? Now(name) : null;
    }

    /// <summary>The value of a field or function as it is now, whatever it will have been at the end.</summary>
    object? Now(string name)
    {
        for (var i = scopes.Length - 1; i >= 0; i--)
        {
            if (scopes[i].IsOpen && scopes[i].Names.Contains(name))
                return scopes[i].Values.GetValueOrDefault(name);
        }
        return Column(name, row);
    }

    /// <summary>The outermost group that ends before the row it stands at; the number of the groups where all go on.</summary>
    int Ended()
    {
        for (var g = 0; g < watched.Length; g++)
        {
            if (report.Groups[g].Watched is { } name && !Same(watched[g], Now(name)))
                return g;
        }
        return watched.Length;
    }

    readonly Stack<int> keeping = new();

    void Begin(int g)
    {
        var group = report.Groups[g];
        Open(scopes[g + 1]);
        if (!isPrinting)
            return;
        stretch++;
        if (group.IsNumbered && !isNumbered)
            isBreaking = isNumbered = true;
        keeping.Push(Prints.Count);
        isLeading = report.Groups.Take(g + 1).Any(o => o.Keep == OdfReportKeep.FirstDetail);
        if (isPaged && group.Header is { IsRepeated: true } header && Filled(header) is { } filled)
            repeated[g] = filled;
        else
            Print(group.Header, Place.Within);
    }

    void End(int g)
    {
        if (isPrinting)
        {
            Print(report.Groups[g].Footer, Place.Within);
            repeated[g] = null;
            var first = keeping.Pop();
            for (var i = first; report.Groups[g].Keep != OdfReportKeep.Nothing && i < Prints.Count; i++)
            {
                if (report.Groups[g].Keep == OdfReportKeep.WholeGroup)
                    (Prints[i].KeepsWhole, Prints[i].KeepsNext) = (true, Prints[i].KeepsNext || i < Prints.Count - 1);
            }
        }
        Close(scopes[g + 1]);
    }

    // ---------------------------------------------------------------- sections

    /// <summary>A section with the values of the row it stands at; null for one that is not printed here.</summary>
    OdfReportPrint? Filled(OdfReportSection? section)
    {
        if (section is not { IsShown: true } || section.IsConditional && section.When?.Holds(state) != true)
            return null;
        if ((printed += section.Items.Count + section.Rows.Count) > MaxValues)
            throw new InvalidDataException("The report prints more than a document holds.");
        var (values, looks) = (new object?[section.Items.Count], (string?[]?)null);
        foreach (var item in section.Items)
        {
            if (item.Condition != null && item.When?.Holds(state) != true)
                continue;
            // A field there is not ties nothing (measured).
            var value = item.Text ?? (item.Chart is { } chart ? chart.Links.Where(l => Has(l.Field)).Select(l => (l.Name, Field(l.Field))).ToArray() : item.Formula?.Value(state));
            if (item.IsOnce)
            {
                var same = shown.TryGetValue(item, out var last) && Same(last, value);
                shown[item] = value;
                if (same)
                    continue;
            }
            values[item.Index] = value;
            if (item.Looks.Find(l => l.When?.Holds(state) == true).Style is { } look)
                (looks ??= new string?[section.Items.Count])[item.Index] = look;
        }
        return new OdfReportPrint(section, values, looks);
    }

    void Print(OdfReportSection? section, Place place, bool isRow = false)
    {
        if (!isPrinting || Filled(section) is not { } print)
            return;
        if (isPaged)
            Flow(print, place);
        if (isLeading)
        {
            // The headers stay with the first row, which is a table of its own for that.
            (print.KeepsNext, print.KeepsWhole) = (true, true);
            isLeading = !isRow;
        }
        print.Stretch = stretch;
        if (print.KeepsNext && isRow)
            stretch++;
        Prints.Add(print);
    }

    /// <summary>
    /// Begins a page where one has to: where a section asks for it, where other headers of groups stand at the top of the pages, where the header or footer
    /// of the pages has to be left out beside the report's, and with the report's footer unless all has gone on from the page of its header (measured).
    /// </summary>
    void Flow(OdfReportPrint print, Place place)
    {
        bool Has(OdfReportSection? section) => section is { IsShown: true } && (place != Place.ReportHeader || section.WithHeader) && (place != Place.ReportFooter || section.WithFooter);
        var (header, footer) = (Has(report.PageHeader), Has(report.PageFooter));
        var tops = place == Place.Within ? repeated.OfType<OdfReportPrint>().ToList() : [];
        var goesOn = page != null && !isBreaking && !(print.Section.Before && place != Place.ReportHeader) && place switch
        {
            _ when pagePlace == Place.Within => place == Place.Within && tops.SequenceEqual(page.Repeated),
            _ => header == pageHasHeader && footer == pageHasFooter && tops.Count == 0,
        };
        if (!goesOn)
        {
            page = print.Page = new(header ? Filled(report.PageHeader) : null, tops, footer ? Filled(report.PageFooter) : null);
            (pagePlace, pageHasHeader, pageHasFooter) = (place, header, footer);
        }
        // Either break makes the report's header stand alone.
        isBreaking = print.Section.After || print.Section.Before && place == Place.ReportHeader;
    }
}
