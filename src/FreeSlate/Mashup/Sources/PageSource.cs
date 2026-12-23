using System.Globalization;
using FreeSlate.Mashup.Html;

namespace FreeSlate.Mashup;

/// <summary>
/// The tables of a page and the page itself as a table of tables (<c>Web.Page</c>), as Excel's answers show it
/// (questions/m/sources-page.txt). Excel leaves the reading of the page to Internet Explorer; here it is read as
/// <c>Html.Table</c> reads it, which is not the same where tags are crossed or unknown.
/// </summary>
static class PageSource
{
    static readonly MTableType Listed = MTableType.Of(MRecordType.Of(MKeys.Of(["Caption", "Source", "ClassName", "Id", "Data"]),
        [MType.Text.Nullable, MType.Text.Nullable, MType.Text.Nullable, MType.Text.Nullable, MTableType.Unknown]));

    static readonly MTableType Nodes = MTableType.Of(MRecordType.Of(MKeys.Of(["Kind", "Name", "Children", "Text"]),
        [MType.Text, MType.Text.Nullable, MTableType.Unknown.Nullable, MType.Text.Nullable]));

    public static void Add(LibraryBuilder to) => to.Function("Web.Page", "(html as any) as table", Page);

    static MValue Page(Call call)
    {
        var text = call[0] switch
        {
            MText given => given.Text,
            MBinary bytes => TextCode.Text(bytes.Bytes),
            var other => throw MException.Expression("Web.Page reads a text or bytes.", other),
        };
        var page = new ShownPage(HtmlTree.Read(text));
        var tables = new PageTables(page, call.Engine.Cancellation);
        var rows = new List<MRecord>();
        foreach (var table in page.Root.Elements.Where(e => e is { Name: "table", Space: HtmlSpace.Html }))
        {
            if (!IsWithinHidden(table) && tables.Of(table) is { } data)
            {
                rows.Add(new MRecord(Listed.Columns, TextOrNull(Caption(page, table)), MText.Of("Table"), TextOrNull(table.Attribute("class")), TextOrNull(table.Attribute("id")),
                    data.WithMetadata(new MRecord([.. (data.Metadata is { } known ? known.Names.Zip(known.Fields.ToArray()).Select(p => (p.First, p.Second)) : []), .. Whence(table)]))));
            }
        }
        var root = MTable.Of(Nodes, [new MRecord(Nodes.Columns, MText.Of("Element"), MText.Of("HTML"), Inner(page, page.Root), MNull.Value)]);
        rows.Add(new MRecord(Listed.Columns, MText.Of("Document"), MText.Of("Service"), MNull.Value, MNull.Value, root.WithMetadata(new MRecord([.. Whence(page.Root)]))));
        return MTable.Of(Listed, rows);
    }

    static MValue TextOrNull(string? text) => text == null ? MNull.Value : MText.Of(text);

    static bool IsWithinHidden(HtmlElement element)
    {
        for (var around = element.Parent; around != null; around = around.Parent)
        {
            if (ShownPage.IsHidden(around))
                return true;
        }
        return false;
    }

    /// <summary>What says where a table was found, for whoever wants to find it again.</summary>
    static IEnumerable<(string, MReference)> Whence(HtmlElement element) =>
    [
        ("Web.Selectors", MList.OfTexts(ShownPage.Selectors(element))), ("Web.ElementTagName", MText.Of(element.Name.ToUpperInvariant())),
        ("Web.ElementClass", TextOrNull(element.Attribute("class"))), ("Web.ElementId", TextOrNull(element.Attribute("id"))),
    ];

    /// <summary>The caption a table has, or the last heading that stands before it in the same element, whatever stands between.</summary>
    static string? Caption(ShownPage page, HtmlElement table)
    {
        foreach (var child in table.Children)
        {
            if (child is HtmlElement { Name: "caption" } caption)
                return page.Text([caption]).Trim();
        }
        var beside = table.Parent!.Children;
        for (var i = table.Place - 1; i >= 0; i--)
        {
            if (beside[i] is HtmlElement { Name: "h1" or "h2" or "h3" or "h4" or "h5" or "h6" } heading)
                return page.Text([heading]).Trim();
        }
        return null;
    }

    // --- The page as a tree ---------------------------------------------------------------------------------------------

    /// <summary>What is in an element as a table; null where there is nothing. Each is made when it is asked for.</summary>
    static MReference Inner(ShownPage page, HtmlElement element)
    {
        if (ShownPage.IsClosed(element))
            return MNull.Value;
        var children = new List<HtmlNode>();
        if (element.Name == "head")
        {
            // The title comes first, there or not, and says nothing.
            children.Add(new HtmlElement("title", []));
            children.AddRange(element.Children.OfType<HtmlElement>().Where(e => e.Name != "title"));
        }
        else
            children.AddRange(element.Children.Where(c => c is HtmlElement || page.Of((HtmlText)c) != null));
        // A table has a body, though nothing be in it.
        if (element.Name == "table" && children.Count == 0)
            children.Add(new HtmlElement("tbody", []));
        return children.Count == 0 ? MNull.Value : MDelayed.Of(() => MTable.Of(Nodes, [.. children.Select(child => child is HtmlElement inner
            ? new MRecord(Nodes.Columns, MText.Of("Element"), MText.Of(inner.Name.ToUpperInvariant()), Inner(page, inner), MNull.Value)
            : new MRecord(Nodes.Columns, MText.Of("Text"), MNull.Value, MNull.Value, MText.Of(page.Of((HtmlText)child)!)))]));
    }
}

/// <summary>The tables of a page as tables of M: which rows are their headers, which their data.</summary>
sealed class PageTables(ShownPage page, CancellationToken cancel)
{
    /// <summary>What a cell may stand for: as many rows and columns as the page says, but not more than anybody would.</summary>
    const int MostSpanned = 1000;

    sealed class Row(HtmlElement element, bool isHead)
    {
        public HtmlElement Element { get; } = element;
        public bool IsHead { get; } = isHead;

        /// <summary>For each column the cell in it; one that spans several is there several times.</summary>
        public List<HtmlElement?> Cells { get; } = [];
    }

    /// <summary>Each table once, though it is looked at for the cell it stands in, too, and for those around that.</summary>
    readonly Dictionary<HtmlElement, MValue?> known = [];

    /// <summary>
    /// The table; null for one that is none to Excel, but a way to lay out a page: it needs a row below a header, or two
    /// rows and two columns (measured).
    /// </summary>
    public MValue? Of(HtmlElement table) => known.TryGetValue(table, out var made) ? made : known[table] = Made(table);

    MValue? Made(HtmlElement table)
    {
        cancel.ThrowIfCancellationRequested();
        var rows = Rows(table);
        Fill(rows);
        var texts = new Dictionary<HtmlElement, MValue>();
        var width = rows.Count == 0 ? 0 : rows.Max(r => r.Cells.Count);
        rows.RemoveAll(r => r.Cells.TrueForAll(c => c == null || c.Name == "td" && Value(c) is MNull));

        // Rows of one header cell over all columns are headings of what follows them, where the first row is one, or the
        // first below the header. They fill a column of their own.
        var isHeaded = rows.Exists(r => r.IsHead);
        var header = isHeaded ? rows.FindAll(r => r.IsHead && !IsHeading(r)) : [];
        for (var i = rows.Count > 0 && !isHeaded && IsHeading(rows[0]) ? 1 : 0; !isHeaded && i < rows.Count && !IsHeading(rows[i]) && rows[i].Cells.TrueForAll(c => c is null or { Name: "th" }); i++)
            header.Add(rows[i]);
        var first = rows.Find(r => !header.Contains(r));
        var hasHeadings = rows.Count > 0 && IsHeading(rows[0]) || first != null && IsHeading(first);

        var names = Names(header);
        var data = new List<(MValue Heading, MValue[] Cells)>();
        MValue heading = MNull.Value;
        foreach (var row in rows)
        {
            if (hasHeadings && IsHeading(row))
                heading = Value(row.Cells[0]!) is MNull ? MText.Empty : Value(row.Cells[0]!);
            else if (!row.IsHead && !IsHeader(row))
                data.Add((heading, [.. row.Cells.Select(c => c == null ? MNull.Value : Value(c))]));
        }
        width = data.Count == 0 ? 0 : data.Max(d => d.Cells.Length);
        if (data.Count == 0 || header.Count == 0 && (data.Count < 2 || width < 2))
            return null;

        var columns = new List<string>();
        for (var i = 0; i < width; i++)
        {
            var name = i < names.Count ? names[i] : string.Create(CultureInfo.InvariantCulture, $"Column{i + 1 + (hasHeadings ? 1 : 0)}");
            columns.Add(Free(name, columns, 2));
        }
        if (hasHeadings)
            columns.Insert(0, header.Count == 0 ? "Column1" : Free("Header", columns, 1));
        var keys = MKeys.Of([.. columns]);
        var made = MTable.Of(MTableType.Of(MRecordType.Of(keys, [.. columns.Select(_ => MType.Text.Nullable)])),
            [.. data.Select(d => new MRecord(keys, [.. hasHeadings ? [d.Heading] : (IEnumerable<MReference>)[], .. d.Cells, .. Enumerable.Repeat(MNull.Value, width - d.Cells.Length)]))]);
        return header.Count > 0 ? made : made.WithMetadata(new MRecord(("FirstRowMayContainHeaders", MNull.Value)));

        bool IsHeading(Row row) => width > 1 && row.Cells.Count == width && row.Cells[0] is { Name: "th" } only && row.Cells.TrueForAll(c => c == only);

        MValue Value(HtmlElement cell) => texts.TryGetValue(cell, out var known) ? known : texts[cell] = Read(cell);

        // Each part of a header in several rows once, one behind the other.
        List<string> Names(List<Row> rows)
        {
            var made = new List<string>();
            for (var i = 0; i < width && rows.Exists(r => i < r.Cells.Count); i++)
            {
                var parts = rows.Select(r => i < r.Cells.Count ? r.Cells[i] : null).Distinct().Select(c => c == null ? "" : page.Text([c]).Trim());
                made.Add(string.Join(' ', parts).Replace("\r\n", " "));
            }
            return made;
        }

        // A row that says the same as the header is one, wherever it stands and whatever its cells are. That goes by the
        // texts: a header in two rows, or one with a break in it, stays among the data (measured, however odd).
        bool IsHeader(Row row)
        {
            if (names.Count == 0 || row.Cells.Count != names.Count && !header.Contains(row))
                return false;
            for (var i = 0; i < row.Cells.Count; i++)
            {
                if (i >= names.Count || (row.Cells[i] is { } cell ? Value(cell) : MNull.Value) is var value && (value is MNull ? "" : (value as MText)?.Text) != names[i])
                    return false;
            }
            return true;
        }
    }

    /// <summary>A name nobody else has: with a number behind it, if need be.</summary>
    static string Free(string name, List<string> taken, int number)
    {
        var free = name;
        for (; taken.Contains(free); number++)
            free = name + number.ToString(CultureInfo.InvariantCulture);
        return free;
    }

    /// <summary>The rows of a table without those of its foot.</summary>
    static List<Row> Rows(HtmlElement table)
    {
        var (heads, others) = (new List<Row>(), new List<Row>());
        foreach (var part in table.Children.OfType<HtmlElement>())
        {
            var isHead = part.Name == "thead";
            foreach (var row in part.Name is "thead" or "tbody" ? part.Children.OfType<HtmlElement>() : part.Name == "tr" ? [part] : [])
            {
                if (row.Name == "tr")
                    (isHead ? heads : others).Add(new Row(row, isHead));
            }
        }
        return [.. heads, .. others];
    }

    /// <summary>Puts the cells into the columns they stand in. Where a page says that there are millions more of them than it has, the rest of it stays empty.</summary>
    static void Fill(List<Row> rows)
    {
        var budget = 2_000_000;
        // What reaches down from above: for a column the cell and how many rows it goes on.
        var above = new List<(HtmlElement? Cell, int Rows)>();
        foreach (var row in rows)
        {
            foreach (var cell in row.Element.Children.OfType<HtmlElement>().Where(e => e.Name is "td" or "th"))
            {
                while (row.Cells.Count < above.Count && above[row.Cells.Count].Rows > 0)
                    Down(row);
                var (columns, down) = (Span(cell, "colspan"), Span(cell, "rowspan"));
                if ((budget -= columns - 1) < 0)
                    return;
                for (var i = 0; i < columns; i++)
                {
                    if (above.Count == row.Cells.Count)
                        above.Add(default);
                    above[row.Cells.Count] = (cell, down - 1);
                    row.Cells.Add(cell);
                }
            }
            for (var last = above.FindLastIndex(a => a.Rows > 0); row.Cells.Count <= last;)
                Down(row);
        }

        void Down(Row row)
        {
            var (cell, left) = above[row.Cells.Count];
            above[row.Cells.Count] = (cell, Math.Max(0, left - 1));
            row.Cells.Add(left > 0 ? cell : null);
            budget--;
        }

        static int Span(HtmlElement cell, string name) =>
            int.TryParse(cell.Attribute(name), NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite, CultureInfo.InvariantCulture, out var span) ? Math.Clamp(span, 1, MostSpanned) : 1;
    }

    // --- Cells -----------------------------------------------------------------------------------------------------------

    /// <summary>
    /// What a cell holds: its text; for a list right in it a list, for a table a table, for terms and what they mean a
    /// record; a list of all of it where there is more than one of these, or one and a text.
    /// </summary>
    MValue Read(HtmlElement cell)
    {
        var parts = new List<MValue>();
        var between = new List<HtmlNode>();
        var hasShape = false;
        foreach (var child in cell.Children)
        {
            var shape = child is HtmlElement { Name: "ul" or "ol" or "dl" or "table" } element ? Shape(element) : null;
            if (shape == null)
            {
                if (child is not HtmlText text || page.Of(text) != null)
                    between.Add(child);
                continue;
            }
            hasShape = true;
            Between();
            if (shape is not MNull)
                parts.Add(shape);
        }
        if (!hasShape)
            return between.Count == 0 ? MNull.Value : MText.Of(page.Text(between).Trim());
        Between();
        return parts.Count switch { 0 => MNull.Value, 1 => parts[0], _ => MList.Of([.. parts]) };

        void Between()
        {
            if (page.Text(between).Trim() is { Length: > 0 } text)
                parts.Add(MText.Of(text));
            between.Clear();
        }
    }

    /// <summary>A list, a record or a table; null for a table that only lays out a page, whose text counts.</summary>
    MValue? Shape(HtmlElement element)
    {
        switch (element.Name)
        {
            case "table":
                return Of(element);
            case "dl":
                var fields = new List<(string Name, MReference Value)>();
                string? term = null;
                foreach (var item in element.Children.OfType<HtmlElement>())
                {
                    if (item.Name == "dt")
                        term = page.Text([item]).Trim();
                    else if (item.Name == "dd" && term != null && !fields.Exists(f => f.Name == term))
                        fields.Add((term, Read(item)));
                }
                return fields.Count == 0 ? MNull.Value : new MRecord([.. fields]);
            default:
                MReference[] items = [.. element.Children.OfType<HtmlElement>().Where(e => e.Name == "li").Select(e => Read(e))];
                return items.Length == 0 ? MNull.Value : MList.Of(items);
        }
    }
}
