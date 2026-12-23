using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Queries;

/// <summary>Some letters of a line in one look.</summary>
sealed class PageRun(PageLook look)
{
    public PageLook Look { get; } = look;
    public StringBuilder Text { get; } = new();
}

/// <summary>A line of a page: the text of one cell of the sheet.</summary>
sealed class PageLine(PageLook look)
{
    /// <summary>The look at the line's beginning, which its cell takes.</summary>
    public PageLook Look { get; } = look;

    public List<PageRun> Runs { get; } = [];

    /// <summary>Where a link in the line leads, and how many there are.</summary>
    public string? Link { get; set; }

    public int Links { get; set; }

    /// <summary>Whether its last character is a blank that goes where nothing follows.</summary>
    public bool Loose { get; set; }

    /// <summary>The cell's place, counted from the page's first.</summary>
    public int Row { get; set; }

    public int Column { get; set; }

    /// <summary>The cells of a table it stands in; null for a line outside of tables.</summary>
    public PageBox? Box { get; set; }

    /// <summary>Whether it is a line with fixed columns, kept in one cell.</summary>
    public bool Prepared { get; init; }

    public void Append(string text, PageLook look)
    {
        if (Runs.Count == 0 || !Runs[^1].Look.SameFont(look))
            Runs.Add(new PageRun(look));
        Runs[^1].Text.Append(text);
    }

    /// <summary>The line as the cell has it: blanks that keep words together are blanks.</summary>
    public string Text => string.Concat(Runs.Select(r => r.Text)).Replace('\u00A0', ' ');
}

/// <summary>The cells of the sheet a cell of a table takes, with what is said of all of them.</summary>
sealed class PageBox
{
    public int Row { get; init; }
    public int Column { get; init; }
    public int Rows { get; init; }
    public int Columns { get; init; }

    /// <summary>The look of the cell; null for a place of the table no cell stands at.</summary>
    public PageLook? Look { get; init; }

    public PageFrame Frame { get; init; }

    /// <summary>Whether the cells are one: they hold a line at most.</summary>
    public bool Joined { get; init; }

    /// <summary>Whether a table stands in it, whose cells have looks of their own: this one's lines are around them all the same (measured).</summary>
    public bool Holds { get; init; }

    /// <summary>What the page says the cell holds in place of its text: a number (num), a text (str) or a formula (fmla), as Excel writes its own pages.</summary>
    public (string Kind, string Value)? Said { get; init; }
}

/// <summary>
/// A page or some of its tables laid out over the cells of a sheet, as Excel's web queries lay it out (measured on pages made
/// for it, XlsxCheck make 46):
/// - Each line of text is a cell of the first column. A block begins a line and ends one; around paragraphs, headings, lists,
///   quotations and prepared text stands an empty row, one between two of them; a line across the page is a row with an
///   empty one below; a table stands right below what comes before it.
/// - A table's columns and rows are as many of the sheet's as the most its cells need: a line break makes a row, a table within
///   a cell spreads over the columns, the first of the cell's own columns being the wider ones. The other cells take
///   all those columns and rows.
/// - Lists keep the empty row below them within a table's cell, where paragraphs do not.
/// - Items of ordered lists have their number before them. Pictures are the text that stands for them, fields are nothing.
/// </summary>
sealed class PageLayout
{
    readonly PageStyles styles;
    readonly Uri? address;
    readonly bool split, joined;
    readonly CancellationToken cancel;

    /// <summary>How many columns of a table a cell takes at most, as pages have it.</summary>
    const int MostSpan = 1000;

    public List<PageLine> Lines { get; } = [];

    public List<PageBox> Boxes { get; } = [];

    public int Rows { get; private set; }

    public int Columns { get; private set; } = 1;

    /// <param name="split">Whether the lines of prepared text are taken apart at tabs, and whether several count as one.</param>
    PageLayout(PageNode page, string address, bool split, bool joined, CancellationToken cancel)
    {
        (styles, this.split, this.joined, this.cancel) = (new PageStyles(page), split, joined, cancel);
        Uri.TryCreate(address, UriKind.Absolute, out this.address);
        // The place from which the page counts its links may be another than its own.
        if (PageStyles.Within(page).FirstOrDefault(n => n.Name == "base" && n["href"] != null) is { } from && Uri.TryCreate(this.address, from["href"], out var based))
            this.address = based;
    }

    /// <summary>Lays out a whole page.</summary>
    public static PageLayout Of(PageNode page, WebSettings settings, CancellationToken cancel)
    {
        var layout = new PageLayout(page, settings.Address, settings.SplitPreformatted, settings.Joined, cancel);
        var flow = new Flow(layout);
        if (settings.TablesOnly)
        {
            foreach (var node in Chosen(page, settings.Tables))
            {
                flow.Space();
                flow.Add(node, layout.Around(node));
                flow.End();
            }
        }
        else
            flow.Add(page, new PageLook());
        flow.End();
        layout.Rows = flow.Rows;
        layout.Columns = Math.Max(flow.Columns, 1);
        layout.Place(flow, 0, 0, null);
        return layout;
    }

    /// <summary>
    /// The tables a query takes, in the order of the page: all that lie in no other, or those named. Prepared text counts
    /// as a table; tables within others have numbers of their own (measured).
    /// </summary>
    static IEnumerable<PageNode> Chosen(PageNode page, IReadOnlyList<string> names)
    {
        var number = 0;
        foreach (var node in PageStyles.Within(page).Where(n => n.Name is "table" or "pre"))
        {
            number++;
            if (names.Count == 0 ? !Inside(node) : names.Any(n => int.TryParse(n, NumberStyles.None, CultureInfo.InvariantCulture, out var at) ? at == number : string.Equals(n, node["id"] ?? node["name"], StringComparison.OrdinalIgnoreCase)))
                yield return node;
        }
    }

    static bool Inside(PageNode node)
    {
        for (var around = node.Parent; around != null; around = around.Parent)
        {
            if (around.Name is "table" or "pre")
                return true;
        }
        return false;
    }

    /// <summary>The look of what lies around an element.</summary>
    PageLook Around(PageNode node)
    {
        var above = new Stack<PageNode>();
        for (var around = node.Parent; around != null; around = around.Parent)
            above.Push(around);
        return above.Aggregate(new PageLook(), (look, one) => styles.Look(one, look));
    }

    // ---------------------------------------------------------------- places

    /// <summary>Gives the pieces of a flow their cells.</summary>
    void Place(Flow flow, int row, int column, PageBox? box)
    {
        foreach (var piece in flow.Pieces)
        {
            for (var i = 0; i < piece.Cells?.Count; i++)
            {
                var line = piece.Cells[i];
                (line.Row, line.Column, line.Box) = (row, column + i, box);
                Lines.Add(line);
            }
            if (piece.Table is { } table)
                Place(table, row, column);
            row += piece.Rows;
        }
    }

    void Place(Table table, int row, int column)
    {
        var (rows, columns) = (Sums(table.Heights), Sums(table.Widths));
        foreach (var cell in table.Cells)
        {
            var (top, left) = (row + rows[cell.Row], column + columns[cell.Column]);
            var holds = cell.Flow?.Pieces.Exists(p => p.Table != null) == true;
            var single = !holds && cell.Flow is not { Pieces: { Count: > 1 } or [{ Cells.Count: > 1 }] };
            var box = new PageBox
            {
                Row = top, Column = left, Rows = rows[cell.Row + cell.Rows] - rows[cell.Row], Columns = columns[cell.Column + cell.Columns] - columns[cell.Column],
                Look = cell.Look, Frame = Framed(table, cell), Joined = single, Holds = holds, Said = single ? cell.Said : null,
            };
            Boxes.Add(box);
            if (cell.Flow != null)
                Place(cell.Flow, top, left, box);
        }
    }

    static int[] Sums(int[] parts)
    {
        var sums = new int[parts.Length + 1];
        for (var i = 0; i < parts.Length; i++)
            sums[i + 1] = sums[i] + parts[i];
        return sums;
    }

    /// <summary>
    /// The color and the lines of a table's cell. At the edges of the table its own lines go before those of the cell, within
    /// it those of the cell before the ones the table has everywhere (measured with lines of other widths and colors).
    /// </summary>
    static PageFrame Framed(Table table, Cell cell)
    {
        var (own, around, inner) = (cell.Frame, table.Frame, table.Edge);
        PageEdge? Edge(bool outer, PageEdge? of, PageEdge? whole) => outer ? whole ?? inner ?? of : cell.Look == null ? null : of ?? inner;
        // A caption stands outside of the lines: the one below it is the table's upper one.
        if (cell.Caption)
            return new PageFrame { Fill = around.Fill, Bottom = around.Top ?? inner };
        return own with
        {
            Fill = own.Fill ?? around.Fill,
            Left = Edge(cell.Column == 0, own.Left, around.Left),
            Top = Edge(cell.Row == (table.Captioned ? 1 : 0), own.Top, around.Top),
            Right = Edge(cell.Column + cell.Columns == table.Widths.Length, own.Right, around.Right),
            Bottom = Edge(cell.Row + cell.Rows == table.Heights.Length, own.Bottom, around.Bottom),
        };
    }

    // ---------------------------------------------------------------- lines and tables

    /// <summary>What takes one or more rows: cells beside each other (one, but for prepared text taken apart), a table, or nothing, an empty row.</summary>
    sealed class Piece
    {
        public List<PageLine>? Cells;
        public Table? Table;

        /// <summary>Whether it is an empty row a line break made, which serves as the one before a paragraph too.</summary>
        public bool Broken;

        public int Rows => Table?.Rows ?? 1;

        public int Columns => Table?.Columns ?? Cells?.Count ?? 1;
    }

    /// <summary>A cell of a table: its place among the table's rows and columns, and what it holds; one without a look is a place no cell stands at.</summary>
    sealed class Cell
    {
        public int Row, Column, Rows = 1, Columns = 1;
        public PageLook? Look;
        public PageFrame Frame;
        public Flow? Flow;
        public bool Caption;
        public (string, string)? Said;
    }

    /// <summary>A table with the number of the sheet's columns and rows each of its own takes.</summary>
    sealed class Table
    {
        public required List<Cell> Cells;
        public required int[] Widths, Heights;
        public PageFrame Frame;
        public PageEdge? Edge;
        public bool Captioned;

        /// <summary>The rows and columns of the sheet it takes.</summary>
        public int Rows, Columns;
    }

    /// <summary>The lines and tables one below the other that a page, or a cell of a table, holds.</summary>
    sealed class Flow(PageLayout layout, bool cell = false)
    {
        public List<Piece> Pieces { get; } = [];

        public int Rows { get; private set; }

        public int Columns { get; private set; }

        PageLine? line;

        /// <summary>Whether an empty row is wanted before what comes next, and whether a list wanted it.</summary>
        bool space, listed;

        /// <summary>The number of an item of a list, which stands before its text.</summary>
        string? mark;

        int lists;

        void Put(Piece piece)
        {
            Pieces.Add(piece);
            Rows += piece.Rows;
            Columns = Math.Max(Columns, piece.Columns);
            if (Rows > Grid.Rows)
                throw new InvalidOperationException("The page has more rows than a sheet.");
        }

        void Settle()
        {
            if (space && Pieces.Count > 0 && !Pieces[^1].Broken)
                Put(new Piece());
            (space, listed) = (false, false);
        }

        /// <summary>Ends the line that is written.</summary>
        void Close()
        {
            if (line == null)
                return;
            if (line.Loose && line.Runs[^1].Text is var last)
            {
                last.Length--;
                if (last.Length == 0 && line.Runs.Count > 1)
                    line.Runs.RemoveAt(line.Runs.Count - 1);
            }
            Put(new Piece { Cells = layout.split && line.Prepared ? layout.Split(line) : [line] });
            line = null;
        }

        /// <summary>Has an empty row stand before what comes next.</summary>
        public void Space()
        {
            Close();
            space = true;
        }

        public void End()
        {
            Close();
            if (cell && listed && Pieces.Count > 0)
                Put(new Piece());
            (space, listed) = (false, false);
        }

        void Break()
        {
            if (line != null)
            {
                Close();
                return;
            }
            Settle();
            Put(new Piece { Broken = true });
        }

        PageLine Line(PageLook look, bool prepared = false)
        {
            if (line != null)
                return line;
            Settle();
            line = new PageLine(look) { Prepared = prepared };
            if (mark != null)
                line.Append(mark, look);
            mark = null;
            return line;
        }

        /// <summary>Writes a text, its blanks and line breaks as one blank each.</summary>
        void Write(string text, PageLook look)
        {
            var from = -1;
            for (var i = 0; i <= text.Length; i++)
            {
                if (i < text.Length && text[i] is not (' ' or '\t' or '\r' or '\n' or '\f'))
                {
                    if (from < 0)
                        from = i;
                    continue;
                }
                if (from >= 0)
                {
                    var written = Line(look);
                    written.Append(text[from..i], look);
                    written.Loose = false;
                    from = -1;
                }
                if (i < text.Length && line is { Loose: false })
                {
                    line.Append(" ", look);
                    line.Loose = true;
                }
            }
        }

        /// <summary>Writes a text with its line breaks and blanks; tabs reach to the next of the places eight letters apart.</summary>
        void Prepare(string text, PageLook look)
        {
            var from = 0;
            for (var i = 0; i <= text.Length; i++)
            {
                if (i < text.Length && text[i] is not ('\r' or '\n') && (text[i] != '\t' || layout.split))
                    continue;
                if (i > from)
                    Line(look, prepared: true).Append(text[from..i], look);
                from = i + 1;
                if (i < text.Length && text[i] == '\n')
                {
                    Line(look, prepared: true);
                    Close();
                }
                else if (i < text.Length && text[i] == '\t')
                {
                    var written = Line(look, prepared: true);
                    written.Append(new string(' ', 8 - written.Runs.Sum(r => r.Text.Length) % 8), look);
                }
            }
        }

        /// <summary>Adds an element and what it holds.</summary>
        public void Add(PageNode node, PageLook around)
        {
            layout.cancel.ThrowIfCancellationRequested();
            if (node.Name.Length == 0)
            {
                if (around.Keep)
                    Prepare(node.Text, around);
                else
                    Write(node.Text, around);
                return;
            }
            var look = layout.styles.Look(node, around);
            switch (node.Name)
            {
                case "head" or "script" or "style" or "title" or "template" or "noscript" or "noembed" or "noframes" or "select" or "datalist" or "svg" or "math" or "audio" or "video" or "canvas" or "iframe":
                    return;
                case "br":
                    Break();
                    return;
                case "hr":
                    Close();
                    Settle();
                    Put(new Piece());
                    space = true;
                    return;
                case "img":
                    if (node["alt"] is { Length: > 0 } shown)
                        Write(shown, look);
                    return;
                case "table":
                    var table = layout.Read(node, look, around);
                    Close();
                    Settle();
                    if (table != null)
                        Put(new Piece { Table = table });
                    return;
                case "a" when node["href"] is { Length: > 0 } target && node.Children.Count > 0:
                    var before = Pieces.Count;
                    Children(node, look);
                    if ((line ?? (Pieces.Count > before ? Pieces[^1].Cells?[^1] : null)) is { } linked)
                    {
                        linked.Links++;
                        linked.Link = target;
                    }
                    return;
                case "p" or "h1" or "h2" or "h3" or "h4" or "h5" or "h6" or "blockquote" or "pre" or "xmp":
                    Space();
                    Children(node, look);
                    Space();
                    return;
                case "ul" or "ol" or "menu" or "dir" or "dl":
                    if (lists == 0)
                        Space();
                    else
                        Close();
                    lists++;
                    List(node, look);
                    lists--;
                    Close();
                    if (lists == 0)
                        (space, listed) = (true, true);
                    return;
                case "address" or "article" or "aside" or "center" or "dd" or "details" or "div" or "dt" or "fieldset" or "figcaption" or "figure" or "footer" or "form" or "header" or "legend" or "li"
                    or "main" or "nav" or "section" or "summary":
                    Close();
                    Children(node, look);
                    Close();
                    return;
                default:
                    Children(node, look);
                    return;
            }
        }

        void Children(PageNode node, PageLook look)
        {
            var first = node.Name is "pre" or "xmp";
            foreach (var child in node.Children)
            {
                // The first line break behind the beginning is none of the text's.
                if (first && child.Name.Length == 0 && child.Text.TrimStart('\r').StartsWith('\n'))
                    Prepare(child.Text.TrimStart('\r')[1..], look);
                else
                    Add(child, look);
                first = false;
            }
        }

        void List(PageNode list, PageLook look)
        {
            var number = list["start"] is { } start && int.TryParse(start, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var from) ? from : 1;
            foreach (var child in list.Children)
            {
                if (child.Name == "li" && list.Name == "ol")
                {
                    if (child["value"] is { } value && int.TryParse(value, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var said))
                        number = said;
                    mark = Numbered(number, list["type"]) + ". ";
                    number = number == int.MaxValue ? number : number + 1;
                }
                Add(child, look);
                mark = null;
            }
        }

        /// <summary>The number of an item: 3, C, c, III or iii.</summary>
        static string Numbered(int number, string? type)
        {
            var decimals = number.ToString(CultureInfo.InvariantCulture);
            switch (type)
            {
                case "A" or "a" when number > 0:
                    var letters = "";
                    for (var rest = number; rest > 0; rest = (rest - 1) / 26)
                        letters = (char)((type == "A" ? 'A' : 'a') + (rest - 1) % 26) + letters;
                    return letters;
                case "I" or "i" when number is > 0 and < 4000:
                    var made = new StringBuilder();
                    foreach (var (value, sign) in new[] { (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I") })
                    {
                        for (; number >= value; number -= value)
                            made.Append(sign);
                    }
                    return type == "I" ? made.ToString() : made.ToString().ToLowerInvariant();
                default:
                    return decimals;
            }
        }
    }

    /// <summary>The cells a line of prepared text is taken apart into, at its tabs (measured: at blanks it is not).</summary>
    List<PageLine> Split(PageLine line)
    {
        var parts = line.Text.Split('\t', joined ? StringSplitOptions.RemoveEmptyEntries : StringSplitOptions.None);
        if (parts.Length < 2)
            return [line];
        return [.. parts.Take(Grid.Columns).Select(part =>
        {
            var made = new PageLine(line.Look);
            made.Append(part.Trim(' '), line.Runs[0].Look);
            return made;
        })];
    }

    /// <summary>Reads a table: where its cells stand and how much room each needs. Null for one without a cell.</summary>
    Table? Read(PageNode node, PageLook look, PageLook around)
    {
        var frame = styles.Frame(node);
        var cells = new List<Cell>();
        var taken = new List<int>();
        var (row, columns) = (0, 0);
        PageNode? caption = null;
        foreach (var (line, lineLook, lineFrame) in RowsOf(node, look, frame.Fill))
        {
            if (line.Name == "caption")
            {
                caption ??= line;
                continue;
            }
            cancel.ThrowIfCancellationRequested();
            var column = 0;
            foreach (var one in line.Children.Where(c => c.Name is "td" or "th"))
            {
                while (column < taken.Count && taken[column] > row)
                    column++;
                var (across, down) = (Span(one["colspan"], 1, MostSpan), Span(one["rowspan"], 0, ushort.MaxValue));
                if (column + across > Grid.Columns)
                    break;
                var cellLook = styles.Look(one, lineLook);
                var own = styles.Frame(one);
                var flow = new Flow(this, cell: true);
                foreach (var child in one.Children)
                    flow.Add(child, cellLook);
                flow.End();
                cells.Add(new Cell
                {
                    Row = row, Column = column, Rows = down == 0 ? int.MaxValue : down, Columns = across, Look = cellLook with { Placed = true }, Frame = own with { Fill = own.Fill ?? lineFrame },
                    Flow = flow.Pieces.Count > 0 ? flow : null, Said = Said(one),
                });
                while (taken.Count < column + across)
                    taken.Add(0);
                for (var c = column; c < column + across; c++)
                    taken[c] = down == 0 ? int.MaxValue : row + down;
                column += across;
            }
            columns = Math.Max(columns, taken.Count);
            row++;
        }
        if (caption != null)
        {
            // It stands above the table, over all of its columns.
            foreach (var one in cells)
                one.Row++;
            row++;
            columns = Math.Max(columns, 1);
            var captionLook = styles.Look(caption, look);
            var flow = new Flow(this, cell: true);
            foreach (var child in caption.Children)
                flow.Add(child, captionLook);
            flow.End();
            cells.Insert(0, new Cell { Columns = columns, Look = captionLook, Flow = flow.Pieces.Count > 0 ? flow : null, Caption = true });
        }
        if (columns == 0 || row == 0)
            return null;
        foreach (var one in cells)
            one.Rows = Math.Min(one.Rows, row - one.Row);
        var table = new Table
        {
            Cells = cells, Frame = frame, Edge = styles.Edge(node), Widths = [.. Enumerable.Repeat(1, columns)], Heights = [.. Enumerable.Repeat(1, row)],
        };
        Widen(table.Widths, cells.Select(c => (c.Column, c.Columns, c.Flow?.Columns ?? 1)));
        Widen(table.Heights, cells.Select(c => (c.Row, c.Rows, c.Flow?.Rows ?? 1)));
        var (high, wide) = (table.Heights.Sum(h => (long)h), table.Widths.Sum(w => (long)w));
        if (high > Grid.Rows || wide > Grid.Columns)
            throw new InvalidOperationException("The page has more rows or columns than a sheet.");
        (table.Rows, table.Columns, table.Captioned) = ((int)high, (int)wide, caption != null);
        if (frame.Fill != null || table.Edge != null || frame.Left != null || frame.Right != null || frame.Bottom != null)
            Fill(table);
        return table;
    }

    /// <summary>Gives columns or rows the room their cells need: first the cells of one alone, then what others lack, from the first of their own on.</summary>
    static void Widen(int[] sizes, IEnumerable<(int At, int Count, int Needed)> cells)
    {
        var wide = new List<(int At, int Count, int Needed)>();
        foreach (var one in cells)
        {
            if (one.Count == 1)
                sizes[one.At] = Math.Max(sizes[one.At], one.Needed);
            else if (one.Needed > one.Count)
                wide.Add(one);
        }
        foreach (var (at, count, needed) in wide)
        {
            var lacks = needed - sizes.AsSpan(at, count).ToArray().Sum();
            for (var i = 0; i < count && lacks > 0; i++)
            {
                var more = (lacks + count - i - 1) / (count - i);
                sizes[at + i] += more;
                lacks -= more;
            }
        }
    }

    /// <summary>The places of a table up to which those without a cell are looked for.</summary>
    const int MostPlaces = 20_000_000;

    /// <summary>Marks the places no cell stands at, which have the table's color and its lines at its edges all the same.</summary>
    static void Fill(Table table)
    {
        var (rows, columns) = (table.Heights.Length, table.Widths.Length);
        if ((long)rows * columns > MostPlaces)
            return;
        var cells = table.Cells.ToLookup(c => c.Row);
        // Up to which row the cells so far reach in each column.
        var taken = new int[columns];
        for (var r = 0; r < rows; r++)
        {
            foreach (var cell in cells[r])
                taken.AsSpan(cell.Column, cell.Columns).Fill(r + cell.Rows);
            for (var c = 0; c < columns; c++)
            {
                if (taken[c] <= r)
                    table.Cells.Add(new Cell { Row = r, Column = c });
            }
        }
    }

    /// <summary>The rows of a table in the order they are written, with the look and the color they have from the table and its parts, and its caption.</summary>
    IEnumerable<(PageNode Row, PageLook Look, uint? Fill)> RowsOf(PageNode node, PageLook look, uint? fill)
    {
        foreach (var child in node.Children)
        {
            if (child.Name == "caption")
                yield return (child, look, fill);
            else if (child.Name == "tr")
                yield return (child, styles.Look(child, look), styles.Frame(child).Fill ?? fill);
            else if (child.Name is not ("" or "table" or "colgroup" or "col" or "script" or "style"))
            {
                foreach (var one in RowsOf(child, styles.Look(child, look), styles.Frame(child).Fill ?? fill))
                    yield return one;
            }
        }
    }

    static int Span(string? said, int least, int most) => said != null && int.TryParse(said.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? Math.Clamp(number, least, most) : 1;

    /// <summary>What a page Excel wrote says a cell holds, beside the text it shows.</summary>
    static (string, string)? Said(PageNode cell)
    {
        foreach (var kind in new[] { "fmla", "num", "str" })
        {
            if (cell["x:" + kind] is { } value)
                return (kind, value);
        }
        return null;
    }

    /// <summary>Where a link of the page leads, counted from the page's own address.</summary>
    public string? Target(string link) =>
        Uri.TryCreate(link.Trim(), UriKind.Absolute, out var whole) ? whole.OriginalString : address != null && Uri.TryCreate(address, link.Trim(), out var made) ? made.AbsoluteUri : null;
}
