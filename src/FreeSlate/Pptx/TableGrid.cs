using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Pptx;

/// <summary>A cell of a table's grid with the places it covers: its first row and column, and how many of each.</summary>
readonly record struct GridCell(int Row, int Column, int Rows, int Columns)
{
    public int Bottom => Row + Rows;

    public int Right => Column + Columns;

    public bool IsMerged => Rows > 1 || Columns > 1;

    public bool Covers(int row, int column) => row >= Row && row < Bottom && column >= Column && column < Right;

    public bool Meets(GridCell other) => Row < other.Bottom && other.Row < Bottom && Column < other.Right && other.Column < Right;

    public bool Holds(GridCell other) => Row <= other.Row && other.Bottom <= Bottom && Column <= other.Column && other.Right <= Right;
}

/// <summary>
/// The grid of a table on a slide (a:tbl, catalog: table.structure) while its rows, columns and merged cells change. Every place of the grid has a cell of its own in the file, also those a merged cell
/// covers, which say so (hMerge, vMerge). What becomes of merged cells, of heights and widths was measured with PowerPoint 365's object model.
/// </summary>
sealed class TableGrid
{
    static readonly XNamespace A = Ns.A, A16 = "http://schemas.microsoft.com/office/drawing/2014/main";
    const string ColumnExtension = "{9D8B030D-6E8A-4147-A177-3AD203B41FA5}", RowExtension = "{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}";

    /// <summary>The most rows and columns a table has here; PowerPoint makes none with more than 75, and adds more to those that are there.</summary>
    const int Most = 1000;

    readonly XElement table, columnList;
    readonly List<XElement> columns, rows;
    readonly List<List<XElement>> cells;
    readonly List<GridCell> merged = [];

    /// <param name="table">The table, which stays as it is until <see cref="Write"/>.</param>
    /// <exception cref="NotSupportedException">The table has no rows or no columns.</exception>
    public TableGrid(XElement table)
    {
        this.table = table;
        columnList = table.Element(A + "tblGrid") ?? throw new NotSupportedException("The table says nothing of its columns.");
        columns = [.. columnList.Elements(A + "gridCol")];
        rows = [.. table.Elements(A + "tr")];
        if (columns.Count == 0 || rows.Count == 0)
            throw new NotSupportedException("The table has no rows or no columns.");
        // A row that says less than the grid has empty cells at its end, as it is drawn.
        cells = [.. rows.Select(r => r.Elements(A + "tc").Take(columns.Count).ToList())];
        foreach (var row in cells)
        {
            while (row.Count < columns.Count)
                row.Add(Empty());
        }
        for (var r = 0; r < rows.Count; r++)
        {
            for (var c = 0; c < columns.Count; c++)
            {
                var (down, across) = (cells[r][c].Int("rowSpan") ?? 1, cells[r][c].Int("gridSpan") ?? 1);
                var cell = new GridCell(r, c, Math.Clamp(down, 1, rows.Count - r), Math.Clamp(across, 1, columns.Count - c));
                if (cell.IsMerged && cells[r][c].Bool("hMerge") != true && cells[r][c].Bool("vMerge") != true && !merged.Exists(m => m.Meets(cell)))
                    merged.Add(cell);
            }
        }
    }

    public int Rows => rows.Count;

    public int Columns => columns.Count;

    /// <summary>The cell that covers a place.</summary>
    public GridCell At(int row, int column) => merged.Find(m => m.Covers(row, column)) is { IsMerged: true } found ? found : new GridCell(row, column, 1, 1);

    /// <summary>The element of the cell that begins at a place.</summary>
    public XElement this[int row, int column] => cells[row][column];

    /// <summary>The cells in reading order, a merged one once.</summary>
    public IEnumerable<GridCell> All => Enumerable.Range(0, Rows).SelectMany(r => Enumerable.Range(0, Columns).Select(c => At(r, c)).Where((cell, c) => cell.Row == r && cell.Column == c));

    static string Emu(double points) => ((long)Math.Round(points * Units.EmuPerPoint)).ToString(CultureInfo.InvariantCulture);

    public double Width(int column) => (columns[column].Long("w") ?? 0) / Units.EmuPerPoint;

    public void SetWidth(int column, double points) => columns[column].SetAttributeValue("w", Emu(points));

    /// <summary>How high a row is at least.</summary>
    public double Height(int row) => (rows[row].Long("h") ?? 0) / Units.EmuPerPoint;

    public void SetHeight(int row, double points) => rows[row].SetAttributeValue("h", Emu(points));

    /// <summary>A cell without a text.</summary>
    static XElement Empty() => new(A + "tc", new XElement(A + "txBody", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"), new XElement(A + "p", new XElement(A + "endParaRPr", new XAttribute("lang", "en-US")))), new XElement(A + "tcPr"));

    /// <summary>A cell that looks as another, without its text: its paragraph's form and its first letters' look stay (measured: a row added is as bold and as filled as the one it was added before).</summary>
    static XElement Alike(XElement cell)
    {
        var made = new XElement(cell.Name, cell.Elements().Where(e => e.Name.LocalName is "txBody" or "tcPr"));
        if (made.Element(A + "txBody") is { } body)
            SlideWords.WriteBody(body, "");
        else
            made.AddFirst(Empty().Element(A + "txBody"));
        return made;
    }

    /// <summary>A new row or column like another one, with a number of its own where those of the table have such.</summary>
    XElement Alike(XElement line, string extension, string number, IEnumerable<XElement> lines)
    {
        var made = new XElement(line.Name, line.Attributes());
        var numbers = lines.Concat([line]).Select(l => l.Element(A + "extLst")?.Descendants(A16 + number).FirstOrDefault()?.Long("val")).OfType<long>().ToHashSet();
        if (numbers.Count == 0)
            return made;
        var next = numbers.Max() + 1;
        for (var i = 10000L; next > uint.MaxValue; i++)
        {
            if (!numbers.Contains(i))
                next = i;
        }
        made.Add(Numbered(extension, number, next));
        return made;
    }

    static XElement Numbered(string extension, string number, long value) => new(A + "extLst", new XElement(A + "ext", new XAttribute("uri", extension),
        new XElement(A16 + number, new XAttribute(XNamespace.Xmlns + "a16", A16.NamespaceName), new XAttribute("val", value))));

    /// <summary>A new table, its first row a head and the others banded, as PowerPoint makes one.</summary>
    /// <param name="widths">The columns' widths in points.</param>
    /// <param name="heights">The rows' heights.</param>
    public static XElement Made(IReadOnlyList<double> widths, IReadOnlyList<double> heights, string style) => new(A + "tbl",
        new XElement(A + "tblPr", new XAttribute("firstRow", 1), new XAttribute("bandRow", 1), new XElement(A + "tableStyleId", style)),
        new XElement(A + "tblGrid", widths.Select((w, i) => new XElement(A + "gridCol", new XAttribute("w", Emu(w)), Numbered(ColumnExtension, "colId", 20000 + i)))),
        heights.Select((h, i) => new XElement(A + "tr", new XAttribute("h", Emu(h)), widths.Select(_ => Empty()), Numbered(RowExtension, "rowId", 10000 + i))));

    // ---- Rows and columns come, go and move

    static void Bounds(int at, int count, int all, string line)
    {
        if (at < 0 || at > all || count < 1 || all + count > Most)
            throw new ArgumentOutOfRangeException(nameof(at), $"The table has {all} {line}, and at most {Most}.");
    }

    /// <summary>
    /// Puts rows before one, or at the end, each like the one they are put before, at the end like the last: as high, its cells looking the same and merged across the same. A cell that is merged over the place
    /// gets longer.
    /// </summary>
    public void AddRows(int at, int count, int? like)
    {
        Bounds(at, count, Rows, "rows");
        var model = Math.Clamp(like ?? (at < Rows ? at : at - 1), 0, Rows - 1);
        var looks = Enumerable.Range(0, Columns).Select(c => At(model, c) is var cell ? cells[cell.Row][cell.Column] : null!).ToList();
        var across = merged.Where(m => m.Row <= model && model < m.Bottom && m.Columns > 1 && !(m.Row < at && at < m.Bottom)).ToList();
        Replace(m => m.Row >= at ? m with { Row = m.Row + count } : at < m.Bottom ? m with { Rows = m.Rows + count } : m);
        for (var i = 0; i < count; i++)
        {
            rows.Insert(at + i, Alike(rows[model + (model >= at ? i : 0)], RowExtension, "rowId", rows));
            cells.Insert(at + i, [.. looks.Select(Alike)]);
            merged.AddRange(across.Select(m => m with { Row = at + i, Rows = 1 }));
        }
    }

    /// <summary>
    /// Puts columns before one, or at the end, each like the one they are put before, at the end like the last. The table stays as wide as it was: all its columns, the new ones too, get narrower (measured: a
    /// column of 60 points put into 100, 60 and 100 gives 81.25, 48.75, 48.75 and 81.25).
    /// </summary>
    public void AddColumns(int at, int count, int? like)
    {
        Bounds(at, count, Columns, "columns");
        var model = Math.Clamp(like ?? (at < Columns ? at : at - 1), 0, Columns - 1);
        var whole = Enumerable.Range(0, Columns).Sum(Width);
        var looks = Enumerable.Range(0, Rows).Select(r => At(r, model) is var cell ? cells[cell.Row][cell.Column] : null!).ToList();
        var down = merged.Where(m => m.Column <= model && model < m.Right && m.Rows > 1 && !(m.Column < at && at < m.Right)).ToList();
        Replace(m => m.Column >= at ? m with { Column = m.Column + count } : at < m.Right ? m with { Columns = m.Columns + count } : m);
        for (var i = 0; i < count; i++)
        {
            columns.Insert(at + i, Alike(columns[model + (model >= at ? i : 0)], ColumnExtension, "colId", columns));
            for (var r = 0; r < Rows; r++)
                cells[r].Insert(at + i, Alike(looks[r]));
            merged.AddRange(down.Select(m => m with { Column = at + i, Columns = 1 }));
        }
        var now = Enumerable.Range(0, Columns).Sum(Width);
        if (whole > 0 && now > 0)
            Scale(whole / now);
    }

    /// <summary>Makes all columns wider or narrower alike.</summary>
    public void Scale(double by)
    {
        for (var c = 0; c < Columns; c++)
            SetWidth(c, Width(c) * by);
    }

    void Replace(Func<GridCell, GridCell> change)
    {
        for (var i = 0; i < merged.Count; i++)
            merged[i] = change(merged[i]);
        merged.RemoveAll(m => m.Rows < 1 || m.Columns < 1 || !m.IsMerged);
    }

    /// <summary>
    /// Takes rows away. A merged cell that loses its first row goes on in the next with its look, but without its text, as in PowerPoint; one that loses another gets shorter.
    /// </summary>
    /// <exception cref="InvalidOperationException">No row would be left.</exception>
    public void RemoveRows(int at, int count)
    {
        if (at < 0 || count < 1 || at + count > Rows)
            throw new ArgumentOutOfRangeException(nameof(at), $"The table has {Rows} rows.");
        if (count == Rows)
            throw new InvalidOperationException("The last row of a table does not go; the table is deleted as a shape.");
        foreach (var cell in merged.Where(m => m.Row >= at && m.Row < at + count && m.Bottom > at + count))
            Look(cells[cell.Row][cell.Column], cells[at + count][cell.Column]);
        Replace(m => Cut(m.Row, m.Rows, at, count) is var (row, left) ? m with { Row = row, Rows = left } : m);
        rows.RemoveRange(at, count);
        cells.RemoveRange(at, count);
    }

    /// <summary>Takes columns away; the others stay as wide as they are, and merged cells become narrower as with rows.</summary>
    /// <exception cref="InvalidOperationException">No column would be left.</exception>
    public void RemoveColumns(int at, int count)
    {
        if (at < 0 || count < 1 || at + count > Columns)
            throw new ArgumentOutOfRangeException(nameof(at), $"The table has {Columns} columns.");
        if (count == Columns)
            throw new InvalidOperationException("The last column of a table does not go; the table is deleted as a shape.");
        foreach (var cell in merged.Where(m => m.Column >= at && m.Column < at + count && m.Right > at + count))
            Look(cells[cell.Row][cell.Column], cells[cell.Row][at + count]);
        Replace(m => Cut(m.Column, m.Columns, at, count) is var (column, left) ? m with { Column = column, Columns = left } : m);
        columns.RemoveRange(at, count);
        cells.ForEach(r => r.RemoveRange(at, count));
    }

    /// <summary>What is left of a stretch when another is cut out.</summary>
    static (int Start, int Length) Cut(int start, int length, int at, int count)
    {
        var end = start + length;
        var gone = Math.Max(0, Math.Min(end, at + count) - Math.Max(start, at));
        return (start <= at ? start : Math.Max(at, start - count), length - gone);
    }

    /// <summary>Gives a cell the look of another.</summary>
    static void Look(XElement from, XElement to)
    {
        to.Element(A + "tcPr")?.Remove();
        if (from.Element(A + "tcPr") is not { } look)
            return;
        if (to.Element(A + "txBody") is { } body)
            body.AddAfterSelf(new XElement(look));
        else
            to.AddFirst(new XElement(look));
    }

    /// <summary>Moves rows before another one, counted as they stand before.</summary>
    /// <exception cref="InvalidOperationException">A merged cell would be torn.</exception>
    public void MoveRows(int from, int count, int before)
    {
        var order = Moved(from, count, before, Rows, "rows", merged.Select(m => (m.Row, m.Rows)));
        Replace(m => m with { Row = order.IndexOf(m.Row) });
        Sorted(rows, order);
        Sorted(cells, order);
    }

    /// <summary>Moves columns before another one, counted as they stand before.</summary>
    /// <exception cref="InvalidOperationException">A merged cell would be torn.</exception>
    public void MoveColumns(int from, int count, int before)
    {
        var order = Moved(from, count, before, Columns, "columns", merged.Select(m => (m.Column, m.Columns)));
        Replace(m => m with { Column = order.IndexOf(m.Column) });
        Sorted(columns, order);
        cells.ForEach(r => Sorted(r, order));
    }

    static List<int> Moved(int from, int count, int before, int all, string line, IEnumerable<(int Start, int Length)> held)
    {
        if (from < 0 || count < 1 || from + count > all || before < 0 || before > all)
            throw new ArgumentOutOfRangeException(nameof(from), $"The table has {all} {line}.");
        if (held.Any(h => Splits(h, from) || Splits(h, from + count) || Splits(h, before)))
            throw new InvalidOperationException($"A merged cell holds these {line} together with others.");
        var order = Enumerable.Range(0, all).ToList();
        if (before > from && before < from + count)
            return order;
        order.RemoveRange(from, count);
        order.InsertRange(before > from ? before - count : before, Enumerable.Range(from, count));
        return order;
        static bool Splits((int Start, int Length) held, int line) => line > held.Start && line < held.Start + held.Length;
    }

    static void Sorted<T>(List<T> list, List<int> order)
    {
        var had = list.ToList();
        for (var i = 0; i < order.Count; i++)
            list[i] = had[order[i]];
    }

    // ---- Cells are merged and split

    static bool Holds(XElement cell) => cell.Element(A + "txBody") is { } body
        && (body.Elements(A + "p").Skip(1).Any() || body.Elements(A + "p").Elements().Any(e => e.Name.LocalName is not ("pPr" or "endParaRPr")));

    /// <summary>
    /// Merges the cells of a rectangle into one, which holds their texts one after the other and looks as the first; empty ones add nothing. Rows and columns in which no cell begins any more go, their neighbors
    /// taking their room (measured).
    /// </summary>
    /// <exception cref="InvalidOperationException">A merged cell reaches out of the rectangle.</exception>
    public void Merge(int row, int column, int down, int across)
    {
        Join(row, column, down, across);
        Collapse();
    }

    /// <summary>Merges several rectangles, whose places are those before the first is merged.</summary>
    public void Merge(IEnumerable<GridCell> several)
    {
        foreach (var one in several)
            Join(one.Row, one.Column, one.Rows, one.Columns);
        Collapse();
    }

    void Join(int row, int column, int down, int across)
    {
        var whole = new GridCell(row, column, down, across);
        if (row < 0 || column < 0 || down < 1 || across < 1 || whole.Bottom > Rows || whole.Right > Columns)
            throw new ArgumentOutOfRangeException(nameof(row), $"The table has {Rows} rows and {Columns} columns.");
        if (merged.Exists(m => m.Meets(whole) && !whole.Holds(m)))
            throw new InvalidOperationException("A merged cell reaches out of the cells to be merged.");
        if (!whole.IsMerged || At(row, column) == whole)
            return;
        var first = cells[row][column];
        var parts = All.Where(whole.Holds).Select(c => cells[c.Row][c.Column]).ToList();
        var emptied = parts.Where(p => p != first).Select(p => (Part: p, Body: Alike(p).Element(A + "txBody"))).ToList();
        var texts = parts.Where(Holds).SelectMany(c => c.Element(A + "txBody")!.Elements(A + "p")).ToList();
        if (texts.Count > 0 && first.Element(A + "txBody") is { } body)
        {
            foreach (var paragraph in texts)
                paragraph.Remove();
            body.Elements(A + "p").Remove();
            body.Add(texts);
        }
        // The edges of the merged cell are those of the cells that lay there.
        Edge(At(row, whole.Right - 1), "lnR");
        Edge(At(whole.Bottom - 1, column), "lnB");
        foreach (var (part, empty) in emptied)
        {
            part.Element(A + "txBody")?.Remove();
            part.AddFirst(empty);
        }
        merged.RemoveAll(whole.Holds);
        merged.Add(whole);

        void Edge(GridCell at, string side)
        {
            if (cells[at.Row][at.Column] is var from && from != first && from.Element(A + "tcPr")?.Element(A + side) is { } line)
                Said(first, new XElement(line), side);
        }
    }

    /// <summary>The children of a cell's properties in their order (ECMA-376 Part 1, 21.1.3.17).</summary>
    public static readonly string[] CellOrder = ["lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "headers", "extLst"];

    /// <summary>The properties of a cell, made where it has none.</summary>
    public static XElement PropertiesOf(XElement cell)
    {
        if (cell.Element(A + "tcPr") is { } properties)
            return properties;
        properties = new XElement(A + "tcPr");
        if (cell.Element(A + "txBody") is { } body)
            body.AddAfterSelf(properties);
        else
            cell.AddFirst(properties);
        return properties;
    }

    /// <summary>Gives a cell a line at a side, or with null takes away what it says of it.</summary>
    public static void Said(XElement cell, XElement? line, string side)
    {
        var properties = PropertiesOf(cell);
        if (line == null)
            properties.Elements(A + side).Remove();
        else
            Xlsx.Shapes.Dml.Put(properties, line, CellOrder);
    }

    /// <summary>
    /// Splits a cell, a merged one too, into rows and columns of the same size; its text stays in the first. Where the grid has no line at their edges it gets one, which the cells above, beneath and beside
    /// reach over; a line that is there already counts (measured: a cell merged of two by two split so again has the columns it had).
    /// </summary>
    /// <param name="heights">The rows' heights in points as they are drawn.</param>
    public void Split(int row, int column, int down, int across, double[] heights)
    {
        if (row < 0 || column < 0 || row >= Rows || column >= Columns)
            throw new ArgumentOutOfRangeException(nameof(row), $"The table has {Rows} rows and {Columns} columns.");
        if (down < 1 || across < 1 || Rows + down > Most || Columns + across > Most)
            throw new ArgumentOutOfRangeException(nameof(down), "A cell is split into one or more rows and columns.");
        var cell = At(row, column);
        var tall = heights.ToList();
        var verticals = Lines(cell.Column, cell.Columns, across, c => Width(c), (at, part) =>
        {
            CutColumn(at, part);
        });
        cell = At(row, column);
        var horizontals = Lines(cell.Row, cell.Rows, down, r => tall[r], (at, part) =>
        {
            CutRow(at, part, tall);
        });
        cell = At(row, column);
        merged.Remove(cell);
        var model = cells[cell.Row][cell.Column];
        for (var i = 0; i < down; i++)
        {
            for (var k = 0; k < across; k++)
            {
                var piece = new GridCell(horizontals[i], verticals[k], horizontals[i + 1] - horizontals[i], verticals[k + 1] - verticals[k]);
                if (piece.IsMerged)
                    merged.Add(piece);
                if (i > 0 || k > 0)
                    cells[piece.Row][piece.Column] = Alike(model);
            }
        }
        Collapse();
    }

    /// <summary>The lines of the grid that part a stretch of it evenly, those it has or new ones: from its begin to its end.</summary>
    static List<int> Lines(int start, int length, int parts, Func<int, double> size, Action<int, double> cut)
    {
        // Lines closer than half a point are one (not measured).
        const double Close = 0.5;
        var whole = Enumerable.Range(start, length).Sum(size);
        var lines = new List<int> { start };
        var at = start;
        var (end, passed) = (start + length, 0.0);
        for (var i = 1; i < parts; i++)
        {
            var wanted = whole * i / parts;
            while (at < end && passed + size(at) < wanted - Close)
                passed += size(at++);
            if (at < end && Math.Abs(passed + size(at) - wanted) <= Close && at + 1 < end)
                passed += size(at++);
            else if (at == lines[^1] || Math.Abs(passed - wanted) > Close)
            {
                cut(at, wanted - passed);
                passed += size(at++);
                end++;
            }
            lines.Add(at);
        }
        lines.Add(end);
        return lines;
    }

    /// <summary>Cuts a column in two, its first part so wide; its cells reach over both.</summary>
    void CutColumn(int column, double part)
    {
        var rest = Math.Max(0, Width(column) - part);
        var made = Alike(columns[column], ColumnExtension, "colId", columns);
        for (var r = 0; r < Rows; r++)
        {
            if (At(r, column) is { IsMerged: false } single)
                merged.Add(single with { Columns = 2 });
            else if (At(r, column) is var cell && cell.Row == r)
            {
                merged.Remove(cell);
                merged.Add(cell with { Columns = cell.Columns + 1 });
            }
        }
        Replace(m => m.Column > column ? m with { Column = m.Column + 1 } : m);
        foreach (var row in cells)
            row.Insert(column + 1, Empty());
        columns.Insert(column + 1, made);
        SetWidth(column, part);
        SetWidth(column + 1, rest);
    }

    /// <summary>Cuts a row in two, its first part so high; its cells reach over both.</summary>
    void CutRow(int row, double part, List<double> tall)
    {
        var rest = Math.Max(0, tall[row] - part);
        var made = Alike(rows[row], RowExtension, "rowId", rows);
        for (var c = 0; c < Columns; c++)
        {
            if (At(row, c) is { IsMerged: false } single)
                merged.Add(single with { Rows = 2 });
            else if (At(row, c) is var cell && cell.Column == c)
            {
                merged.Remove(cell);
                merged.Add(cell with { Rows = cell.Rows + 1 });
            }
        }
        Replace(m => m.Row > row ? m with { Row = m.Row + 1 } : m);
        cells.Insert(row + 1, [.. columns.Select(_ => Empty())]);
        rows.Insert(row + 1, made);
        tall[row] = part;
        tall.Insert(row + 1, rest);
        SetHeight(row, part);
        SetHeight(row + 1, rest);
    }

    /// <summary>Takes rows and columns away in which no cell begins; those before them get their room.</summary>
    void Collapse()
    {
        for (var c = Columns - 1; c > 0; c--)
        {
            if (!Enumerable.Range(0, Rows).All(r => At(r, c).Column < c))
                continue;
            SetWidth(c - 1, Width(c - 1) + Width(c));
            Replace(m => m.Column >= c ? m with { Column = m.Column - 1 } : m.Right > c ? m with { Columns = m.Columns - 1 } : m);
            columns.RemoveAt(c);
            cells.ForEach(r => r.RemoveAt(c));
        }
        for (var r = Rows - 1; r > 0; r--)
        {
            if (!Enumerable.Range(0, Columns).All(c => At(r, c).Row < r))
                continue;
            SetHeight(r - 1, Height(r - 1) + Height(r));
            Replace(m => m.Row >= r ? m with { Row = m.Row - 1 } : m.Bottom > r ? m with { Rows = m.Rows - 1 } : m);
            rows.RemoveAt(r);
            cells.RemoveAt(r);
        }
    }

    // ---- Written

    static void Arrange(XElement parent, string name, IReadOnlyList<XElement> wanted)
    {
        if (parent.Elements(A + name).SequenceEqual(wanted))
            return;
        var before = parent.Elements(A + name).FirstOrDefault()?.ElementsBeforeSelf().LastOrDefault() ?? (parent.Element(A + name) == null ? parent.Elements().LastOrDefault(e => e.Name.LocalName != "extLst") : null);
        parent.Elements(A + name).ToList().ForEach(e => e.Remove());
        foreach (var element in wanted)
        {
            if (element.Parent != null)
                element.Remove();
            if (before == null)
                parent.AddFirst(element);
            else
                before.AddAfterSelf(element);
            before = element;
        }
    }

    /// <summary>Writes the grid into the table: its columns, rows and cells in their order, and which are merged.</summary>
    public void Write()
    {
        Arrange(columnList, "gridCol", columns);
        Arrange(table, "tr", rows);
        for (var r = 0; r < Rows; r++)
        {
            Arrange(rows[r], "tc", cells[r]);
            for (var c = 0; c < Columns; c++)
            {
                var cell = At(r, c);
                Say(cells[r][c], "rowSpan", cell.Rows > 1 && cell.Row == r ? cell.Rows : null);
                Say(cells[r][c], "gridSpan", cell.Columns > 1 && cell.Column == c ? cell.Columns : null);
                Say(cells[r][c], "hMerge", cell.Column < c ? 1 : null);
                Say(cells[r][c], "vMerge", cell.Row < r ? 1 : null);
            }
        }
        static void Say(XElement cell, string name, int? value)
        {
            // What is said already stays in its own words.
            var spans = name is "rowSpan" or "gridSpan";
            if ((value ?? (spans ? 1 : 0)) != (spans ? cell.Int(name) ?? 1 : cell.Bool(name) == true ? 1 : 0))
                cell.SetAttributeValue(name, value);
        }
    }
}
