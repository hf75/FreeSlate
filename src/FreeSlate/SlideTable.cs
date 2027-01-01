using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Pptx;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;
using ShapeLook = FreeSlate.Xlsx.ShapeLook;

namespace FreeSlate;

/// <summary>A line of a table on a slide: its width in points, its color (the text's where left out), how it is broken and made up.</summary>
public sealed record TableLine(double Width = 1, StyleColor? Color = null, LineDash Dash = LineDash.Solid, LineCompound Compound = LineCompound.Single)
{
    /// <summary>No line, whatever the table's style says.</summary>
    public static readonly TableLine None = new(0);
}

/// <summary>A style tables on slides can have: its id as files name it, and its English name.</summary>
public sealed record SlideTableStyle(string Id, string Name);

/// <summary>
/// A table on a slide (catalog: table.structure, table.cells, table.styles): its rows and columns, counted from 0, their heights and widths in points, its cells, merged ones among them, and its style. Every
/// change is a version of the presentation; what PowerPoint does was measured with its object model (PowerPoint 365).
/// </summary>
public sealed class SlideTable
{
    static readonly XNamespace A = Ns.A;

    readonly SlideShape shape;

    internal SlideTable(SlideShape shape) => this.shape = shape;

    /// <summary>The object on the slide that holds the table.</summary>
    public SlideShape Shape => shape;

    internal XElement Element => shape.TableElement ?? throw new InvalidOperationException("The object is no table.");

    internal TableGrid Grid => new(Element);

    /// <summary>Changes the table's grid and has its rows and its frame fit the texts.</summary>
    void Reshape(Action<TableGrid> change) => shape.Change(() =>
    {
        var grid = Grid;
        change(grid);
        grid.Write();
        Settle();
    });

    /// <summary>
    /// Has the frame be as large as the table, and the last row of each merged cell high enough for its text, as PowerPoint draws it (measured: four lines merged over two rows of 40 points make the second one
    /// 53.6 points high).
    /// </summary>
    internal void Settle()
    {
        if (shape.TableSizes is not var (columns, own, rows))
            return;
        var grid = Grid;
        for (var r = 0; r < rows.Length; r++)
        {
            if (rows[r] > own[r] + 0.01)
                grid.SetHeight(r, rows[r]);
        }
        shape.Extend(columns.Sum(), rows.Sum());
    }

    // ---- Rows and columns

    public int Rows => Grid.Rows;

    public int Columns => Grid.Columns;

    /// <summary>The heights of the rows in points as the table is drawn: at least as high as their texts need.</summary>
    public IReadOnlyList<double> RowHeights => shape.TableSizes?.Rows ?? [];

    /// <summary>The widths of the columns in points.</summary>
    public IReadOnlyList<double> ColumnWidths => Grid is var grid ? [.. Enumerable.Range(0, grid.Columns).Select(grid.Width)] : [];

    static void Size(double points)
    {
        if (!(points is >= 0 and <= 169000))
            throw new ArgumentOutOfRangeException(nameof(points), points, "A row or a column is 0 to 169000 points high or wide.");
    }

    /// <summary>Says how high a row is at least, in points; its texts make it higher.</summary>
    public void SetRowHeight(int row, double height)
    {
        Size(height);
        Reshape(g => g.SetHeight(Within(row, g.Rows, "rows"), height));
    }

    /// <summary>Makes a column so many points wide; the others stay as they are, the table gets wider or narrower.</summary>
    public void SetColumnWidth(int column, double width)
    {
        Size(width);
        Reshape(g => g.SetWidth(Within(column, g.Columns, "columns"), width));
    }

    static int Within(int at, int count, string line) => at >= 0 && at < count ? at : throw new ArgumentOutOfRangeException(nameof(at), at, $"The table has {count} {line}.");

    /// <summary>Puts rows before a row, or at the end where this is their number. They are as high and look as the one they come before, at the end as the last one, or as another one; a cell merged over the place gets longer.</summary>
    /// <param name="like">The row the new ones are like, if not the one they come before.</param>
    public void AddRows(int at, int count = 1, int? like = null) => Reshape(g => g.AddRows(at, count, like));

    /// <summary>
    /// Puts columns before a column, or at the end where this is their number, that look as the one they come before, at the end as the last one, or as another one. The table stays as wide as it was: all columns get
    /// narrower alike.
    /// </summary>
    /// <param name="like">The column the new ones are like, if not the one they come before.</param>
    public void AddColumns(int at, int count = 1, int? like = null) => Reshape(g => g.AddColumns(at, count, like));

    /// <summary>Takes rows away with their texts; a merged cell gets shorter, and loses its text with its first row, as in PowerPoint.</summary>
    /// <exception cref="InvalidOperationException">All rows are to go: the table is deleted as a shape.</exception>
    public void RemoveRows(int at, int count = 1) => Reshape(g => g.RemoveRows(at, count));

    /// <summary>Takes columns away with their texts; the others keep their widths.</summary>
    /// <exception cref="InvalidOperationException">All columns are to go: the table is deleted as a shape.</exception>
    public void RemoveColumns(int at, int count = 1) => Reshape(g => g.RemoveColumns(at, count));

    /// <summary>Moves rows before another one, or to the end; both are counted as they stand before.</summary>
    /// <exception cref="InvalidOperationException">A merged cell holds rows that move and others.</exception>
    public void MoveRows(int from, int count, int before) => Reshape(g => g.MoveRows(from, count, before));

    /// <summary>Moves columns before another one, or to the end; both are counted as they stand before.</summary>
    /// <exception cref="InvalidOperationException">A merged cell holds columns that move and others.</exception>
    public void MoveColumns(int from, int count, int before) => Reshape(g => g.MoveColumns(from, count, before));

    /// <summary>Makes all rows as high as they are on average, as PowerPoint's button "Distribute Rows" does.</summary>
    public void DistributeRows() => Reshape(g =>
    {
        var heights = RowHeights;
        for (var r = 0; r < g.Rows; r++)
            g.SetHeight(r, heights.Average());
    });

    /// <summary>Makes all columns as wide as they are on average.</summary>
    public void DistributeColumns() => Reshape(g =>
    {
        var width = Enumerable.Range(0, g.Columns).Average(g.Width);
        for (var c = 0; c < g.Columns; c++)
            g.SetWidth(c, width);
    });

    /// <summary>Makes the whole table as wide and as high as this, its columns and rows in their proportions.</summary>
    internal void Resize(double width, double height) => Reshape(g =>
    {
        var (wide, heights) = (Enumerable.Range(0, g.Columns).Sum(g.Width), RowHeights);
        if (wide > 0)
            g.Scale(width / wide);
        if (heights.Sum() is > 0 and var high && Math.Abs(high - height) > 0.005)
        {
            for (var r = 0; r < g.Rows; r++)
                g.SetHeight(r, heights[r] * height / high);
        }
    });

    // ---- Cells

    /// <summary>The cell that covers a place; of a merged one the same for all its places.</summary>
    public SlideCell this[int row, int column]
    {
        get
        {
            var grid = Grid;
            var cell = grid.At(Within(row, grid.Rows, "rows"), Within(column, grid.Columns, "columns"));
            return new SlideCell(this, cell.Row, cell.Column);
        }
    }

    /// <summary>The cells in reading order, a merged one once.</summary>
    public IReadOnlyList<SlideCell> Cells => [.. Grid.All.Select(c => new SlideCell(this, c.Row, c.Column))];

    /// <summary>
    /// Merges the cells of a rectangle into one, which holds their texts one after the other and looks as the first. Rows and columns in which no cell begins any more go; the table keeps its size.
    /// </summary>
    /// <exception cref="InvalidOperationException">A merged cell reaches out of the rectangle.</exception>
    public SlideCell Merge(int row, int column, int rows, int columns)
    {
        Reshape(g => g.Merge(row, column, rows, columns));
        return this[row, column];
    }

    /// <summary>Merges the cells of several rectangles, whose places are those before the first is merged.</summary>
    internal void Merge(IReadOnlyList<GridCell> several)
    {
        if (several.Count > 0)
            Reshape(g => g.Merge(several));
    }

    /// <summary>Splits a cell, a merged one too, into so many rows and columns of the same size; its text stays in the first. The other cells beside, above and beneath reach over the new lines.</summary>
    public void Split(int row, int column, int rows, int columns) => Reshape(g => g.Split(row, column, rows, columns, [.. RowHeights]));

    /// <summary>
    /// Gives lines to the cells of a rectangle: around it, between its cells, or both; null gives them back to the table's style. Beside a line between two cells both are told of it, as PowerPoint does. A merged
    /// cell that reaches out of the rectangle is meant whole.
    /// </summary>
    public void SetLines(int row, int column, int rows, int columns, CellLines which, TableLine? line)
    {
        shape.Change(() =>
        {
            var grid = Grid;
            var whole = new GridCell(row, column, rows, columns);
            if (row < 0 || column < 0 || rows < 1 || columns < 1 || whole.Bottom > grid.Rows || whole.Right > grid.Columns)
                throw new ArgumentOutOfRangeException(nameof(row), $"The table has {grid.Rows} rows and {grid.Columns} columns.");
            for (var grown = true; grown;)
            {
                grown = false;
                foreach (var cell in grid.All.Where(c => whole.Meets(c) && !whole.Holds(c)).ToList())
                {
                    var (top, left) = (Math.Min(whole.Row, cell.Row), Math.Min(whole.Column, cell.Column));
                    (whole, grown) = (new GridCell(top, left, Math.Max(whole.Bottom, cell.Bottom) - top, Math.Max(whole.Right, cell.Right) - left), true);
                }
            }
            for (var r = whole.Row; r < whole.Bottom; r++)
            {
                for (var c = whole.Column; c <= whole.Right; c++)
                {
                    if (which.HasFlag(c == whole.Column ? CellLines.Left : c == whole.Right ? CellLines.Right : CellLines.Upright) && !(c > 0 && c < grid.Columns && grid.At(r, c - 1) == grid.At(r, c)))
                        Edge(grid, c > 0 ? grid.At(r, c - 1) : null, "lnR", c < grid.Columns ? grid.At(r, c) : null, "lnL", cell => cell.Row == r, line);
                }
            }
            for (var c = whole.Column; c < whole.Right; c++)
            {
                for (var r = whole.Row; r <= whole.Bottom; r++)
                {
                    if (which.HasFlag(r == whole.Row ? CellLines.Top : r == whole.Bottom ? CellLines.Bottom : CellLines.Across) && !(r > 0 && r < grid.Rows && grid.At(r - 1, c) == grid.At(r, c)))
                        Edge(grid, r > 0 ? grid.At(r - 1, c) : null, "lnB", r < grid.Rows ? grid.At(r, c) : null, "lnT", cell => cell.Column == c, line);
                }
            }

            // A merged cell tells its line where it begins; where it goes on, the cell beside it does.
            static void Edge(TableGrid grid, GridCell? before, string own, GridCell? after, string next, Func<GridCell, bool> begins, TableLine? line)
            {
                if (before is { } first && begins(first))
                    TableGrid.Said(grid[first.Row, first.Column], Markup(line, own), own);
                if (after is { } second && begins(second))
                    TableGrid.Said(grid[second.Row, second.Column], Markup(line, next), next);
            }
        });
    }

    static readonly string[] Dashes = ["solid", "sysDot", "sysDash", "dash", "dashDot", "lgDash", "lgDashDot", "lgDashDotDot"], Compounds = ["sng", "dbl", "thinThick", "thickThin", "tri"];

    internal static XElement? Markup(TableLine? line, string name)
    {
        if (line == null)
            return null;
        if (!(line.Width is >= 0 and <= 1584))
            throw new ArgumentOutOfRangeException(nameof(line), line.Width, "A line is 0 to 1584 points wide.");
        if (line.Width == 0)
            return new XElement(A + name, new XAttribute("w", 12700), new XAttribute("cmpd", "sng"), new XElement(A + "noFill"));
        return new XElement(A + name, new XAttribute("w", Dml.Text(line.Width * 12700)), new XAttribute("cap", "flat"), new XAttribute("cmpd", Compounds[(int)line.Compound]), new XAttribute("algn", "ctr"),
            ShapeColors.Fill(line.Color ?? StyleColor.FromTheme(1)), new XElement(A + "prstDash", new XAttribute("val", Dashes[(int)line.Dash])), new XElement(A + "round"),
            new XElement(A + "headEnd", new XAttribute("type", "none"), new XAttribute("w", "med"), new XAttribute("len", "med")),
            new XElement(A + "tailEnd", new XAttribute("type", "none"), new XAttribute("w", "med"), new XAttribute("len", "med")));
    }

    internal static TableLine? Read(XElement? line)
    {
        if (line == null)
            return null;
        if (line.Element(A + "noFill") != null)
            return TableLine.None;
        var dash = (string?)line.Element(A + "prstDash")?.Attribute("val") switch { "dot" => 2, "sysDashDot" => 4, "sysDashDotDot" => 7, var said => Math.Max(0, Array.IndexOf(Dashes, said)) };
        return new TableLine(Dml.Number(line, "w", 12700) / 12700, line.Element(A + "solidFill") is { } fill ? ShapeColors.Read(fill) : null, (LineDash)dash, (LineCompound)Math.Max(0, Array.IndexOf(Compounds, (string?)line.Attribute("cmpd"))));
    }

    // ---- The style

    XElement? Properties => Element.Element(A + "tblPr");

    void Say(Action<XElement> change, bool settles = true) => shape.Change(() =>
    {
        var table = Element;
        var properties = table.Element(A + "tblPr");
        if (properties == null)
            table.AddFirst(properties = new XElement(A + "tblPr"));
        change(properties);
        if (settles)
            Settle();
    });

    bool Option(string name) => Properties.Bool(name) ?? false;

    void Option(string name, bool value) => Say(p =>
    {
        if (value != (p.Bool(name) ?? false))
            p.SetAttributeValue(name, value ? "1" : null);
    });

    /// <summary>Whether the first row looks as the head of the table.</summary>
    public bool HeaderRow { get => Option("firstRow"); set => Option("firstRow", value); }

    /// <summary>Whether the last row looks as a sum of the others.</summary>
    public bool TotalRow { get => Option("lastRow"); set => Option("lastRow", value); }

    /// <summary>Whether every second row looks different.</summary>
    public bool BandedRows { get => Option("bandRow"); set => Option("bandRow", value); }

    /// <summary>Whether the first column looks different from the others.</summary>
    public bool FirstColumn { get => Option("firstCol"); set => Option("firstCol", value); }

    public bool LastColumn { get => Option("lastCol"); set => Option("lastCol", value); }

    /// <summary>Whether every second column looks different.</summary>
    public bool BandedColumns { get => Option("bandCol"); set => Option("bandCol", value); }

    /// <summary>Whether the first column stands at the right, as in Arabic and Hebrew.</summary>
    public bool RightToLeft { get => Option("rtl"); set => Option("rtl", value); }

    /// <summary>The styles of PowerPoint's gallery.</summary>
    public static IReadOnlyList<SlideTableStyle> Styles => BuiltInTableStyles.All;

    /// <summary>The table's style. One the gallery does not have is drawn as "No Style, Table Grid", by PowerPoint too.</summary>
    public SlideTableStyle Style
    {
        get
        {
            var id = Properties?.Element(A + "tableStyleId")?.Value.Trim() ?? BuiltInTableStyles.TableGrid;
            return Styles.FirstOrDefault(s => s.Id.Equals(id, StringComparison.OrdinalIgnoreCase)) ?? new SlideTableStyle(id, shape.Document.TableStyleName(id) ?? "");
        }
    }

    /// <summary>
    /// Gives the table a style of the gallery, by its English name ("Medium Style 2 - Accent 1") or its id. What the cells say of their fills and lines themselves goes, and the table's own fill, as in PowerPoint;
    /// margins, the texts' look and the options (<see cref="HeaderRow"/> and the others) stay.
    /// </summary>
    /// <param name="keepLooks">Whether the cells keep their fills and lines, too.</param>
    /// <exception cref="ArgumentException">There is no such style.</exception>
    public void SetStyle(string style, bool keepLooks = false)
    {
        ArgumentNullException.ThrowIfNull(style);
        var known = Styles.FirstOrDefault(s => s.Id.Equals(style, StringComparison.OrdinalIgnoreCase) || s.Name.Equals(style, StringComparison.OrdinalIgnoreCase)) ?? throw new ArgumentException($"There is no table style '{style}'.", nameof(style));
        shape.Document.Edited(edit =>
        {
            Say(properties =>
            {
                properties.Elements(A + "tableStyleId").Remove();
                properties.Elements(A + "tableStyle").Remove();
                var said = new XElement(A + "tableStyleId", known.Id);
                if (properties.Element(A + "extLst") is { } more)
                    more.AddBeforeSelf(said);
                else
                    properties.Add(said);
                if (keepLooks)
                    return;
                Dml.Fill(properties)?.Remove();
                foreach (var cell in Element.Elements(A + "tr").Elements(A + "tc").Select(c => c.Element(A + "tcPr")).OfType<XElement>())
                    cell.Elements().Where(e => Dml.IsFill(e) || e.Name.LocalName.StartsWith("ln", StringComparison.Ordinal) || e.Name.LocalName == "cell3D").Remove();
            });
            shape.Document.Describe(edit, known.Id);
        });
    }

    /// <summary>The color behind the cells, seen through those without a fill; null for none, or for a fill that is not one color.</summary>
    public StyleColor? Background
    {
        get => Properties?.Element(A + "solidFill") is { } fill ? ShapeColors.Read(fill) : null;
        set => Say(properties =>
        {
            Dml.Fill(properties)?.Remove();
            if (value is { } color)
                properties.AddFirst(ShapeColors.Fill(color));
        }, false);
    }
}

/// <summary>
/// A cell of a table on a slide, known by its row and column, counted from 0: when rows or columns come before it, it is another one. A merged cell is known by its first place.
/// </summary>
public sealed class SlideCell : IEquatable<SlideCell>
{
    static readonly XNamespace A = Ns.A;

    internal SlideCell(SlideTable table, int row, int column) => (Table, Row, Column) = (table, row, column);

    public SlideTable Table { get; }

    public int Row { get; }

    public int Column { get; }

    public bool Equals(SlideCell? other) => other != null && other.Table.Shape.Equals(Table.Shape) && (other.Row, other.Column) == (Row, Column);

    public override bool Equals(object? obj) => Equals(obj as SlideCell);

    public override int GetHashCode() => HashCode.Combine(Table.Shape, Row, Column);

    SlideShape Shape => Table.Shape;

    XElement Element => Table.Grid is var grid && Row < grid.Rows && Column < grid.Columns ? grid[Row, Column] : throw new InvalidOperationException("The table has no such cell any more.");

    /// <summary>Changes the cell's element in the slide; a cell a damaged row leaves out is written first.</summary>
    void Change(Action<XElement> change, bool settles = false) => Shape.Change(() =>
    {
        var cell = Element;
        if (cell.Parent == null)
        {
            Table.Grid.Write();
            cell = Element;
        }
        change(cell);
        if (settles)
            Table.Settle();
    });

    /// <summary>How many rows and columns the cell covers: one of each where it is not merged.</summary>
    public (int Rows, int Columns) Span => Table.Grid.At(Row, Column) is var cell ? (cell.Rows, cell.Columns) : default;

    // ---- Its text

    /// <summary>The cell's text, its paragraphs with "\n" between them, line breaks within one as "\v". A text set anew looks throughout as the first letters did.</summary>
    public string Text
    {
        get => SlideWords.Read(Element.Element(A + "txBody"));
        set => Change(cell => SlideWords.WriteBody(Body(cell), value ?? ""), true);
    }

    static XElement Body(XElement cell)
    {
        if (cell.Element(A + "txBody") is { } body)
            return body;
        cell.AddFirst(body = new XElement(A + "txBody", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"), new XElement(A + "p")));
        return body;
    }

    /// <summary>The paragraphs of the cell by the ids the members of <see cref="PresentationDocument"/> that change text take.</summary>
    public IReadOnlyList<int> Paragraphs => Shape.Document.ParagraphsOf(Shape.Slide, Shape.Id, (Row, Column));

    /// <summary>Gives all letters of the cell a look (see <see cref="PresentationDocument.Format(int, int, int, TextFormatting)"/>).</summary>
    public void Format(TextFormatting format) => Texts(p => SlideEdits.Format(p, 0, SlideText.Of(p).Length, format));

    /// <summary>Gives all paragraphs of the cell a form (see <see cref="PresentationDocument.Format(int, ParagraphFormatting)"/>).</summary>
    public void Format(ParagraphFormatting format) => Texts(p => PresentationDocument.Form(p, format, format.ListLevel == null ? null : Shape.Document.LooksOf(Shape.Slide, Element)));

    void Texts(Action<XElement> change) => Change(cell => Body(cell).Elements(A + "p").ToList().ForEach(change), true);

    /// <summary>Has all of the cell's text lead somewhere, in the color it has.</summary>
    internal void Lead(SlideLink link) => Shape.Document.Edited(edit => Texts(p =>
    {
        if (SlideText.Of(p).Length is > 0 and var length)
        {
            SlideEdits.Letters(p, 0, length, letters =>
            {
                Dml.Put(letters, link.Write("hlinkClick", Shape.Document, edit, Shape.Document.PartOf(Shape.Slide)), Dml.LetterOrder);
                SlideEdits.Colored(letters, true);
            });
        }
    }));

    // ---- Its room

    XElement? Properties => Element.Element(A + "tcPr");

    void Say(string name, string? value, bool settles = true) => Change(cell => TableGrid.PropertiesOf(cell).SetAttributeValue(name, value), settles);

    /// <summary>The space between the cell's edges and its text, in points; 7.2 at the sides and 3.6 above and beneath as long as nothing else is said.</summary>
    public (double Left, double Top, double Right, double Bottom) Margins
    {
        get => (Dml.Number(Properties, "marL", 91440) / 12700, Dml.Number(Properties, "marT", 45720) / 12700, Dml.Number(Properties, "marR", 91440) / 12700, Dml.Number(Properties, "marB", 45720) / 12700);
        set
        {
            if (new[] { value.Left, value.Top, value.Right, value.Bottom }.Any(v => !(v is >= 0 and <= 1584)))
                throw new ArgumentOutOfRangeException(nameof(value), "A margin is 0 to 1584 points.");
            Change(cell =>
            {
                var properties = TableGrid.PropertiesOf(cell);
                properties.SetAttributeValue("marL", Dml.Text(value.Left * 12700));
                properties.SetAttributeValue("marR", Dml.Text(value.Right * 12700));
                properties.SetAttributeValue("marT", Dml.Text(value.Top * 12700));
                properties.SetAttributeValue("marB", Dml.Text(value.Bottom * 12700));
            }, true);
        }
    }

    /// <summary>Whether the text stands at the top of the cell, in its middle or at the bottom.</summary>
    public TextAnchor Anchor
    {
        get => Properties.Str("anchor") switch { "ctr" => TextAnchor.Middle, "b" => TextAnchor.Bottom, _ => TextAnchor.Top };
        set => Say("anchor", value switch { TextAnchor.Middle => "ctr", TextAnchor.Bottom => "b", _ => null }, false);
    }

    /// <summary>Whether the text as a whole stands in the middle between the cell's left and right edge, its lines aligned with one another.</summary>
    public bool Centered
    {
        get => Properties.Bool("anchorCtr") ?? false;
        set => Say("anchorCtr", value ? "1" : null, false);
    }

    static readonly string[] Ways = ["horz", "vert", "vert270", "wordArtVert", "wordArtVertRtl", "eaVert", "mongolianVert"];

    /// <summary>Which way the lines run.</summary>
    public TextWay Way
    {
        get => (TextWay)Math.Max(0, Array.IndexOf(Ways, Properties.Str("vert")));
        set => Say("vert", value == TextWay.Horizontal ? null : Ways[(int)value]);
    }

    // ---- Its look

    ShapeLook Look => new(() => Element, "tcPr", change => Change(_ => change()), 12700, ["txBody", "tcPr", "extLst"]) { Home = () => (Shape.Home, Shape.Document.PartOf(Shape.Slide)) };

    /// <summary>The color of the cell; null where the table's style gives it, or for a gradient, a pattern or a picture.</summary>
    public StyleColor? Fill { get => Look.Fill; set => Look.Fill = value; }

    /// <summary>Whether the cell has a fill, its own or its style's; without one the table's background or the slide is seen.</summary>
    public bool Filled { get => Look.Filled; set => Look.Filled = value; }

    /// <summary>How far one sees through the cell's own fill, from 0 (not at all) to 1.</summary>
    /// <exception cref="InvalidOperationException">The cell has no fill of its own.</exception>
    public double Transparency { get => Look.Transparency; set => Look.Transparency = value; }

    /// <summary>The colors the cell is filled with one after the other; null for another fill.</summary>
    public GradientFill? Gradient { get => Look.Gradient; set => Look.Gradient = value; }

    /// <summary>The pattern the cell is filled with; null for another fill.</summary>
    public PatternFill? Pattern { get => Look.Pattern; set => Look.Pattern = value; }

    /// <summary>The picture the cell is filled with, as its file; null for another fill.</summary>
    public byte[]? Picture => Look.Picture;

    /// <summary>Fills the cell with a picture as large as it is.</summary>
    public void SetPicture(byte[] picture) => Look.SetPicture(picture);

    TableLine? Line(string side) => SlideTable.Read(Properties?.Element(A + side));

    /// <summary>The line at the left the cell says itself; null where its style or the cell beside it gives it.</summary>
    public TableLine? LeftLine => Line("lnL");

    public TableLine? TopLine => Line("lnT");

    public TableLine? RightLine => Line("lnR");

    public TableLine? BottomLine => Line("lnB");

    /// <summary>Gives the cell lines around it; null gives them back to the table's style (see <see cref="SlideTable.SetLines"/>).</summary>
    public void SetLines(CellLines which, TableLine? line)
    {
        var (rows, columns) = Span;
        Table.SetLines(Row, Column, rows, columns, which, line);
    }

    /// <summary>The line from the cell's upper left corner to its lower right one; null for none.</summary>
    public TableLine? FallingLine { get => Line("lnTlToBr"); set => Change(cell => TableGrid.Said(cell, SlideTable.Markup(value, "lnTlToBr"), "lnTlToBr")); }

    /// <summary>The line from the cell's lower left corner to its upper right one; null for none.</summary>
    public TableLine? RisingLine { get => Line("lnBlToTr"); set => Change(cell => TableGrid.Said(cell, SlideTable.Markup(value, "lnBlToTr"), "lnBlToTr")); }
}
