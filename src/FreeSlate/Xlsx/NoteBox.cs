using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>Which way the lines of text in the box of a note run.</summary>
public enum NoteDirection
{
    Across,
    /// <summary>Turned to the left: from below upwards, one line right of the other.</summary>
    Upward,
    /// <summary>Turned to the right: from above downwards, one line left of the other.</summary>
    Downward,
    /// <summary>Downwards, with the letters of East Asia upright.</summary>
    DownwardEastAsian,
    /// <summary>One upright letter below the other.</summary>
    Stacked,
    /// <summary>Across, with the letters of East Asia turned.</summary>
    AcrossEastAsian,
}

/// <summary>
/// The box a note's text stands in (<see cref="Worksheet.NoteBox(int, int)"/>): where it lies over the sheet, how large it is, how it is filled and outlined and how the text stands in it.
/// Lengths are points; the file keeps places in whole pixels (measured). What is read is as it is now; what is set can be undone as every change of the sheet.
/// </summary>
public sealed partial class NoteBox
{
    const long Pixel = 9525;
    static readonly XNamespace V = LegacyDrawing.V, O = LegacyDrawing.O;

    internal NoteBox(Worksheet sheet, CellRef cell) => (Sheet, Cell) = (sheet, cell);

    public Worksheet Sheet { get; }

    /// <summary>The cell the note is at.</summary>
    public CellRef Cell { get; }

    /// <summary>The shape of a cell's note in the sheet's old drawing; null for a cell without one.</summary>
    internal static LegacyShape? Find(Worksheet sheet, CellRef cell)
    {
        var (row, column) = (cell.Row.ToString(CultureInfo.InvariantCulture), cell.Column.ToString(CultureInfo.InvariantCulture));
        return LegacyDrawing.Of(sheet)?.Shapes.FirstOrDefault(s => s.Type == "Note" && s.Element != null && s.Field("Row") == row && s.Field("Column") == column);
    }

    LegacyShape Shape => Find(Sheet, Cell) ?? throw new InvalidOperationException($"The cell {Cell} has no note.");

    void Change(Action<LegacyShape> change)
    {
        Sheet.Formattable("objects");
        var shape = Shape;
        change(shape);
        shape.Drawing.Write();
        Sheet.Touch();
    }

    // ---- Place

    /// <summary>The number the box has among the shapes of the sheet's old drawing, from 1 on.</summary>
    public int Number => Shape.Id % LegacyDrawing.Block;

    public double Left { get => Bounds.Left; set => Place(value, Bounds.Top, Bounds.Width, Bounds.Height); }

    public double Top { get => Bounds.Top; set => Place(Bounds.Left, value, Bounds.Width, Bounds.Height); }

    public double Width { get => Bounds.Width; set => Place(Bounds.Left, Bounds.Top, value, Bounds.Height); }

    public double Height { get => Bounds.Height; set => Place(Bounds.Left, Bounds.Top, Bounds.Width, value); }

    (double Left, double Top, double Width, double Height) Bounds
    {
        get
        {
            var ((left, top), (right, bottom)) = Corners(Shape);
            return (left / 12700.0, top / 12700.0, (right - left) / 12700.0, (bottom - top) / 12700.0);
        }
    }

    ((long X, long Y), (long X, long Y)) Corners(LegacyShape shape)
    {
        var numbers = (shape.Field("Anchor") ?? "").Split(',').Select(t => int.TryParse(t, NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) ? Math.Max(0, n) : 0).ToArray();
        if (numbers.Length != 8)
            return default;
        var geometry = new DrawingEdits.Geometry(Sheet);
        return (geometry.Place((Math.Min(numbers[0], Grid.Columns - 1), numbers[1] * Pixel, Math.Min(numbers[2], Grid.Rows - 1), numbers[3] * Pixel)),
            geometry.Place((Math.Min(numbers[4], Grid.Columns - 1), numbers[5] * Pixel, Math.Min(numbers[6], Grid.Rows - 1), numbers[7] * Pixel)));
    }

    /// <summary>The cells the box lies over, from the one under its first corner to the one under its last.</summary>
    public RangeRef Covered
    {
        get
        {
            var numbers = (Shape.Field("Anchor") ?? "").Split(',').Select(t => int.TryParse(t, NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) ? Math.Max(0, n) : 0).ToArray();
            return numbers.Length != 8 ? new RangeRef(Cell) : new RangeRef(Math.Min(numbers[2], Grid.Rows - 1), Math.Min(numbers[0], Grid.Columns - 1),
                Math.Clamp(numbers[6], numbers[2], Grid.Rows - 1), Math.Clamp(numbers[4], numbers[0], Grid.Columns - 1));
        }
    }

    /// <summary>Moves the box and gives it a size, never left of the sheet or above it. One of another size than its text wants fits that no longer (measured).</summary>
    public void Place(double left, double top, double width, double height)
    {
        var fitted = FitsText;
        var before = Bounds;
        Put(left, top, width, height);
        if (fitted && Bounds is var now && (now.Width != before.Width || now.Height != before.Height))
            Change(shape => Say(shape, "mso-fit-shape-to-text", null));
    }

    /// <summary>Gives a box that fits its text the size that text wants now.</summary>
    internal void Refit()
    {
        if (FitsText && ScreenPainter.FittedNote(Sheet, Cell) is var (width, height) && Bounds is var now && (now.Width != width || now.Height != height))
            Put(now.Left, now.Top, width, height);
    }

    void Put(double left, double top, double width, double height)
    {
        if (!double.IsFinite(left) || !double.IsFinite(top) || !double.IsFinite(width) || !double.IsFinite(height))
            throw new ArgumentOutOfRangeException(nameof(left), "A place on a sheet is told by numbers.");
        static long Whole(double points, double least) => (long)Math.Round(Math.Clamp(points, least, 1e6) * 12700 / Pixel, MidpointRounding.AwayFromZero) * Pixel;
        Change(shape =>
        {
            var geometry = new DrawingEdits.Geometry(Sheet);
            var (x, y) = (Whole(left, 0), Whole(top, 0));
            var (wide, high) = (Whole(width, 0.75), Whole(height, 0.75));
            var (from, to) = (geometry.Marker(x, y), geometry.Marker(x + wide, y + high));
            long[] numbers = [from.Column, from.ColumnOffset / Pixel, from.Row, from.RowOffset / Pixel, to.Column, to.ColumnOffset / Pixel, to.Row, to.RowOffset / Pixel];
            shape.Set("Anchor", string.Join(", ", numbers.Select(n => n.ToString(CultureInfo.InvariantCulture))));
            foreach (var (name, emu) in new[] { ("margin-left", x), ("margin-top", y), ("width", wide), ("height", high) })
                shape.Style(name, Points(emu / 12700.0));
        });
    }

    static string Points(double points) => points.ToString("0.##", CultureInfo.InvariantCulture) + "pt";

    /// <summary>What becomes of the box when the cells below it are moved or get other sizes. A new one stays where it is (measured).</summary>
    public DrawingPlacement Placement
    {
        get => Shape is var shape && shape.Flag("MoveWithCells", false) ? DrawingPlacement.Fixed : shape.Flag("SizeWithCells", false) ? DrawingPlacement.Move : DrawingPlacement.MoveAndSize;
        set => Change(shape =>
        {
            shape.Set("MoveWithCells", value == DrawingPlacement.Fixed ? [""] : null);
            shape.Set("SizeWithCells", value == DrawingPlacement.MoveAndSize ? null : [""]);
        });
    }

    /// <summary>Whether the box is printed where the sheet prints notes as it shows them.</summary>
    public bool Prints
    {
        get => Shape.Flag("PrintObject", true);
        set => Change(shape => shape.Set("PrintObject", value ? null : ["False"]));
    }

    /// <summary>Lays the box over those of all other notes; notes lie over all other objects of the sheet.</summary>
    public void BringToFront() => Order(int.MaxValue);

    /// <summary>Lays the box under those of all other notes.</summary>
    public void SendToBack() => Order(int.MinValue);

    /// <summary>The boxes of a sheet's notes from the one furthest behind on, which is the order Excel counts them in (measured).</summary>
    internal static List<LegacyShape> Ordered(Worksheet sheet) => LegacyDrawing.Of(sheet) is not { } drawing ? []
        : LegacyDrawing.InOrder(drawing.Shapes.Where(s => s.Type == "Note" && s.Element != null), s => s.Style("z-index"));

    /// <summary>Moves the box so many places forward, or backward, as far as there are others.</summary>
    internal void Order(int places) => Change(shape =>
    {
        var order = Ordered(Sheet);
        var at = order.IndexOf(shape);
        order.RemoveAt(at);
        order.Insert((int)Math.Clamp((long)at + places, 0, order.Count), shape);
        for (var i = 0; i < order.Count; i++)
            order[i].Style("z-index", (i + 1).ToString(CultureInfo.InvariantCulture));
    });

    // ---- What it is called

    /// <summary>The name of the box: the one it was given, or its kind and its number ("Comment 1").</summary>
    public string Name
    {
        get => Shape is var shape && shape.Name is { } name ? name : "Comment " + (shape.Id % LegacyDrawing.Block).ToString(CultureInfo.InvariantCulture);
        set
        {
            ArgumentException.ThrowIfNullOrEmpty(value);
            Change(shape =>
            {
                var id = "_x0000_s" + shape.Id.ToString(CultureInfo.InvariantCulture);
                shape.Put("id", XmlConvert.EncodeLocalName(value));
                shape.Put(O + "spid", id);
            });
        }
    }

    /// <summary>What a screen reader reads for the box; null where nothing is said.</summary>
    public string? Description
    {
        get => (string?)Shape.Element!.Attribute("alt");
        set => Change(shape => shape.Put("alt", value));
    }

    /// <summary>Whether the box is locked where the sheet's objects are protected.</summary>
    public bool Locked
    {
        get => Shape.Flag("Locked", true);
        set => Change(shape => shape.Set("Locked", value ? null : ["False"]));
    }

    /// <summary>
    /// Whether the box itself is drawn. (Whether it always shows and not only under the pointer is <see cref="CellNote.Visible"/>; both are apart, measured with Shape.Visible and Comment.Visible.)
    /// </summary>
    public bool Drawn
    {
        get => !string.Equals(Shape.Style("visibility"), "hidden", StringComparison.OrdinalIgnoreCase);
        set => Change(shape => shape.Style("visibility", value ? "visible" : "hidden"));
    }

    // ---- Its text

    static XElement? Words(LegacyShape shape) => shape.Element!.Elements(V + "textbox").FirstOrDefault();

    static string? Said(LegacyShape shape, string property) => ((string?)Words(shape)?.Attribute("style"))?.Split(';').Select(p => p.Split(':', 2))
        .FirstOrDefault(p => p.Length == 2 && p[0].Trim().Equals(property, StringComparison.OrdinalIgnoreCase))?[1].Trim();

    /// <summary>Lets the style of the text say something, or nothing of it any more (null).</summary>
    static void Say(LegacyShape shape, string property, string? value)
    {
        if (Words(shape) is not { } words)
            return;
        var parts = ((string?)words.Attribute("style") ?? "").Split(';').Select(p => p.Trim()).Where(p => p.Length > 0 && !p.Split(':')[0].Trim().Equals(property, StringComparison.OrdinalIgnoreCase)).ToList();
        if (value != null)
            parts.Add(property + ":" + value);
        words.SetAttributeValue("style", string.Join(";", parts));
        shape.Changed();
    }

    /// <summary>Whether the box is as large as its text, whatever that and the look of the box become. Giving it another size ends it.</summary>
    public bool FitsText
    {
        get => string.Equals(Said(Shape, "mso-fit-shape-to-text"), "t", StringComparison.OrdinalIgnoreCase);
        set
        {
            Change(shape => Say(shape, "mso-fit-shape-to-text", value ? "t" : null));
            Refit();
        }
    }

    /// <summary>What the text keeps from the edges of the box in points; null where that is left to Excel, as in a new one.</summary>
    public (double Left, double Top, double Right, double Bottom)? Margins
    {
        get => UsualMargins ? null : MarginsKept;
        set
        {
            if (value is var (left, top, right, bottom) && new[] { left, top, right, bottom }.Any(m => m is not (>= 0 and <= 169056)))
                throw new ArgumentOutOfRangeException(nameof(value), value, "A margin is not less than nothing.");
            Change(shape =>
            {
                shape.Put(O + "insetmode", value == null ? "auto" : null);
                if (value is { } margins)
                    Keep(shape, margins);
            });
            Refit();
        }
    }

    /// <summary>Whether Excel chooses what the text keeps from the edges, whatever the box says of it.</summary>
    internal bool UsualMargins
    {
        get => (string?)Shape.Element!.Attribute(O + "insetmode") == "auto";
        set => Change(shape => shape.Put(O + "insetmode", value ? "auto" : null));
    }

    /// <summary>What the box says of its margins, also where Excel does not go by it; 7.2 points at the sides, 3.6 above and below where it says nothing.</summary>
    internal (double Left, double Top, double Right, double Bottom) MarginsKept
    {
        get
        {
            var sides = ((string?)Words(Shape)?.Attribute("inset") ?? "").Split(',');
            double Side(int i, double usual) => i < sides.Length && sides[i].Trim() is { Length: > 0 } side && Docx.Vml.Length(side) is { } points ? points : usual;
            return (Side(0, 7.2), Side(1, 3.6), Side(2, 7.2), Side(3, 3.6));
        }
        set
        {
            Change(shape => Keep(shape, value));
            Refit();
        }
    }

    static void Keep(LegacyShape shape, (double Left, double Top, double Right, double Bottom) margins)
    {
        if (Words(shape) is not { } words)
            return;
        words.SetAttributeValue("inset", margins == (7.2, 3.6, 7.2, 3.6) ? null : string.Join(",", Points(margins.Left), Points(margins.Top), Points(margins.Right), Points(margins.Bottom)));
        shape.Changed();
    }

    /// <summary>Which way the lines of the text run.</summary>
    public NoteDirection Direction
    {
        get => (Said(Shape, "layout-flow"), Said(Shape, "mso-layout-flow-alt")) switch
        {
            (_, "bottom-to-top") => NoteDirection.Upward,
            (_, "top-to-bottom") => NoteDirection.Stacked,
            ("vertical", _) => NoteDirection.Downward,
            ("vertical-ideographic", _) => NoteDirection.DownwardEastAsian,
            ("horizontal-ideographic", _) => NoteDirection.AcrossEastAsian,
            _ => NoteDirection.Across,
        };
        set
        {
            var (flow, other) = value switch
            {
                NoteDirection.Across => (null, null),
                NoteDirection.Upward => ("vertical", "bottom-to-top"),
                NoteDirection.Downward => ("vertical", null),
                NoteDirection.DownwardEastAsian => ("vertical-ideographic", null),
                NoteDirection.Stacked => ("vertical", "top-to-bottom"),
                NoteDirection.AcrossEastAsian => ("horizontal-ideographic", (string?)null),
                _ => throw new ArgumentOutOfRangeException(nameof(value), value, "There is no such direction."),
            };
            Change(shape =>
            {
                Say(shape, "layout-flow", flow);
                Say(shape, "mso-layout-flow-alt", other);
            });
            Refit();
        }
    }

    public HorizontalAlignment HorizontalAlignment
    {
        get => Enum.TryParse<HorizontalAlignment>(Shape.Field("TextHAlign"), out var way) ? way : HorizontalAlignment.Left;
        set => Change(shape => shape.Set("TextHAlign", value is HorizontalAlignment.Left or HorizontalAlignment.General ? null : [value.ToString()]));
    }

    public VerticalAlignment VerticalAlignment
    {
        get => Enum.TryParse<VerticalAlignment>(Shape.Field("TextVAlign"), out var way) ? way : VerticalAlignment.Top;
        set => Change(shape => shape.Set("TextVAlign", value == VerticalAlignment.Top ? null : [value.ToString()]));
    }
}

public sealed partial class Worksheet
{
    /// <summary>The box of a cell's note, to be moved, resized and colored; null for a cell without a note.</summary>
    public NoteBox? NoteBox(int row, int column)
    {
        Check(row, column);
        return Xlsx.NoteBox.Find(this, new CellRef(row, column)) != null ? new NoteBox(this, new CellRef(row, column)) : null;
    }

    /// <inheritdoc cref="NoteBox(int, int)"/>
    public NoteBox? NoteBox(string cell) => CellRef.Parse(cell) is var place ? NoteBox(place.Row, place.Column) : null;
}
