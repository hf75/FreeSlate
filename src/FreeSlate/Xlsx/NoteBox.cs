using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>
/// The box a note's text stands in (<see cref="Worksheet.NoteBox(int, int)"/>): where it lies over the sheet, how large it is, how it is filled and outlined and how the text stands in it.
/// Lengths are points; the file keeps places in whole pixels (measured). What is read is as it is now; what is set can be undone as every change of the sheet.
/// </summary>
public sealed class NoteBox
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

    /// <summary>Moves the box and gives it a size, never left of the sheet or above it.</summary>
    public void Place(double left, double top, double width, double height)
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

    // ---- Its look

    SheetNotes.Look Look => SheetNotes.LookOf(Shape.Element!);

    static string Hex(RgbColor color) => "#" + color.ToHex().TrimStart('#').ToLowerInvariant()[..6];

    /// <summary>A child of the shape with an attribute given or taken away; made where it says something new.</summary>
    static void Say(LegacyShape shape, string child, string attribute, string? value)
    {
        var element = shape.Element!.Elements(V + child).FirstOrDefault();
        if (element == null)
        {
            if (value == null)
                return;
            element = new XElement(V + child);
            if (child == "stroke" && shape.Element.Elements(V + "fill").LastOrDefault() is { } fill)
                fill.AddAfterSelf(element);
            else
                shape.Element.AddFirst(element);
        }
        if ((string?)element.Attribute(attribute) == value)
            return;
        element.SetAttributeValue(attribute, value);
        shape.Changed();
    }

    /// <summary>The color the box is filled with; null for one that is not filled.</summary>
    public RgbColor? Fill
    {
        get => Look.Fill;
        set => Change(shape =>
        {
            shape.Put("filled", value == null ? "f" : null);
            Say(shape, "fill", "on", null);
            if (value is not { } color)
                return;
            shape.Put("fillcolor", Hex(color));
            foreach (var name in new[] { "color", "type" })
                Say(shape, "fill", name, null);
        });
    }

    /// <summary>How much of what lies below shows through the fill, from 0 to 1.</summary>
    public double FillTransparency
    {
        get => 1 - Look.Opacity;
        set
        {
            if (value is not (>= 0 and <= 1))
                throw new ArgumentOutOfRangeException(nameof(value), value, "A part is between 0 and 1.");
            Change(shape => Say(shape, "fill", "opacity", value == 0 ? null : ((long)Math.Round((1 - value) * 65536)).ToString(CultureInfo.InvariantCulture) + "f"));
        }
    }

    /// <summary>The color of the outline; null for a box without one, to which no arrow leads either.</summary>
    public RgbColor? Line
    {
        get => Look.Line;
        set => Change(shape =>
        {
            shape.Put("stroked", value == null ? "f" : null);
            Say(shape, "stroke", "on", null);
            if (value is not { } color)
                return;
            shape.Put("strokecolor", Hex(color));
            Say(shape, "stroke", "color", null);
        });
    }

    /// <summary>How wide the outline is.</summary>
    public double LineWidth
    {
        get => Look.Weight;
        set
        {
            if (value is not (>= 0 and <= 1584))
                throw new ArgumentOutOfRangeException(nameof(value), value, "An outline is up to 1584 points wide.");
            Change(shape =>
            {
                shape.Put("strokeweight", Points(value));
                Say(shape, "stroke", "weight", null);
            });
        }
    }

    /// <summary>How the outline is broken, as DrawingML names it ("dash", "sysDot"); null for a solid one.</summary>
    public string? LineDash
    {
        get => Look.Dash;
        set => Change(shape => Say(shape, "stroke", "dashstyle", value switch
        {
            null or "solid" => null,
            "sysDash" => "shortdash",
            "sysDot" => "shortdot",
            "sysDashDot" => "shortdashdot",
            "sysDashDotDot" => "shortdashdotdot",
            "dot" => "dot",
            "dashDot" => "dashdot",
            "lgDash" => "longdash",
            "lgDashDot" => "longdashdot",
            "lgDashDotDot" => "longdashdotdot",
            _ => "dash",
        }));
    }

    public bool HasShadow
    {
        get => Look.Shadow != null;
        set => Change(shape =>
        {
            Say(shape, "shadow", "on", value ? "t" : "f");
            if (value && shape.Element!.Elements(V + "shadow").First().Attribute("color") is null or { Value: "none" or "none [81]" })
                Say(shape, "shadow", "color", "black");
        });
    }

    // ---- Its text

    static XElement? Words(LegacyShape shape) => shape.Element!.Elements(V + "textbox").FirstOrDefault();

    /// <summary>Whether the box is as large as its text. (It is so for whoever draws it; <see cref="Width"/> and <see cref="Height"/> stay what the file says.)</summary>
    public bool FitsText
    {
        get => (string?)Words(Shape)?.Attribute("style") is { } style && style.Replace(" ", "", StringComparison.Ordinal).Contains("mso-fit-shape-to-text:t", StringComparison.OrdinalIgnoreCase);
        set => Change(shape =>
        {
            if (Words(shape) is not { } words)
                return;
            var parts = ((string?)words.Attribute("style") ?? "").Split(';').Select(p => p.Trim()).Where(p => p.Length > 0 && !p.StartsWith("mso-fit-shape-to-text", StringComparison.OrdinalIgnoreCase)).ToList();
            if (value)
                parts.Add("mso-fit-shape-to-text:t");
            words.SetAttributeValue("style", string.Join(";", parts));
            shape.Changed();
        });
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
