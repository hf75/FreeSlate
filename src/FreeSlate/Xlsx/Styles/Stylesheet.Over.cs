using System.Xml.Linq;

namespace FreeSlate.Xlsx.Styles;

// Differential formats laid over cells' formats for good, as the formats of a pivot table's parts are when it is laid out.
public sealed partial class Stylesheet
{
    /// <summary>The lines a border names, whether it gives them a style or takes them away.</summary>
    static BorderSides Lines(XElement? border)
    {
        var sides = BorderSides.None;
        foreach (var edge in border?.Elements() ?? [])
        {
            sides |= edge.Name.LocalName switch
            {
                "left" or "start" => BorderSides.Left, "right" or "end" => BorderSides.Right, "top" => BorderSides.Top, "bottom" => BorderSides.Bottom,
                "vertical" => BorderSides.InsideVertical, "horizontal" => BorderSides.InsideHorizontal, "diagonal" => BorderSides.DiagonalDown | BorderSides.DiagonalUp, _ => BorderSides.None,
            };
        }
        return sides;
    }

    /// <summary>What an alignment and a protection name, as a change of a format.</summary>
    static FormatChange Named(XElement? alignment, XElement? protection)
    {
        var (all, guard) = (ReadAlignment(alignment), ReadProtection(protection));
        if (all == null && guard == null)
            return new FormatChange();
        bool Has(string name) => alignment!.Attribute(name) != null;
        var change = all == null ? new FormatChange() : new FormatChange
        {
            Horizontal = Has("horizontal") ? all.Horizontal : null, Vertical = Has("vertical") ? all.Vertical : null, WrapText = Has("wrapText") ? all.WrapText : null,
            ShrinkToFit = Has("shrinkToFit") ? all.ShrinkToFit : null, Indent = Has("indent") ? all.Indent : null,
            // The file counts the degrees below the line on from 90.
            TextRotation = Has("textRotation") ? all.TextRotation is > 90 and <= 180 ? 90 - all.TextRotation : all.TextRotation : null,
            ReadingOrder = Has("readingOrder") ? all.ReadingOrder : null, JustifyLastLine = Has("justifyLastLine") ? all.JustifyLastLine : null,
        };
        return guard == null ? change : change with
        {
            Locked = protection!.Attribute("locked") != null ? guard.Locked : null, FormulaHidden = protection.Attribute("hidden") != null ? guard.Hidden : null,
        };
    }

    /// <summary>
    /// The place of the cell format that is another one with a differential format laid over it: what that names takes the
    /// place of the cell's own (measured part by part, make p1 and p2). Lines around and between the cells of a range are
    /// told apart by the edges of the range the cell stands at.
    /// </summary>
    internal int EnsureOver(int index, DifferentialFormat format, BorderSides edges)
    {
        Begin();
        if ((uint)index >= (uint)cellFormats.Count)
            index = 0;
        var from = cellFormats[index];
        var change = format.Rest with
        {
            NumberFormat = format.NumberFormatCode is { Length: > 0 } code && Formats.NumberFormat.TryParse(code, out _) ? Meant(code) : null,
            FontName = format.Scheme is FontScheme.Major or FontScheme.Minor || format.FontName is not { Length: > 0 and <= 31 } ? null : format.FontName, FontScheme = format.Scheme, FontSize = format.FontSize is >= 1 and <= 409 ? format.FontSize : null,
            Bold = format.Bold, Italic = format.Italic, Strike = format.Strike, Underline = format.Underline, VerticalAlign = format.VerticalAlign, FontColor = format.FontColor,
            FontOutline = format.Outline, FontShadow = format.Shadow, FontCondense = format.Condense, FontExtend = format.Extend,
            Fill = format.Fill is { } fill ? Over(from.Fill, fill, format.NamesPattern) : null,
            Border = format.Border is { } border ? Over(from.Border, border, format.Lines, edges) : null,
        };
        var made = Make(from, change);
        return Ensure(index, made, from.QuotePrefix, from.NamedFormatIndex, from.Own | Differing(Of(from), made));
    }

    /// <summary>A fill over another one: a background without a pattern colors a cell that has none, and lies behind one that has.</summary>
    static CellFill Over(CellFill own, CellFill fill, bool pattern)
    {
        if (fill.Gradient != null)
            return fill;
        if (pattern && fill.Pattern == FillPattern.None)
            return CellFill.None;
        if (pattern ? fill.Pattern == FillPattern.Solid : own.Pattern is FillPattern.None or FillPattern.Solid)
            return fill.Background is { } ground ? CellFill.Solid(ground) : pattern && fill.Foreground is { } ink ? CellFill.Solid(ink) : own;
        return new CellFill
        {
            Pattern = pattern ? fill.Pattern : own.Pattern,
            Foreground = fill.Foreground ?? (own.Pattern is FillPattern.None or FillPattern.Solid ? null : own.Foreground),
            Background = fill.Background ?? (own.Pattern == FillPattern.Solid ? own.Foreground : own.Background),
        };
    }

    /// <summary>The number of a differential format that says what a change names and nothing else.</summary>
    /// <param name="lines">Lines around and between cells, in place of the change's border.</param>
    /// <param name="pattern">Whether a fill says that it is a solid one: where the cells are filled already Excel names the color alone.</param>
    /// <param name="whole">Whether the change is all that a style names: Excel then writes the fill's colors that no change names as well.</param>
    internal int AddDifferentialFormat(FormatChange change, XElement? lines, bool pattern, bool whole)
    {
        var content = Differential(change, this, named: true, lines ?? Lines(change.Border));
        if (!pattern)
            content = content.Replace("<patternFill patternType=\"solid\">", "<patternFill>", StringComparison.Ordinal);
        if (whole)
        {
            content = content.Replace("<patternFill patternType=\"solid\"><bgColor", "<patternFill patternType=\"solid\"><fgColor indexed=\"65\"/><bgColor", StringComparison.Ordinal)
                .Replace("<patternFill patternType=\"none\" />", "<patternFill patternType=\"none\"><fgColor indexed=\"64\"/><bgColor indexed=\"65\"/></patternFill>", StringComparison.Ordinal);
        }
        return AddDifferentialFormat(content);
    }

    /// <summary>A line for some sides of a range, as the border of a differential format; the sides alone where there is to be none.</summary>
    internal static XElement Lines(BorderSides sides, BorderEdge line)
    {
        var border = new XElement("border");
        // Lines on all sides of all cells are each cell's, as Excel writes them of Range.Borders.
        if ((sides & BorderSides.All) == BorderSides.All)
        {
            sides &= ~BorderSides.Inside;
            border.SetAttributeValue("outline", "0");
        }
        if ((sides & BorderSides.DiagonalUp) != 0 && line.Style != BorderStyle.None)
            border.SetAttributeValue("diagonalUp", "1");
        if ((sides & BorderSides.DiagonalDown) != 0 && line.Style != BorderStyle.None)
            border.SetAttributeValue("diagonalDown", "1");
        foreach (var (side, name) in SideNames)
        {
            if ((sides & side) != 0)
                border.Add(Side(name, line));
        }
        return border;
    }

    static XElement Side(string name, BorderEdge line) =>
        line.Style == BorderStyle.None ? new XElement(name) : new XElement(name, new XAttribute("style", LineName(line.Style)), Written("color", line.Color));

    /// <summary>The lines of a border, and on the sides it does not name those of an earlier format's.</summary>
    internal static XElement Joined(XElement lines, DifferentialFormat earlier)
    {
        var (border, own) = (new XElement("border", lines.Attributes()), earlier.Border!);
        foreach (var (side, name) in SideNames)
        {
            if (lines.Element(name) is { } given)
                border.Add(given);
            else if ((earlier.Lines & side) != 0 && side is not (BorderSides.DiagonalDown | BorderSides.DiagonalUp))
            {
                border.Add(Side(name, side switch
                {
                    BorderSides.Left => own.Left, BorderSides.Right => own.Right, BorderSides.Top => own.Top, BorderSides.Bottom => own.Bottom,
                    BorderSides.InsideVertical => own.Vertical, _ => own.Horizontal,
                }));
            }
        }
        return border;
    }

    /// <summary>Whether a differential format names nothing but lines.</summary>
    internal static bool NamesLinesOnly(DifferentialFormat format) => format.Border != null && ChangeOver(format) with { Border = null } is { Parts: FormatParts.None };

    /// <summary>The place of the cell format that looks like another one and is based on no named style but Normal.</summary>
    internal int Unnamed(int index)
    {
        Begin();
        if ((uint)index >= (uint)cellFormats.Count)
            return 0;
        var normal = NamedStyles.FirstOrDefault(s => s.BuiltinId == 0)?.FormatIndex ?? 0;
        var from = cellFormats[index];
        if (from.NamedFormatIndex == normal || (uint)normal >= (uint)namedFormats.Count)
            return index;
        return Ensure(index, Of(from), from.QuotePrefix, normal, Differing(Of(from), Of(namedFormats[normal])));
    }

    static readonly (BorderSides Side, string Name)[] SideNames =
    [
        (BorderSides.Left, "left"), (BorderSides.Right, "right"), (BorderSides.Top, "top"), (BorderSides.Bottom, "bottom"), (BorderSides.DiagonalDown | BorderSides.DiagonalUp, "diagonal"),
        (BorderSides.InsideVertical, "vertical"), (BorderSides.InsideHorizontal, "horizontal"),
    ];

    /// <summary>The border every cell of a range has, as the border of a differential format: "outline" 0 says that its lines are each cell's, not those around the range (measured: make p3, "lines all over at once").</summary>
    internal static XElement? Lines(CellBorder? border)
    {
        if (border == null)
            return null;
        var made = Written(border);
        made.Elements().Where(e => e.Name.LocalName is "vertical" or "horizontal" || e.Name.LocalName == "diagonal" && border.Diagonal.Style == BorderStyle.None).Remove();
        made.SetAttributeValue("outline", "0");
        return made;
    }

    /// <summary>The content of a condition's differential format. That of a file of another program names what its style does and nothing else, also a side that is to have no line.</summary>
    internal static string Conditional(FormatChange look, Stylesheet styles)
    {
        if (look.Said is not { } said)
            return Differential(look, styles);
        if (look.Border is not { } border)
            return Differential(look, styles, named: true);
        var lines = new XElement("border", border.DiagonalUp ? new XAttribute("diagonalUp", "1") : null, border.DiagonalDown ? new XAttribute("diagonalDown", "1") : null);
        foreach (var (side, name, line) in new[] { (BorderSides.Left, "left", border.Left), (BorderSides.Right, "right", border.Right), (BorderSides.Top, "top", border.Top),
            (BorderSides.Bottom, "bottom", border.Bottom), (BorderSides.DiagonalUp, "diagonal", border.Diagonal) })
        {
            if ((said.Lines & side) != 0)
                lines.Add(Side(name, line));
        }
        return Differential(look, styles, named: true, lines);
    }

    /// <summary>An alignment with all that a change names, the defaults too.</summary>
    static XElement? Aligned(FormatChange change)
    {
        var element = new XElement("alignment");
        void Set(string name, string? value) => element.SetAttributeValue(name, value);
        static string? Flag(bool? flag) => flag is { } on ? on ? "1" : "0" : null;
        static string? Text(int? number) => number?.ToString(System.Globalization.CultureInfo.InvariantCulture);
        Set("horizontal", change.Horizontal is { } horizontal ? HorizontalNames[(int)horizontal] : null);
        Set("vertical", change.Vertical is { } vertical ? VerticalNames[(int)vertical] : null);
        Set("textRotation", Text(change.TextRotation is < 0 and var turn ? 90 - turn : change.TextRotation));
        Set("wrapText", Flag(change.WrapText));
        Set("indent", Text(change.Indent));
        Set("justifyLastLine", Flag(change.JustifyLastLine));
        Set("shrinkToFit", Flag(change.ShrinkToFit));
        Set("readingOrder", Text(change.ReadingOrder));
        return element.HasAttributes ? element : null;
    }

    /// <summary>What a named style gives a cell, as a change that names all of the parts the style includes.</summary>
    internal FormatChange Change(NamedStyle style)
    {
        if ((uint)style.FormatIndex >= (uint)namedFormats.Count)
            return new FormatChange();
        var format = namedFormats[style.FormatIndex];
        bool Has(FormatParts part) => (format.Own & part) != 0;
        var change = new FormatChange
        {
            NumberFormat = Has(FormatParts.Number) ? format.NumberFormatCode : null, Fill = Has(FormatParts.Fill) ? format.Fill : null, Border = Has(FormatParts.Border) ? format.Border : null,
            Locked = Has(FormatParts.Protection) ? format.Protection.Locked : null, FormulaHidden = Has(FormatParts.Protection) ? format.Protection.Hidden : null,
        };
        if (Has(FormatParts.Font))
        {
            var font = format.Font;
            change = change with
            {
                FontName = font.Scheme == FontScheme.None ? font.Name : null, FontScheme = font.Scheme == FontScheme.None ? null : font.Scheme, FontSize = font.Size, Bold = font.Bold, Italic = font.Italic,
                Strike = font.Strike, Underline = font.Underline, VerticalAlign = font.VerticalAlign, FontColor = font.Color ?? StyleColor.Automatic,
                FontOutline = font.Outline, FontShadow = font.Shadow, FontCondense = font.Condense, FontExtend = font.Extend,
            };
        }
        return !Has(FormatParts.Alignment) ? change : change with
        {
            Horizontal = format.Alignment.Horizontal, Vertical = format.Alignment.Vertical, WrapText = format.Alignment.WrapText, ShrinkToFit = format.Alignment.ShrinkToFit, Indent = format.Alignment.Indent,
            TextRotation = format.Alignment.TextRotation is > 90 and <= 180 and var turn ? 90 - turn : format.Alignment.TextRotation, ReadingOrder = format.Alignment.ReadingOrder,
            JustifyLastLine = format.Alignment.JustifyLastLine,
        };
    }

    /// <summary>A differential format as the change it makes where it is laid over cells for good.</summary>
    internal static FormatChange ChangeOver(DifferentialFormat format, Stylesheet? styles = null) => Changes(format, styles) with
    {
        Horizontal = format.Rest.Horizontal, Vertical = format.Rest.Vertical, WrapText = format.Rest.WrapText, ShrinkToFit = format.Rest.ShrinkToFit, Indent = format.Rest.Indent,
        TextRotation = format.Rest.TextRotation, ReadingOrder = format.Rest.ReadingOrder, JustifyLastLine = format.Rest.JustifyLastLine, Locked = format.Rest.Locked, FormulaHidden = format.Rest.FormulaHidden,
        VerticalAlign = format.VerticalAlign, FontScheme = format.Scheme is FontScheme.None ? null : format.Scheme,
    };

    /// <summary>Whether a differential format names all that another one names.</summary>
    internal static bool NamesAll(DifferentialFormat format, DifferentialFormat other)
    {
        if ((other.Lines & ~format.Lines) != 0 || other.NamesPattern && !format.NamesPattern)
            return false;
        var (all, some) = (ChangeOver(format), ChangeOver(other));
        // No fill names no color: that of the fill before stays behind it (measured: make p1, "filled, then no fill").
        if (format.Fill is { Gradient: null, Pattern: FillPattern.None, Foreground: null, Background: null } && other.Fill is { } filled && (filled.Gradient != null || filled.Foreground != null || filled.Background != null))
            return false;
        static bool Kept(object? own, object? asked) => asked == null || own != null;
        return Kept(all.NumberFormat, some.NumberFormat) && Kept(all.FontName ?? (object?)all.FontScheme, some.FontName ?? (object?)some.FontScheme) && Kept(all.FontSize, some.FontSize) && Kept(all.Bold, some.Bold)
            && Kept(all.Italic, some.Italic) && Kept(all.Strike, some.Strike) && Kept(all.Underline, some.Underline) && Kept(all.VerticalAlign, some.VerticalAlign) && Kept(all.FontColor, some.FontColor)
            && Kept(all.FontOutline, some.FontOutline) && Kept(all.FontShadow, some.FontShadow) && Kept(all.FontCondense, some.FontCondense) && Kept(all.FontExtend, some.FontExtend)
            && Kept(all.Fill, some.Fill) && Kept(all.Horizontal, some.Horizontal) && Kept(all.Vertical, some.Vertical) && Kept(all.WrapText, some.WrapText) && Kept(all.ShrinkToFit, some.ShrinkToFit)
            && Kept(all.Indent, some.Indent) && Kept(all.TextRotation, some.TextRotation) && Kept(all.ReadingOrder, some.ReadingOrder) && Kept(all.JustifyLastLine, some.JustifyLastLine)
            && Kept(all.Locked, some.Locked) && Kept(all.FormulaHidden, some.FormulaHidden);
    }

    static CellBorder Over(CellBorder own, CellBorder border, BorderSides named, BorderSides edges)
    {
        BorderEdge Edge(BorderSides side, BorderSides inside, BorderEdge outer, BorderEdge inner, BorderEdge before) =>
            (edges & side) != 0 ? (named & side) != 0 ? outer : before : (named & inside) != 0 ? inner : before;
        var crossed = (named & BorderSides.DiagonalDown) != 0;
        return own with
        {
            Left = Edge(BorderSides.Left, BorderSides.InsideVertical, border.Left, border.Vertical, own.Left),
            Right = Edge(BorderSides.Right, BorderSides.InsideVertical, border.Right, border.Vertical, own.Right),
            Top = Edge(BorderSides.Top, BorderSides.InsideHorizontal, border.Top, border.Horizontal, own.Top),
            Bottom = Edge(BorderSides.Bottom, BorderSides.InsideHorizontal, border.Bottom, border.Horizontal, own.Bottom),
            Diagonal = crossed ? border.Diagonal : own.Diagonal, DiagonalDown = crossed ? border.DiagonalDown : own.DiagonalDown, DiagonalUp = crossed ? border.DiagonalUp : own.DiagonalUp,
        };
    }
}
