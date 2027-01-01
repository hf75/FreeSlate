using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx.Painting;

/// <summary>Letters of the pictures the engine draws itself, for the files it embeds and the lines to sign on: sizes and places in pixels at 96 to the inch.</summary>
readonly struct PictureText(TextMeasurer measurer, BookFonts faces, string family, double pixels, bool bold = false)
{
    public PictureText(Workbook book, string family, double pixels, bool bold = false) : this(book.TextMeasurer, book.Faces, family, pixels, bold) { }

    /// <summary>The points in a pixel.</summary>
    public const double Point = 0.75;

    // A face without serifs stands in where the family is missing.
    readonly FontWidths widths = measurer.Font(family, 2, pixels * Point, bold, false);
    readonly ResolvedFont font = faces.Font(family, 2, bold, false);

    public double Width(string text) => widths.Width(text);

    /// <summary>A line of text, as large as said or by <paramref name="scale"/> of that.</summary>
    public TextItem Line(string text, double x, double baseline, RgbColor color, double scale = 1)
    {
        var positions = new double[text.Length + 1];
        for (var i = 0; i <= text.Length; i++)
            positions[i] = widths.Width(text.AsSpan(0, i)) * scale * Point;
        return new TextItem(text, x * Point, positions, baseline * Point, font.Data, pixels * scale * Point, color) { Bold = bold, Width = positions[^1], Features = SheetPainter.Plain };
    }

    /// <summary>As much of a text as fits a width, three dots behind it where something is missing, as Windows cuts it.</summary>
    public string Fitted(string text, double width)
    {
        const string Dots = "...";
        // No character is narrower than nothing: of an endless text only so many could stand there.
        var some = text.Length > 1000 ? text[..1000] : text;
        if (some.Length == text.Length && Width(text) <= width)
            return text;
        var fits = some.Length;
        while (fits > 0 && Width(some[..fits] + Dots) > width)
            fits--;
        if (fits > 0 && char.IsHighSurrogate(some[fits - 1]))
            fits--;
        return some[..fits] + Dots;
    }
}
