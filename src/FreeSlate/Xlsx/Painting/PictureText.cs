using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx.Painting;

/// <summary>Letters of the pictures the engine draws itself, for the files it embeds and the lines to sign on: sizes and places in pixels at 96 to the inch.</summary>
readonly struct PictureText(Workbook book, string family, double pixels, bool bold = false)
{
    /// <summary>The points in a pixel.</summary>
    public const double Point = 0.75;

    // A face without serifs stands in where the family is missing.
    readonly FontWidths widths = book.TextMeasurer.Font(family, 2, pixels * Point, bold, false);
    readonly ResolvedFont font = PrintMetrics.Font(family, 2, bold, false);

    public double Width(string text) => widths.Width(text);

    /// <summary>A line of text, as large as said or by <paramref name="scale"/> of that.</summary>
    public TextItem Line(string text, double x, double baseline, RgbColor color, double scale = 1)
    {
        var positions = new double[text.Length + 1];
        for (var i = 0; i <= text.Length; i++)
            positions[i] = widths.Width(text.AsSpan(0, i)) * scale * Point;
        return new TextItem(text, x * Point, positions, baseline * Point, font.Data, pixels * scale * Point, color) { Bold = bold, Width = positions[^1], Features = SheetPainter.Plain };
    }

    /// <summary>As much of a text as fits a width, an ellipsis behind it where something is missing.</summary>
    public string Fitted(string text, double width)
    {
        if (Width(text) <= width)
            return text;
        var fits = text.Length;
        while (fits > 0 && Width(text[..fits] + "\u2026") > width)
            fits--;
        if (fits > 0 && char.IsHighSurrogate(text[fits - 1]))
            fits--;
        return text[..fits] + "\u2026";
    }
}
