namespace FreeSlate.Xlsx.Styles;

/// <summary>
/// The named styles every Excel offers, by the names files give them, as measured of Excel 16: a workbook has only those
/// it uses, and gets one when it is first given to a cell.
/// </summary>
static class BuiltinStyles
{
    /// <summary>A style: its number among Excel's own, the parts it includes, its number format's number, and what it says otherwise than Normal.</summary>
    public sealed record Style(string Name, int Id, FormatParts Parts, int NumberFormatId, FormatChange Look);

    static readonly Dictionary<string, Style> ByName = All().ToDictionary(s => s.Name, StringComparer.OrdinalIgnoreCase);

    public static Style? Find(string name) => ByName.GetValueOrDefault(name);

    public static IEnumerable<string> Names => ByName.Keys;

    static IEnumerable<Style> All()
    {
        const FormatParts Font = FormatParts.Font, Fill = FormatParts.Fill, Border = FormatParts.Border;
        yield return new("Comma", 3, FormatParts.Number, 43, new());
        yield return new("Currency", 4, FormatParts.Number, 44, new());
        yield return new("Percent", 5, FormatParts.Number, 9, new());
        yield return new("Comma [0]", 6, FormatParts.Number, 41, new());
        yield return new("Currency [0]", 7, FormatParts.Number, 42, new());
        yield return new("Hyperlink", 8, Font, 0, new() { Underline = UnderlineStyle.Single, FontColor = StyleColor.FromTheme(10) });
        yield return new("Followed Hyperlink", 9, Font, 0, new() { Underline = UnderlineStyle.Single, FontColor = StyleColor.FromTheme(11) });
        yield return new("Note", 10, Fill | Border, 0, new() { Fill = Solid(0xFFFFCC), Border = Box(BorderStyle.Thin, 0xB2B2B2) });
        yield return new("Warning Text", 11, Font, 0, new() { FontColor = Rgb(0xFF0000) });
        yield return new("Title", 15, Font, 0, new() { FontScheme = FontScheme.Major, FontSize = 18, FontColor = StyleColor.FromTheme(3) });
        yield return new("Heading 1", 16, Font | Border, 0, new() { Bold = true, FontSize = 15, FontColor = StyleColor.FromTheme(3), Border = Below(BorderStyle.Thick, StyleColor.FromTheme(4)) });
        yield return new("Heading 2", 17, Font | Border, 0, new() { Bold = true, FontSize = 13, FontColor = StyleColor.FromTheme(3), Border = Below(BorderStyle.Thick, StyleColor.FromTheme(4, 0.5)) });
        yield return new("Heading 3", 18, Font | Border, 0, new() { Bold = true, FontColor = StyleColor.FromTheme(3), Border = Below(BorderStyle.Medium, StyleColor.FromTheme(4, 0.4)) });
        yield return new("Heading 4", 19, Font, 0, new() { Bold = true, FontColor = StyleColor.FromTheme(3) });
        yield return new("Input", 20, Font | Fill | Border, 0, new() { FontColor = Rgb(0x3F3F76), Fill = Solid(0xFFCC99), Border = Box(BorderStyle.Thin, 0x7F7F7F) });
        yield return new("Output", 21, Font | Fill | Border, 0, new() { Bold = true, FontColor = Rgb(0x3F3F3F), Fill = Solid(0xF2F2F2), Border = Box(BorderStyle.Thin, 0x3F3F3F) });
        yield return new("Calculation", 22, Font | Fill | Border, 0, new() { Bold = true, FontColor = Rgb(0xFA7D00), Fill = Solid(0xF2F2F2), Border = Box(BorderStyle.Thin, 0x7F7F7F) });
        yield return new("Check Cell", 23, Font | Fill | Border, 0, new() { Bold = true, FontColor = StyleColor.FromTheme(0), Fill = Solid(0xA5A5A5), Border = Box(BorderStyle.Double, 0x3F3F3F) });
        yield return new("Linked Cell", 24, Font | Border, 0, new() { FontColor = Rgb(0xFA7D00), Border = Below(BorderStyle.Double, Rgb(0xFF8001)) });
        yield return new("Total", 25, Font | Border, 0, new()
        {
            Bold = true, Border = new CellBorder { Top = new(BorderStyle.Thin, StyleColor.FromTheme(4)), Bottom = new(BorderStyle.Double, StyleColor.FromTheme(4)) },
        });
        yield return new("Good", 26, Font | Fill, 0, new() { FontColor = Rgb(0x006100), Fill = Solid(0xC6EFCE) });
        yield return new("Bad", 27, Font | Fill, 0, new() { FontColor = Rgb(0x9C0006), Fill = Solid(0xFFC7CE) });
        yield return new("Neutral", 28, Font | Fill, 0, new() { FontColor = Rgb(0x9C5700), Fill = Solid(0xFFEB9C) });
        yield return new("Explanatory Text", 53, Font, 0, new() { Italic = true, FontColor = Rgb(0x7F7F7F) });
        for (var accent = 1; accent <= 6; accent++)
        {
            var (id, theme) = (25 + 4 * accent, 3 + accent);
            yield return new($"Accent{accent}", id, Font | Fill, 0, new() { FontColor = StyleColor.FromTheme(0), Fill = CellFill.Solid(StyleColor.FromTheme(theme)) });
            foreach (var (share, tint, at) in new[] { (20, 0.8, 1), (40, 0.6, 2), (60, 0.4, 3) })
            {
                // The shades name the background too (measured).
                yield return new($"{share}% - Accent{accent}", id + at, Font | Fill, 0, new()
                {
                    FontColor = StyleColor.FromTheme(1),
                    Fill = new CellFill { Pattern = FillPattern.Solid, Foreground = StyleColor.FromTheme(theme, tint), Background = new StyleColor(ColorKind.Indexed, 65) },
                });
            }
        }

        static StyleColor Rgb(uint rgb) => StyleColor.FromRgb(rgb);
        static CellFill Solid(uint rgb) => CellFill.Solid(StyleColor.FromRgb(rgb));
        static CellBorder Below(BorderStyle style, StyleColor color) => new() { Bottom = new(style, color) };
        static CellBorder Box(BorderStyle style, uint rgb)
        {
            var edge = new BorderEdge(style, StyleColor.FromRgb(rgb));
            return new CellBorder { Left = edge, Right = edge, Top = edge, Bottom = edge };
        }
    }
}
