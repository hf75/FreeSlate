using System.Globalization;
using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// A sheet's headers and footers as Excel prints them (ECMA-376 Part 1, 18.3.1.39: the codes of &amp;L, &amp;C and &amp;R
/// sections, fields such as &amp;P and &amp;N, fonts, sizes and styles). Measured with Excel 16 at 600 pixels per inch
/// (tests/corpus/xlsx/print/p-margins, p-order, p-firstpage): the header's first line stands 8 pixels below the header
/// margin, the footer's last line ends 8 pixels above the footer margin, a line as high as the default row of its
/// largest font, its baseline its ascent below its top; the left section begins 8 pixels inside the left margin, the
/// right one ends 8 pixels inside the right margin, and the centre one stands 4 pixels left of the middle between them.
/// </summary>
static class HeaderFooter
{
    const double Pt = Paper.Point;

    /// <summary>A piece of a section's line in one font.</summary>
    sealed record Run(string Text, string Family, double Size, bool Bold, bool Italic, UnderlineStyle Underline, bool Strike, FontVerticalAlign Shift, RgbColor Color);

    public static void Draw(PrintPage page, PrintJob job, List<SceneItem> items)
    {
        var print = page.Sheet;
        if (print.Settings.HeaderFooter is not { } texts)
            return;
        var (header, footer) = texts.Of(page.Index);
        if (!string.IsNullOrEmpty(header))
            Section(page, job, header, footer: false, items);
        if (!string.IsNullOrEmpty(footer))
            Section(page, job, footer, footer: true, items);
    }

    static void Section(PrintPage page, PrintJob job, string code, bool footer, List<SceneItem> items)
    {
        var print = page.Sheet;
        var parts = Parse(code, page, job);
        var settings = print.Settings;
        var scale = settings.HeaderFooter!.ScaleWithDocument ? print.Scale : 100;
        var (from, to) = settings.HeaderFooter.AlignWithMargins ? (print.Left, print.PageWidth - print.Right) : (Paper.InchPixels(0.7), print.PageWidth - Paper.InchPixels(0.7));
        foreach (var (where, lines) in parts)
        {
            // The lines' heights, their baselines, from the top of the header or the bottom of the footer.
            var measured = lines.Select(line => Measure(line, print, scale)).ToList();
            var height = measured.Sum(m => m.Height);
            double y = footer ? print.PageHeight - Paper.InchPixels(settings.Footer) - 8 - height : Paper.InchPixels(settings.Header) + 8;
            for (var i = 0; i < lines.Count; i++)
            {
                var (lineHeight, ascent, width, pieces) = measured[i];
                var baseline = y + ascent;
                double x = where switch
                {
                    'L' => from + 8,
                    'R' => to - 8 - width,
                    _ => Math.Floor((from + to - width) / 2.0 + 0.5) - 4,
                };
                foreach (var (run, widths, font, pixels, runWidth) in pieces)
                {
                    var shift = run.Shift switch
                    {
                        FontVerticalAlign.Superscript => -pixels * 0.33,
                        FontVerticalAlign.Subscript => pixels * 0.14,
                        _ => 0,
                    };
                    var item = Text(run.Text, x, baseline + shift, widths, font, pixels, run.Color, run.Bold, run.Italic, runWidth);
                    items.Add(item);
                    if (run.Underline != UnderlineStyle.None)
                    {
                        var thickness = Math.Max(1, pixels / 15.0);
                        items.Add(new RectItem(x * Pt, (baseline + pixels * 0.1) * Pt, runWidth * Pt, thickness * Pt, run.Color));
                        if (run.Underline is UnderlineStyle.Double or UnderlineStyle.DoubleAccounting)
                            items.Add(new RectItem(x * Pt, (baseline + pixels * 0.1 + thickness * 2) * Pt, runWidth * Pt, thickness * Pt, run.Color));
                    }
                    if (run.Strike)
                        items.Add(new RectItem(x * Pt, (baseline - pixels * 0.27) * Pt, runWidth * Pt, Math.Max(1, pixels / 15.0) * Pt, run.Color));
                    x += runWidth;
                }
                y += lineHeight;
            }
        }
    }

    /// <summary>A line's height (the default row of its largest font), its ascent, its width and its pieces measured.</summary>
    static (int Height, int Ascent, int Width, List<(Run Run, FontWidths Widths, ResolvedFont Font, int Pixels, int Width)> Pieces)
        Measure(List<Run> line, SheetPrint print, int scale)
    {
        var pieces = new List<(Run, FontWidths, ResolvedFont, int, int)>();
        int height = 0, ascent = 0, width = 0;
        foreach (var run in line)
        {
            var pixels = PrintMetrics.Scaled(PrintMetrics.PrinterSize(run.Size), scale);
            var font = FontResolver.Default.Resolve(run.Family, run.Bold, run.Italic);
            var widths = print.Metrics.Widths(run.Family, 0, pixels, run.Bold, run.Italic);
            var runWidth = widths.Width(run.Text);
            pieces.Add((run, widths, font, pixels, runWidth));
            width += runWidth;
            var (a, _, leading) = PrintMetrics.Vertical(font.Data, pixels);
            height = Math.Max(height, PrintMetrics.Scaled(print.Metrics.RowOf(run.Family, run.Size, run.Bold, run.Italic), scale));
            ascent = Math.Max(ascent, a + leading);
        }
        if (line.Count == 0)
        {
            var normal = print.Sheet.Workbook.Styles.DefaultFont;
            height = PrintMetrics.Scaled(print.Metrics.RowOf(print.Metrics.FontName, normal.Size, false, false), scale);
        }
        return (height, ascent, width, pieces);
    }

    static TextItem Text(string text, double x, double baseline, FontWidths widths, ResolvedFont font, int pixels, RgbColor color, bool bold, bool italic, int width)
    {
        var positions = new double[text.Length + 1];
        var advance = 0;
        for (var i = 0; i < text.Length; i++)
        {
            positions[i] = advance * Pt;
            advance += widths.Width(text[i]);
        }
        positions[text.Length] = advance * Pt;
        return new TextItem(text, x * Pt, positions, baseline * Pt, font.Data, pixels * Pt, color) { Bold = bold, Italic = italic, Width = width * Pt };
    }

    /// <summary>
    /// The sections of a header's or footer's code, each a list of lines of runs: the text before any section code is
    /// the centre's, as Excel shows it.
    /// </summary>
    static List<(char Where, List<List<Run>> Lines)> Parse(string code, PrintPage page, PrintJob job)
    {
        var print = page.Sheet;
        var styles = print.Sheet.Workbook.Styles;
        var normal = styles.DefaultFont;
        var defaultFamily = print.Metrics.FontName;
        var sections = new Dictionary<char, List<List<Run>>>();
        var order = new List<char>();
        var where = 'C';
        string family = defaultFamily;
        double size = normal.Size;
        bool bold = false, italic = false, strike = false;
        var underline = UnderlineStyle.None;
        var shift = FontVerticalAlign.Baseline;
        var color = RgbColor.Black;
        var text = new StringBuilder();

        List<List<Run>> Lines()
        {
            if (!sections.TryGetValue(where, out var lines))
            {
                sections[where] = lines = [[]];
                order.Add(where);
            }
            return lines;
        }

        void Flush()
        {
            if (text.Length == 0)
                return;
            Lines()[^1].Add(new Run(text.ToString(), family, size, bold, italic, underline, strike, shift, color));
            text.Clear();
        }

        for (var i = 0; i < code.Length; i++)
        {
            var ch = code[i];
            if (ch == '\r')
                continue;
            if (ch == '\n')
            {
                Flush();
                Lines().Add([]);
                continue;
            }
            if (ch != '&' || i + 1 >= code.Length)
            {
                text.Append(ch);
                continue;
            }
            var next = code[++i];
            switch (char.ToUpperInvariant(next))
            {
                case '&':
                    text.Append('&');
                    break;
                case 'L' or 'C' or 'R':
                    Flush();
                    where = char.ToUpperInvariant(next);
                    Lines();
                    break;
                case 'P':
                    var number = page.Number;
                    // &P+n and &P-n add to the page's number or take from it.
                    if (i + 1 < code.Length && code[i + 1] is '+' or '-')
                    {
                        var sign = code[i + 1] == '-' ? -1 : 1;
                        var end = i + 2;
                        while (end < code.Length && char.IsAsciiDigit(code[end]))
                            end++;
                        if (end > i + 2 && int.TryParse(code.AsSpan(i + 2, end - i - 2), NumberStyles.None, CultureInfo.InvariantCulture, out var offset))
                        {
                            number += sign * offset;
                            i = end - 1;
                        }
                    }
                    text.Append(number.ToString(CultureInfo.InvariantCulture));
                    break;
                case 'N':
                    text.Append(job.PagesOf(print).ToString(CultureInfo.InvariantCulture));
                    break;
                case 'D':
                    text.Append(job.Date());
                    break;
                case 'T':
                    text.Append(job.Time());
                    break;
                case 'F':
                    text.Append(job.FileName);
                    break;
                case 'Z':
                    text.Append(job.Folder);
                    break;
                case 'A':
                    text.Append(print.Sheet.Name);
                    break;
                case 'G':
                    break;
                case 'B':
                    Flush();
                    bold = !bold;
                    break;
                case 'I':
                    Flush();
                    italic = !italic;
                    break;
                case 'U':
                    Flush();
                    underline = underline == UnderlineStyle.Single ? UnderlineStyle.None : UnderlineStyle.Single;
                    break;
                case 'E':
                    Flush();
                    underline = underline == UnderlineStyle.Double ? UnderlineStyle.None : UnderlineStyle.Double;
                    break;
                case 'S':
                    Flush();
                    strike = !strike;
                    break;
                case 'X':
                    Flush();
                    shift = shift == FontVerticalAlign.Superscript ? FontVerticalAlign.Baseline : FontVerticalAlign.Superscript;
                    break;
                case 'Y':
                    Flush();
                    shift = shift == FontVerticalAlign.Subscript ? FontVerticalAlign.Baseline : FontVerticalAlign.Subscript;
                    break;
                case 'O' or 'H':
                    break;
                case 'K':
                    Flush();
                    // &KRRGGBB, or &KttSnnn for a theme color (tt the theme's color, S + or -, nnn the tint in percent).
                    if (code.Length - i - 1 >= 6)
                    {
                        var value = code.Substring(i + 1, 6);
                        if (uint.TryParse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var rgb))
                            color = new RgbColor((rgb >> 16 & 0xFF) / 255.0, (rgb >> 8 & 0xFF) / 255.0, (rgb & 0xFF) / 255.0);
                        else if (int.TryParse(value.AsSpan(0, 2), NumberStyles.None, CultureInfo.InvariantCulture, out var theme)
                                 && int.TryParse(value.AsSpan(3, 3), NumberStyles.None, CultureInfo.InvariantCulture, out var percent)
                                 && styles.Resolve(new StyleColor(ColorKind.Theme, (uint)theme, (value[2] == '-' ? -1 : 1) * percent / 100.0)) is { } themed)
                            color = new RgbColor((themed >> 16 & 0xFF) / 255.0, (themed >> 8 & 0xFF) / 255.0, (themed & 0xFF) / 255.0);
                        i += 6;
                    }
                    break;
                case '"':
                    Flush();
                    var close = code.IndexOf('"', i + 1);
                    if (close < 0)
                        close = code.Length;
                    var spec = code[(i + 1)..close];
                    i = close;
                    var comma = spec.IndexOf(',');
                    var name = comma < 0 ? spec : spec[..comma];
                    var style = comma < 0 ? "" : spec[(comma + 1)..];
                    family = name is "-" or "" ? defaultFamily : name;
                    bold = style.Contains("Bold", StringComparison.OrdinalIgnoreCase) || style.Contains("Fett", StringComparison.OrdinalIgnoreCase);
                    italic = style.Contains("Italic", StringComparison.OrdinalIgnoreCase) || style.Contains("Kursiv", StringComparison.OrdinalIgnoreCase)
                             || style.Contains("Oblique", StringComparison.OrdinalIgnoreCase);
                    break;
                default:
                    if (char.IsAsciiDigit(next))
                    {
                        Flush();
                        var end = i;
                        while (end < code.Length && char.IsAsciiDigit(code[end]))
                            end++;
                        if (int.TryParse(code.AsSpan(i, end - i), NumberStyles.None, CultureInfo.InvariantCulture, out var points) && points > 0)
                            size = points;
                        i = end - 1;
                    }
                    break;
            }
        }
        Flush();
        return [.. order.Select(w => (w, sections[w]))];
    }
}

/// <summary>What the pages of a print share: the file's name and folder, the time it prints at, the language of dates, the pages of each sheet.</summary>
sealed class PrintJob(string fileName, string folder, DateTime printed, Culture culture)
{
    public string FileName { get; } = fileName;
    public string Folder { get; } = folder;
    public DateTime Printed { get; } = printed;
    public Culture Culture { get; } = culture;

    /// <summary>The paint of fills that need definitions in HTML, one for all pages so that their ids differ.</summary>
    public Html.SvgPaint Paint { get; } = new();

    readonly Dictionary<SheetPrint, int> pages = [];

    public void SetPages(SheetPrint sheet, int count) => pages[sheet] = count;

    /// <summary>The number of pages &amp;N says: those of the sheet.</summary>
    public int PagesOf(SheetPrint sheet) => pages.TryGetValue(sheet, out var count) ? count : sheet.Pages.Count;

    /// <summary>The date as the system writes it short: 21.12.2026 in German, 12/21/2026 in English.</summary>
    public string Date() => Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase)
        ? $"{Two(Printed.Day)}.{Two(Printed.Month)}.{Printed.Year.ToString(CultureInfo.InvariantCulture)}"
        : $"{Printed.Month.ToString(CultureInfo.InvariantCulture)}/{Printed.Day.ToString(CultureInfo.InvariantCulture)}/{Printed.Year.ToString(CultureInfo.InvariantCulture)}";

    /// <summary>The time as the system writes it short: 14:05 in German, 2:05 PM in English.</summary>
    public string Time()
    {
        if (Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase))
            return $"{Two(Printed.Hour)}:{Two(Printed.Minute)}";
        var hour = Printed.Hour % 12 == 0 ? 12 : Printed.Hour % 12;
        return $"{hour.ToString(CultureInfo.InvariantCulture)}:{Two(Printed.Minute)} {(Printed.Hour < 12 ? "AM" : "PM")}";
    }

    static string Two(int value) => value.ToString("00", CultureInfo.InvariantCulture);
}
