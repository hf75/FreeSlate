using FreeSlate.Xlsx.Painting;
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
/// (tests/corpus/xlsx/print/h-lines, h-fields, h-firstodd, h-scale):
/// <list type="bullet">
/// <item>Every section starts in the workbook's default font; its codes change the font from there.</item>
/// <item>A section of one line in one font stands 8 pixels inside its margins: the header's line 8 pixels below the
/// header margin, the footer's 8 pixels above the footer margin, the left section 8 pixels right of the left margin,
/// the right one 8 pixels left of the right margin, the centre one 4 pixels left of the middle. A section of more lines
/// or fonts stands at the margins themselves, its lines each centred on the middle.</item>
/// <item>A line reaches above its baseline as far as its highest font's ascent and leading, and below it as far as the
/// default row of its fonts reaches below theirs; superscripts and subscripts are two thirds of their size, half
/// their size higher and a fifth of it lower, and reach as far further.</item>
/// <item>An italic run is followed by its font's lean, at its full size (see FontWidths.Lean).</item>
/// <item>Without aligning with the page's margins, the sections stand 0.75 inch inside the paper's edges.</item>
/// <item>A picture (&amp;G) is as large as its size in points makes it on the screen, mapped to the printer as columns
/// and rows are. Alone in its section it stands at the margins; among text or lines it is the line's height above
/// the baseline and stands 16 pixels lower, and beside text 24 pixels wider (h-pictures).</item>
/// </list>
/// </summary>
static partial class HeaderFooter
{
    const double Pt = Paper.Point;
    const double Css = Pt * 96 / 72;

    /// <summary>A piece of a section's line in one font, or a picture.</summary>
    sealed record Run(string Text, string Family, double Size, bool Bold, bool Italic, UnderlineStyle Underline, bool Strike, FontVerticalAlign Shift, RgbColor Color)
    {
        public HeaderPictures.Picture? Picture { get; init; }

        /// <summary>Whether it shows nothing: no text and no picture.</summary>
        public bool Empty => Text.Length == 0 && Picture == null;
    }

    /// <summary>
    /// A run as it prints: its font at the size it prints at, its advance and the lean after it, how far its baseline
    /// stands below the line's (above it for a superscript), and how far it reaches above and below the line's baseline;
    /// for a picture its height as Pixels and the width it is drawn at as Drawn. Of a text that is not simply set from left
    /// to right the width of each character, and whether it goes from right to left.
    /// </summary>
    readonly record struct Piece(Run Run, ResolvedFont Font, FontWidths Widths, int Pixels, int Advance, int Lean, int Rise, int Above, int Below, int Drawn = 0,
        int[]? Advances = null, bool FromRight = false);

    /// <summary>The distance of the sections from the paper's edges where they do not align with the page's margins.</summary>
    const double FixedInches = 0.75;

    /// <summary>How far a section of one line in one font stands inside its margins.</summary>
    const int Inset = 8;

    public static void Draw(PrintPage page, PrintJob job, List<SceneItem> items)
    {
        var print = page.Sheet;
        if (print.Settings.HeaderFooter is not { } texts)
            return;
        var (header, footer, kind) = texts.Of(page.Index, page.Number);
        if (!string.IsNullOrEmpty(header))
            Section(page, job, header, footer: false, "H" + kind, items);
        if (!string.IsNullOrEmpty(footer))
            Section(page, job, footer, footer: true, "F" + kind, items);
    }

    /// <param name="pictures">What the names of the section's pictures end in: H or F, and FIRST or EVEN.</param>
    static void Section(PrintPage page, PrintJob job, string code, bool footer, string pictures, List<SceneItem> items)
    {
        var print = page.Sheet;
        var parts = Parse(code, page, job, pictures);
        var settings = print.Settings;
        var scale = settings.HeaderFooter!.ScaleWithDocument ? print.Scale : 100;
        var (from, to) = settings.HeaderFooter.AlignWithMargins
            ? (print.Left, print.PageWidth - print.Right)
            : (Paper.InchPixels(FixedInches), print.PageWidth - Paper.InchPixels(FixedInches));
        var mirrored = Mirrored(print, parts);
        foreach (var (where, lines) in parts)
        {
            if (lines.All(line => line.All(run => run.Empty)))
                continue;
            var laid = lines.Select(line => line.SelectMany(run => Split(Lay(run, print, scale), print)).ToList()).ToList();
            var alone = lines.Count == 1 && lines[0].Count == 1;
            var inset = alone && lines[0][0].Picture == null ? Inset : 0;
            var turned = inset > 0 && print.Sheet.View.RightToLeft;
            var fromRight = FromRight(lines);
            // A picture among text or lines stands lower than the baseline, beside text it is wider.
            if (!alone)
            {
                foreach (var line in laid)
                {
                    var text = line.Any(p => p.Run.Picture == null && p.Run.Text.Length > 0);
                    for (var k = 0; k < line.Count; k++)
                    {
                        if (line[k].Run.Picture != null)
                        {
                            var lower = PrintMetrics.Scaled(16, scale);
                            var wider = text ? PrintMetrics.Scaled(24, scale) : 0;
                            line[k] = line[k] with { Advance = line[k].Advance + wider, Drawn = line[k].Drawn + wider, Rise = lower, Below = lower };
                        }
                    }
                }
            }
            // The baselines: the header's from its margin down, the footer's from its margin up.
            var baselines = new double[laid.Count];
            if (footer)
            {
                double y = print.PageHeight - Paper.InchPixels(settings.Footer) - inset;
                for (var i = laid.Count - 1; i >= 0; i--)
                {
                    baselines[i] = y - laid[i].Max(p => p.Below);
                    y = baselines[i] - laid[i].Max(p => p.Above);
                }
            }
            else
            {
                double y = Paper.InchPixels(settings.Header) + inset;
                for (var i = 0; i < laid.Count; i++)
                {
                    baselines[i] = y + laid[i].Max(p => p.Above);
                    y = baselines[i] + laid[i].Max(p => p.Below);
                }
            }
            for (var i = 0; i < laid.Count; i++)
            {
                var width = laid[i].Sum(p => p.Advance + p.Lean);
                double x = Side(where, mirrored) switch
                {
                    'L' => from + inset,
                    'R' => to - inset - width,
                    _ => Math.Floor((from + to - width) / 2.0 + 0.5) + (turned ? inset : -inset) / 2,
                } + (turned ? 1 + laid[i][^1].Lean : 0);
                foreach (var piece in Seen(laid[i], fromRight))
                {
                    if (piece.Run.Picture is { } picture)
                        items.Add(new ImageItem(picture.Uri, x * Css, (baselines[i] + piece.Rise - piece.Pixels) * Css, piece.Drawn * Css, piece.Pixels * Css));
                    else if (piece.Run.Text.Length > 0)
                        Paint(piece, x, baselines[i] + piece.Rise, items);
                    x += piece.Advance + piece.Lean;
                }
            }
        }
    }

    /// <summary>
    /// A run laid out: superscripts and subscripts two thirds of the size, the lean of an italic font at the full size;
    /// a picture as wide and high as its points are on the screen, in columns' and rows' printer pixels (its Pixels its
    /// height).
    /// </summary>
    static Piece Lay(Run run, SheetPrint print, int scale)
    {
        if (run.Picture is { } picture)
        {
            // It takes its printed width scaled, and is drawn as wide as its width scaled on the screen makes it
            // (h-pictures' G5: 645 pixels at 50 percent take 323, the 48 pixels of the screen draw 322).
            var wide = PrintMetrics.Scaled(print.Metrics.Column((int)Math.Round(picture.Width * 4 / 3, MidpointRounding.AwayFromZero)), scale);
            var drawn = print.Metrics.Column((int)Math.Round(picture.Width * 4 / 3 * scale / 100, MidpointRounding.AwayFromZero));
            var high = print.Metrics.Row(picture.Height * scale / 100);
            var normal = PrintMetrics.Font(run.Family, 0, run.Bold, run.Italic);
            return new Piece(run, normal, print.Metrics.Widths(run.Family, 0, 1, false, false), high, wide, 0, 0, high, 0, drawn);
        }
        var full = PrintMetrics.Scaled(PrintMetrics.PrinterSize(run.Size), scale);
        var shifted = run.Shift != FontVerticalAlign.Baseline;
        var pixels = shifted ? (int)Math.Round(full * 2 / 3.0, MidpointRounding.AwayFromZero) : full;
        var font = PrintMetrics.Font(run.Family, 0, run.Bold, run.Italic);
        var widths = print.Metrics.Widths(run.Family, 0, pixels, run.Bold, run.Italic);
        var lean = (shifted ? print.Metrics.Widths(run.Family, 0, full, run.Bold, run.Italic) : widths).Lean;
        var rise = run.Shift switch
        {
            FontVerticalAlign.Superscript => -(full / 2),
            FontVerticalAlign.Subscript => (int)Math.Round(full / 5.0, MidpointRounding.AwayFromZero),
            _ => 0,
        };
        var (ascent, _, leading) = PrintMetrics.Vertical(font.Data, pixels);
        var row = PrintMetrics.PrinterLine(font.Data, pixels);
        return new Piece(run, font, widths, pixels, widths.Width(run.Text), run.Text.Length > 0 ? lean : 0, rise,
            ascent + leading + Math.Max(0, -rise), row - ascent - leading + Math.Max(0, rise));
    }

    /// <summary>A run's text with its underlines and its line through, as the cells draw them.</summary>
    static void Paint(Piece piece, double x, double baseline, List<SceneItem> items)
    {
        var run = piece.Run;
        var data = piece.Font.Data;
        var pixels = piece.Pixels;
        items.Add(piece.Advances != null ? Item(piece, x, baseline) : Text(run.Text, x, baseline, piece.Widths, piece.Font, pixels, run.Color, run.Bold, run.Italic, piece.Advance));
        var thickness = Math.Max(1, Math.Round(data.UnderlineThickness * pixels, MidpointRounding.AwayFromZero));
        var under = baseline + Math.Round(data.UnderlinePosition * pixels, MidpointRounding.AwayFromZero);
        switch (run.Underline)
        {
            case UnderlineStyle.Single or UnderlineStyle.SingleAccounting:
                items.Add(new RectItem(x * Pt, under * Pt, piece.Advance * Pt, thickness * Pt, run.Color));
                break;
            case UnderlineStyle.Double or UnderlineStyle.DoubleAccounting:
                items.Add(new RectItem(x * Pt, (under - thickness) * Pt, piece.Advance * Pt, thickness * Pt, run.Color));
                items.Add(new RectItem(x * Pt, (under + thickness) * Pt, piece.Advance * Pt, thickness * Pt, run.Color));
                break;
        }
        if (run.Strike)
        {
            var strike = Math.Max(1, Math.Round(data.StrikeoutThickness * pixels, MidpointRounding.AwayFromZero));
            var middle = baseline - Math.Round(data.StrikeoutPosition * pixels, MidpointRounding.AwayFromZero);
            items.Add(new RectItem(x * Pt, (middle - strike / 2) * Pt, piece.Advance * Pt, strike * Pt, run.Color));
        }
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
        return new TextItem(text, x * Pt, positions, baseline * Pt, font.Data, pixels * Pt, color)
        {
            Bold = bold, Italic = italic, Width = width * Pt, Features = SheetPainter.Plain,
        };
    }

    /// <summary>
    /// The sections of a header's or footer's code, each a list of lines of runs: the text before any section code is
    /// the centre's, as Excel shows it. Every section starts in the default font (h-lines' F10); an empty line keeps
    /// an empty run in the font it stands in, for its height.
    /// </summary>
    static List<(char Where, List<List<Run>> Lines)> Parse(string code, PrintPage page, PrintJob job, string pictures)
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

        void Reset()
        {
            (family, size, bold, italic, strike) = (defaultFamily, normal.Size, false, false, false);
            (underline, shift, color) = (UnderlineStyle.None, FontVerticalAlign.Baseline, RgbColor.Black);
        }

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

        // An empty line, or a line of codes alone, is as high as the font it ends in.
        void EndLine()
        {
            Flush();
            if (Lines()[^1].Count == 0)
                Lines()[^1].Add(new Run("", family, size, bold, italic, underline, strike, shift, color));
        }

        var i = 0;
        for (; i < code.Length; i++)
        {
            var ch = code[i];
            if (ch == '\r')
                continue;
            if (ch == '\n')
            {
                EndLine();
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
                    if (sections.ContainsKey(where))
                        EndLine();
                    Reset();
                    where = char.ToUpperInvariant(next);
                    Lines();
                    break;
                case 'P':
                    text.Append(Added(page.Number).ToString(CultureInfo.InvariantCulture));
                    break;
                case 'N':
                    text.Append(Added(job.Pages).ToString(CultureInfo.InvariantCulture));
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
                    Flush();
                    if (print.Pictures.Of(where + pictures) is { } picture)
                        Lines()[^1].Add(new Run("", family, size, bold, italic, underline, strike, shift, color) { Picture = picture });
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
                    // "-" keeps the font's family and changes its style alone.
                    if (name is not ("-" or ""))
                        family = name;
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
        EndLine();
        return [.. order.Select(w => (w, sections[w]))];

        // &P+n, &P-n, &N+n and &N-n add to the number or take from it (h-lines' P01).
        int Added(int value)
        {
            if (i + 1 >= code.Length || code[i + 1] is not ('+' or '-'))
                return value;
            var end = i + 2;
            while (end < code.Length && char.IsAsciiDigit(code[end]))
                end++;
            if (end == i + 2 || !int.TryParse(code.AsSpan(i + 2, end - i - 2), NumberStyles.None, CultureInfo.InvariantCulture, out var offset))
                return value;
            var sum = code[i + 1] == '-' ? value - offset : value + offset;
            i = end - 1;
            return sum;
        }
    }
}

/// <summary>What the pages of a print share: the file's name and folder, the time it prints at, the language of dates, the number of its pages.</summary>
sealed class PrintJob(string fileName, string folder, DateTime printed, Culture culture)
{
    public string FileName { get; } = fileName;
    public string Folder { get; } = folder;
    public DateTime Printed { get; } = printed;
    public Culture Culture { get; } = culture;

    /// <summary>The paint of fills that need definitions in HTML, one for all pages so that their ids differ.</summary>
    public Html.SvgPaint Paint { get; } = new();

    /// <summary>The number of pages &amp;N says: all the print's, of all its sheets (h-lines' P01).</summary>
    public int Pages { get; set; }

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
