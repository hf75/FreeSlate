using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Styles;
using FreeSlate.Xlsx.Xlsb;

namespace FreeSlate.Xlsx.Ods;

// How the sheets print: a page layout and a master page with the headers and footers for each way there is.
sealed partial class OdsWriter
{
    readonly Markup layouts = Markup.Piece(), masters = Markup.Piece(), pageTexts = Markup.Piece();
    readonly Dictionary<string, string> pages = new(StringComparer.Ordinal), pageStyles = new(StringComparer.Ordinal);

    /// <summary>The paper of a sheet as it lies before the reader, in millimetres.</summary>
    (double Width, double Height) Sides(Worksheet sheet)
    {
        var (setup, read) = (sheet.PageSetup, PrintSettings.Read(sheet));
        var paper = (sheet.HasCells ? read.PaperMillimetres : null) ?? Paper.Size(setup.PaperSize != 0 ? setup.PaperSize : read.PaperLeftOut ? 1 : culturePaper);
        return setup.Orientation == PageOrientation.Landscape ? (paper.Height, paper.Width) : paper;
    }

    /// <summary>What a page of a sheet has room for between its margins, in points.</summary>
    (double Width, double Height) Room(Worksheet sheet)
    {
        var ((width, height), margins) = (Sides(sheet), sheet.PageSetup.Margins);
        return (width * 72 / 25.4 - (margins.Left + margins.Right) * 72, height * 72 / 25.4 - (margins.Top + margins.Bottom) * 72);
    }

    /// <summary>The master page a sheet prints on.</summary>
    string Page(Worksheet sheet)
    {
        var setup = sheet.PageSetup;
        var landscape = setup.Orientation == PageOrientation.Landscape;
        var (width, height) = Sides(sheet);
        static string Millimetres(double value) => value.ToString("0.##", CultureInfo.InvariantCulture) + "mm";
        static string Inches(double value) => value.ToString("0.####", CultureInfo.InvariantCulture) + "in";
        var margins = setup.Margins;

        // A workbook that says nothing of its pages prints on what the reader's printer has, and so does a page that says no size. One that
        // lies on its side has to say it, or it stands upright in LibreOffice (measured).
        var sized = landscape || setup.PaperSize != 0 || !sheet.HasCells || PrintSettings.Read(sheet) is { PaperMillimetres: not null } or { PaperLeftOut: true };
        // The margin reaches to the header, whose height takes the page to where the cells begin (as Excel writes and reads it). LibreOffice makes an empty one a line high at least: where there
        // is less room, one that says nothing is left out, and how far from the edge it would stand said in the engine's own word.
        var line = Math.Max(11, book.Styles.DefaultFont.Size) * 1.5 / 72;
        var above = margins.Top - margins.Header >= line || new[] { setup.Header, setup.EvenHeader, setup.FirstHeader }.Any(t => t is not { Left: "", Center: "", Right: "" });
        var below = margins.Bottom - margins.Footer >= line || new[] { setup.Footer, setup.EvenFooter, setup.FirstFooter }.Any(t => t is not { Left: "", Center: "", Right: "" });
        var layout = Markup.Piece();
        layout.Start("style:page-layout-properties").Attr("fo:page-width", sized ? Millimetres(width) : null).Attr("fo:page-height", sized ? Millimetres(height) : null)
            .Attr("fo:margin-top", Inches(above ? Math.Min(margins.Header, margins.Top) : margins.Top)).Attr("fo:margin-bottom", Inches(below ? Math.Min(margins.Footer, margins.Bottom) : margins.Bottom))
            .Attr("fo:margin-left", Inches(margins.Left)).Attr("fo:margin-right", Inches(margins.Right)).Attr("style:print-orientation", landscape ? "landscape" : "portrait")
            .Attr("style:print-page-order", setup.OverThenDown ? "ltr" : "ttb").Attr("style:first-page-number", setup.FirstPageNumber is >= 0 and var first ? first.ToString(CultureInfo.InvariantCulture) : "continue");
        // The one object of a sheet without cells prints on one page.
        if (!sheet.HasCells)
            layout.Attr("style:scale-to-pages", 1).Attr("style:scale-to-X", 1).Attr("style:scale-to-Y", 1);
        else if (setup.Fit is { } fit)
        {
            if (fit is { Wide: > 0, High: > 0 } && fit.Wide * fit.High == 1)
                layout.Attr("style:scale-to-pages", 1);
            layout.Attr("style:scale-to-X", fit.Wide).Attr("style:scale-to-Y", fit.High);
        }
        else if (setup.Scale != 100)
            layout.Attr("style:scale-to", setup.Scale.ToString(CultureInfo.InvariantCulture) + "%");
        layout.Attr("style:table-centering", (setup.CenterHorizontally, setup.CenterVertically) switch { (true, true) => "both", (true, _) => "horizontal", (_, true) => "vertical", _ => "none" });
        List<string> printed = [];
        if (setup.Headings)
            printed.Add("headers");
        if (setup.GridLines)
            printed.Add("grid");
        // Excel says this of notes printed where they stand, too. LibreOffice prints notes that show without a word, and with it all of them behind the cells (measured).
        if (setup.Notes == PrintedNotes.AtEnd || setup.Notes == PrintedNotes.AsDisplayed && sheet.Workbook.Said == null)
            printed.Add("annotations");
        printed.AddRange(["objects", "charts", "drawings"]);
        if (sheet.Workbook.Said?.Pages.GetValueOrDefault(sheet) is not { Zeros: false })
            printed.Add("zero-values");
        layout.Attr("style:print", string.Join(' ', printed));
        if (!above || !below)
            layout.Attr("xmlns:fs", told != null ? null : Docx.Wml.Own.NamespaceName).Attr("fs:header", above ? null : Inches(margins.Header)).Attr("fs:footer", below ? null : Inches(margins.Footer));
        layout.End();
        foreach (var (element, shown, room, side) in new[] { ("style:header-style", above, margins.Top - margins.Header, "fo:margin-bottom"), ("style:footer-style", below, margins.Bottom - margins.Footer, "fo:margin-top") })
        {
            if (!shown)
            {
                layout.Start(element).End();
                continue;
            }
            layout.Start(element).Start("style:header-footer-properties").Attr("fo:min-height", Inches(Math.Max(0, room))).Attr("fo:margin-left", "0in").Attr("fo:margin-right", "0in").Attr(side, "0in").End().End();
        }

        var master = Markup.Piece();
        Region(master, "style:header", setup.Header, above);
        // LibreOffice shows a header its page style says nothing of where one for the first page stands beside it, whether that is shown or not (measured).
        if (above)
        {
            Region(master, "style:header-left", setup.EvenHeader, setup.DifferentEvenPages);
            Region(master, "style:header-first", setup.FirstHeader, setup.DifferentFirstPage);
        }
        Region(master, "style:footer", setup.Footer, below);
        if (below)
        {
            Region(master, "style:footer-left", setup.EvenFooter, setup.DifferentEvenPages);
            Region(master, "style:footer-first", setup.FirstFooter, setup.DifferentFirstPage);
        }

        var (looks, texts) = (Encoding.UTF8.GetString(layout.Written), Encoding.UTF8.GetString(master.Written));
        var key = looks + "\n" + texts;
        if (!pages.TryGetValue(key, out var name))
        {
            var number = (pages.Count + 1).ToString(CultureInfo.InvariantCulture);
            pages[key] = name = told != null ? OdsTold.Called("mp", key) : "mp" + number;
            var room = told != null ? OdsTold.Called("pm", key) : "pm" + number;
            layouts.Start("style:page-layout").Attr("style:name", room).Raw(looks).End();
            // LibreOffice calls the page of a sheet of Excel's by the sheet, and its lists of styles show the name.
            masters.Start("style:master-page").Attr("style:name", name).Attr("style:display-name", told != null ? null : "PageStyle_" + sheet.Name).Attr("style:page-layout-name", room).Raw(texts).End();
        }
        return name;
    }

    /// <summary>The paper of a sheet that names none: that of the culture.</summary>
    int culturePaper => culture.Name is "en-US" or "en-CA" ? 1 : 9;

    void Region(Markup output, string element, PageText text, bool shown)
    {
        output.Start(element).Attr("style:display", shown ? null : "false");
        if (shown)
        {
            Part("style:region-left", text.Left);
            Part("style:region-center", text.Center);
            Part("style:region-right", text.Right);
        }
        output.End();

        void Part(string region, string code)
        {
            if (code.Length == 0)
                return;
            output.Start(region).Start("text:p");
            Codes(output, code);
            output.EndTo(output.Depth - 2);
        }
    }

    /// <summary>A header's text with its codes (&amp;P the page, &amp;B bold …) as runs and fields.</summary>
    void Codes(Markup output, string code)
    {
        var normal = book.Styles.DefaultFont;
        var font = normal with { Bold = false, Italic = false, Strike = false, Underline = UnderlineStyle.None, Color = null };
        var text = new StringBuilder();
        void Flush(Action? field = null)
        {
            if (text.Length == 0 && field == null)
                return;
            output.Start("text:span").Attr("text:style-name", PageStyle(font));
            if (text.Length > 0)
                Characters(output, text.ToString());
            text.Clear();
            field?.Invoke();
            output.End();
        }
        void Field(string element, string? name = null, string? value = null) => Flush(() => output.Start(element).Attr(name ?? "", name == null ? null : value).End());
        for (var i = 0; i < code.Length; i++)
        {
            var c = code[i];
            if (c == '\r')
                continue;
            if (c == '\n')
            {
                Flush();
                output.End().Start("text:p");
                continue;
            }
            if (c != '&' || i + 1 >= code.Length)
            {
                text.Append(c);
                continue;
            }
            var next = code[++i];
            switch (char.ToUpperInvariant(next))
            {
                case '&':
                    text.Append('&');
                    break;
                case 'P':
                    Field("text:page-number");
                    break;
                case 'N':
                    // The standard wants a number there; whoever reads the file counts the pages.
                    Flush(() => output.TextElement("text:page-count", "1"));
                    break;
                case 'D':
                    Field("text:date");
                    break;
                case 'T':
                    Field("text:time");
                    break;
                case 'F':
                    Field("text:file-name", "text:display", "name-and-extension");
                    break;
                case 'Z':
                    Field("text:file-name", "text:display", "path");
                    break;
                case 'A':
                    Field("text:sheet-name");
                    break;
                case 'B':
                    Flush();
                    font = font with { Bold = !font.Bold };
                    break;
                case 'I':
                    Flush();
                    font = font with { Italic = !font.Italic };
                    break;
                case 'U' or 'E':
                    Flush();
                    var line = char.ToUpperInvariant(next) == 'U' ? UnderlineStyle.Single : UnderlineStyle.Double;
                    font = font with { Underline = font.Underline == line ? UnderlineStyle.None : line };
                    break;
                case 'S':
                    Flush();
                    font = font with { Strike = !font.Strike };
                    break;
                case 'X' or 'Y':
                    Flush();
                    var shift = char.ToUpperInvariant(next) == 'X' ? FontVerticalAlign.Superscript : FontVerticalAlign.Subscript;
                    font = font with { VerticalAlign = font.VerticalAlign == shift ? FontVerticalAlign.Baseline : shift };
                    break;
                case 'K' when i + 6 < code.Length:
                    {
                        Flush();
                        var value = code.AsSpan(i + 1, 6);
                        if (uint.TryParse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var rgb))
                            font = font with { Color = StyleColor.FromRgb(rgb) };
                        else if (int.TryParse(value[..2], NumberStyles.None, CultureInfo.InvariantCulture, out var theme) && int.TryParse(value[3..], NumberStyles.None, CultureInfo.InvariantCulture, out var tint))
                            font = font with { Color = StyleColor.FromTheme(theme, (value[2] == '-' ? -1 : 1) * tint / 100.0) };
                        i += 6;
                        break;
                    }
                case '"':
                    {
                        Flush();
                        var close = code.IndexOf('"', i + 1);
                        if (close < 0)
                            close = code.Length;
                        var (name, style) = code[(i + 1)..close] is var spec && spec.IndexOf(',') is >= 0 and var comma ? (spec[..comma], spec[(comma + 1)..]) : (spec, "");
                        bool Says(params string[] words) => words.Any(w => style.Contains(w, StringComparison.OrdinalIgnoreCase));
                        font = font with { Name = name is "-" or "" ? font.Name : name, Bold = Says("Bold", "Fett"), Italic = Says("Italic", "Kursiv", "Oblique") };
                        i = close;
                        break;
                    }
                default:
                    if (char.IsAsciiDigit(next))
                    {
                        Flush();
                        var end = i;
                        while (end < code.Length && char.IsAsciiDigit(code[end]))
                            end++;
                        if (int.TryParse(code.AsSpan(i, end - i), NumberStyles.None, CultureInfo.InvariantCulture, out var points) && points > 0)
                            font = font with { Size = points };
                        i = end - 1;
                    }
                    break;
            }
        }
        Flush();
    }

    string PageStyle(CellFont font)
    {
        var properties = styles.Properties(font);
        if (!pageStyles.TryGetValue(properties, out var name))
        {
            pageStyles[properties] = name = told != null ? OdsTold.Called("MT", properties) : "MT" + (pageStyles.Count + 1).ToString(CultureInfo.InvariantCulture);
            pageTexts.Start("style:style").Attr("style:name", name).Attr("style:family", "text").Raw(properties).End();
        }
        return name;
    }
}
