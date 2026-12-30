using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Ods;

// How the sheets print: the page of a table's master page with its headers and footers, the ranges that print, the
// rows and columns at the top and left of every page, the breaks set by hand.
sealed partial class OdsReader
{
    void Page(OdsSheet from, Worksheet sheet)
    {
        if (!styles.MasterPages.TryGetValue(styles.Find(from.StyleName, "table")?.MasterPage ?? "Default", out var master))
        {
            // The page LibreOffice takes has room for a header and a footer, and prints the notes that show.
            if (sheet.Workbook.Said is { } usual && sheet.PageSetup.Margins is var own)
            {
                usual.Pages[sheet] = new(own.Top, own.Header, OtherBand, own.Bottom, own.Footer, OtherBand, 0);
                sheet.PageSetup = sheet.PageSetup with { Notes = PrintedNotes.AsDisplayed };
            }
            return;
        }
        var said = (string?)master.Attribute(OdsNs.XStyle + "page-layout-name") is { } name && styles.PageLayouts.TryGetValue(name, out var layout)
            ? layout.Element(OdsNs.XStyle + "page-layout-properties") : null;
        string? Said(XNamespace space, string attribute) => (string?)said?.Attribute(space + attribute);
        if (said != null && sheet.Workbook.Said is { } sizes)
        {
            var margins = sheet.PageSetup.Margins;
            sizes.Pages[sheet] = new(margins.Top, margins.Header, Band("header", "margin-bottom"), margins.Bottom, margins.Footer, Band("footer", "margin-top"),
                Whole(Said(OdsNs.XStyle, "scale-to-pages")) ?? 0)
            {
                Zeros = Said(OdsNs.XStyle, "print")?.Contains("zero-values", StringComparison.Ordinal) != false,
            };

            // Without a header shown there is no room for one either.
            SaidBand Band(string element, string side)
            {
                if (Shown(element) == null)
                    return SaidBand.None;
                if (Properties(element) is not { HasAttributes: true } properties)
                    return OtherBand;
                double? Points(XNamespace space, string name) => OdsUnits.Points(space == OdsNs.XFo ? Side(properties, name) : (string?)properties.Attribute(space + name));
                // Two centimeters stay free towards the cells where the file does not say how much (measured with LibreOffice under five page margins).
                return new(Points(OdsNs.XSvg, "height") ?? Points(OdsNs.XFo, "min-height") ?? 0, Points(OdsNs.XFo, side) ?? 2 / 2.54 * 72, Points(OdsNs.XFo, "margin-left") ?? 0, Points(OdsNs.XFo, "margin-right") ?? 0,
                    Points(OdsNs.XSvg, "height") != null);
            }
        }
        var landscape = Said(OdsNs.XStyle, "print-orientation") == "landscape";
        var (width, height) = (Millimetres(Said(OdsNs.XFo, "page-width")), Millimetres(Said(OdsNs.XFo, "page-height")));
        if (landscape)
            (width, height) = (height, width);
        var printed = (Said(OdsNs.XStyle, "print") ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries);
        var centered = Said(OdsNs.XStyle, "table-centering");
        PageFit? fit = null;
        // Files of the version before write the two in LibreOffice's own namespace.
        if (Whole(Said(OdsNs.XStyle, "scale-to-X") ?? Said(OdsNs.XLoext, "scale-to-X")) is var across && Whole(Said(OdsNs.XStyle, "scale-to-Y") ?? Said(OdsNs.XLoext, "scale-to-Y")) is var down && (across > 0 || down > 0))
            fit = new PageFit(across ?? 0, down ?? 0);
        else if (Whole(Said(OdsNs.XStyle, "scale-to-pages")) is > 0 and var pages)
            fit = new PageFit(1, pages);
        var scale = Said(OdsNs.XStyle, "scale-to")?.TrimEnd('%') is { } percent && double.TryParse(percent, NumberStyles.Float, CultureInfo.InvariantCulture, out var share) ? (int)Math.Clamp(Math.Round(share), 10, 400) : 100;

        // One the page's style says nothing of LibreOffice does not show, unless one for the first page stands beside it or one for the left pages that is shown
        // (measured, only in spreadsheets).
        XElement? Shown(string element) => master.Element(OdsNs.XStyle + element) is { } region && Displayed(region)
            && (sheet.Workbook.Said == null || said == null || Properties(element.Split('-')[0])?.HasAttributes == true || Others(element.Split('-')[0])) ? region : null;
        bool Others(string band) => master.Element(OdsNs.XStyle + (band + "-first")) != null || master.Element(OdsNs.XStyle + (band + "-left")) is { } left && Displayed(left);
        XElement? Properties(string band) => said!.Parent!.Element(OdsNs.XStyle + (band + "-style"))?.Element(OdsNs.XStyle + "header-footer-properties");
        static bool Displayed(XElement region) => (string?)region.Attribute(OdsNs.XStyle + "display") != "false";
        var (header, footer) = (Region(Shown("header")), Region(Shown("footer")));
        var (left, leftFoot, first, firstFoot) = (Shown("header-left"), Shown("footer-left"), Shown("header-first"), Shown("footer-first"));
        var (even, opening) = (left != null || leftFoot != null, first != null || firstFoot != null);
        sheet.PageSetup = sheet.PageSetup with
        {
            Orientation = landscape ? PageOrientation.Landscape : PageOrientation.Portrait, PaperSize = Paper.Number(width, height), Fit = fit, Scale = fit == null ? scale : 100,
            CenterHorizontally = centered is "horizontal" or "both", CenterVertically = centered is "vertical" or "both", GridLines = printed.Contains("grid"), Headings = printed.Contains("headers"),
            Notes = printed.Contains("annotations") ? PrintedNotes.AtEnd : sheet.Workbook.Said != null ? PrintedNotes.AsDisplayed : PrintedNotes.None, OverThenDown = Said(OdsNs.XStyle, "print-page-order") == "ltr", FirstPageNumber = Whole(Said(OdsNs.XStyle, "first-page-number")),
            Header = header, Footer = footer, DifferentEvenPages = even, EvenHeader = left != null ? Region(left) : even ? header : new PageText(), EvenFooter = leftFoot != null ? Region(leftFoot) : even ? footer : new PageText(),
            DifferentFirstPage = opening, FirstHeader = first != null ? Region(first) : opening ? header : new PageText(), FirstFooter = firstFoot != null ? Region(firstFoot) : opening ? footer : new PageText(),
        };
        // A paper none of the usual ones is as large as is named by its sides. One the file does not say is unknown, which Excel writes as 0 when it saves such a file as a
        // workbook of its own: without a number it would be Letter.
        var sized = width > 0 && height > 0;
        if (sized && sheet.Workbook.Said?.Pages is { } exact && exact.TryGetValue(sheet, out var kept))
            exact[sheet] = kept with { Paper = (width, height) };
        if (!sized || Paper.Number(width, height) == 0)
        {
            Editing.SheetSections.Change(sheet, "pageSetup", setup =>
            {
                setup.SetAttributeValue("paperSize", sized ? null : 0);
                setup.SetAttributeValue("paperWidth", sized ? Number(Math.Round(width, 3)) + "mm" : null);
                setup.SetAttributeValue("paperHeight", sized ? Number(Math.Round(height, 3)) + "mm" : null);
            });
        }
    }

    /// <summary>The room for headers, and for footers, where a file says nothing of its pages: 7.5 millimetres, 2.5 of them between them and the cells.</summary>
    static readonly SaidBand OtherBand = new(7.5 / 25.4 * 72, 2.5 / 25.4 * 72, 0, 0, false);

    static double Millimetres(string? length) => (OdsUnits.Points(length) ?? 0) * 25.4 / 72;

    /// <summary>A header or footer: its three parts, or a text that stands in the middle.</summary>
    PageText Region(XElement? region)
    {
        if (region == null)
            return new PageText();
        var (left, center, right) = (region.Element(OdsNs.XStyle + "region-left"), region.Element(OdsNs.XStyle + "region-center"), region.Element(OdsNs.XStyle + "region-right"));
        return left == null && center == null && right == null ? new PageText(Center: Codes(region)) : new PageText(Codes(left), Codes(center), Codes(right));
    }

    /// <summary>The paragraphs of a header's part with Excel's codes for its fields and fonts.</summary>
    string Codes(XElement? part)
    {
        if (part == null)
            return "";
        var normal = styles.Resolved(formats.DefaultStyle, "text");
        var code = new StringBuilder();
        var font = Letter(normal);
        var usual = font;
        var sized = false;
        foreach (var (paragraph, number) in part.Elements(OdsNs.XText + "p").Select((p, i) => (p, i)))
        {
            if (number > 0)
                code.Append('\n');
            Walk(paragraph, usual);
        }
        return code.ToString();

        void Walk(XElement element, PageFont look)
        {
            foreach (var node in element.Nodes())
            {
                switch (node)
                {
                    case XText text:
                        Write(look, text.Value.ReplaceLineEndings(" ").Replace("&", "&&", StringComparison.Ordinal));
                        break;
                    case XElement { Name.LocalName: "span" } span:
                        {
                            var style = styles.Page((string?)span.Attribute(OdsNs.XText + "style-name"));
                            var letters = new Dictionary<string, string>(normal, StringComparer.Ordinal);
                            OdsStyles.Lay(letters, styles.Said(style, "text"));
                            Walk(span, style == null ? look : Letter(letters));
                            break;
                        }
                    case XElement field:
                        {
                            var display = (string?)field.Attribute(OdsNs.XText + "display");
                            var value = field.Name.LocalName switch
                            {
                                "page-number" => "&P",
                                "page-count" => "&N",
                                "date" => "&D",
                                "time" => "&T",
                                "sheet-name" => "&A",
                                "file-name" => display switch { "path" => "&Z", "name" or "name-and-extension" => "&F", _ => "&Z&F" },
                                "s" => new string(' ', Math.Clamp(Whole((string?)field.Attribute(OdsNs.XText + "c")) ?? 1, 1, 255)),
                                "tab" => " ",
                                "line-break" => "\n",
                                "a" => null,
                                _ => field.Value,
                            };
                            if (value == null)
                                Walk(field, look);
                            else
                                Write(look, value);
                            break;
                        }
                }
            }
        }

        void Write(PageFont look, string text)
        {
            if (text.Length == 0)
                return;
            if (look.Name != font.Name || look.Bold != font.Bold || look.Italic != font.Italic)
                code.Append("&\"").Append(look.Name).Append(',').Append((look.Bold, look.Italic) switch { (true, true) => "Bold Italic", (true, _) => "Bold", (_, true) => "Italic", _ => "Regular" }).Append('"');
            if (look.Size != font.Size)
            {
                code.Append('&').Append(look.Size.ToString(CultureInfo.InvariantCulture));
                sized = true;
            }
            if (look.Line != font.Line)
                code.Append(look.Line == 0 ? font.Line == 1 ? "&U" : "&E" : look.Line == 1 ? "&U" : "&E");
            if (look.Strike != font.Strike)
                code.Append("&S");
            if (look.Shift != font.Shift)
                code.Append((look.Shift == 0 ? font.Shift : look.Shift) > 0 ? "&X" : "&Y");
            if (look.Color != font.Color)
                code.Append("&K").Append(look.Color ?? "000000");
            // A number right after the size would be read as part of it.
            if (sized && code.Length > 0 && char.IsAsciiDigit(code[^1]) && char.IsAsciiDigit(text[0]))
                code.Append(' ');
            sized = false;
            font = look;
            code.Append(text);
        }
    }

    /// <summary>How the letters of a header look: an underline (1 single, 2 double), above (1) or below (-1) the line, the color as six digits.</summary>
    sealed record PageFont(string Name, int Size, bool Bold, bool Italic, int Line, bool Strike, int Shift, string? Color);

    PageFont Letter(Dictionary<string, string> text)
    {
        var family = OdsCellFormats.FontName(text) ?? (text.GetValueOrDefault("fo:font-family") is { } named ? OdsStyles.Unquote(named) : formats.UsualFont);
        var line = text.GetValueOrDefault("style:text-underline-style") is null or "none" ? 0 : text.GetValueOrDefault("style:text-underline-type") == "double" ? 2 : 1;
        var shift = text.GetValueOrDefault("style:text-position")?.TrimStart() is { Length: > 0 } position ? position.StartsWith("super", StringComparison.Ordinal) ? 1 : position.StartsWith("sub", StringComparison.Ordinal) || position[0] == '-' ? -1
            : position[0] == '0' ? 0 : 1 : 0;
        var color = OdsCellFormats.Color(OdsStyles.Letters(text)) is { Length: 8 } argb ? argb[2..].ToUpperInvariant() : null;
        return new PageFont(family, (int)Math.Round(OdsUnits.Points(text.GetValueOrDefault("fo:font-size")) ?? formats.UsualSize), OdsCellFormats.Bold(text.GetValueOrDefault("fo:font-weight") ?? ""),
            text.GetValueOrDefault("fo:font-style") is "italic" or "oblique", line, (text.GetValueOrDefault("style:text-line-through-style") ?? "none") != "none", shift, color == "000000" ? null : color);
    }

    // ---------------------------------------------------------------- what prints

    void Printed(OdsSheet from, Worksheet sheet)
    {
        var ranges = Addresses(from.PrintRanges).Select(a => a.Range).ToList();
        if (ranges.Count > 0)
            Try(() => sheet.SetPrintArea(string.Join(",", ranges.Select(r => r.ToString()))));
        else if (!from.Prints)
            sheet.IsPrinted = false;
        if (from.HeaderRows != null || from.HeaderColumns != null)
        {
            Try(() => sheet.SetPrintTitles(from.HeaderRows is var (top, bottom) ? $"{top + 1}:{bottom + 1}" : null,
                from.HeaderColumns is var (first, last) ? $"{CellRef.ColumnName(first)}:{CellRef.ColumnName(last)}" : null));
        }
        foreach (var row in from.Rows)
        {
            if (row is { First: > 0, Count: 1 } && Breaks(row.Style, "table-row", "row"))
                Try(() => sheet.AddRowBreak(row.First));
        }
        foreach (var column in from.Columns)
        {
            if (column is { First: > 0, Count: 1 } && Breaks(column.Style, "table-column", "column"))
                Try(() => sheet.AddColumnBreak(column.First));
        }
    }

    bool Breaks(string? style, string family, string kind) => styles.Find(style, family) is { } found && styles.Resolved(found, kind).GetValueOrDefault("fo:break-before") == "page";
}
