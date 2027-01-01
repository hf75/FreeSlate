using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The styles part of a workbook read from a BIFF file: its fonts, fills and borders as the cell formats (XF records)
/// and what XFExt records add to them give them, the number formats, the cell formats and the named styles' formats,
/// the named styles, the formats of conditional formats (DXF), the palette.
/// </summary>
sealed class XlsxStyles
{
    readonly XlsBook book;
    readonly BookFonts faces;
    readonly (string Major, string Minor) themeFonts;
    readonly List<string> fonts = [];
    readonly Dictionary<string, int> fontIndex = [];
    readonly List<string> fills = [];
    readonly Dictionary<string, int> fillIndex = [];
    readonly List<string> borders = [];
    readonly Dictionary<string, int> borderIndex = [];
    readonly List<string> dxfs = [];

    /// <summary>The place of each XF record among the cell formats (cellXfs) or the named styles' formats (cellStyleXfs).</summary>
    readonly int[] cellIndex;
    readonly int[] styleIndex;
    readonly StringBuilder cellXfs = new();
    readonly StringBuilder styleXfs = new();
    int cellCount, styleCount;

    /// <param name="book">The workbook read.</param>
    /// <param name="faces">The fonts its lines are measured in.</param>
    /// <param name="themeFonts">The names of the theme's fonts for headings and for body text.</param>
    public XlsxStyles(XlsBook book, BookFonts faces, (string Major, string Minor) themeFonts)
    {
        (this.book, this.faces, this.themeFonts) = (book, faces, themeFonts);
        Add(fills, fillIndex, "<fill><patternFill patternType=\"none\"/></fill>");
        Add(fills, fillIndex, "<fill><patternFill patternType=\"gray125\"/></fill>");
        cellIndex = new int[book.Xfs.Count];
        styleIndex = new int[book.Xfs.Count];
        for (var i = 0; i < book.Xfs.Count; i++)
        {
            var xf = book.Xfs[i];
            if (xf.Style)
            {
                styleIndex[i] = styleCount++;
                cellIndex[i] = -1;
            }
            else
            {
                cellIndex[i] = cellCount++;
                styleIndex[i] = -1;
            }
        }
        if (styleCount == 0)
        {
            // A file without a style's format: the Normal style's of a new workbook.
            styleXfs.Append("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>");
            styleCount = 1;
            FontOf(null);
            Add(borders, borderIndex, "<border><left/><right/><top/><bottom/><diagonal/></border>");
        }
        foreach (var xf in book.Xfs)
            Inherit(xf);
        for (var i = 0; i < book.Xfs.Count; i++)
            Format(book.Xfs[i]);
        if (cellCount == 0)
        {
            cellXfs.Append("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>");
            cellCount = 1;
        }
    }

    /// <summary>
    /// What a cell's format has of its style's colors in full: where it does not set an attribute group itself and has
    /// the style's values in it, it is the style's color, though its record gives only the nearest of the palette
    /// (measured with files of Excel 5.0/95, where Excel writes the styles' properties in full and the cells' not at all).
    /// </summary>
    void Inherit(XlsXf xf)
    {
        if (xf.Style || (uint)xf.Parent >= (uint)book.Xfs.Count || book.Xfs[xf.Parent] is not { Style: true } style)
            return;
        void Take(int type, bool same)
        {
            if (same && style.Full != null && style.Full.TryGetValue(type, out var color))
                (xf.Full ??= []).TryAdd(type, color);
        }
        if (!xf.UsedFont && xf.Font == style.Font)
        {
            Take(13, true);
            xf.FontScheme ??= style.FontScheme;
        }
        if (!xf.UsedFill && xf.Pattern == style.Pattern)
        {
            Take(4, xf.PatternColor == style.PatternColor);
            Take(5, xf.BackgroundColor == style.BackgroundColor);
            xf.Gradient ??= style.Gradient;
        }
        if (!xf.UsedBorder)
        {
            Take(7, xf.TopStyle == style.TopStyle && xf.TopColor == style.TopColor);
            Take(8, xf.BottomStyle == style.BottomStyle && xf.BottomColor == style.BottomColor);
            Take(9, xf.LeftStyle == style.LeftStyle && xf.LeftColor == style.LeftColor);
            Take(10, xf.RightStyle == style.RightStyle && xf.RightColor == style.RightColor);
            Take(11, xf.DiagonalStyle == style.DiagonalStyle && xf.DiagonalColor == style.DiagonalColor);
        }
    }

    /// <summary>The cell format of an XF record's number; 0 (the default) for a number that is none or a style's.</summary>
    public int Cell(int xf) => (uint)xf < (uint)cellIndex.Length && cellIndex[xf] >= 0 ? cellIndex[xf] : 0;

    /// <summary>The place of a conditional format's formats among the formats of conditional formats.</summary>
    public int Dxf(string markup)
    {
        dxfs.Add(markup);
        return dxfs.Count - 1;
    }

    static int Add(List<string> list, Dictionary<string, int> index, string markup)
    {
        if (index.TryGetValue(markup, out var found))
            return found;
        list.Add(markup);
        index[markup] = list.Count - 1;
        return list.Count - 1;
    }

    // ------------------------------------------------------------------------------------------------------------
    // Fonts

    /// <summary>A font record by the number the formats give it: number 4 is never written, those after it count from 5.</summary>
    public XlsFont? Font(int index) => Font(book, index);

    public static XlsFont? Font(XlsBook book, int index)
    {
        if (index == 4 || index < 0)
            return null;
        var at = index > 4 ? index - 1 : index;
        return at < book.Fonts.Count ? book.Fonts[at] : null;
    }

    /// <summary>The place of a font record's font among the workbook's fonts.</summary>
    public int FontId(int index) => Font(index) is { } font ? Add(fonts, fontIndex, FontMarkup(font, null, null, "font")) : 0;

    int FontOf(XlsXf? xf)
    {
        var font = xf == null ? null : Font(xf.Font);
        XlsColor? color = null;
        if (xf?.Full != null && xf.Full.TryGetValue(13, out var full) && full.Kind != XlsColor.Unset)
            color = full;
        var (scheme, name) = SchemeOf(xf, font);
        return Add(fonts, fontIndex, FontMarkup(font, color, scheme, "font", name));
    }

    /// <summary>
    /// The theme's font a format's font is, with the name the theme gives it, whatever its record says (measured: Arial of
    /// a file whose theme has Calibri is Calibri). In a file of Excel 5.0/95 it is the record's font: of the theme only
    /// where the theme has the same.
    /// </summary>
    (int? Scheme, string? Name) SchemeOf(XlsXf? xf, XlsFont? font)
    {
        if (xf?.FontScheme is not (1 or 2) || (xf.FontScheme == 1 ? themeFonts.Major : themeFonts.Minor) is var name && book.Version < 0x0600 && !name.Equals(font?.Name, StringComparison.OrdinalIgnoreCase))
            return (null, null);
        return (xf.FontScheme, name);
    }

    /// <summary>The Normal style's font, whose digits columns are measured in.</summary>
    public (string Name, double Size, bool Bold, bool Italic) Normal
    {
        get
        {
            var xf = book.Xfs.Count > 0 ? book.Xfs[0] : null;
            var font = (xf == null ? null : Font(xf.Font)) ?? new XlsFont();
            return (SchemeOf(xf, font).Name ?? font.Name, font.Height / 20.0, font.Weight >= 700, font.Italic);
        }
    }

    readonly Dictionary<int, (int Above, int Below, bool Bottom)> lines = [];

    /// <summary>
    /// How far a line of a cell format's font reaches above its baseline and below it on a screen of 96 dots per inch, in
    /// pixels, and whether texts stand at the bottom of their cells.
    /// </summary>
    /// <param name="xf">The number of the format's record; one that is none or a style's stands for the default format.</param>
    public (int Above, int Below, bool Bottom) Line(int xf)
    {
        var index = Cell(xf);
        if (lines.TryGetValue(index, out var line))
            return line;
        var record = Array.IndexOf(cellIndex, index) is >= 0 and var at ? book.Xfs[at] : null;
        var font = (record == null ? null : Font(record.Font)) ?? new XlsFont();
        var data = faces.Font(SchemeOf(record, font).Name ?? font.Name, font.Family, font.Weight >= 700, font.Italic).Data;
        var (above, below) = PrintMetrics.ScreenLine(data, TextMeasurer.PixelsPerEm(font.Height / 20.0));
        return lines[index] = (above, below, record == null || record.Vertical == 2);
    }

    /// <summary>The markup of a font, as a cell format's font (font, name) or a run's (rPr, rFont).</summary>
    /// <param name="name">Another name than the font record's.</param>
    public string FontMarkup(XlsFont? font, XlsColor? fullColor, int? scheme, string element, string? name = null)
    {
        font ??= new XlsFont();
        name ??= font.Name;
        var markup = new StringBuilder("<").Append(element).Append('>');
        if (element == "rPr")
        {
            // A run's properties in the order Excel writes them.
            if (font.Weight >= 700)
                markup.Append("<b/>");
            if (font.Italic)
                markup.Append("<i/>");
            if (font.Strike)
                markup.Append("<strike/>");
            if (font.Condense)
                markup.Append("<condense/>");
            if (font.Extend)
                markup.Append("<extend/>");
            if (font.Outline)
                markup.Append("<outline/>");
            if (font.Shadow)
                markup.Append("<shadow/>");
            Underline(markup, font.Underline);
            if (font.Script is 1 or 2)
                markup.Append("<vertAlign val=\"").Append(font.Script == 1 ? "superscript" : "subscript").Append("\"/>");
            markup.Append("<sz val=\"").Append(Points(font.Height)).Append("\"/>");
            FontColor(markup, font, fullColor);
            markup.Append("<rFont val=\"").Append(XmlOut.Escape(name, attribute: true)).Append("\"/>");
        }
        else
        {
            if (font.Weight >= 700)
                markup.Append("<b/>");
            if (font.Italic)
                markup.Append("<i/>");
            if (font.Strike)
                markup.Append("<strike/>");
            if (font.Condense)
                markup.Append("<condense/>");
            if (font.Extend)
                markup.Append("<extend/>");
            if (font.Outline)
                markup.Append("<outline/>");
            if (font.Shadow)
                markup.Append("<shadow/>");
            Underline(markup, font.Underline);
            if (font.Script is 1 or 2)
                markup.Append("<vertAlign val=\"").Append(font.Script == 1 ? "superscript" : "subscript").Append("\"/>");
            markup.Append("<sz val=\"").Append(Points(font.Height)).Append("\"/>");
            FontColor(markup, font, fullColor);
            markup.Append("<name val=\"").Append(XmlOut.Escape(name, attribute: true)).Append("\"/>");
        }
        // Some files hold more in the family's byte than one of its five values: Excel then takes none (measured with 16 to 110).
        if (font.Family is > 0 and <= 5)
            markup.Append("<family val=\"").Append(font.Family).Append("\"/>");
        if (font.Charset != 0)
            markup.Append("<charset val=\"").Append(font.Charset).Append("\"/>");
        if (scheme is 1 or 2)
            markup.Append("<scheme val=\"").Append(scheme == 1 ? "major" : "minor").Append("\"/>");
        return markup.Append("</").Append(element).Append('>').ToString();
    }

    static void Underline(StringBuilder markup, int underline)
    {
        switch (underline)
        {
            case 1:
                markup.Append("<u/>");
                break;
            case 2:
                markup.Append("<u val=\"double\"/>");
                break;
            case 0x21:
                markup.Append("<u val=\"singleAccounting\"/>");
                break;
            case 0x22:
                markup.Append("<u val=\"doubleAccounting\"/>");
                break;
        }
    }

    void FontColor(StringBuilder markup, XlsFont font, XlsColor? fullColor)
    {
        if (fullColor is { } full)
            Color(markup, "color", full);
        else if (font.Color != 0x7FFF)
            markup.Append("<color indexed=\"").Append(font.Color).Append("\"/>");
    }

    /// <summary>A size in points from twentieths: 10, 11.5, 8.25.</summary>
    static string Points(int twentieths) => (twentieths / 20.0).ToString(CultureInfo.InvariantCulture);

    /// <summary>A color element in full: automatic, by the palette, by red, green and blue, or of the theme with a tint.</summary>
    public static void Color(StringBuilder markup, string element, XlsColor color)
    {
        markup.Append('<').Append(element);
        switch (color.Kind)
        {
            case XlsColor.Auto:
                markup.Append(" auto=\"1\"");
                break;
            case XlsColor.Indexed:
                markup.Append(" indexed=\"").Append(color.Value).Append('"');
                break;
            case XlsColor.Rgb:
                markup.Append(" rgb=\"FF").Append(color.Value.ToString("X6", CultureInfo.InvariantCulture)).Append('"');
                break;
            default:
                markup.Append(" theme=\"").Append(color.Value).Append('"');
                break;
        }
        if (color.Tint != 0)
            markup.Append(" tint=\"").Append(Tint(color.Tint)).Append('"');
        markup.Append("/>");
    }

    /// <summary>A tint as Excel writes it: fifteen digits.</summary>
    /// <summary>A tint as Excel writes one: seventeen digits at most, without the zeros at the end (measured).</summary>
    static string Tint(double tint) => tint.ToString("G17", CultureInfo.InvariantCulture);

    // ------------------------------------------------------------------------------------------------------------
    // Fills and borders

    static readonly string[] Patterns =
    [
        "none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical", "darkDown", "darkUp",
        "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid", "lightTrellis",
        "gray125", "gray0625",
    ];

    int FillOf(XlsXf xf)
    {
        var markup = new StringBuilder("<fill>");
        if (xf.Gradient is { } gradient)
            Gradient(markup, gradient);
        else
        {
            var pattern = xf.Pattern < Patterns.Length ? Patterns[xf.Pattern] : "none";
            if (xf.Pattern == 0)
                markup.Append("<patternFill patternType=\"none\"/>");
            else
            {
                // The colors as Excel converts them (measured): a pattern's color of the system's foreground (64)
                // is no color; the system's background (65) behind a pattern is none either, unless the pattern is
                // not solid and has a color of its own.
                markup.Append("<patternFill patternType=\"").Append(pattern).Append("\">");
                var colored = FillColor(markup, "fgColor", xf, 4, xf.PatternColor, 64);
                FillColor(markup, "bgColor", xf, 5, xf.BackgroundColor, xf.Pattern != 1 && colored ? -1 : 65);
                markup.Append("</patternFill>");
            }
        }
        return Add(fills, fillIndex, markup.Append("</fill>").ToString());
    }

    /// <summary>Writes a color of a fill unless it is the index that stands for none; whether it wrote one.</summary>
    /// <summary>A gradient fill ([MS-XLS] 2.5.287 XFExtGradient) as the gradientFill element.</summary>
    public static void Gradient(StringBuilder markup, XlsGradient gradient)
    {
        markup.Append("<gradientFill");
        if (gradient.Path)
        {
            markup.Append(" type=\"path\"");
            if (gradient.Left != 0)
                markup.Append(" left=\"").Append(Number(gradient.Left)).Append('"');
            if (gradient.Right != 0)
                markup.Append(" right=\"").Append(Number(gradient.Right)).Append('"');
            if (gradient.Top != 0)
                markup.Append(" top=\"").Append(Number(gradient.Top)).Append('"');
            if (gradient.Bottom != 0)
                markup.Append(" bottom=\"").Append(Number(gradient.Bottom)).Append('"');
        }
        else if (gradient.Degree != 0)
            markup.Append(" degree=\"").Append(Number(gradient.Degree)).Append('"');
        markup.Append('>');
        foreach (var (position, color) in gradient.Stops)
        {
            markup.Append("<stop position=\"").Append(Number(position)).Append("\">");
            Color(markup, "color", color);
            markup.Append("</stop>");
        }
        markup.Append("</gradientFill>");
    }

    static bool FillColor(StringBuilder markup, string element, XlsXf xf, int type, int index, int none)
    {
        if (xf.Full != null && xf.Full.TryGetValue(type, out var full) && full.Kind != XlsColor.Unset)
            Color(markup, element, full);
        else if (index != none)
            markup.Append('<').Append(element).Append(" indexed=\"").Append(index).Append("\"/>");
        else
            return false;
        return true;
    }

    static readonly string[] BorderStyles =
    [
        "", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot",
        "dashDotDot", "mediumDashDotDot", "slantDashDot",
    ];

    int BorderOf(XlsXf xf)
    {
        var markup = new StringBuilder("<border");
        if (xf.DiagonalUp)
            markup.Append(" diagonalUp=\"1\"");
        if (xf.DiagonalDown)
            markup.Append(" diagonalDown=\"1\"");
        markup.Append('>');
        Side(markup, "left", xf, xf.LeftStyle, xf.LeftColor, 9);
        Side(markup, "right", xf, xf.RightStyle, xf.RightColor, 10);
        Side(markup, "top", xf, xf.TopStyle, xf.TopColor, 7);
        Side(markup, "bottom", xf, xf.BottomStyle, xf.BottomColor, 8);
        Side(markup, "diagonal", xf, xf.DiagonalUp || xf.DiagonalDown ? xf.DiagonalStyle : 0, xf.DiagonalColor, 11);
        return Add(borders, borderIndex, markup.Append("</border>").ToString());
    }

    static void Side(StringBuilder markup, string element, XlsXf xf, int style, int color, int type)
    {
        if (style <= 0 || style >= BorderStyles.Length)
        {
            markup.Append('<').Append(element).Append("/>");
            return;
        }
        markup.Append('<').Append(element).Append(" style=\"").Append(BorderStyles[style]).Append("\">");
        if (xf.Full != null && xf.Full.TryGetValue(type, out var full) && full.Kind != XlsColor.Unset)
            Color(markup, "color", full);
        else
            markup.Append("<color indexed=\"").Append(color).Append("\"/>");
        markup.Append("</").Append(element).Append('>');
    }

    static string Number(double value) => value.ToString("R", CultureInfo.InvariantCulture);

    // ------------------------------------------------------------------------------------------------------------
    // Cell formats

    static readonly string[] Horizontals = ["general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];
    static readonly string[] Verticals = ["top", "center", "bottom", "justify", "distributed"];

    void Format(XlsXf xf)
    {
        var target = xf.Style ? styleXfs : cellXfs;
        var font = FontOf(xf);
        var fill = FillOf(xf);
        var border = BorderOf(xf);
        target.Append("<xf numFmtId=\"").Append(NumberFormatOf(xf.Format)).Append("\" fontId=\"").Append(font)
            .Append("\" fillId=\"").Append(fill).Append("\" borderId=\"").Append(border).Append('"');
        if (!xf.Style)
        {
            var parent = (uint)xf.Parent < (uint)styleIndex.Length && styleIndex[xf.Parent] >= 0 ? styleIndex[xf.Parent] : 0;
            target.Append(" xfId=\"").Append(parent).Append('"');
            if (xf.Prefix)
                target.Append(" quotePrefix=\"1\"");
            if (xf.Button)
                target.Append(" pivotButton=\"1\"");
            if (xf.UsedNumber)
                target.Append(" applyNumberFormat=\"1\"");
            if (xf.UsedFont)
                target.Append(" applyFont=\"1\"");
            if (xf.UsedFill)
                target.Append(" applyFill=\"1\"");
            if (xf.UsedBorder)
                target.Append(" applyBorder=\"1\"");
            if (xf.UsedAlignment)
                target.Append(" applyAlignment=\"1\"");
            if (xf.UsedProtection)
                target.Append(" applyProtection=\"1\"");
        }
        else
        {
            // A style's format leaves out what the bits say it does not set.
            if (xf.UsedNumber)
                target.Append(" applyNumberFormat=\"0\"");
            if (xf.UsedFont)
                target.Append(" applyFont=\"0\"");
            if (xf.UsedFill)
                target.Append(" applyFill=\"0\"");
            if (xf.UsedBorder)
                target.Append(" applyBorder=\"0\"");
            if (xf.UsedAlignment)
                target.Append(" applyAlignment=\"0\"");
            if (xf.UsedProtection)
                target.Append(" applyProtection=\"0\"");
        }
        var alignment = Alignment(xf);
        var protection = xf.Locked && !xf.Hidden ? "" : $"<protection{(xf.Locked ? "" : " locked=\"0\"")}{(xf.Hidden ? " hidden=\"1\"" : "")}/>";
        if (alignment.Length == 0 && protection.Length == 0)
            target.Append("/>");
        else
            target.Append('>').Append(alignment).Append(protection).Append("</xf>");
    }

    static string Alignment(XlsXf xf)
    {
        var markup = new StringBuilder();
        if (xf.Horizontal is > 0 and < 8)
            markup.Append(" horizontal=\"").Append(Horizontals[xf.Horizontal]).Append('"');
        if (xf.Vertical is >= 0 and < 5 && xf.Vertical != 2)
            markup.Append(" vertical=\"").Append(Verticals[xf.Vertical]).Append('"');
        if (xf.Rotation is > 0 and <= 180 or 255)
            markup.Append(" textRotation=\"").Append(xf.Rotation).Append('"');
        if (xf.Wrap)
            markup.Append(" wrapText=\"1\"");
        var indent = xf.FullIndent ?? xf.Indent;
        if (indent > 0)
            markup.Append(" indent=\"").Append(indent).Append('"');
        if (xf.JustifyLast)
            markup.Append(" justifyLastLine=\"1\"");
        if (xf.Shrink)
            markup.Append(" shrinkToFit=\"1\"");
        if (xf.ReadingOrder is 1 or 2)
            markup.Append(" readingOrder=\"").Append(xf.ReadingOrder).Append('"');
        return markup.Length == 0 ? "" : "<alignment" + markup + "/>";
    }

    // ------------------------------------------------------------------------------------------------------------
    // The part

    static readonly string[] BuiltInStyles =
    [
        "Normal", "RowLevel_", "ColLevel_", "Comma", "Currency", "Percent", "Comma [0]", "Currency [0]", "Hyperlink",
        "Followed Hyperlink", "Note", "Warning Text", "Emphasis 1", "Emphasis 2", "Emphasis 3", "Title", "Heading 1",
        "Heading 2", "Heading 3", "Heading 4", "Input", "Output", "Calculation", "Check Cell", "Linked Cell", "Total",
        "Good", "Bad", "Neutral", "Accent1", "20% - Accent1", "40% - Accent1", "60% - Accent1", "Accent2",
        "20% - Accent2", "40% - Accent2", "60% - Accent2", "Accent3", "20% - Accent3", "40% - Accent3", "60% - Accent3",
        "Accent4", "20% - Accent4", "40% - Accent4", "60% - Accent4", "Accent5", "20% - Accent5", "40% - Accent5",
        "60% - Accent5", "Accent6", "20% - Accent6", "40% - Accent6", "60% - Accent6", "Explanatory Text",
    ];

    /// <summary>The number formats that have a code of their own in the package, by their numbers there.</summary>
    readonly SortedDictionary<int, string> codes = [];

    /// <summary>The numbers formats of the file have in the package where they are others.</summary>
    readonly Dictionary<int, int> renumbered = [];

    /// <summary>
    /// The number a number format has in the package. A file says the codes of the formats for money (5 to 8 and 37 to
    /// 44) in the currency of the machine it was written on, while a package's reader takes these numbers for the formats
    /// of its own machine: they get numbers of their own there, as do codes under numbers that stand for something else
    /// in a package. All as Excel does it (measured). The numbers East Asian versions of Excel keep for their dates and
    /// times (27 to 36, 50 to 58) stay where the file has no code for them: what they show is the workbook's culture's to
    /// say (<see cref="FormatWords.Code"/>); a German Excel makes its short date and its time of them, as it shows them (measured).
    /// </summary>
    int NumberFormatOf(int id)
    {
        if (renumbered.TryGetValue(id, out var known))
            return known;
        if (!book.Formats.TryGetValue(id, out var code))
            return renumbered[id] = id;
        code = Formats.NumberFormat.Filed(code);
        if (id < 164)
        {
            var builtIn = Culture.EnUS.Words.BuiltIn.TryGetValue(id, out var usual) && id is not (>= 5 and <= 8 or >= 37 and <= 44);
            if (id == 0 || builtIn && (id is 14 or 22 || code == Formats.NumberFormat.Filed(usual!)))
                return renumbered[id] = id;
            var given = codes.FirstOrDefault(c => c.Value == code);
            if (given.Value != null)
                return renumbered[id] = given.Key;
            // After the numbers the file itself uses.
            renumbered[id] = Math.Max(163, Math.Max(codes.Keys.DefaultIfEmpty(163).Max(), book.Formats.Keys.Max())) + 1;
        }
        else
            renumbered[id] = id;
        codes[renumbered[id]] = code;
        return renumbered[id];
    }

    /// <summary>The styles part.</summary>
    public byte[] Part()
    {
        var markup = new StringBuilder(XmlOut.Declaration);
        markup.Append("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
        foreach (var id in book.FormatOrder.Where(id => id >= 164))
            NumberFormatOf(id);
        if (codes.Count > 0)
        {
            markup.Append("<numFmts count=\"").Append(codes.Count).Append("\">");
            foreach (var (id, code) in codes)
                markup.Append("<numFmt numFmtId=\"").Append(id).Append("\" formatCode=\"").Append(XmlOut.Escape(code, attribute: true)).Append("\"/>");
            markup.Append("</numFmts>");
        }
        List("fonts", fonts, markup);
        List("fills", fills, markup);
        List("borders", borders, markup);
        markup.Append("<cellStyleXfs count=\"").Append(styleCount).Append("\">").Append(styleXfs).Append("</cellStyleXfs>");
        markup.Append("<cellXfs count=\"").Append(cellCount).Append("\">").Append(cellXfs).Append("</cellXfs>");
        CellStyles(markup);
        markup.Append("<dxfs count=\"").Append(dxfs.Count).Append('"');
        if (dxfs.Count == 0)
            markup.Append("/>");
        else
        {
            markup.Append('>');
            foreach (var dxf in dxfs)
                markup.Append(dxf);
            markup.Append("</dxfs>");
        }
        markup.Append("<tableStyles count=\"0\" defaultTableStyle=\"TableStyleMedium2\" defaultPivotStyle=\"PivotStyleLight16\"/>");
        if (book.Palette is { } palette)
        {
            markup.Append("<colors><indexedColors>");
            for (var i = 0; i < 8; i++)
                markup.Append("<rgbColor rgb=\"FF").Append(Styles.Palette.Default[i].ToString("X6", CultureInfo.InvariantCulture)).Append("\"/>");
            for (var i = 0; i < 56; i++)
            {
                var color = i < palette.Length ? palette[i] : Styles.Palette.Default[i + 8];
                markup.Append("<rgbColor rgb=\"FF").Append(color.ToString("X6", CultureInfo.InvariantCulture)).Append("\"/>");
            }
            markup.Append("</indexedColors></colors>");
        }
        markup.Append("</styleSheet>");
        return Encoding.UTF8.GetBytes(markup.ToString());
    }

    static void List(string element, List<string> items, StringBuilder markup)
    {
        markup.Append('<').Append(element).Append(" count=\"").Append(items.Count).Append("\">");
        foreach (var item in items)
            markup.Append(item);
        markup.Append("</").Append(element).Append('>');
    }

    void CellStyles(StringBuilder markup)
    {
        var styles = new StringBuilder();
        var count = 0;
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var style in book.Styles)
        {
            if ((uint)style.Xf >= (uint)styleIndex.Length || styleIndex[style.Xf] < 0)
                continue;
            string name;
            if (style.BuiltIn)
            {
                // The name the file gives it (STYLEEXT, in the language of the Excel that wrote it), else Excel's English one.
                var id = style.BuiltInId;
                if (style.Name is { Length: > 0 } given)
                    name = given;
                else
                {
                    name = id < BuiltInStyles.Length ? BuiltInStyles[id] : "Style " + id;
                    if (id is 1 or 2)
                        name += (style.Level + 1).ToString(CultureInfo.InvariantCulture);
                }
            }
            else
                name = style.Name ?? "";
            if (name.Length == 0 || !names.Add(name))
                continue;
            styles.Append("<cellStyle name=\"").Append(XmlOut.Escape(XString.Encode(name), attribute: true)).Append("\" xfId=\"").Append(styleIndex[style.Xf]).Append('"');
            if (style.BuiltIn && style.BuiltInId < BuiltInStyles.Length)
            {
                styles.Append(" builtinId=\"").Append(style.BuiltInId).Append('"');
                if (style.BuiltInId is 1 or 2)
                    styles.Append(" iLevel=\"").Append(style.Level).Append('"');
            }
            if (style.Hidden)
                styles.Append(" hidden=\"1\"");
            if (style.Custom && style.BuiltIn)
                styles.Append(" customBuiltin=\"1\"");
            styles.Append("/>");
            count++;
        }
        if (count == 0)
        {
            styles.Append("<cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/>");
            count = 1;
        }
        markup.Append("<cellStyles count=\"").Append(count).Append("\">").Append(styles).Append("</cellStyles>");
    }
}
