using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Styles;
using FreeSlate.Xlsx.Xlsb;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// The styles of an OpenDocument file made from a workbook's formats: its named styles as the file's (Normal as
/// "Default", which every other is built on), each format cells have as an automatic style built on its named style that
/// says what differs from it, and the styles of columns, rows, tables and runs of text. What OpenDocument has no words
/// for becomes what comes nearest: a pattern or a gradient the color it has from afar, a slanted line a dashed one.
/// </summary>
sealed class OdsStyleWriter
{
    readonly Workbook book;
    readonly Stylesheet styles;
    readonly Culture culture;
    readonly OdsNumberStyles numbers;
    readonly Markup data = Markup.Piece(), named = Markup.Piece(), conditional = Markup.Piece(), automatic = Markup.Piece(), texts = Markup.Piece();
    readonly Dictionary<Key, (string Name, string Type)> cells = [];
    readonly Dictionary<(int Format, int Conditions), (string Name, string Type)> byIndex = [];
    readonly Dictionary<int, (string Name, Said Said, string Data)> namedStyles = [];
    readonly Dictionary<(double, bool), string> columns = [];
    readonly Dictionary<(double, bool, bool), string> rows = [];
    readonly Dictionary<(string?, bool, uint?, bool), string> tables = [];
    readonly Dictionary<string, string> runs = new(StringComparer.Ordinal);
    readonly Dictionary<FormatChange, string> looks = [];
    readonly SortedSet<string> fonts = new(StringComparer.Ordinal);
    readonly List<List<(string Condition, string Style, string? Base, string Print)>> conditions = [[]];

    /// <summary>Whether the styles are called by what they say, and say all of it (see <see cref="OdsTold"/>).</summary>
    readonly bool told;

    /// <summary>The names of the styles that are written, where several could be the same.</summary>
    readonly HashSet<string> written = new(StringComparer.Ordinal);

    /// <summary>What a cell's style stands for: the format's parts and the conditions the cell is under (0 for none).</summary>
    readonly record struct Key(int NumberFormat, CellFont Font, CellFill Fill, Xlsx.Styles.CellBorder Border, CellAlignment Alignment, CellProtection Protection, int Named, int Conditions);

    /// <summary>What a format says in OpenDocument's words, every property with its value, in the order of the names below.</summary>
    sealed record Said(string?[] Cell, string?[] Paragraph, string?[] Text);

    static readonly string[] CellNames =
    [
        "style:vertical-align", "fo:background-color", "fo:wrap-option", "style:text-align-source", "style:repeat-content", "style:rotation-angle", "style:direction",
        "style:shrink-to-fit", "style:cell-protect", "fo:border-left", "fo:border-right", "fo:border-top", "fo:border-bottom", "style:diagonal-bl-tr", "style:diagonal-tl-br",
    ];

    static readonly string[] ParagraphNames = ["fo:text-align", "css3t:text-justify", "fo:margin-left", "fo:margin-right", "style:writing-mode"];

    static readonly string[] TextNames =
    [
        "fo:color", LeftToProgram, "style:font-name", "style:font-name-asian", "style:font-name-complex", "fo:font-size", "style:font-size-asian", "style:font-size-complex",
        "fo:font-weight", "style:font-weight-asian", "style:font-weight-complex", "fo:font-style", "style:font-style-asian", "style:font-style-complex",
        "style:text-underline-style", "style:text-underline-type", "style:text-line-through-style", "style:text-position", "style:text-outline", "fo:text-shadow",
    ];

    /// <summary>
    /// The word for letters whose color is left to the program. It goes beside the black that Excel takes them for, which knows no such
    /// letters in a file and lets the color stand; to LibreOffice the word stands over the color of the same style, and a color over the
    /// word of the style it is built on (measured with both).
    /// </summary>
    const string LeftToProgram = "style:use-window-font-color";

    public OdsStyleWriter(Workbook book, bool told = false)
    {
        (this.book, this.told) = (book, told);
        (styles, culture) = (book.Styles, book.Culture);
        numbers = new OdsNumberStyles(data, culture, styles, told) { OfReader = book.Said?.Dates };
        // Normal first: the others are built on it.
        var taken = new HashSet<string>(StringComparer.Ordinal) { "Default" };
        var normal = styles.NamedStyles.FirstOrDefault(s => s.BuiltinId == 0) ?? styles.NamedStyles.FirstOrDefault(s => s.FormatIndex == 0);
        Named(normal?.FormatIndex ?? 0, normal?.Format ?? styles.CellFormat(0), "Default", null);
        foreach (var style in styles.NamedStyles)
        {
            if (style == normal || style.Format is not { } format || namedStyles.ContainsKey(style.FormatIndex))
                continue;
            var name = Encoded(style.Name);
            while (!taken.Add(name))
                name += "_";
            Named(style.FormatIndex, format, name, style.Name);
        }
    }

    void Named(int index, CellFormat format, string name, string? shown)
    {
        var said = Of(format);
        var (number, _) = numbers.Style(format.NumberFormat(culture));
        namedStyles[index] = (name, said, number);
        (string Name, Said Said, string Data)? normal = shown == null ? null : namedStyles.Values.First();
        named.Start("style:style").Attr("style:name", name).Attr("style:display-name", shown == name ? null : shown).Attr("style:family", "table-cell");
        if (normal is { } on)
            named.Attr("style:parent-style-name", on.Name);
        named.Attr("style:data-style-name", number);
        Write(named, said, normal?.Said);
        named.End();
    }

    /// <summary>The style on which formats of a named style are built, Default where it is not there.</summary>
    (string Name, Said Said, string Data) Parent(int index) => namedStyles.TryGetValue(index, out var found) ? found : namedStyles.Values.First();

    /// <summary>A set of conditions for cells to be under, by the number their styles are asked for with.</summary>
    public int Conditions(List<(string Condition, string Style, string? Base, string Print)> maps)
    {
        conditions.Add(maps);
        return conditions.Count - 1;
    }

    /// <summary>The style of a cell with a format of the workbook, and the type its numbers have.</summary>
    public (string Name, string Type) Cell(int format, int conditions = 0)
    {
        if (!byIndex.TryGetValue((format, conditions), out var style))
            byIndex[(format, conditions)] = style = Cell(styles.CellFormat(format), conditions);
        return style;
    }

    /// <summary>The same for a format as it shows, with what a table's style adds.</summary>
    public (string Name, string Type) Cell(CellFormat format, int conditions = 0)
    {
        var key = new Key(format.NumberFormatId, format.Font, format.Fill, format.Border, format.Alignment, format.Protection, format.NamedFormatIndex, conditions);
        if (cells.TryGetValue(key, out var style))
            return style;
        var parent = Parent(format.NamedFormatIndex);
        var said = Of(format);
        // Nothing but no alignment at all is "general" to Excel: where the named style has one, the format is built on Normal.
        if (said.Paragraph[0] == null && parent.Said.Paragraph[0] != null)
            parent = namedStyles.Values.First();
        var (number, type) = numbers.Style(format.NumberFormat(culture));
        var name = parent.Name;
        if (told)
        {
            var all = Markup.Piece();
            Write(all, said, null);
            name = OdsTold.Called("ce", $"{parent.Name}|{number}|{Encoding.UTF8.GetString(all.Written)}|{string.Join(' ', this.conditions[conditions].Select(m => m.Print))}");
            if (written.Add(name))
            {
                automatic.Start("style:style").Attr("style:name", name).Attr("style:family", "table-cell").Attr("style:parent-style-name", parent.Name).Attr("style:data-style-name", number).Raw(all.Written);
                Maps(automatic);
                automatic.End();
            }
        }
        else if (number != parent.Data || conditions != 0 || !Same(said, parent.Said))
        {
            name = "ce" + (cells.Count + 1).ToString(CultureInfo.InvariantCulture);
            automatic.Start("style:style").Attr("style:name", name).Attr("style:family", "table-cell").Attr("style:parent-style-name", parent.Name).Attr("style:data-style-name", number);
            Write(automatic, said, parent.Said);
            Maps(automatic);
            automatic.End();
        }
        return cells[key] = (name, type);

        void Maps(Markup to)
        {
            foreach (var (condition, applied, at, print) in this.conditions[conditions])
                to.Start("style:map").Attr("style:condition", condition).Attr("style:apply-style-name", applied).Attr("style:base-cell-address", at).Attr("fs:called", told ? print : null).End();
        }
    }

    static bool Same(Said one, Said other) => one.Cell.AsSpan().SequenceEqual(other.Cell) && one.Paragraph.AsSpan().SequenceEqual(other.Paragraph) && one.Text.AsSpan().SequenceEqual(other.Text);

    static void Write(Markup output, Said said, Said? parent)
    {
        Properties(output, "style:table-cell-properties", CellNames, said.Cell, parent?.Cell);
        Properties(output, "style:paragraph-properties", ParagraphNames, said.Paragraph, parent?.Paragraph);
        Properties(output, "style:text-properties", TextNames, said.Text, parent?.Text);
    }

    static void Properties(Markup output, string element, string[] names, string?[] values, string?[]? parent)
    {
        var begun = false;
        for (var i = 0; i < names.Length; i++)
        {
            // Black letters built on automatic ones have to say their color, though those have the same beside their word.
            if (values[i] is not { } value || parent != null && parent[i] == value && !(names[i] == "fo:color" && parent[i + 1] != values[i + 1]))
                continue;
            if (!begun)
                output.Start(element);
            begun = true;
            output.Attr(names[i], value);
        }
        if (begun)
            output.End();
    }

    Said Of(CellFormat format)
    {
        var (alignment, border) = (format.Alignment, format.Border);
        var turned = alignment.TextRotation;
        string?[] cell =
        [
            Vertical(alignment.Vertical),
            Fill(format.Fill) ?? "transparent",
            alignment.WrapText ? "wrap" : "no-wrap",
            alignment.Horizontal == HorizontalAlignment.General ? "value-type" : "fix",
            alignment.Horizontal == HorizontalAlignment.Fill ? "true" : "false",
            Angle(turned),
            turned == 255 ? "ttb" : "ltr",
            alignment.ShrinkToFit ? "true" : "false",
            Protection(format.Protection.Locked, format.Protection.Hidden),
            Line(border.Left), Line(border.Right), Line(border.Top), Line(border.Bottom),
            border.DiagonalUp ? Line(border.Diagonal) : "none", border.DiagonalDown ? Line(border.Diagonal) : "none",
        ];
        var indent = Indent(alignment.Indent);
        string?[] paragraph =
        [
            alignment.Horizontal == HorizontalAlignment.General ? null : Horizontal(alignment.Horizontal), LastLine(alignment.Horizontal),
            indent, alignment.Horizontal is HorizontalAlignment.Right or HorizontalAlignment.Distributed ? indent : "0pt",
            alignment.ReadingOrder switch { 1 => "lr-tb", 2 => "rl-tb", _ => "page" },
        ];
        return new Said(cell, paragraph, Text(format.Font));
    }

    string?[] Text(CellFont font)
    {
        fonts.Add(font.Name);
        var size = font.Size.ToString("0.##", CultureInfo.InvariantCulture) + "pt";
        var (weight, slant) = (font.Bold ? "bold" : "normal", font.Italic ? "italic" : "normal");
        var color = Color(font.Color);
        return
        [
            color ?? "#000000", color == null ? "true" : null, font.Name, font.Name, font.Name, size, size, size, weight, weight, weight, slant, slant, slant,
            font.Underline == UnderlineStyle.None ? "none" : "solid", font.Underline == UnderlineStyle.None ? "none" : Twice(font.Underline) ? "double" : "single", font.Strike ? "solid" : "none",
            Position(font.VerticalAlign), font.Outline ? "true" : "false", font.Shadow ? "1pt 1pt" : "none",
        ];
    }

    static bool Twice(UnderlineStyle style) => style is UnderlineStyle.Double or UnderlineStyle.DoubleAccounting;

    static string Position(FontVerticalAlign align) => align switch { FontVerticalAlign.Superscript => "33% 58%", FontVerticalAlign.Subscript => "-33% 58%", _ => "0% 100%" };

    static string Vertical(VerticalAlignment vertical) => vertical switch
    {
        VerticalAlignment.Top => "top",
        VerticalAlignment.Center => "middle",
        VerticalAlignment.Bottom => "bottom",
        _ => "automatic",
    };

    static string Horizontal(HorizontalAlignment horizontal) => horizontal switch
    {
        HorizontalAlignment.Center => "center",
        HorizontalAlignment.Right => "end",
        HorizontalAlignment.Justify or HorizontalAlignment.Distributed => "justify",
        _ => "start",
    };

    /// <summary>Whether the last line of a justified text is spread as well: LibreOffice's own word, which makes "distributed" of "justify".</summary>
    static string? LastLine(HorizontalAlignment? horizontal) => horizontal switch { HorizontalAlignment.Distributed => "distribute", HorizontalAlignment.Justify => "auto", _ => null };

    /// <summary>A text turned up to 90 degrees to the left, or (91 to 180) down to the right, as an angle against the clock.</summary>
    static string Angle(int turned) => (turned is > 0 and <= 90 ? turned : turned is > 90 and <= 180 ? 450 - turned : 0).ToString(CultureInfo.InvariantCulture);

    /// <summary>A step of an indent is ten points (measured: Excel writes 0.353 cm and reads it back).</summary>
    static string Indent(int steps) => (steps * 10).ToString(CultureInfo.InvariantCulture) + "pt";

    static string Protection(bool locked, bool hidden) => locked ? hidden ? "protected formula-hidden" : "protected" : hidden ? "formula-hidden" : "none";

    string? Color(StyleColor? color) => color is { Kind: not ColorKind.Automatic } given && styles.Resolve(given) is { } rgb ? OdsWriter.Hex(rgb) : null;

    /// <summary>The color of a fill, null for none: that of its pattern or gradient from afar.</summary>
    string? Fill(CellFill fill)
    {
        if (fill.Gradient is { Stops.Count: > 0 } gradient)
        {
            var (r, g, b) = (0.0, 0.0, 0.0);
            foreach (var stop in gradient.Stops)
            {
                var rgb = styles.Resolve(stop.Color) ?? 0xFFFFFF;
                (r, g, b) = (r + (rgb >> 16 & 0xFF), g + (rgb >> 8 & 0xFF), b + (rgb & 0xFF));
            }
            var count = gradient.Stops.Count;
            return OdsWriter.Hex((uint)Math.Round(r / count) << 16 | (uint)Math.Round(g / count) << 8 | (uint)Math.Round(b / count));
        }
        if (fill.Pattern == FillPattern.None)
            return null;
        var ink = Seen(fill.Foreground, 0);
        if (fill.Pattern == FillPattern.Solid)
            return OdsWriter.Hex(ink);
        var ground = Seen(fill.Background, 0xFFFFFF);
        var share = fill.Pattern switch
        {
            FillPattern.DarkGray => 0.75,
            FillPattern.MediumGray or FillPattern.DarkHorizontal or FillPattern.DarkVertical or FillPattern.DarkDown or FillPattern.DarkUp or FillPattern.DarkGrid => 0.5,
            FillPattern.DarkTrellis => 0.75,
            FillPattern.LightGray or FillPattern.LightHorizontal or FillPattern.LightVertical or FillPattern.LightDown or FillPattern.LightUp => 0.25,
            FillPattern.LightGrid or FillPattern.LightTrellis => 0.4,
            FillPattern.Gray125 => 0.125,
            _ => 0.0625,
        };
        uint Mixed(int shift) => (uint)Math.Round((ink >> shift & 0xFF) * share + (ground >> shift & 0xFF) * (1 - share)) << shift;
        return OdsWriter.Hex(Mixed(16) | Mixed(8) | Mixed(0));
    }

    uint Seen(StyleColor? color, uint otherwise) => color is { Kind: not ColorKind.Automatic } given ? styles.Resolve(given) ?? otherwise : otherwise;

    /// <summary>
    /// A border's line as Excel and LibreOffice both draw it: below two points thin, from there on medium; lines of
    /// dashes and dots are dashed ones, since Excel draws none at all for the words LibreOffice has for them (measured).
    /// </summary>
    string Line(BorderEdge edge) => edge.Style switch
    {
        BorderStyle.None => "none",
        BorderStyle.Medium => "2pt solid ",
        BorderStyle.Dashed => "0.74pt dashed ",
        BorderStyle.Dotted => "0.74pt dotted ",
        BorderStyle.Thick => "thick solid ",
        BorderStyle.Double => "2.49pt double ",
        BorderStyle.Hair => "0.74pt dotted ",
        BorderStyle.DashDot or BorderStyle.DashDotDot => "0.74pt dashed ",
        BorderStyle.MediumDashed or BorderStyle.MediumDashDot or BorderStyle.SlantDashDot or BorderStyle.MediumDashDotDot => "2pt dashed ",
        _ => "0.74pt solid ",
    } + (edge.Style == BorderStyle.None ? "" : Color(edge.Color) ?? "#000000");

    /// <summary>
    /// The style a condition gives the cells it holds for: what the look says and nothing else, built on no other style,
    /// so that the cells keep the rest of their own (as Excel writes them).
    /// </summary>
    public string Look(FormatChange? look)
    {
        look ??= new FormatChange();
        if (looks.TryGetValue(look, out var name))
            return name;
        name = "cf" + (looks.Count + 1).ToString(CultureInfo.InvariantCulture);
        if (look.FontName is { } font)
            fonts.Add(font);
        var border = look.Border;
        string? Edge(BorderEdge? edge) => edge is { Style: not BorderStyle.None } there ? Line(there) : null;
        string?[] cell =
        [
            // A solid fill that names no color leaves the cells theirs.
            look.Vertical is { } vertical ? Vertical(vertical) : null, look.Fill is { } fill and not { Gradient: null, Pattern: FillPattern.Solid, Background: null } ? Fill(fill) : null, look.WrapText is { } wraps ? wraps ? "wrap" : "no-wrap" : null,
            look.Horizontal is { } fixedly ? fixedly == HorizontalAlignment.General ? "value-type" : "fix" : null, null, look.TextRotation is { } turned ? Angle(turned) : null, null,
            look.ShrinkToFit is { } shrinks ? shrinks ? "true" : "false" : null, look.Locked is { } locked ? Protection(locked, look.FormulaHidden ?? false) : null,
            Edge(border?.Left), Edge(border?.Right), Edge(border?.Top), Edge(border?.Bottom), null, null,
        ];
        string?[] paragraph = [look.Horizontal is { } horizontal ? Horizontal(horizontal) : null, LastLine(look.Horizontal), look.Indent is { } indent ? Indent(indent) : null, null, null];
        var size = look.FontSize is { } points ? points.ToString("0.##", CultureInfo.InvariantCulture) + "pt" : null;
        var weight = look.Bold is { } bold ? bold ? "bold" : "normal" : null;
        var slant = look.Italic is { } italic ? italic ? "italic" : "normal" : null;
        var free = look.FontColor is { Kind: ColorKind.Automatic };
        string?[] text =
        [
            free ? "#000000" : Color(look.FontColor), free ? "true" : null, look.FontName, look.FontName, look.FontName, size, size, size, weight, weight, weight, slant, slant, slant,
            look.Underline is { } line ? line == UnderlineStyle.None ? "none" : "solid" : null, look.Underline is { } kind ? kind == UnderlineStyle.None ? "none" : Twice(kind) ? "double" : "single" : null,
            look.Strike is { } strike ? strike ? "solid" : "none" : null, look.VerticalAlign is { } raised ? Position(raised) : null, null, null,
        ];
        var number = look.NumberFormat is { } code ? numbers.Style(NumberFormat.Parse(code)).Name : null;
        var said = Markup.Piece();
        Write(said, new Said(cell, paragraph, text), null);
        if (told)
            name = OdsTold.Called("cf", $"{number}|{Encoding.UTF8.GetString(said.Written)}");
        if (written.Add(name))
            conditional.Start("style:style").Attr("style:name", name).Attr("style:family", "table-cell").Attr("style:data-style-name", number).Raw(said.Written).End();
        return looks[look] = name;
    }

    /// <summary>The style of a run of a text within a cell, null where it looks as the cell does.</summary>
    public string? Run(CellFont font, CellFont cell)
    {
        if (font == cell)
            return null;
        var said = Markup.Piece();
        Properties(said, "style:text-properties", TextNames, Text(font), Text(cell));
        var properties = Encoding.UTF8.GetString(said.Written);
        return properties.Length == 0 ? null : TextStyle(properties);
    }

    /// <summary>Everything a font says, as the markup of text properties.</summary>
    public string Properties(CellFont font)
    {
        var said = Markup.Piece();
        Properties(said, "style:text-properties", TextNames, Text(font), null);
        return Encoding.UTF8.GetString(said.Written);
    }

    /// <summary>The style of a text by its properties' markup.</summary>
    public string TextStyle(string properties)
    {
        if (!runs.TryGetValue(properties, out var name))
        {
            runs[properties] = name = told ? OdsTold.Called("T", properties) : "T" + (runs.Count + 1).ToString(CultureInfo.InvariantCulture);
            texts.Start("style:style").Attr("style:name", name).Attr("style:family", "text").Raw(properties).End();
        }
        return name;
    }

    public string Column(double points, bool breaks)
    {
        if (!columns.TryGetValue((points, breaks), out var name))
            columns[(points, breaks)] = name = told ? OdsTold.Called("co", $"{OdsWriter.Points(points)}|{breaks}") : "co" + (columns.Count + 1).ToString(CultureInfo.InvariantCulture);
        return name;
    }

    /// <param name="fitted">Whether the row's height follows what is in it.</param>
    public string Row(double points, bool fitted, bool breaks)
    {
        if (!rows.TryGetValue((points, fitted, breaks), out var name))
            rows[(points, fitted, breaks)] = name = told ? OdsTold.Called("ro", $"{OdsWriter.Points(points)}|{fitted}|{breaks}") : "ro" + (rows.Count + 1).ToString(CultureInfo.InvariantCulture);
        return name;
    }

    public string Table(string? page, bool shown, uint? tab, bool rightToLeft)
    {
        if (!tables.TryGetValue((page, shown, tab, rightToLeft), out var name))
            tables[(page, shown, tab, rightToLeft)] = name = told ? OdsTold.Called("ta", string.Create(CultureInfo.InvariantCulture, $"{page}|{shown}|{tab}|{rightToLeft}")) : "ta" + (tables.Count + 1).ToString(CultureInfo.InvariantCulture);
        return name;
    }

    /// <summary>Has fonts declared that others than the cells use.</summary>
    public void Name(IEnumerable<string> families) => fonts.UnionWith(families);

    /// <summary>The fonts the styles name, for each part that has styles.</summary>
    public void Fonts(Markup output)
    {
        output.Start("office:font-face-decls");
        foreach (var font in fonts)
            output.Start("style:font-face").Attr("style:name", font).Attr("svg:font-family", font.Contains(' ') ? "'" + font.Replace("'", "", StringComparison.Ordinal) + "'" : font).End();
        output.End();
    }

    /// <summary>The styles a user sees by name, with the data styles and those of the conditions.</summary>
    public void Common(Markup output) => output.Raw(data.Written).Raw(named.Written).Raw(conditional.Written);

    /// <summary>The styles of the columns, rows, tables, cells and texts.</summary>
    public void Automatic(Markup output)
    {
        foreach (var ((points, breaks), name) in columns)
        {
            output.Start("style:style").Attr("style:name", name).Attr("style:family", "table-column")
                .Start("style:table-column-properties").Attr("fo:break-before", breaks ? "page" : "auto").Attr("style:column-width", OdsWriter.Points(points)).End().End();
        }
        foreach (var ((points, fitted, breaks), name) in rows)
        {
            output.Start("style:style").Attr("style:name", name).Attr("style:family", "table-row")
                .Start("style:table-row-properties").Attr("style:row-height", OdsWriter.Points(points)).Attr("style:use-optimal-row-height", fitted ? "true" : "false").Attr("fo:break-before", breaks ? "page" : "auto").End().End();
        }
        foreach (var ((page, shown, tab, rightToLeft), name) in tables)
        {
            output.Start("style:style").Attr("style:name", name).Attr("style:family", "table").Attr("style:master-page-name", page)
                .Start("style:table-properties").Attr("table:display", shown ? "true" : "false").Attr("style:writing-mode", rightToLeft ? "rl-tb" : "lr-tb");
            if (tab is { } color)
                output.Attr("table:tab-color", OdsWriter.Hex(color));
            output.End().End();
        }
        output.Raw(automatic.Written).Raw(texts.Written);
    }

    /// <summary>A name as XML has them: other characters by their numbers ("Akzent_20_1").</summary>
    static string Encoded(string name)
    {
        var text = new StringBuilder();
        foreach (var c in name)
        {
            if (char.IsAsciiLetter(c) || c > 0x7F && char.IsLetter(c) || text.Length > 0 && (char.IsAsciiDigit(c) || c is '-' or '.'))
                text.Append(c);
            else
                text.Append('_').Append(((int)c).ToString("x", CultureInfo.InvariantCulture)).Append('_');
        }
        return text.Length == 0 ? "_" : text.ToString();
    }
}
