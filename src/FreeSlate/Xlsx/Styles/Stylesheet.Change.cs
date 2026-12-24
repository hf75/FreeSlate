using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Styles;

// Formats made and changed: fonts, fills and borders added at the end of their lists, cell formats with a change made,
// and named styles, whose cell formats follow a change in every part they have not of their own.
public sealed partial class Stylesheet
{
    /// <summary>How many of each list the part had: what comes after them was added.</summary>
    int readFonts, readFills, readBorders, readNamedFormats;
    bool hasPart;

    readonly List<XElement?> namedFormatMarkup = [];

    /// <summary>The places among the part's own formats whose elements say something else now.</summary>
    readonly HashSet<int> replacedCellFormats = [], replacedNamedFormats = [];
    readonly List<NamedStyle> addedNamedStyles = [];
    readonly HashSet<int> namedStylesTaken = [];
    readonly List<int> namedStylePlaces = [];

    /// <summary>Keeps what changes, where somebody wants to know. Formats that are added stay when a step is undone, which does no harm; named styles and what follows them do not.</summary>
    internal Cells.Journal? Journal;

    /// <summary>The named styles are about to change, and with them formats of cells in place.</summary>
    void Keeping() => Journal?.Add(new StylesChange(this, Kept.Take(this)));

    /// <summary>The cell formats and named styles at a moment, their elements copied.</summary>
    sealed record Kept(CellFormat[] CellFormats, XElement?[] CellMarkup, int Added, CellFormat[] NamedFormats, XElement?[] NamedMarkup, NamedStyle[] Styles, NamedStyle[] AddedStyles,
        int[] Taken, int[] Places, int[] ReplacedCells, int[] ReplacedNamed)
    {
        public static Kept Take(Stylesheet styles) => new([.. styles.cellFormats], Copied(styles.cellFormatMarkup), styles.addedCellFormats.Count, [.. styles.namedFormats], Copied(styles.namedFormatMarkup),
            [.. styles.namedStyles], [.. styles.addedNamedStyles], [.. styles.namedStylesTaken], [.. styles.namedStylePlaces], [.. styles.replacedCellFormats], [.. styles.replacedNamedFormats]);

        static XElement?[] Copied(List<XElement?> markup) => markup.Select(m => m == null ? null : new XElement(m)).ToArray();

        public void Put(Stylesheet styles)
        {
            Fill(styles.cellFormats, CellFormats);
            Fill(styles.cellFormatMarkup, CellMarkup);
            // The formats added are the last ones; both lists hold the same elements.
            Fill(styles.addedCellFormats, CellMarkup.Skip(CellMarkup.Length - Added).Select(m => m!));
            Fill(styles.namedFormats, NamedFormats);
            Fill(styles.namedFormatMarkup, NamedMarkup);
            Fill(styles.namedStyles, Styles);
            Fill(styles.addedNamedStyles, AddedStyles);
            Fill(styles.namedStylesTaken, Taken);
            Fill(styles.namedStylePlaces, Places);
            Fill(styles.replacedCellFormats, ReplacedCells);
            Fill(styles.replacedNamedFormats, ReplacedNamed);
        }

        static void Fill<T>(ICollection<T> list, IEnumerable<T> items)
        {
            list.Clear();
            foreach (var item in items)
                list.Add(item);
        }
    }

    sealed class StylesChange(Stylesheet styles, Kept kept) : Cells.Change
    {
        Kept kept = kept;

        public override void Exchange()
        {
            var had = Kept.Take(styles);
            kept.Put(styles);
            kept = had;
            styles.Version++;
        }
    }

    /// <summary>Whether the theme's fonts changed: the part's own fonts that are the theme's get its names on saving. And whether the Normal style got another font.</summary>
    bool themed, refonted;

    /// <summary>Takes other colors and fonts for the theme's: every font that names one of the theme's is that one now.</summary>
    internal void SetTheme(uint[] colors, string? major, string? minor)
    {
        Begin();
        Journal?.Add(new ThemeChange(this));
        colors.CopyTo(theme, 0);
        if (major == MajorFont && minor == MinorFont)
            return;
        (MajorFont, MinorFont, themed) = (major, minor, true);
        for (var i = 0; i < fonts.Count; i++)
            fonts[i] = Themed(fonts[i]);
        foreach (var format in cellFormats.Concat(namedFormats))
            format.Font = Themed(format.Font);
    }

    CellFont Themed(CellFont font) => (font.Scheme switch { FontScheme.Major => MajorFont, FontScheme.Minor => MinorFont, _ => null }) is { } name && name != font.Name ? font with { Name = name } : font;

    /// <summary>The theme before a change of it, with the fonts of all formats there were.</summary>
    sealed class ThemeChange(Stylesheet styles) : Cells.Change
    {
        (uint[] Colors, string? Major, string? Minor, CellFont[] Fonts, (CellFormat Format, CellFont Font)[] Formats) kept = Take(styles);

        static (uint[], string?, string?, CellFont[], (CellFormat, CellFont)[]) Take(Stylesheet styles) =>
            ([.. styles.theme], styles.MajorFont, styles.MinorFont, [.. styles.fonts], [.. styles.cellFormats.Concat(styles.namedFormats).Select(f => (f, f.Font))]);

        public override void Exchange()
        {
            var had = Take(styles);
            kept.Colors.CopyTo(styles.theme, 0);
            (styles.MajorFont, styles.MinorFont) = (kept.Major, kept.Minor);
            for (var i = 0; i < kept.Fonts.Length; i++)
                styles.fonts[i] = kept.Fonts[i];
            foreach (var (format, font) in kept.Formats)
                format.Font = font;
            kept = had;
            styles.Version++;
        }
    }

    /// <summary>Counts the changes of the workbook's formats: what is drawn in them holds as long as it stays.</summary>
    internal int Version { get; private set; }

    /// <summary>A workbook's lists begin with the formats every workbook has, whatever its part leaves out.</summary>
    void Begin()
    {
        Version++;
        if (fonts.Count == 0)
            fonts.Add(new CellFont { Family = 2 });
        if (fills.Count == 0)
            fills.Add(new CellFill());
        if (fills.Count == 1)
            fills.Add(new CellFill { Pattern = FillPattern.Gray125 });
        if (borders.Count == 0)
            borders.Add(new CellBorder());
        if (!hasPart)
            (readFonts, readFills, readBorders) = (Math.Max(readFonts, 1), Math.Max(readFills, 2), Math.Max(readBorders, 1));
        if (namedFormats.Count == 0)
        {
            namedFormats.Add(new CellFormat(this)
            {
                Font = fonts[0], Fill = fills[0], Border = borders[0], ApplyNumberFormat = true, ApplyFont = true, ApplyFill = true, ApplyBorder = true, ApplyAlignment = true, ApplyProtection = true,
            });
            namedFormatMarkup.Add(hasPart ? NewFormat(named: true) : null);
            if (!hasPart)
                readNamedFormats = 1;
        }
        if (namedStyles.Count == 0)
        {
            var normal = new NamedStyle { Name = "Normal", FormatIndex = 0, Format = namedFormats[0], BuiltinId = 0 };
            namedStyles.Add(normal);
            namedStylePlaces.Add(hasPart ? -1 : 0);
            if (hasPart)
                addedNamedStyles.Add(normal);
        }
        if (cellFormats.Count == 0)
        {
            cellFormats.Add(new CellFormat(this) { NamedFormatIndex = 0, Font = fonts[0], Fill = fills[0], Border = borders[0] });
            cellFormatMarkup.Add(null);
        }
    }

    static XElement NewFormat(bool named) => new("xf", new XAttribute("numFmtId", 0), new XAttribute("fontId", 0), new XAttribute("fillId", 0), new XAttribute("borderId", 0),
        named ? null : new XAttribute("xfId", 0));

    // ---------------------------------------------------------------- the lists

    internal int EnsureFont(CellFont font)
    {
        var at = fonts.IndexOf(font);
        if (at >= 0)
            return at;
        fonts.Add(font);
        return fonts.Count - 1;
    }

    int EnsureFill(CellFill fill)
    {
        var at = fills.FindIndex(f => Same(f, fill));
        if (at >= 0)
            return at;
        fills.Add(fill);
        return fills.Count - 1;
    }

    int EnsureBorder(CellBorder border)
    {
        var at = borders.IndexOf(border);
        if (at >= 0)
            return at;
        borders.Add(border);
        return borders.Count - 1;
    }

    static bool Same(CellFill a, CellFill b)
    {
        if (a.Gradient is { } one)
        {
            return b.Gradient is { } other && one.Path == other.Path && one.Degree == other.Degree && one.Left == other.Left && one.Right == other.Right && one.Top == other.Top
                && one.Bottom == other.Bottom && one.Stops.SequenceEqual(other.Stops);
        }
        // Behind a solid fill the background does not show, and none and the system's are one.
        return b.Gradient == null && a.Pattern == b.Pattern && a.Foreground == b.Foreground && Behind(a.Background) == Behind(b.Background);

        static StyleColor? Behind(StyleColor? color) => color is { Kind: ColorKind.Indexed, Value: 64 } ? null : color;
    }

    // ---------------------------------------------------------------- cell formats

    /// <summary>What a cell format is made of, by the places of its parts in the lists.</summary>
    readonly record struct Makeup(int Number, int Font, int Fill, int Border, CellAlignment Alignment, CellProtection Protection);

    static Makeup Of(CellFormat format) => new(format.NumberFormatId, format.FontId, format.FillId, format.BorderId, format.Alignment, format.Protection);

    /// <summary>The place of the cell format that is another one with a change made; added where the workbook has none such.</summary>
    internal int EnsureChanged(int index, FormatChange change)
    {
        Begin();
        if ((uint)index >= (uint)cellFormats.Count)
            index = 0;
        var from = cellFormats[index];
        var made = Make(from, change);
        return Ensure(index, made, from.QuotePrefix, from.NamedFormatIndex, from.Own | Differing(Of(from), made));
    }

    /// <summary>The place of the cell format that is another one with borders in place of its own.</summary>
    internal int EnsureBorders(int index, CellBorder border)
    {
        Begin();
        if ((uint)index >= (uint)cellFormats.Count)
            index = 0;
        var from = cellFormats[index];
        var made = Of(from) with { Border = EnsureBorder(border) };
        return Ensure(index, made, from.QuotePrefix, from.NamedFormatIndex, from.Own | Differing(Of(from), made));
    }

    static FormatParts Differing(Makeup a, Makeup b) =>
        (a.Number != b.Number ? FormatParts.Number : 0) | (a.Font != b.Font ? FormatParts.Font : 0) | (a.Fill != b.Fill ? FormatParts.Fill : 0) | (a.Border != b.Border ? FormatParts.Border : 0)
        | (!Same(a.Alignment, b.Alignment) ? FormatParts.Alignment : 0) | (!Same(a.Protection, b.Protection) ? FormatParts.Protection : 0);

    Makeup Make(CellFormat from, FormatChange change)
    {
        var parts = change.Parts;
        return new Makeup(
            change.NumberFormat is { } code ? EnsureNumberFormat(code) : from.NumberFormatId,
            (parts & FormatParts.Font) != 0 ? EnsureFont(With(from.Font, change)) : from.FontId,
            change.Fill is { } fill ? EnsureFill(fill) : from.FillId,
            change.Border is { } border ? EnsureBorder(border) : from.BorderId,
            (parts & FormatParts.Alignment) != 0 ? With(from.Alignment, change) : from.Alignment,
            (parts & FormatParts.Protection) != 0 ? new CellProtection { Locked = change.Locked ?? from.Protection.Locked, Hidden = change.FormulaHidden ?? from.Protection.Hidden } : from.Protection);
    }

    CellFont With(CellFont font, FormatChange change)
    {
        var (name, scheme, family, charset) = (font.Name, font.Scheme, font.Family, font.Charset);
        if (change.FontScheme is { } themed && themed != FontScheme.None)
            (name, scheme, family) = ((themed == FontScheme.Major ? MajorFont : MinorFont) ?? font.Name, themed, 2);
        // A font named as it is already stays the theme's (measured), unless it is said to be none of the theme's.
        else if (change.FontName is { } given && (given != font.Name || font.Scheme != FontScheme.None && change.FontScheme == FontScheme.None))
            (name, scheme, family, charset) = (given, FontScheme.None, FamilyOf(given), given is "Symbol" or "Wingdings" or "Webdings" or "Wingdings 2" or "Wingdings 3" ? 2 : -1);
        return new CellFont
        {
            Name = name, Scheme = scheme, Family = family, Charset = charset,
            Size = change.FontSize ?? font.Size, Bold = change.Bold ?? font.Bold, Italic = change.Italic ?? font.Italic, Strike = change.Strike ?? font.Strike,
            Outline = change.FontOutline ?? font.Outline, Shadow = change.FontShadow ?? font.Shadow, Condense = change.FontCondense ?? font.Condense, Extend = change.FontExtend ?? font.Extend,
            Underline = change.Underline ?? font.Underline, VerticalAlign = change.VerticalAlign ?? font.VerticalAlign,
            Color = change.FontColor is { } color ? color.Kind == ColorKind.Automatic ? null : color : font.Color,
        };
    }

    static readonly HashSet<string> Roman = new(StringComparer.OrdinalIgnoreCase)
    {
        "Times New Roman", "Cambria", "Cambria Math", "Georgia", "Garamond", "Book Antiqua", "Bookman Old Style", "Century", "Century Schoolbook", "Constantia", "Palatino Linotype", "Sylfaen",
        "Baskerville Old Face", "Bell MT", "Bodoni MT", "Californian FB", "Calisto MT", "Centaur", "Footlight MT Light", "Goudy Old Style", "High Tower Text", "Perpetua", "Rockwell", "MS Serif", "Times",
        "Aptos Serif", "Sitka Text",
    };

    static readonly HashSet<string> Modern = new(StringComparer.OrdinalIgnoreCase)
    {
        "Courier New", "Consolas", "Lucida Console", "Lucida Sans Typewriter", "Cascadia Code", "Cascadia Mono", "Courier", "OCR A Extended", "Aptos Mono", "MS Gothic", "MS Mincho", "NSimSun", "MingLiU",
    };

    static readonly HashSet<string> Script = new(StringComparer.OrdinalIgnoreCase)
    {
        "Comic Sans MS", "Brush Script MT", "Segoe Script", "Lucida Handwriting", "Lucida Calligraphy", "Monotype Corsiva", "Mistral", "Freestyle Script", "French Script MT", "Kunstler Script", "Edwardian Script ITC", "Vivaldi",
        "Vladimir Script", "Bradley Hand ITC", "Ink Free",
    };

    /// <summary>
    /// The family a font belongs to, as files number it (measured: 1 for Times New Roman and Cambria, 3 for Courier New and MS Gothic,
    /// 2 for Arial, Segoe UI, Verdana, MS PGothic and Meiryo, none for SimSun).
    /// </summary>
    static int FamilyOf(string name) => Roman.Contains(name) ? 1 : Modern.Contains(name) ? 3 : Script.Contains(name) ? 4 : name.Equals("SimSun", StringComparison.OrdinalIgnoreCase) ? 0 : 2;

    /// <summary>
    /// An alignment with a change made as Excel makes it (measured): a cell aligned neither left, right nor distributed has
    /// no indent, so that centering takes one away and an indent given to a centered cell makes it one aligned left.
    /// </summary>
    static CellAlignment With(CellAlignment from, FormatChange change)
    {
        var horizontal = change.Horizontal ?? from.Horizontal;
        var indent = change.Indent ?? from.Indent;
        if (!Indented(horizontal))
        {
            if (change.Indent is > 0)
                horizontal = HorizontalAlignment.Left;
            else
                indent = 0;
        }
        return new CellAlignment
        {
            Horizontal = horizontal, Vertical = change.Vertical ?? from.Vertical, WrapText = change.WrapText ?? from.WrapText, ShrinkToFit = change.ShrinkToFit ?? from.ShrinkToFit, Indent = indent,
            TextRotation = change.TextRotation is { } turn ? turn < 0 ? 90 - turn : turn : from.TextRotation,
            ReadingOrder = change.ReadingOrder ?? from.ReadingOrder, JustifyLastLine = change.JustifyLastLine ?? from.JustifyLastLine,
        };

        static bool Indented(HorizontalAlignment alignment) => alignment is HorizontalAlignment.Left or HorizontalAlignment.Right or HorizontalAlignment.Distributed;
    }

    /// <summary>The place of a cell format made of parts, like another one in everything else; added where the workbook has none such.</summary>
    int Ensure(int like, Makeup parts, bool quoted, int named, FormatParts own)
    {
        var from = cellFormats[like];
        var extension = Extension(like);
        for (var i = 0; i < cellFormats.Count; i++)
        {
            var other = cellFormats[i];
            // Whether the number format counts as the cell's own shows only when its named style changes.
            if (other.NumberFormatId == parts.Number && other.FontId == parts.Font && other.FillId == parts.Fill && other.BorderId == parts.Border && other.NamedFormatIndex == named
                && other.QuotePrefix == quoted && other.PivotButton == from.PivotButton && Same(other.Alignment, parts.Alignment) && Same(other.Protection, parts.Protection)
                && ((other.Own ^ own) & ~FormatParts.Number) == 0 && Extension(i) == extension)
                return i;
        }
        var markup = cellFormatMarkup[like] is { } old ? new XElement(old) : NewFormat(named: false);
        Write(markup, parts, quoted, named, own);
        cellFormats.Add(Format(parts, quoted, from.PivotButton, named, own, from.Control));
        cellFormatMarkup.Add(markup);
        addedCellFormats.Add(markup);
        return cellFormats.Count - 1;
    }

    /// <summary>The place of the cell format that is another one with a check box, or without a control; added where the workbook has none such.</summary>
    internal int EnsureCheckBox(int index, bool box)
    {
        Begin();
        if ((uint)index >= (uint)cellFormats.Count)
            index = 0;
        var from = cellFormats[index];
        if (from.Control == (box ? CellControl.CheckBox : CellControl.None))
            return index;
        var markup = cellFormatMarkup[index] is { } old ? new XElement(old) : NewFormat(named: false);
        controls.Put(markup, box);
        var (parts, extension) = (Of(from), Extension(markup));
        for (var i = 0; i < cellFormats.Count; i++)
        {
            var other = cellFormats[i];
            if (Of(other) == parts && other.NamedFormatIndex == from.NamedFormatIndex && other.QuotePrefix == from.QuotePrefix && other.PivotButton == from.PivotButton && other.Own == from.Own
                && Extension(cellFormatMarkup[i]) == extension)
                return i;
        }
        cellFormats.Add(Format(parts, from.QuotePrefix, from.PivotButton, from.NamedFormatIndex, from.Own, box ? CellControl.CheckBox : CellControl.None));
        cellFormatMarkup.Add(markup);
        addedCellFormats.Add(markup);
        HasCheckBoxes |= box;
        return cellFormats.Count - 1;
    }

    /// <summary>What a format says beyond the parts (a cell shown as a check box), which formats made from it keep.</summary>
    string? Extension(int index) => Extension(cellFormatMarkup[index]);

    static string? Extension(XElement? format) =>
        format is { HasElements: true } markup ? markup.Elements().FirstOrDefault(e => e.Name.LocalName == "extLst")?.ToString(SaveOptions.DisableFormatting) : null;

    CellFormat Format(Makeup parts, bool quoted, bool button, int named, FormatParts own, CellControl control = CellControl.None) => new(this)
    {
        Control = control,
        NumberFormatId = parts.Number, FontId = parts.Font, FillId = parts.Fill, BorderId = parts.Border,
        Font = fonts[Math.Min(parts.Font, fonts.Count - 1)], Fill = fills[Math.Min(parts.Fill, fills.Count - 1)], Border = borders[Math.Min(parts.Border, borders.Count - 1)],
        Alignment = parts.Alignment, Protection = parts.Protection, NamedFormatIndex = named, QuotePrefix = quoted, PivotButton = button,
        ApplyNumberFormat = (own & FormatParts.Number) != 0, ApplyFont = (own & FormatParts.Font) != 0, ApplyFill = (own & FormatParts.Fill) != 0,
        ApplyBorder = (own & FormatParts.Border) != 0, ApplyAlignment = (own & FormatParts.Alignment) != 0, ApplyProtection = (own & FormatParts.Protection) != 0,
    };

    /// <summary>Writes the parts of a format into its element: a cell's (named: the place of its named style's) or a named style's own (-1).</summary>
    static void Write(XElement markup, Makeup parts, bool quoted, int named, FormatParts own)
    {
        void Set(string name, int value) => markup.SetAttributeValue(name, value.ToString(CultureInfo.InvariantCulture));
        Set("numFmtId", parts.Number);
        Set("fontId", parts.Font);
        Set("fillId", parts.Fill);
        Set("borderId", parts.Border);
        if (named >= 0)
            Set("xfId", named);
        markup.SetAttributeValue("quotePrefix", quoted ? "1" : null);
        // A cell's format names the parts that are its own, a named style's the parts it does not include.
        foreach (var (part, name) in Applied)
            markup.SetAttributeValue(name, named >= 0 ? (own & part) != 0 ? "1" : null : (own & part) != 0 ? null : "0");
        var space = markup.Name.Namespace;
        markup.Elements().Where(e => e.Name.LocalName is "alignment" or "protection").Remove();
        if (!parts.Protection.Locked || parts.Protection.Hidden)
            markup.AddFirst(new XElement(space + "protection", parts.Protection.Locked ? null : new XAttribute("locked", "0"), parts.Protection.Hidden ? new XAttribute("hidden", "1") : null));
        if (Written(parts.Alignment, space) is { } alignment)
            markup.AddFirst(alignment);
    }

    static readonly (FormatParts Part, string Name)[] Applied =
    [
        (FormatParts.Number, "applyNumberFormat"), (FormatParts.Font, "applyFont"), (FormatParts.Fill, "applyFill"), (FormatParts.Border, "applyBorder"), (FormatParts.Alignment, "applyAlignment"),
        (FormatParts.Protection, "applyProtection"),
    ];

    // ---------------------------------------------------------------- named styles

    /// <summary>A named style by its name, or by the name of one of Excel's own whatever the workbook's language calls it; null where the workbook has none such.</summary>
    internal NamedStyle? FindNamedStyle(string name)
    {
        if (namedStyles.Find(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)) is { } style)
            return style;
        var id = name.Equals("Normal", StringComparison.OrdinalIgnoreCase) ? 0 : BuiltinStyles.Find(name)?.Id ?? -1;
        return id < 0 ? null : namedStyles.Find(s => s.BuiltinId == id && s.OutlineLevel == 0);
    }

    /// <summary>A named style of the workbook, or one of Excel's own the workbook gets now; null for a name neither has.</summary>
    internal NamedStyle? EnsureNamedStyle(string name, Culture culture)
    {
        Begin();
        if (FindNamedStyle(name) is { } style)
            return style;
        if (BuiltinStyles.Find(name) is not { } builtin)
            return null;
        var made = Make(namedFormats[0], builtin.Look);
        if (builtin.NumberFormatId != 0)
            made = made with { Number = EnsureBuiltinFormat(builtin.NumberFormatId, culture) };
        return AddNamedStyle(builtin.Name, builtin.Id, made, builtin.Parts);
    }

    /// <summary>One of the number formats that differ from country to country, which a workbook writes out (the four of accounting).</summary>
    int EnsureBuiltinFormat(int id, Culture culture)
    {
        if (id is >= 41 and <= 44 && !numberFormats.ContainsKey(id) && Formats.NumberFormat.FiledBuiltIn(id, culture) is { } code)
        {
            numberFormats[id] = code;
            numberFormatOrder.Add(code);
            replacedCodes = null;
            addedNumberFormats.Add((id, code));
        }
        return id;
    }

    /// <summary>Adds a style of the user's: Normal, or the format of a cell, with a change made.</summary>
    internal NamedStyle AddNamedStyle(string name, FormatChange change, int like, FormatParts parts)
    {
        Begin();
        var from = like >= 0 && like < cellFormats.Count ? cellFormats[like] : namedFormats[0];
        return AddNamedStyle(name, -1, Make(from, change), parts);
    }

    NamedStyle AddNamedStyle(string name, int builtin, Makeup made, FormatParts parts)
    {
        Keeping();
        var markup = NewFormat(named: true);
        Write(markup, made, false, -1, parts);
        namedFormats.Add(Format(made, false, false, -1, parts));
        namedFormatMarkup.Add(markup);
        var style = new NamedStyle { Name = name, FormatIndex = namedFormats.Count - 1, Format = namedFormats[^1], BuiltinId = builtin };
        namedStyles.Add(style);
        namedStylePlaces.Add(-1);
        addedNamedStyles.Add(style);
        return style;
    }

    /// <summary>
    /// The place of the cell format that a named style given to a cell makes of its format (measured): the parts the style
    /// includes are the style's, the others stay the cell's.
    /// </summary>
    internal int EnsureNamed(int index, NamedStyle style)
    {
        if ((uint)index >= (uint)cellFormats.Count)
            index = 0;
        if ((uint)style.FormatIndex >= (uint)namedFormats.Count)
            return index;
        var (from, named) = (cellFormats[index], namedFormats[style.FormatIndex]);
        var included = named.Own;
        var made = Taken(Of(from), Of(named), included);
        return Ensure(index, made, from.QuotePrefix, style.FormatIndex, from.Own & ~included | Differing(made, Of(named)));
    }

    /// <summary>Whether a named style includes a part of the format: gives it to the cells that get the style.</summary>
    internal bool Includes(NamedStyle style, FormatParts part) => (uint)style.FormatIndex < (uint)namedFormats.Count && (namedFormats[style.FormatIndex].Own & part) != 0;

    /// <summary>A format's parts with some of another's in their place.</summary>
    static Makeup Taken(Makeup from, Makeup other, FormatParts parts) => new(
        (parts & FormatParts.Number) != 0 ? other.Number : from.Number, (parts & FormatParts.Font) != 0 ? other.Font : from.Font, (parts & FormatParts.Fill) != 0 ? other.Fill : from.Fill,
        (parts & FormatParts.Border) != 0 ? other.Border : from.Border, (parts & FormatParts.Alignment) != 0 ? other.Alignment : from.Alignment,
        (parts & FormatParts.Protection) != 0 ? other.Protection : from.Protection);

    /// <summary>Changes a named style: its cell formats follow in every part that is not their own (measured).</summary>
    internal void ChangeNamedStyle(NamedStyle style, FormatChange change, bool including = true)
    {
        Begin();
        Keeping();
        refonted |= style.BuiltinId == 0 && (change.Parts & FormatParts.Font) != 0;
        var index = style.FormatIndex;
        var old = namedFormats[index];
        var parts = including ? old.Own | change.Parts : old.Own;
        var made = Make(old, change);
        var markup = namedFormatMarkup[index] ??= NewFormat(named: true);
        Write(markup, made, false, -1, parts);
        namedFormats[index] = Format(made, false, false, -1, parts);
        replacedNamedFormats.Add(index);
        for (var i = 0; i < namedStyles.Count; i++)
        {
            if (namedStyles[i] is var named && named.FormatIndex == index)
                Put(i, new NamedStyle
                {
                    Name = named.Name, FormatIndex = index, Format = namedFormats[index], BuiltinId = named.BuiltinId, OutlineLevel = named.OutlineLevel, Hidden = named.Hidden,
                    CustomBuiltin = named.BuiltinId >= 0,
                });
        }
        for (var i = 0; i < cellFormats.Count; i++)
        {
            if (cellFormats[i].NamedFormatIndex == index)
                Replace(i, Taken(Of(cellFormats[i]), made, change.Parts & parts & ~cellFormats[i].Own), index, cellFormats[i].Own);
        }
    }

    /// <summary>What has a number format, cells and named styles, gets the usual one in its place.</summary>
    internal void ForgetNumberFormat(string code)
    {
        Begin();
        var given = numberFormats.Where(f => f.Value == code).Select(f => f.Key).ToHashSet();
        if (given.Count == 0 || !cellFormats.Exists(f => given.Contains(f.NumberFormatId)) && !namedFormats.Exists(f => given.Contains(f.NumberFormatId)))
            return;
        foreach (var style in namedStyles.Where(s => given.Contains(namedFormats[s.FormatIndex].NumberFormatId)).ToList())
            ChangeNamedStyle(style, new FormatChange { NumberFormat = "General" }, false);
        Keeping();
        for (var i = 0; i < cellFormats.Count; i++)
        {
            if (cellFormats[i] is var format && given.Contains(format.NumberFormatId))
                Replace(i, Of(format) with { Number = 0 }, format.NamedFormatIndex, format.Own);
        }
    }

    /// <summary>Takes a named style away: its cell formats are Normal's in every part that was not their own (measured).</summary>
    internal void DeleteNamedStyle(NamedStyle style)
    {
        Begin();
        var at = namedStyles.IndexOf(style);
        if (at < 0)
            return;
        Keeping();
        var normal = namedStyles.Find(s => s.BuiltinId == 0)?.FormatIndex ?? 0;
        for (var i = 0; i < cellFormats.Count; i++)
        {
            if (cellFormats[i] is var format && format.NamedFormatIndex == style.FormatIndex)
                Replace(i, Taken(Of(format), Of(namedFormats[normal]), FormatParts.All & ~format.Own), normal, format.Own);
        }
        if (namedStylePlaces[at] >= 0)
            namedStylesTaken.Add(namedStylePlaces[at]);
        addedNamedStyles.Remove(style);
        namedStyles.RemoveAt(at);
        namedStylePlaces.RemoveAt(at);
    }

    /// <summary>Puts a named style in another's place: written anew where the part had it.</summary>
    void Put(int at, NamedStyle style)
    {
        var added = addedNamedStyles.IndexOf(namedStyles[at]);
        if (added >= 0)
            addedNamedStyles[added] = style;
        else if (style.CustomBuiltin && namedStylePlaces[at] >= 0)
        {
            namedStylesTaken.Add(namedStylePlaces[at]);
            namedStylePlaces[at] = -1;
            addedNamedStyles.Add(style);
        }
        namedStyles[at] = style;
    }

    /// <summary>Gives a cell format other parts at its place: every cell that has it changes along.</summary>
    void Replace(int index, Makeup parts, int named, FormatParts own)
    {
        var from = cellFormats[index];
        if (from.NamedFormatIndex == named && Differing(Of(from), parts) == FormatParts.None)
            return;
        var markup = cellFormatMarkup[index] ??= NewFormat(named: false);
        Write(markup, parts, from.QuotePrefix, named, own);
        cellFormats[index] = Format(parts, from.QuotePrefix, from.PivotButton, named, own, from.Control);
        if (index < cellFormats.Count - addedCellFormats.Count)
            replacedCellFormats.Add(index);
    }

    // ---------------------------------------------------------------- written

    /// <summary>Whether the lists of fonts, fills, borders and named styles gained or changed something.</summary>
    bool ListsChanged => fonts.Count > readFonts && readFonts + fonts.Count > 1 && Began || fills.Count > readFills && Began || borders.Count > readBorders && Began
        || themed || replacedCellFormats.Count + replacedNamedFormats.Count + addedNamedStyles.Count + namedStylesTaken.Count > 0 || namedFormats.Count > readNamedFormats && Began;

    /// <summary>Whether <see cref="Begin"/> has run: before, lists shorter than read are those of a workbook without a part.</summary>
    bool Began => cellFormats.Count > 0 && fills.Count > 1;

    /// <summary>Puts the fonts, fills, borders and named styles added into the part's text, and what changed in its cell formats and styles in place of what it had.</summary>
    string WriteLists(string text, string prefix, string main)
    {
        text = Markup.Replace(text, "cellXfs", replacedCellFormats.ToDictionary(i => i, i => Element(cellFormatMarkup[i]!, prefix, main)));
        text = Markup.Replace(text, "cellStyleXfs", replacedNamedFormats.Where(i => i < readNamedFormats).ToDictionary(i => i, i => Element(namedFormatMarkup[i]!, prefix, main)));
        text = Markup.Replace(text, "cellStyles", namedStylesTaken.ToDictionary(i => i, _ => ""));
        if (themed)
        {
            text = Markup.Replace(text, "fonts", Enumerable.Range(0, Math.Min(readFonts, fonts.Count)).Where(i => fonts[i].Scheme != FontScheme.None).ToDictionary(i => i, i =>
            {
                var item = new StringBuilder();
                Prefixed(Written(fonts[i]), prefix, item);
                return item.ToString();
            }));
        }
        text = Add(text, "fonts", fonts.Skip(readFonts).Select(Written), ["numFmts"]);
        text = Add(text, "fills", fills.Skip(readFills).Select(Written), ["fonts", "numFmts"]);
        text = Add(text, "borders", borders.Skip(readBorders).Select(Written), ["fills", "fonts", "numFmts"]);
        var formats = namedFormatMarkup.Skip(readNamedFormats).Select(m => Element(m ?? NewFormat(named: true), prefix, main)).ToList();
        if (formats.Count > 0)
            text = Markup.Append(text, "cellStyleXfs", prefix, string.Concat(formats), formats.Count, ["borders", "fills", "fonts", "numFmts"]);
        return Add(text, "cellStyles", addedNamedStyles.Select(s => new XElement("cellStyle", new XAttribute("name", s.Name), new XAttribute("xfId", s.FormatIndex),
            s.BuiltinId >= 0 ? new XAttribute("builtinId", s.BuiltinId) : null, s.OutlineLevel > 0 ? new XAttribute("iLevel", s.OutlineLevel) : null,
            s.Hidden ? new XAttribute("hidden", "1") : null, s.CustomBuiltin ? new XAttribute("customBuiltin", "1") : null)), ["cellXfs", "cellStyleXfs", "borders", "fills", "fonts", "numFmts"]);

        string Add(string text, string list, IEnumerable<XElement> elements, string[] after)
        {
            var items = new StringBuilder();
            var count = 0;
            foreach (var element in elements)
            {
                Prefixed(element, prefix, items);
                count++;
            }
            return count == 0 ? text : Markup.Append(text, list, prefix, items.ToString(), count, after);
        }
    }

    /// <summary>Writes an element made without a namespace with the part's prefix.</summary>
    static void Prefixed(XElement element, string prefix, StringBuilder text)
    {
        text.Append('<').Append(prefix).Append(element.Name.LocalName);
        foreach (var attribute in element.Attributes().Where(a => !a.IsNamespaceDeclaration))
            text.Append(' ').Append(attribute.Name.LocalName).Append("=\"").Append(XmlOut.Escape(attribute.Value, attribute: true)).Append('"');
        if (!element.HasElements && element.Value.Length == 0)
        {
            text.Append("/>");
            return;
        }
        text.Append('>');
        foreach (var child in element.Elements())
            Prefixed(child, prefix, text);
        if (!element.HasElements)
            text.Append(XmlOut.Escape(element.Value, attribute: false));
        text.Append("</").Append(prefix).Append(element.Name.LocalName).Append('>');
    }

    /// <summary>A number as Excel writes it: with fifteen digits where they say it, else with seventeen.</summary>
    static string Number(double value) =>
        value.ToString("G15", CultureInfo.InvariantCulture) is var text && double.Parse(text, CultureInfo.InvariantCulture) == value ? text : value.ToString("G17", CultureInfo.InvariantCulture);

    /// <summary>A color's element: by its red, green and blue, its number in the palette or the theme with its tint, or the system's.</summary>
    internal static XElement? Written(string name, StyleColor? color)
    {
        if (color is not { } given)
            return null;
        return new XElement(name, given.Kind switch
        {
            ColorKind.Rgb => new XAttribute("rgb", given.Value.ToString("X8", CultureInfo.InvariantCulture)),
            ColorKind.Theme => new XAttribute("theme", given.Value.ToString(CultureInfo.InvariantCulture)),
            ColorKind.Indexed => new XAttribute("indexed", given.Value.ToString(CultureInfo.InvariantCulture)),
            _ => new XAttribute("auto", "1"),
        }, given.Tint != 0 ? new XAttribute("tint", Number(given.Tint)) : null);
    }

    static readonly string[] UnderlineNames = ["none", "single", "double", "singleAccounting", "doubleAccounting"];

    /// <summary>A font with a change made to it.</summary>
    internal CellFont WithChange(CellFont font, FormatChange change) => With(font, change);

    /// <summary>A font as the properties of a run of a cell's text (rPr).</summary>
    internal static XElement RunProperties(CellFont font, XNamespace space) => new(space + "rPr",
        Written(font).Elements().Select(e => new XElement(space + (e.Name.LocalName == "name" ? "rFont" : e.Name.LocalName), e.Attributes())));

    static XElement Written(CellFont font)
    {
        XElement? On(string name, bool on) => on ? new XElement(name) : null;
        XElement Value(string name, object value) => new(name, new XAttribute("val", value));
        return new XElement("font",
            On("b", font.Bold), On("i", font.Italic), On("strike", font.Strike), On("condense", font.Condense), On("extend", font.Extend), On("outline", font.Outline), On("shadow", font.Shadow),
            font.Underline switch { UnderlineStyle.None => null, UnderlineStyle.Single => new XElement("u"), _ => Value("u", UnderlineNames[(int)font.Underline]) },
            font.VerticalAlign switch { FontVerticalAlign.Superscript => Value("vertAlign", "superscript"), FontVerticalAlign.Subscript => Value("vertAlign", "subscript"), _ => null },
            Value("sz", Number(font.Size)), Written("color", font.Color), Value("name", font.Name), font.Family > 0 ? Value("family", font.Family) : null, font.Charset >= 0 ? Value("charset", font.Charset) : null,
            font.Scheme switch { FontScheme.Major => Value("scheme", "major"), FontScheme.Minor => Value("scheme", "minor"), _ => null });
    }

    internal static string PatternName(FillPattern pattern) => Camel(pattern.ToString());

    internal static string LineName(BorderStyle style) => Camel(style.ToString());

    static string Camel(string name) => char.ToLowerInvariant(name[0]) + name[1..];

    static XElement Written(CellFill fill)
    {
        if (fill.Gradient is { } gradient)
        {
            XAttribute? Edge(string name, double value) => value != 0 ? new XAttribute(name, Number(value)) : null;
            return new XElement("fill", new XElement("gradientFill", gradient.Path ? new XAttribute("type", "path") : Edge("degree", gradient.Degree),
                gradient.Path ? new[] { Edge("left", gradient.Left), Edge("right", gradient.Right), Edge("top", gradient.Top), Edge("bottom", gradient.Bottom) } : null,
                gradient.Stops.Select(s => new XElement("stop", new XAttribute("position", Number(s.Position)), Written("color", s.Color)))));
        }
        return new XElement("fill", new XElement("patternFill", new XAttribute("patternType", PatternName(fill.Pattern)), Written("fgColor", fill.Foreground),
            Written("bgColor", fill.Background ?? (fill.Pattern == FillPattern.Solid ? new StyleColor(ColorKind.Indexed, 64) : null))));
    }

    static XElement Written(CellBorder border)
    {
        static XElement Edge(string name, BorderEdge edge) => edge.Style == BorderStyle.None ? new XElement(name) : new XElement(name, new XAttribute("style", LineName(edge.Style)), Written("color", edge.Color));
        return new XElement("border", border.DiagonalUp ? new XAttribute("diagonalUp", "1") : null, border.DiagonalDown ? new XAttribute("diagonalDown", "1") : null,
            Edge("left", border.Left), Edge("right", border.Right), Edge("top", border.Top), Edge("bottom", border.Bottom), Edge("diagonal", border.Diagonal),
            border.Vertical.Style != BorderStyle.None ? Edge("vertical", border.Vertical) : null, border.Horizontal.Style != BorderStyle.None ? Edge("horizontal", border.Horizontal) : null);
    }
}
