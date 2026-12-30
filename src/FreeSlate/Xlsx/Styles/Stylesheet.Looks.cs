using System.Xml.Linq;

namespace FreeSlate.Xlsx.Styles;

// Differential formats written of a change of format, and read back as one.
public sealed partial class Stylesheet
{
    /// <summary>The content of a differential format that makes a change: what stands inside dxf, without a prefix (measured: a bold or italic font says of both whether it is).</summary>
    /// <param name="change">What the format changes.</param>
    /// <param name="styles">The workbook's formats, for the number of a number format.</param>
    /// <param name="named">Whether only what the change names is written, as the formats of a pivot table's parts and of a table's columns do.</param>
    /// <param name="lines">The border, where it is another one than the change's.</param>
    internal static string Differential(FormatChange change, Stylesheet styles, bool named = false, XElement? lines = null)
    {
        var parts = new List<XElement>();
        if ((change.Parts & FormatParts.Font) != 0)
        {
            var either = !named && (change.Bold != null || change.Italic != null);
            static XElement On(string name, bool on) => on ? new XElement(name) : new XElement(name, new XAttribute("val", "0"));
            var font = new XElement("font", either || change.Bold != null ? On("b", change.Bold ?? false) : null, either || change.Italic != null ? On("i", change.Italic ?? false) : null, change.Strike is { } strike ? On("strike", strike) : null,
                change.FontCondense is { } condense ? On("condense", condense) : null, change.FontExtend is { } extend ? On("extend", extend) : null,
                change.FontOutline is { } outline ? On("outline", outline) : null, change.FontShadow is { } shadow ? On("shadow", shadow) : null,
                change.Underline is { } underline ? underline == UnderlineStyle.Single ? new XElement("u") : new XElement("u", new XAttribute("val", UnderlineNames[(int)underline])) : null,
                change.VerticalAlign is { } vertical ? new XElement("vertAlign", new XAttribute("val", vertical switch { FontVerticalAlign.Superscript => "superscript", FontVerticalAlign.Subscript => "subscript", _ => "baseline" })) : null,
                change.FontSize is { } size ? new XElement("sz", new XAttribute("val", Number(size))) : null, Written("color", change.FontColor), (change.FontName ?? (named ? change.FontScheme switch { FontScheme.Major => styles.MajorFont, FontScheme.Minor => styles.MinorFont, _ => null } : null)) is { } name ? new XElement("name", new XAttribute("val", name)) : null);
            // A font by its name is none of the theme's any more; one of the theme's goes by the theme.
            if (named && (change.FontName != null || change.FontScheme != null))
                font.Add(new XElement("scheme", new XAttribute("val", change.FontScheme switch { FontScheme.Major => "major", FontScheme.Minor => "minor", _ => "none" })));
            parts.Add(font);
        }
        if (change.NumberFormat is { } given)
        {
            var known = Formats.NumberFormat.BuiltInId(given);
            var code = known < 0 ? Formats.NumberFormat.Filed(given) : styles.Spelled(known) ?? given;
            parts.Add(new XElement("numFmt", new XAttribute("numFmtId", known >= 0 ? known : styles.DifferentialNumber(code)), new XAttribute("formatCode", code)));
        }
        if (change.Fill is { } fill)
        {
            // A solid fill of a differential format is its background, and names no pattern (measured).
            parts.Add(fill.Gradient != null ? Written(fill) : new XElement("fill", fill.Pattern == FillPattern.Solid
                ? new XElement("patternFill", named ? new XAttribute("patternType", "solid") : null, Written("bgColor", fill.Foreground))
                : new XElement("patternFill", new XAttribute("patternType", PatternName(fill.Pattern)), Written("fgColor", fill.Foreground), Written("bgColor", fill.Background))));
        }
        if ((change.Parts & FormatParts.Alignment) != 0 && (named ? Aligned(change) : Written(With(new CellAlignment(), change), XNamespace.None)) is { } alignment)
            parts.Add(alignment);
        if (lines != null)
            parts.Add(lines);
        else if (change.Border is { } border)
        {
            static XElement? Edge(string name, BorderEdge edge) => edge.Style == BorderStyle.None ? null : new XElement(name, new XAttribute("style", LineName(edge.Style)), Written("color", edge.Color));
            parts.Add(new XElement("border", Edge("left", border.Left), Edge("right", border.Right), Edge("top", border.Top), Edge("bottom", border.Bottom), Edge("vertical", border.Vertical), Edge("horizontal", border.Horizontal)));
        }
        if ((change.Parts & FormatParts.Protection) != 0)
            parts.Add(new XElement("protection", change.Locked is { } locked ? new XAttribute("locked", locked ? "1" : "0") : null, change.FormulaHidden is { } hidden ? new XAttribute("hidden", hidden ? "1" : "0") : null));
        return string.Concat(parts.Select(p => p.ToString(SaveOptions.DisableFormatting)));
    }

    /// <summary>The workbook the formats are those of, for the language its Excel writes them in and the fonts it has.</summary>
    internal Workbook? Owner;

    /// <summary>The fonts the formats' cells are shown in.</summary>
    internal BookFonts Faces => Owner?.Faces ?? BookFonts.Default;

    /// <summary>The font Excel draws a cell's font in (see BookFonts.Font).</summary>
    internal Text.ResolvedFont Face(CellFont font) => Faces.Font(Printing.PrintMetrics.FamilyOf(font, this), font.Family, font.Bold, font.Italic);

    /// <summary>
    /// The code of one of Excel's own formats as a differential format has it, which is the one of the workbook's language: only
    /// the code counts there, not its number (measured: a German Excel takes m/d/yyyy for the month before the day whatever its
    /// number, and writes and reads its short date as dd/mm/yyyy); null where it is the American one, and for the formats of
    /// money and accounts, whose codes stand in every file.
    /// </summary>
    string? Spelled(int id) => ByNumber(id) && Owner?.Culture is { } culture && culture.Words.BuiltIn.GetValueOrDefault(id) != Culture.EnUS.Words.BuiltIn.GetValueOrDefault(id)
        ? Formats.NumberFormat.FiledBuiltIn(id, culture) : null;

    /// <summary>Whether cells of a file name a format of Excel's own by its number alone.</summary>
    static bool ByNumber(int id) => id is > 8 and not (>= 41 and <= 44);

    /// <summary>The code of a differential format as a change of format names it: that of one of Excel's own, where it is one in the workbook's language.</summary>
    internal string? Meant(string? code) =>
        code != null && Owner?.Culture is { } culture && culture.Words.BuiltInCode(Formats.NumberFormat.ToLocal(code, culture)) is { } known && ByNumber(Formats.NumberFormat.BuiltInId(known)) ? known : code;

    /// <summary>The number a differential format's number format is written with: that of a format Excel has itself, else one past the workbook's own.</summary>
    int DifferentialNumber(string code)
    {
        foreach (var format in differentialFormats)
        {
            if (format.NumberFormatCode == code && format.NumberFormatId >= 0)
                return format.NumberFormatId;
        }
        var known = Formats.NumberFormat.BuiltInId(code);
        return known >= 0 ? known : Math.Max(164, numberFormats.Keys.Concat(differentialFormats.Select(f => f.NumberFormatId)).DefaultIfEmpty(163).Max() + 1);
    }

    /// <summary>A differential format as the change it makes.</summary>
    /// <param name="styles">Those it is one of, whose language says which codes are Excel's own; null where the number format does not matter.</param>
    internal static FormatChange Changes(DifferentialFormat format, Stylesheet? styles) => format.Rest with
    {
        NumberFormat = styles == null ? format.NumberFormatCode : styles.Meant(format.NumberFormatCode), FontName = format.FontName, FontSize = format.FontSize, Bold = format.Bold, Italic = format.Italic, Strike = format.Strike,
        Underline = format.Underline, FontColor = format.FontColor, FontOutline = format.Outline, FontShadow = format.Shadow, FontCondense = format.Condense, FontExtend = format.Extend,
        Fill = format.Fill is { Gradient: null, Pattern: FillPattern.None or FillPattern.Solid, Background: { } ground } ? CellFill.Solid(ground) : format.Fill,
        Border = format.Border, Locked = format.Protection?.Locked, FormulaHidden = format.Protection?.Hidden,
    };
}
