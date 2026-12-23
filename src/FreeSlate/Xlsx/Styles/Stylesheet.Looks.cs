using System.Xml.Linq;

namespace FreeSlate.Xlsx.Styles;

// Differential formats written of a change of format, and read back as one.
public sealed partial class Stylesheet
{
    /// <summary>The content of a differential format that makes a change: what stands inside dxf, without a prefix (measured: a bold or italic font says of both whether it is).</summary>
    internal static string Differential(FormatChange change, Stylesheet styles)
    {
        var parts = new List<XElement>();
        if ((change.Parts & FormatParts.Font) != 0)
        {
            var either = change.Bold != null || change.Italic != null;
            static XElement On(string name, bool on) => on ? new XElement(name) : new XElement(name, new XAttribute("val", "0"));
            var font = new XElement("font", either ? On("b", change.Bold ?? false) : null, either ? On("i", change.Italic ?? false) : null, change.Strike is { } strike ? On("strike", strike) : null,
                change.FontCondense is { } condense ? On("condense", condense) : null, change.FontExtend is { } extend ? On("extend", extend) : null,
                change.FontOutline is { } outline ? On("outline", outline) : null, change.FontShadow is { } shadow ? On("shadow", shadow) : null,
                change.Underline is { } underline ? underline == UnderlineStyle.Single ? new XElement("u") : new XElement("u", new XAttribute("val", UnderlineNames[(int)underline])) : null,
                change.VerticalAlign is { } vertical ? new XElement("vertAlign", new XAttribute("val", vertical switch { FontVerticalAlign.Superscript => "superscript", FontVerticalAlign.Subscript => "subscript", _ => "baseline" })) : null,
                change.FontSize is { } size ? new XElement("sz", new XAttribute("val", Number(size))) : null, Written("color", change.FontColor), change.FontName is { } name ? new XElement("name", new XAttribute("val", name)) : null);
            parts.Add(font);
        }
        if (change.NumberFormat is { } given && Formats.NumberFormat.BuiltInId(given) is var known && (known >= 0 ? given : Formats.NumberFormat.Filed(given)) is { } code)
            parts.Add(new XElement("numFmt", new XAttribute("numFmtId", styles.DifferentialNumber(code)), new XAttribute("formatCode", code)));
        if (change.Fill is { } fill)
        {
            // A solid fill of a differential format is its background, and names no pattern (measured).
            parts.Add(fill.Gradient != null ? Written(fill) : new XElement("fill", fill.Pattern == FillPattern.Solid
                ? new XElement("patternFill", Written("bgColor", fill.Foreground))
                : new XElement("patternFill", new XAttribute("patternType", PatternName(fill.Pattern)), Written("fgColor", fill.Foreground), Written("bgColor", fill.Background))));
        }
        if ((change.Parts & FormatParts.Alignment) != 0 && Written(With(new CellAlignment(), change), XNamespace.None) is { } alignment)
            parts.Add(alignment);
        if (change.Border is { } border)
        {
            static XElement? Edge(string name, BorderEdge edge) => edge.Style == BorderStyle.None ? null : new XElement(name, new XAttribute("style", LineName(edge.Style)), Written("color", edge.Color));
            parts.Add(new XElement("border", Edge("left", border.Left), Edge("right", border.Right), Edge("top", border.Top), Edge("bottom", border.Bottom), Edge("vertical", border.Vertical), Edge("horizontal", border.Horizontal)));
        }
        if ((change.Parts & FormatParts.Protection) != 0)
            parts.Add(new XElement("protection", change.Locked is { } locked ? new XAttribute("locked", locked ? "1" : "0") : null, change.FormulaHidden is { } hidden ? new XAttribute("hidden", hidden ? "1" : "0") : null));
        return string.Concat(parts.Select(p => p.ToString(SaveOptions.DisableFormatting)));
    }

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
    internal static FormatChange Changes(DifferentialFormat format) => new()
    {
        NumberFormat = format.NumberFormatCode, FontName = format.FontName, FontSize = format.FontSize, Bold = format.Bold, Italic = format.Italic, Strike = format.Strike,
        Underline = format.Underline, FontColor = format.FontColor, FontOutline = format.Outline, FontShadow = format.Shadow, FontCondense = format.Condense, FontExtend = format.Extend,
        Fill = format.Fill is { Gradient: null, Pattern: FillPattern.None or FillPattern.Solid, Background: { } ground } ? CellFill.Solid(ground) : format.Fill,
        Border = format.Border, Locked = format.Protection?.Locked, FormulaHidden = format.Protection?.Hidden,
    };
}
