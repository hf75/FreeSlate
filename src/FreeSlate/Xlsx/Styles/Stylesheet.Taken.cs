using System.Xml.Linq;

namespace FreeSlate.Xlsx.Styles;

// Formats taken over from another workbook, for sheets that are copied from there.
public sealed partial class Stylesheet
{
    /// <summary>
    /// The place here of a cell format of another workbook. What the format has of its own comes along; the rest it has from its named style, and that is the style of the same name here, where
    /// there is one: cells nobody formatted look as this workbook's do.
    /// </summary>
    internal int Take(Stylesheet other, int index)
    {
        // The format of cells without any is the first in every workbook.
        if (index == 0)
            return 0;
        Begin();
        var format = other.CellFormat(index);
        var style = TakeStyle(other, format.NamedFormatIndex);
        var own = format.Own | ((uint)format.NamedFormatIndex < (uint)other.namedFormats.Count ? Differing(Of(other.namedFormats[format.NamedFormatIndex]), Of(format)) : FormatParts.All);
        return Ensure(0, Taken(Of(namedFormats[style]), Take(other, format), own), format.QuotePrefix, style, own);
    }

    Makeup Take(Stylesheet other, CellFormat format) =>
        new(TakeNumberFormat(other, format.NumberFormatId), EnsureFont(Themed(format.Font)), EnsureFill(format.Fill), EnsureBorder(format.Border), format.Alignment, format.Protection);

    /// <summary>The number of a number format of another workbook: the same for one of Excel's own that neither writes out.</summary>
    int TakeNumberFormat(Stylesheet other, int id) => id < 164 && !other.numberFormats.ContainsKey(id) && !numberFormats.ContainsKey(id) ? id : EnsureNumberFormat(other.Code(id));

    /// <summary>The place of the format of the named style that is called as one of another workbook; that comes along where there is none.</summary>
    int TakeStyle(Stylesheet other, int index)
    {
        if (other.namedStyles.Find(s => s.FormatIndex == index) is not { } style)
            return 0;
        var mine = namedStyles.Find(s => string.Equals(s.Name, style.Name, StringComparison.OrdinalIgnoreCase))
                   ?? (style.BuiltinId >= 0 ? namedStyles.Find(s => s.BuiltinId == style.BuiltinId && s.OutlineLevel == style.OutlineLevel) : null);
        if (mine == null)
        {
            var format = (uint)index < (uint)other.namedFormats.Count ? other.namedFormats[index] : other.namedFormats[0];
            mine = AddNamedStyle(style.Name, style.BuiltinId, Take(other, format), format.Own);
        }
        return (uint)mine.FormatIndex < (uint)namedFormats.Count ? mine.FormatIndex : 0;
    }

    /// <summary>The number here of a differential format of another workbook, given as its element.</summary>
    internal int Take(XElement differential) => AddDifferentialFormat(string.Concat(differential.Elements().Where(e => e.Name.LocalName != "extLst").Select(e => Bare(e).ToString(SaveOptions.DisableFormatting))));

    /// <summary>An element without the names of namespaces, as the lists here keep them.</summary>
    static XElement Bare(XElement element) =>
        new(element.Name.LocalName, element.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.Namespace == XNamespace.None), element.HasElements ? element.Elements().Select(Bare) : element.Value.Length > 0 ? element.Value : null);
}
