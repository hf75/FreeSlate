using System.Xml.Linq;

namespace FreeSlate.Xlsx.Charts;

using static ChartXml;

/// <summary>
/// What Excel 2013 and later say of a chart of the classic kinds beside the words of the standard ([MS-ODRAWXML] 2.24.3):
/// labels with the texts of cells, series and categories that are filtered out, names that do not show.
/// </summary>
static class ChartExtensions
{
    public static readonly XNamespace C15 = "http://schemas.microsoft.com/office/drawing/2012/chart";

    /// <summary>The number of the extensions of series, groups and references, and that of labels.</summary>
    const string OfSeries = "{02D57815-91ED-43cb-92C2-25804820EDAC}";
    const string OfLabels = "{CE6537A1-D6FC-4f65-9D91-7224C49458BB}";

    /// <summary>The order Excel writes the pieces of the one extension of labels in.</summary>
    static readonly string[] LabelPieces = ["spPr", "layout", "dlblFieldTable", "xForSave", "showDataLabelsRange", "showLeaderLines", "leaderLines"];

    public static IEnumerable<XElement> All(XElement? element, string name) => element?.Elements(C + "extLst").Elements(C + "ext").Elements(C15 + name) ?? [];

    public static XElement? Find(XElement? element, string name) => All(element, name).FirstOrDefault();

    /// <summary>Whether an extension has a setting that is on.</summary>
    public static bool Flag(XElement? element, string name) => Find(element, name) is { } said && Editing.SheetSections.Flag(said, "val", true);

    static XElement Made(string uri, params object?[] content) => new(C + "ext", new XAttribute("uri", uri), new XAttribute(XNamespace.Xmlns + "c15", C15.NamespaceName), content);

    /// <summary>An extension of a series, a group or a reference.</summary>
    public static XElement Made(params object?[] content) => Made(OfSeries, content);

    /// <summary>The list of an element's extensions, made at its end.</summary>
    public static XElement List(XElement element)
    {
        if (element.Element(C + "extLst") is not { } list)
            element.Add(list = new XElement(C + "extLst"));
        return list;
    }

    /// <summary>Takes a piece out of an element's extensions, and what is empty then.</summary>
    public static void Remove(XElement element, string name)
    {
        foreach (var piece in All(element, name).ToList())
        {
            var (extension, list) = (piece.Parent!, piece.Parent!.Parent!);
            piece.Remove();
            if (extension.HasElements)
                continue;
            extension.Remove();
            if (!list.HasElements)
                list.Remove();
        }
    }

    /// <summary>Puts a piece in the one extension of labels, in place of one that stands there.</summary>
    public static XElement PutLabel(XElement labels, XElement piece)
    {
        var list = List(labels);
        var extension = list.Elements(C + "ext").FirstOrDefault(e => string.Equals((string?)e.Attribute("uri"), OfLabels, StringComparison.OrdinalIgnoreCase));
        if (extension == null)
            list.AddFirst(extension = Made(OfLabels, []));
        extension.Elements(piece.Name).Remove();
        var rank = Array.IndexOf(LabelPieces, piece.Name.LocalName);
        if (extension.Elements().LastOrDefault(e => Array.IndexOf(LabelPieces, e.Name.LocalName) is >= 0 and var at && at < rank) is { } before)
            before.AddAfterSelf(piece);
        else
            extension.AddFirst(piece);
        return piece;
    }

    public static void SetLabel(XElement labels, string name, bool value) => PutLabel(labels, new XElement(C15 + name, new XAttribute("val", value ? "1" : "0")));

    /// <summary>The references of a series to cells, in the order they stand.</summary>
    public static IEnumerable<XElement> References(XElement series) => series.Elements().Where(e => e.Name.Namespace == C && e.Name.LocalName is "tx" or "cat" or "val" or "xVal" or "yVal" or "bubbleSize")
        .Elements().Where(e => e.Name.Namespace == C && e.Name.LocalName is "numRef" or "strRef" or "multiLvlStrRef");
}
