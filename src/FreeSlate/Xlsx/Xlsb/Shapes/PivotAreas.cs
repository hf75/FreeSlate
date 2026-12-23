namespace FreeSlate.Xlsx.Xlsb;

/// <summary>A part of a pivot table, by what it shows and not by its cells ([MS-XLSB] 2.1.7.40, PIVOTRULE): what a format, a selection or a calculated item is for.</summary>
static class PivotAreas
{
    /// <summary>The kinds of subtotals, in the order of their bits.</summary>
    public const string Subtotals = "defaultSubtotal sumSubtotal countASubtotal avgSubtotal maxSubtotal minSubtotal productSubtotal countSubtotal stdDevSubtotal stdDevPSubtotal varSubtotal varPSubtotal";

    static readonly Shape Reference = new("reference", Brt.BeginPRFilter, Brt.EndPRFilter, x =>
    {
        x.U32("field", uint.MaxValue);
        x.Count("x");
        // The data, and with them the subtotals it names.
        x.Flags(2, "+1 " + Subtotals + " -3");
        x.Flags(1, "!selected -7");
    }, new Shape("x", Brt.BeginPRFItem, Brt.EndPRFItem, x => x.U32("v", null)));

    static readonly string[] kinds = ["none", "normal", "data", "all", "origin", "button", "topRight"];

    /// <summary>The cells of some items, a total, a button.</summary>
    public static readonly Shape Area = new("pivotArea", Brt.BeginPRule, Brt.EndPRule, x =>
    {
        x.I32("field", -1);
        if (x.Writes)
            x.Records.U8(x.Attribute("type") is { } kind ? kind == "topEnd" ? 6 : Math.Max(0, Array.IndexOf(kinds, kind)) : 1);
        else if (x.U8(null) is not 1 and var kind && kind < kinds.Length)
            x.Markup.Attr("type", kinds[kind]);
        x.Flags(1, "!dataOnly labelOnly grandRow grandCol cacheIndex !outline ?offset collapsedLevelsAreSubtotals");
        x.Flags(2, "axis/4=|axisRow|axisCol||axisPage||||axisValues fieldPosition/8,* -4");
        if (x.Has("offset"))
            x.Area("offset");
    },
        new Shape("references", Brt.BeginPRFilters, Brt.EndPRFilters, x => x.Count("reference"), Reference));
}
