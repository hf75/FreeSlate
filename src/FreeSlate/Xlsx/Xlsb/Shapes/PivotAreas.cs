namespace FreeSlate.Xlsx.Xlsb;

/// <summary>A part of a pivot table, by what it shows and not by its cells ([MS-XLSB] 2.1.7.40, PIVOTRULE): what a format, a selection or a calculated item is for.</summary>
static class PivotAreas
{
    /// <summary>The kinds of subtotals, in the order of their bits.</summary>
    public const string Subtotals = "defaultSubtotal sumSubtotal countASubtotal avgSubtotal maxSubtotal minSubtotal productSubtotal countSubtotal stdDevSubtotal stdDevPSubtotal varSubtotal varPSubtotal";

    static readonly string[] kinds = ["none", "normal", "data", "all", "origin", "button", "topRight"];

    /// <summary>The cells of some items, a total, a button.</summary>
    public static readonly Shape Area = Made(false);

    /// <summary>The same for the conditional formats of the extensions: records of their own with a header before the same fields.</summary>
    public static readonly Shape NewArea = Made(true);

    static Shape Made(bool newer)
    {
        Shape Of(string element, int begin, int end, int newBegin, int newEnd, Action<Exchange> fields, params Shape[] children) => newer
            ? new Shape(element, newBegin, newEnd, x => { x.Skip(4); fields(x); }, children)
            : new Shape(element, begin, end, fields, children);
        return Of("pivotArea", Brt.BeginPRule, Brt.EndPRule, Brt.BeginPRule14, Brt.EndPRule14, Cells,
            Of("references", Brt.BeginPRFilters, Brt.EndPRFilters, Brt.BeginPRFilters14, Brt.EndPRFilters14, x => x.Count("reference"),
                Of("reference", Brt.BeginPRFilter, Brt.EndPRFilter, Brt.BeginPRFilter14, Brt.EndPRFilter14, Reference,
                    Of("x", Brt.BeginPRFItem, Brt.EndPRFItem, Brt.BeginPRFItem14, Brt.EndPRFItem14, x => x.U32("v", null)))));
    }

    static void Reference(Exchange x)
    {
        x.U32("field", uint.MaxValue);
        x.Count("x");
        // The data, and with them the subtotals it names.
        x.Flags(2, "+1 " + Subtotals + " -3");
        x.Flags(1, "!selected -7");
    }

    static void Cells(Exchange x)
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
    }
}
