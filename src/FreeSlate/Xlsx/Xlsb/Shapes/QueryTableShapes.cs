namespace FreeSlate.Xlsx.Xlsb;

/// <summary>What a range or a table shows of a connection's answer, and how it takes in the next one ([MS-XLSB] 2.1.7.42).</summary>
static class QueryTableShapes
{
    /// <summary>A column of the answer, or one a user added to it.</summary>
    static readonly Shape Field = new("queryTableField", Brt.BeginQSIF, Brt.EndQSIF, x =>
    {
        x.Flags(4, "^!dataBound fillFormulas rowNumbers clipped ?name -27");
        x.U32("id", null);
        x.U32("tableColumnId");
        x.Optional("name");
    });

    static readonly Shape Refresh = new("queryTableRefresh", Brt.BeginQSIR, Brt.EndQSIR, x =>
    {
        // One attribute in markup, three bits in the record: the layout, the sorting and the filters.
        const string flags = "-3 fieldIdWrapped !headersInLastRefresh minimumVersion/5 -6";
        if (x.Writes)
            x.Put(2, Exchange.Gather(x.Element, flags) | (x.Truth("preserveSortFilterLayout", true) ? 7u : 0));
        else if ((x.Flags(2, flags) & 1) == 0)
            x.Markup.Attr("preserveSortFilterLayout", 0);
        x.U32("nextId", 1);
        x.U16("unboundColumnsLeft");
        x.U16("unboundColumnsRight");
    },
        new Shape("queryTableFields", Brt.BeginQSIFs, Brt.EndQSIFs, x => x.Count("queryTableField"), Field),
        new Shape("queryTableDeletedFields", Brt.BeginDeletedNames, Brt.EndDeletedNames, x => x.Count("deletedField"), new Shape("deletedField", Brt.BeginDeletedName, Brt.EndDeletedName, x => x.Text("name"))),
        FilterShapes.SortState);

    public static readonly Shape Definition = new("queryTable", Brt.BeginQSI, Brt.EndQSI, x =>
    {
        const string flags = "!headers rowNumbers disableRefresh !backgroundRefresh firstBackgroundRefresh refreshOnLoad growShrinkType/2,1=insertClear|insertDelete|overwriteClear fillFormulas ^removeDataOnSave disableEdit"
            + " !preserveFormatting !adjustColumnWidth intermediate applyNumberFormats/1,* applyFontFormats/1,* applyAlignmentFormats/1,* applyBorderFormats/1,* applyPatternFormats/1,* applyWidthHeightFormats/1,* -12";
        // A bit [MS-XLSB] 2.4.188 has no use for is set where the query table has an automatic format.
        if (x.Writes)
            x.Put(4, Exchange.Gather(x.Element, flags) | (x.Whole("autoFormatId") != 0 ? 1u << 20 : 0));
        else
            x.Flags(4, flags);
        x.U16("autoFormatId", null);
        x.U32("connectionId", null);
        x.Text("name");
    }, Refresh,
        new Shape("x15:queryTable", Brt.Qsi15, 0, x =>
        {
            x.Skip(4);
            x.Flags(1, "clipped drillThrough -6");
            x.Text("sourceDataName", "");
        }).Of(0xF03, "{883FBD77-0823-4A55-B5E3-86C4891E6966}"))
    { Marked = 0x1105, Mark = "xr16:uid", Declares = "| xr16" };
}
