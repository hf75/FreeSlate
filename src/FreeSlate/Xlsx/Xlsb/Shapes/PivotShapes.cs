using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// A pivot table ([MS-XLSB] 2.1.7.40): its fields with their items, how they stand in rows and columns, the values, the
/// formats of its parts, the filters. The cells it shows are the sheet's.
/// </summary>
static class PivotShapes
{
    static Shape Areas => new("pivotAreas", Brt.BeginSXRules, Brt.EndSxRules, x => x.Count("pivotArea"), PivotAreas.Area);

    // ----------------------------------------------------------------------------------------------------------------
    // Where it stands, what it shows

    static readonly Shape Location = new("location", Brt.BeginSXLocation, Brt.EndSXLocation, x =>
    {
        // Markup counts the first rows and the column of the parts from the table's corner, the record from the sheet's.
        var area = x.Area("ref");
        foreach (var (name, first) in ((string, int)[])[("firstHeaderRow", area.Row), ("firstDataRow", area.Row), ("firstDataCol", area.Column)])
        {
            if (x.Writes)
                x.Records.I32(first + (int)x.Whole(name));
            else
                x.Markup.Attr(name, x.I32(null) - first);
        }
        x.U32("rowPageCount");
        x.U32("colPageCount");
    });

    static readonly string[] itemKinds = ["data", "default", "sum", "countA", "avg", "max", "min", "product", "count", "stdDev", "stdDevP", "var", "varP", "grand", "blank"];

    static readonly string kindsOfItems = "t/8=" + string.Join('|', itemKinds);

    static readonly Shape Item = new("item", Brt.BeginSXVI, Brt.EndSXVI, x =>
    {
        x.Flags(1, kindsOfItems);
        x.Flags(2, "h ^!sd f m ?n d c ^!e s -7");
        x.I32("x", -1);
        x.Optional("n");
    });

    static readonly Shape Field = new("pivotField", Brt.BeginSXVD, Brt.EndSXVD, x =>
    {
        x.Flags(1, "axis/3=|axisRow|axisCol||axisPage dataField -4");
        // A field with subtotals of its own has not the one every field has, which markup does not say then.
        const string shown = " -4 allDrilled ^!showDropDowns hiddenLevel ?uniqueMemberProperty !compact ?name ?subtotalCaption dataSourceSort";
        if (x.Writes)
        {
            var own = Exchange.Gather(x.Element, "-1" + PivotAreas.Subtotals["defaultSubtotal".Length..] + shown);
            x.Put(3, own | ((own & 0xFFE) == 0 && x.Truth("defaultSubtotal", true) || x.Truth("defaultSubtotal", false) ? 1u : 0));
        }
        else if ((x.Flags(3, "-1" + PivotAreas.Subtotals["defaultSubtotal".Length..] + shown) & 0xFFF) == 0)
            x.Markup.Attr("defaultSubtotal", 0);
        x.U32("numFmtId");
        const string first = "!dragToRow !dragToCol !dragToPage !dragOff !dragToData !showAll !outline insertBlankRow !subtotalTop serverField -1 insertPageBreak",
            rest = "autoShow !topAutoShow hideNewItems measureFilter ^includeNewItemsInFilter multipleItemSelectionAllowed nonAutoSortDefault showPropCell showPropTip showPropAsCaption defaultAttributeDrillState -7";
        if (x.Writes)
        {
            // Sorted, and the other way round.
            var sorted = x.Attribute("sortType") switch { "ascending" => 3u, "descending" => 1u, _ => 0u };
            x.Put(4, Exchange.Gather(x.Element, first) | (ulong)sorted << 12 | Exchange.Gather(x.Element, rest) << 14);
        }
        else
        {
            var bits = x.Flags(4, first + " -2 " + rest);
            if ((bits & 0x1000) != 0)
                x.Markup.Attr("sortType", (bits & 0x2000) != 0 ? "ascending" : "descending");
        }
        x.U32("itemPageCount", 10);
        x.I32("rankBy", -1);
        x.Optional("name");
        x.Optional("subtotalCaption");
        x.Optional("uniqueMemberProperty");
    },
    new Shape("items", Brt.BeginSXVIs, Brt.EndSXVIs, x => x.Count("item"), Item),
    new Shape("autoSortScope", Brt.BeginAutoSortScope, Brt.EndAutoSortScope, null, PivotAreas.Area),
    new Shape("x14:pivotField", Brt.SXVD14, 0, x => { x.Skip(4); x.Bool32("fillDownLabels"); x.Bool32("ignore"); }).Of(0xE02, "{2946ED86-A175-432a-8AC1-64E0C546D7DE}"));

    // ----------------------------------------------------------------------------------------------------------------
    // Rows and columns

    static Shape Lines(string element, int begin, int end) => new(element, begin, end, x => x.Count("i"),
        new Shape("i", Brt.BeginSXLI, Brt.EndSXLI, x =>
        {
            x.U16("r");
            x.Flags(2, kindsOfItems);
            x.Count("x", null);
            x.U32("i");
        }, new Shape("", Brt.BeginISXVIs, Brt.EndISXVIs, x =>
        {
            while (x.Left >= 4)
            {
                x.Markup.Start("x");
                x.I32("v");
                x.Markup.End();
            }
        }))
        {
            Own = x =>
            {
                var given = x.Element.Elements().Where(e => e.Name.LocalName == "x").ToList();
                if (given.Count == 0)
                    return;
                x.Records.Begin(Brt.BeginISXVIs);
                foreach (var index in given)
                    x.Records.I32((int?)index.Attribute("v") ?? 0);
                x.Records.End();
                x.Records.Empty(Brt.EndISXVIs);
            },
        });

    static Shape Indexes(string element, int begin, int end, string child, string attribute) => new(element, begin, end, x => PivotCacheShapes.Numbered(x, child, attribute));

    static readonly Shape PageFields = new("pageFields", Brt.BeginSXPIs, Brt.EndSXPIs, x => x.Count("pageField"), new Shape("pageField", Brt.BeginSXPI, Brt.EndSXPI, x =>
    {
        x.I32("fld", null);
        x.U32("item", 0x1000FE);
        // Excel says that there is no hierarchy.
        if (x.Writes)
            x.I32("hier", -1);
        else
            x.I32("hier", null);
        x.Flags(1, "?name ?cap -6");
        x.Optional("name");
        x.Optional("cap");
    }));

    const string Functions = "sum|count|average|max|min|product|countNums|stdDev|stdDevp|var|varp";

    static readonly Shape DataFields = new("dataFields", Brt.BeginSXDIs, Brt.EndSXDIs, x => x.Count("dataField"), new Shape("dataField", Brt.BeginSXDI, Brt.EndSXDI, x =>
    {
        x.I32("fld", null);
        x.Flags(4, "subtotal/32=" + Functions);
        x.Flags(4, "showDataAs/32=normal|difference|percent|percentDiff|runTotal|percentOfRow|percentOfCol|percentOfTotal|index");
        x.I32("baseField", -1);
        x.U32("baseItem", 1048832);
        x.U32("numFmtId");
        x.Flags(1, "?name -7");
        x.Optional("name");
    },
    new Shape("x14:dataField", Brt.SXDI14, 0, x =>
    {
        x.Skip(4);
        x.Flags(4, "pivotShowAs/32=normal|difference|percent|percentDiff|runTotal|percentOfRow|percentOfCol|percentOfTotal|index|percentOfParentRow|percentOfParentCol|percentOfParent|percentOfRunningTotal|rankAscending|rankDescending");
        x.I32("sourceField", -1);
        x.Flags(1, "?uniqueName -7");
        x.Optional("uniqueName");
    }).Of(0xE02, "{E15A36E0-9728-4e99-A89B-3F7291B0FE68}"),
    new Shape("x15:dataField", Brt.SXDI15, 0, x => x.Flags(1, "isCountDistinct -7")).Of(0xF03, "{FABC7310-3BB5-11E1-824E-6D434824019B}")));

    // ----------------------------------------------------------------------------------------------------------------
    // Formats

    static readonly Shape Formats = new("formats", Brt.BeginSXFormats, Brt.EndSxFormats, x => x.Count("format"), new Shape("format", Brt.BeginSXFormat, Brt.EndSXFormat, x =>
    {
        x.Flags(2, "action/16,1=blank|formatting");
        x.U32("dxfId", uint.MaxValue);
    }, PivotAreas.Area));

    static readonly Shape ConditionalFormats = new("conditionalFormats", Brt.BeginSXCondFmts, Brt.EndSXCondFmts, x => x.Count("conditionalFormat"),
        new Shape("conditionalFormat", Brt.BeginSXCondFmt, Brt.EndSXCondFmt, x =>
        {
            x.Flags(4, "scope/32=selection|data|field");
            x.Flags(4, "type/32=none|all|row|column");
            x.U32("priority", null);
        }, Areas));

    /// <summary>The same for rules of the extensions (icons and bars newer than Excel 2007), which are named by their identity as well.</summary>
    static readonly Shape NewConditionalFormats = new("x14:conditionalFormats", Brt.BeginSXCondFmts14, Brt.EndSXCondFmts14, x => { x.Skip(4); x.Count("conditionalFormat"); },
        new Shape("x14:conditionalFormat", Brt.BeginSXCondFmt14, Brt.EndSXCondFmt14, x =>
        {
            x.Skip(4);
            x.Guid("id", always: true);
            x.Flags(4, "scope/32=selection|data|field");
            x.Flags(4, "type/32=none|all|row|column");
            x.U32("priority", null);
        }, new Shape("x14:pivotAreas", Brt.BeginSXRules14, Brt.EndSXRules14, x => { x.Skip(4); x.Count("pivotArea"); }, PivotAreas.NewArea)));

    static readonly Shape ChartFormats = new("chartFormats", Brt.BeginSXCrtFormats, Brt.EndSXCrtFormats, x => x.Count("chartFormat"),
        new Shape("chartFormat", Brt.BeginSXCrtFormat, Brt.EndSXCrtFormat, x => { x.U32("chart", null); x.U32("format", null); x.Bool32("series"); }, PivotAreas.Area));

    /// <summary>The name of the style and which of its parts apply; the record is there with no style too.</summary>
    static readonly Shape Style = new("pivotTableStyleInfo", Brt.TableStyleClient, 0, x =>
    {
        const string flags = "-1 showLastColumn showRowStripes showColStripes showRowHeaders showColHeaders -10";
        if (!x.Writes)
        {
            // Markup says each of them, the name first.
            var bits = x.U16(null);
            x.NullableText("name");
            foreach (var (name, bit) in ((string, int)[])[("showRowHeaders", 0x10), ("showColHeaders", 0x20), ("showRowStripes", 4), ("showColStripes", 8), ("showLastColumn", 2)])
                x.Markup.Attr(name, (bits & bit) != 0 ? 1 : 0);
            return;
        }
        x.Flags(2, flags);
        x.NullableText("name");
    });

    // ----------------------------------------------------------------------------------------------------------------
    // Hierarchies

    static readonly Shape Hierarchies = new("pivotHierarchies", Brt.BeginSXTHs, Brt.EndSXTHs, x => x.Count("pivotHierarchy"),
        new Shape("pivotHierarchy", Brt.BeginSXTH, Brt.EndSXTH, x =>
        {
            x.Flags(6, "outline multipleItemSelectionAllowed subtotalTop ^!showInFieldList !dragToRow !dragToCol !dragToPage !dragOff dragToData ^includeNewItemsInFilter -22 ?caption -15");
            x.Optional("caption");
        },
        new Shape("mps", Brt.BeginSXTDMPS, Brt.EndSXTDMPs, x => x.Count("mp"),
            // A field alone gives a property its place among those shown.
            new Shape("mp", Brt.SXTDMPOrder, Brt.EndSXTDMP, x => x.I32("field", null)) { Fits = e => e.Attribute("name") == null },
            new Shape("mp", Brt.BeginSXTDMP, Brt.EndSXTDMP, x =>
            {
                x.U16("nameLen");
                x.U16("pPos");
                x.U16("pLen");
                x.U32("level");
                x.I32("field", null);
                x.Flags(2, "showCell showTip showAsCaption -13");
                x.Text("name");
            })),
        new Shape("members", Brt.BeginSXTHItems, Brt.EndSXTHItems, x => { x.Count("member"); x.I32("level", -1); },
            new Shape("member", Brt.BeginSXTHItem, Brt.EndSXTHItem, x => x.Text("name"))),
        new Shape("x14:pivotHierarchy", Brt.SXTH14, 0, x => { x.Skip(4); x.Flags(1, "ignore -7"); }).Of(0xE02, "{F1805F06-0CD304483-9156-8803C3D141DF}")));

    // ----------------------------------------------------------------------------------------------------------------
    // Filters

    static readonly string filterKinds = "type/32,*=unknown|count|percent|sum|" + string.Join('|', ((string[])["Equal", "NotEqual", "BeginsWith", "NotBeginsWith", "EndsWith", "NotEndsWith", "Contains", "NotContains",
            "GreaterThan", "GreaterThanOrEqual", "LessThan", "LessThanOrEqual", "Between", "NotBetween"]).Select(k => "caption" + k))
        + "|" + string.Join('|', ((string[])["Equal", "NotEqual", "GreaterThan", "GreaterThanOrEqual", "LessThan", "LessThanOrEqual", "Between", "NotBetween"]).Select(k => "value" + k))
        + "|dateEqual|dateOlderThan|dateNewerThan|dateBetween|tomorrow|today|yesterday|nextWeek|thisWeek|lastWeek|nextMonth|thisMonth|lastMonth|nextQuarter|thisQuarter|lastQuarter|nextYear|thisYear|lastYear|yearToDate|"
        + string.Join('|', Enumerable.Range(1, 4).Select(q => "Q" + q.ToString(CultureInfo.InvariantCulture))) + "|" + string.Join('|', Enumerable.Range(1, 12).Select(m => "M" + m.ToString(CultureInfo.InvariantCulture)))
        + "|dateNotEqual|dateOlderThanOrEqual|dateNewerThanOrEqual|dateNotBetween";

    static readonly Shape Filters = new("filters", Brt.BeginSXFilters, Brt.EndSXFilters, x => x.Count("filter"), new Shape("filter", Brt.BeginSXFILTER, Brt.EndSXFilter, x =>
    {
        x.I32("fld", null);
        x.I32("mpFld", -1);
        x.Flags(4, filterKinds);
        x.I32("evalOrder");
        x.U32("id", null);
        x.I32("iMeasureFld", -1);
        x.I32("iMeasureHier", -1);
        x.Flags(2, "?name ?description ?stringValue1 ?stringValue2 -12");
        x.Optional("name");
        x.Optional("description");
        x.Optional("stringValue1");
        x.Optional("stringValue2");
    }, FilterShapes.TableFilter,
    new Shape("x15:pivotFilter", Brt.SxFilter15, 0, x => x.Flags(1, "useWholeDay -7")).Of(0xF03, "{0605FD5F-26C8-4aeb-8148-2DB25E43C511}")));

    // ----------------------------------------------------------------------------------------------------------------
    // The table

    /// <summary>The whole definition.</summary>
    public static readonly Shape Definition = new("pivotTableDefinition", Brt.BeginSXView, Brt.EndSXView, x =>
    {
        x.U8("createdVersion");
        x.Flags(8, "!showItems editData disableFieldList -1 ^!showCalcMbrs ^!visualTotals !showMultipleLabel -1 "
            + "^!showDataDropDown -3 ^!showDrill printDrill !showMemberPropertyTips ^!showDataTips indent/7,1 ^!showHeaders "
            + "^!showDropZones asteriskTotals showEmptyRow showEmptyCol !enableWizard !enableDrill !enableFieldProperties !preserveFormatting "
            + "useAutoFormatting showError !showMissing pageOverThenDown subtotalHiddenItems !rowGrandTotals !colGrandTotals fieldPrintTitles "
            + "-1 itemPrintTitles mergeItem ?dataCaption ?grandTotalCaption ?pageStyle ?pivotTableStyle ?vacatedStyle "
            + "applyNumberFormats/1,* applyFontFormats/1,* applyAlignmentFormats/1,* applyBorderFormats/1,* applyPatternFormats/1,* applyWidthHeightFormats/1,* ?tag -1 "
            + "!compact outline outlineData !compactData ^gridDropZones published ^?errorCaption ^?missingCaption");
        x.Flags(3, "^!immersive ^!multipleFieldFilters ?rowHeaderCaption ?colHeaderCaption fieldListSortAscending -1 ^!customListSort -17");
        // Where several values stand beside each other: in rows, else in columns.
        if (x.Writes)
            x.Records.U8(x.Truth("dataOnRows", false) ? 1 : 2);
        else if (x.U8(null) == 1)
            x.Markup.Attr("dataOnRows", 1);
        x.U8("pageWrap");
        x.U8("updatedVersion");
        x.U8("minRefreshableVersion");
        x.I32("dataPosition", -1);
        x.U16("autoFormatId", 1);
        x.Skip(2);
        x.U32("chartFormat");
        x.U32("cacheId", null);
        x.Text("name");
        x.Optional("dataCaption");
        x.Optional("grandTotalCaption");
        x.Optional("errorCaption");
        x.Optional("missingCaption");
        x.Optional("pageStyle");
        x.Optional("pivotTableStyle");
        x.Optional("vacatedStyle");
        x.Optional("tag");
        x.Optional("colHeaderCaption");
        x.Optional("rowHeaderCaption");
    },
    Location, new Shape("pivotFields", Brt.BeginSXVDs, Brt.EndSXVDs, x => x.Count("pivotField"), Field),
    Indexes("rowFields", Brt.BeginISXVDRws, Brt.EndISXVDRws, "field", "x"), Lines("rowItems", Brt.BeginSXLIRws, Brt.EndSXLIRws),
    Indexes("colFields", Brt.BeginISXVDCols, Brt.EndISXVDCols, "field", "x"), Lines("colItems", Brt.BeginSXLICols, Brt.EndSXLICols),
    PageFields, DataFields, Formats, ConditionalFormats, ChartFormats, Hierarchies, Style, Filters,
    Indexes("rowHierarchiesUsage", Brt.BeginISXTHRws, Brt.EndISXTHRws, "rowHierarchyUsage", "hierarchyUsage"),
    Indexes("colHierarchiesUsage", Brt.BeginISXTHCols, Brt.EndISXTHCols, "colHierarchyUsage", "hierarchyUsage"),
    new Shape("x14:pivotTableDefinition", Brt.BeginSXView14, Brt.EndSXView14, x =>
    {
        x.Skip(4);
        x.Flags(1, "fillDownLabelsDefault visualTotalsForSets enableEdit autoApply ^hideValuesRow calculatedMembersInFilters -2");
        x.Flags(4, "allocationMethod/32=equalAllocation|equalIncrement|weightedAllocation|weightedIncrement");
        x.NullableText("altText");
        x.NullableText("altTextSummary");
        x.NullableText("weightExpression");
    }, NewConditionalFormats).Of(0xE02, "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}"),
    PivotValues.Formats, PivotValues.Values,
    new Shape("x15:pivotTableUISettings", Brt.BeginPivotTableUISettings, Brt.EndPivotTableUISettings, x => { x.Skip(4); x.Flags(1, "-2 relNeededHidden -5"); x.NullableText("sourceDataName"); },
        new Shape("x15:activeTabTopLevelEntity", Brt.FieldListActiveItem, 0, x => { x.Skip(4); x.U32("type"); x.Text("name"); })).Of(0xF03, "{E67621CE-5B39-4880-91FE-76760E9C1902}"),
    new Shape("xpdl:pivotTableDefinition16", Brt.BeginSXViewDefaults, Brt.EndSXViewDefaults, x =>
    {
        x.U8("EnabledSubtotalsDefault", 1);
        x.U8("SubtotalsOnTopDefault", 1);
        x.U8("InsertBlankRowDefault");
    }).Of(0x1103, "{747A6164-185A-40DC-8AA5-F01512510D54}"))
    { Marked = 0x1000, Declares = "| xr" };
}
