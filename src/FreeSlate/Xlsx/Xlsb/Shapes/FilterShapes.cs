using System.Globalization;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// What a filter shows and how rows are sorted ([MS-XLSB] 2.4.31, 2.4.225): the same records stand in sheets, tables,
/// query tables and the filters of pivot tables. Filters on dates Excel writes in the records and the markup it made
/// for rich values, even where the cells have none (measured).
/// </summary>
static class FilterShapes
{
    /// <summary>Records for rich values begin with four bytes for newer versions and end with the name of the field they compare.</summary>
    static Action<Exchange> Rich(Action<Exchange> fields) => x =>
    {
        x.Skip(4);
        fields(x);
        x.NullableText("key");
    };

    // ----------------------------------------------------------------------------------------------------------------
    // Values and dates

    const string Calendars = "calendarType/32=none|gregorian|gregorianUs|japan|taiwan|korea|hijri|thai|hebrew|gregorianMeFrench|gregorianArabic|gregorianXlitEnglish|gregorianXlitFrench";

    static readonly string[] Groupings = ["year", "month", "day", "hour", "minute", "second"];

    /// <summary>A year, or a part of one down to a second: markup names as much of it as counts.</summary>
    static void Date(Exchange x)
    {
        if (x.Writes)
        {
            x.U16("year");
            x.U16("month", 1);
            x.U32("day", 1);
            x.U16("hour");
            x.U16("minute");
            x.U16("second");
            x.Skip(6);
            x.Records.I32(Math.Max(0, Array.IndexOf(Groupings, x.Attribute("dateTimeGrouping"))));
            return;
        }
        int[] parts = [x.U16(null), x.U16(null), x.I32(null), x.U16(null), x.U16(null), x.U16(null)];
        x.Skip(6);
        var grouping = Math.Clamp(x.I32(null), 0, Groupings.Length - 1);
        for (var i = 0; i <= grouping; i++)
            x.Markup.Attr(Groupings[i], parts[i]);
        x.Markup.Attr("dateTimeGrouping", Groupings[grouping]);
    }

    static readonly Shape Values = new("filters", Brt.BeginFilters, Brt.EndFilters, x =>
    {
        x.Bool32("blank");
        x.Flags(4, Calendars);
    }, new Shape("filter", Brt.Filter, 0, x => x.Text("val")), new Shape("dateGroupItem", Brt.AFilterDateGroupItem, 0, Date));

    // ----------------------------------------------------------------------------------------------------------------
    // Comparisons

    static readonly string[] Signs = ["", "lessThan", "equal", "lessThanOrEqual", "greaterThan", "notEqual", "greaterThanOrEqual"];

    /// <summary>A comparison: with a number, a text, a truth, or whether there is anything at all.</summary>
    static void Compared(Exchange x)
    {
        if (x.Writes)
        {
            var sign = Math.Max(1, Array.IndexOf(Signs, x.Attribute("operator") ?? "equal"));
            var value = x.Attribute("val") ?? "";
            if (value.Length == 0 || value == " " && sign == 5)
                x.Records.U8(value.Length == 0 ? 0x0C : 0x0E).U8(sign).Zeros(8);
            else if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var given) && double.IsFinite(given))
                x.Records.U8(4).U8(sign).F64(given);
            else
                x.Records.U8(6).U8(sign).Zeros(8).Text(XString.Decode(value));
            return;
        }
        var (kind, compared) = (x.U8(null), x.U8(null));
        if (compared is > 0 and < 7 and not 2)
            x.Markup.Attr("operator", Signs[compared]);
        var number = x.F64(null);
        switch (kind)
        {
            case 4:
                x.Markup.Attr("val", Markup.Number(number));
                break;
            case 6:
                x.Text("val");
                break;
            case 8:
                x.Markup.Attr("val", (BitConverter.DoubleToInt64Bits(number) & 0xFF) != 0 ? 1 : 0);
                break;
            default:
                x.Markup.Attr("val", kind == 0x0E ? " " : "");
                break;
        }
    }

    static readonly Shape Comparisons = new("customFilters", Brt.BeginCustomFilters, Brt.EndCustomFilters, x => x.Bool32("and"), new Shape("customFilter", Brt.CustomFilter, 0, Compared));

    static void Top(Exchange x)
    {
        // Bit 2 says that the smallest number shown is known; those behind it Excel sets, though they are reserved.
        const string flags = "!top percent - +5";
        var known = x.Writes && x.Attribute("filterVal") != null;
        if (x.Writes)
            x.Put(1, Exchange.Gather(x.Element, flags) | (known ? 4u : 0));
        else
            known = (x.Flags(1, flags) & 4) != 0;
        x.F64("val", null);
        x.F64(known ? "filterVal" : null, null);
    }

    static void Moving(Exchange x)
    {
        if (x.Writes)
        {
            x.Records.I32(Math.Max(0, Array.IndexOf(RuleNames.DynamicFilters, x.Attribute("type") ?? "null"))).U8(x.Attribute("val") != null ? 1 : 0);
            x.F64("val");
            x.F64("maxVal");
            return;
        }
        var kind = x.I32(null);
        x.Markup.Attr("type", kind >= 0 && kind < RuleNames.DynamicFilters.Length && RuleNames.DynamicFilters[kind].Length > 0 ? RuleNames.DynamicFilters[kind] : "null");
        var known = x.U8(null) != 0;
        x.F64(known ? "val" : null, null);
        // Only spans of time have an end.
        x.F64(known && kind is >= 8 and < 0x18 ? "maxVal" : null, null);
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Looks

    static void Icon(Exchange x)
    {
        x.Flags(4, "iconSet/32,*" + RuleNames.IconValues);
        x.I32("iconId", -1);
    }

    static readonly Shape Colored = new("colorFilter", Brt.ColorFilter, 0, x =>
    {
        x.U32("dxfId", null);
        x.Bool32("cellColor", true);
    });

    // ----------------------------------------------------------------------------------------------------------------

    const int RichVersion = 0x20003;

    static readonly Shape Column = new("filterColumn", Brt.BeginFilterColumn, Brt.EndFilterColumn, x =>
    {
        x.U32("colId", null);
        x.Flags(2, "hiddenButton ^!showButton -14");
    }, Values, Comparisons, new Shape("top10", Brt.Top10Filter, 0, Top), new Shape("dynamicFilter", Brt.DynamicFilter, 0, Moving), Colored, new Shape("iconFilter", Brt.IconFilter, 0, Icon),
        new Shape("xlrd2:filterColumn", Brt.BeginRichFilterColumn, Brt.EndRichFilterColumn, null,
            new Shape("xlrd2:filters", Brt.BeginRichFilters, Brt.EndRichFilters, x => x.Skip(12),
                new Shape("xlrd2:filter", Brt.RichFilter, 0, x =>
                {
                    x.Skip(4);
                    x.Flags(1, "nodata blank -6");
                    x.Text("val");
                    x.NullableText("key");
                }),
                new Shape("xlrd2:dateGroupItem", Brt.RichFilterDateGroupItem, 0, Rich(Date))) { Framed = RichVersion },
            new Shape("xlrd2:top10", Brt.Top10RichFilter, 0, Rich(Top)) { Framed = RichVersion },
            new Shape("xlrd2:customFilters", Brt.BeginCustomRichFilters, Brt.EndCustomRichFilters, x => { x.Skip(4); x.Bool32("and"); }, new Shape("xlrd2:customFilter", Brt.CustomRichFilter, 0, Rich(Compared))) { Framed = RichVersion },
            new Shape("xlrd2:dynamicFilter", Brt.DynamicRichFilter, 0, Rich(Moving)) { Framed = RichVersion })
            .Of(RichVersion, "{1AD28BCE-077C-4C59-8B6E-1921CE8616D4}"));

    /// <summary>What rows or columns are sorted by: values, in the order of a list where one is given, colors or icons.</summary>
    static void Sorted(Exchange x)
    {
        var by = (int)(x.Flags(2, "descending sortBy/4=value|cellColor|fontColor|icon -11") >> 1 & 15);
        x.Area("ref");
        switch (by)
        {
            case 1 or 2:
                x.U32("dxfId", null);
                x.Skip(4);
                break;
            case 3:
                Icon(x);
                break;
            default:
                x.Skip(8);
                break;
        }
        if (x.More(4))
            x.NullableText(by == 0 || x.Writes ? "customList" : null);
    }

    public static readonly Shape SortState = new("sortState", Brt.BeginSortState, Brt.EndSortState, x =>
    {
        x.Flags(2, "columnSort caseSensitive sortMethod/1=|stroke -13");
        x.Area("ref");
    }, new Shape("sortCondition", Brt.BeginSortCond, Brt.EndSortCond, Sorted));

    /// <summary>The filter of a sheet, which holds how its rows are sorted.</summary>
    public static readonly Shape Filter = new("autoFilter", Brt.BeginAFilter, Brt.EndAFilter, x => x.Area("ref"), Column, SortState) { Marked = 0x1000 };

    /// <summary>The filter of a table, which has its sorting behind it.</summary>
    public static readonly Shape TableFilter = new("autoFilter", Brt.BeginAFilter, Brt.EndAFilter, x => x.Area("ref"), Column) { Marked = 0x1000 };
}
