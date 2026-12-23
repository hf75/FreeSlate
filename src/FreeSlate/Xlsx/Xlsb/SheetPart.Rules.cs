using System.Globalization;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>Conditional formats, data validations and filters of a sheet.</summary>
static partial class SheetPart
{
    /// <summary>Where the rules of the conditional format being read stand: the cell their formulas count from.</summary>
    sealed class RuleState
    {
        public int Row, Column;
    }

    internal static readonly string[] Operators = ["", "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];

    internal static readonly string[] TimePeriods = ["today", "yesterday", "last7Days", "thisWeek", "lastWeek", "lastMonth", "tomorrow", "nextWeek", "nextMonth", "thisMonth"];

    internal static readonly string[] IconSets =
    [
        "3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray",
        "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters", "3Stars", "3Triangles", "5Boxes",
    ];

    /// <summary>The namespace of a validation's list that is written into the validation, in the way of versions from 2013 on.</summary>
    internal const string ListNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac";

    /// <summary>The sets of icons as a field of a record names them.</summary>
    internal static readonly string IconValues = "=" + string.Join('|', IconSets);

    internal static readonly string[] ValueObjects = ["", "num", "min", "max", "percent", "percentile", "", "formula", "autoMin", "autoMax"];

    static readonly string[] ValidationTypes = ["none", "whole", "decimal", "list", "date", "time", "textLength", "custom"];

    static readonly string[] ValidationOperators = ["between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];

    static readonly string[] ImeModes = ["noControl", "on", "off", "disabled", "hiragana", "fullKatakana", "halfKatakana", "fullAlpha", "halfAlpha", "fullHangul", "halfHangul"];

    internal static readonly string[] DynamicFilters =
    [
        "null", "aboveAverage", "belowAverage", "", "", "", "", "", "tomorrow", "today", "yesterday", "nextWeek", "thisWeek", "lastWeek", "nextMonth",
        "thisMonth", "lastMonth", "nextQuarter", "thisQuarter", "lastQuarter", "nextYear", "thisYear", "lastYear", "yearToDate", "Q1", "Q2", "Q3",
        "Q4", "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12",
    ];

    static readonly string[] Groupings = ["year", "month", "day", "hour", "minute", "second"];

    static void Rule(Markup xml, ref Fields data, int type, SheetContext context, Stack<int> depths, RuleState state)
    {
        switch (type)
        {
            case Brt.BeginConditionalFormatting:
                {
                    depths.Push(xml.Depth);
                    data.Skip(4);
                    var pivot = data.U32();
                    (state.Row, state.Column) = First(data.Rest);
                    var sqref = Sqref(ref data);
                    xml.Start("conditionalFormatting").Flag("pivot", pivot != 0).Attr("sqref", sqref);
                    break;
                }
            case Brt.BeginCFRule:
                {
                    depths.Push(xml.Depth);
                    var kind = data.I32();
                    var template = data.I32();
                    var dxf = data.U32();
                    var priority = data.I32();
                    var parameter = data.I32();
                    data.Skip(8);
                    var flags = data.U16();
                    var has1 = data.U32() != 0;
                    var has2 = data.U32() != 0;
                    var has3 = data.U32() != 0;
                    var text = data.NullableText();
                    xml.Start("cfRule");
                    RuleKind(xml, kind, template, parameter, flags, text, m =>
                    {
                        if (dxf != uint.MaxValue)
                            m.Attr("dxfId", dxf);
                        m.Attr("priority", priority);
                    });
                    if (has1)
                        xml.Raw("<formula>" + WorkbookPart.FormulaContent(Formula(ref data, context, state.Row, state.Column, FormulaPlace.Shared)) + "</formula>");
                    if (has2)
                        xml.Raw("<formula>" + WorkbookPart.FormulaContent(Formula(ref data, context, state.Row, state.Column, FormulaPlace.Shared)) + "</formula>");
                    if (has3)
                        xml.Raw("<formula>" + WorkbookPart.FormulaContent(Formula(ref data, context, state.Row, state.Column, FormulaPlace.Shared)) + "</formula>");
                    break;
                }
            case Brt.BeginColorScale:
                depths.Push(xml.Depth);
                xml.Start("colorScale");
                break;
            case Brt.BeginDatabar:
                {
                    depths.Push(xml.Depth);
                    var least = data.U8();
                    var most = data.U8();
                    var show = data.U8();
                    xml.Start("dataBar").Attr("minLength", least, 10).Attr("maxLength", most, 90).Flag("showValue", show != 0, true);
                    break;
                }
            case Brt.BeginIconSet:
                {
                    depths.Push(xml.Depth);
                    var set = data.I32();
                    var flags = data.U16();
                    xml.Start("iconSet");
                    if (set != 3 && set >= 0 && set < IconSets.Length)
                        xml.Attr("iconSet", IconSets[set]);
                    xml.Flag("showValue", (flags & 2) == 0, true).Flag("reverse", (flags & 4) != 0);
                    break;
                }
            case Brt.CFVO:
                {
                    var kind = data.I32();
                    var number = data.F64();
                    var saveGte = data.U32();
                    var gte = data.U32();
                    var cb = data.U32();
                    xml.Start("cfvo").Attr("type", kind > 0 && kind < ValueObjects.Length && ValueObjects[kind].Length > 0 ? ValueObjects[kind] : "num");
                    if (cb != 0)
                        xml.Escaped("val", Formula(ref data, context, state.Row, state.Column, FormulaPlace.Shared));
                    else if (kind is 1 or 4 or 5)
                        xml.Attr("val", Number(number));
                    if (saveGte != 0 && gte == 0)
                        xml.Attr("gte", "0");
                    xml.End();
                    break;
                }
            case Brt.Color:
                StylesPart.Color(xml, "color", data.Bytes(8));
                break;
            case Brt.CFRuleExt:
                {
                    data.Skip(4);
                    var id = WorkbookPart.GuidText(new Guid(data.Bytes(16)));
                    xml.Raw("<extLst><ext uri=\"{B025F937-C7B1-47D3-B67F-A62EFF666E3E}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:id>"
                        + id + "</x14:id></ext></extLst>");
                    break;
                }
        }
    }

    /// <summary>The attributes that say what a rule is, from its kind (CFType), its template (CFTemp), its parameter and its flags.</summary>
    /// <param name="place">Writes the rule's format and place among the others, which stand behind its type.</param>
    internal static void RuleKind(Markup xml, int kind, int template, int parameter, int flags, string? text, Action<Markup>? place)
    {
        string? op = null, period = null;
        bool? above = null;
        var equal = false;
        var stdDev = 0;
        switch (kind)
        {
            case 1:
                xml.Attr("type", "cellIs");
                op = parameter > 0 && parameter < Operators.Length ? Operators[parameter] : "between";
                break;
            case 2:
                switch (template)
                {
                    case 7: xml.Attr("type", "uniqueValues"); break;
                    case 8:
                        switch (parameter)
                        {
                            case 1: xml.Attr("type", "notContainsText"); op = "notContains"; break;
                            case 2: xml.Attr("type", "beginsWith"); op = "beginsWith"; break;
                            case 3: xml.Attr("type", "endsWith"); op = "endsWith"; break;
                            default: xml.Attr("type", "containsText"); op = "containsText"; break;
                        }
                        break;
                    case 9: xml.Attr("type", "containsBlanks"); break;
                    case 10: xml.Attr("type", "notContainsBlanks"); break;
                    case 11: xml.Attr("type", "containsErrors"); break;
                    case 12: xml.Attr("type", "notContainsErrors"); break;
                    case >= 0x0F and <= 0x18:
                        xml.Attr("type", "timePeriod");
                        period = parameter >= 0 && parameter < TimePeriods.Length ? TimePeriods[parameter] : "today";
                        break;
                    case 0x19: xml.Attr("type", "aboveAverage"); stdDev = parameter; break;
                    case 0x1A: xml.Attr("type", "aboveAverage"); above = false; stdDev = parameter; break;
                    case 0x1B: xml.Attr("type", "duplicateValues"); break;
                    case 0x1D: xml.Attr("type", "aboveAverage"); equal = true; break;
                    case 0x1E: xml.Attr("type", "aboveAverage"); above = false; equal = true; break;
                    default: xml.Attr("type", "expression"); break;
                }
                break;
            case 3: xml.Attr("type", "colorScale"); break;
            case 4: xml.Attr("type", "dataBar"); break;
            case 5: xml.Attr("type", "top10"); break;
            case 6: xml.Attr("type", "iconSet"); break;
            default: xml.Attr("type", "expression"); break;
        }
        place?.Invoke(xml);
        xml.Flag("stopIfTrue", (flags & 2) != 0);
        if (above == false)
            xml.Attr("aboveAverage", "0");
        if (kind == 5)
            xml.Flag("percent", (flags & 16) != 0).Flag("bottom", (flags & 8) != 0);
        xml.Attr("operator", op).Escaped("text", template == 8 ? text : null).Attr("timePeriod", period);
        if (kind == 5)
            xml.Attr("rank", parameter);
        xml.Attr("stdDev", stdDev, 0).Flag("equalAverage", equal);
    }

    /// <summary>The attributes that say what a validation allows and how it speaks, from the flags of its record.</summary>
    internal static void ValidationKind(Markup xml, uint flags)
    {
        var kind = (int)(flags & 15);
        var style = (int)((flags >> 4) & 7);
        var ime = (int)((flags >> 10) & 0xFF);
        var op = (int)((flags >> 20) & 15);
        if (kind != 0)
            xml.Attr("type", kind < ValidationTypes.Length ? ValidationTypes[kind] : "none");
        if (style != 0)
            xml.Attr("errorStyle", style == 1 ? "warning" : "information");
        if (ime != 0)
            xml.Attr("imeMode", ime < ImeModes.Length ? ImeModes[ime] : "noControl");
        if (op != 0 && kind is not (0 or 3 or 7))
            xml.Attr("operator", op < ValidationOperators.Length ? ValidationOperators[op] : "between");
        xml.Flag("allowBlank", (flags & 0x100) != 0).Flag("showDropDown", (flags & 0x200) != 0).Flag("showInputMessage", (flags & 0x40000) != 0)
            .Flag("showErrorMessage", (flags & 0x80000) != 0);
    }

    static void Validation(Markup xml, ref Fields data, SheetContext context, string? uid, string? list)
    {
        var flags = data.U32();
        var start = data.Rest;
        var (row, column) = First(start);
        var sqref = Sqref(ref data);
        var errorTitle = data.NullableText();
        var error = data.NullableText();
        var promptTitle = data.NullableText();
        var prompt = data.NullableText();
        xml.Start("dataValidation");
        ValidationKind(xml, flags);
        xml.Escaped("errorTitle", errorTitle).Escaped("error", error).Escaped("promptTitle", promptTitle).Escaped("prompt", prompt).Attr("sqref", sqref).Attr("xr:uid", uid);
        var first = data.Left >= 4 ? Formula(ref data, context, row, column, FormulaPlace.Shared) : "";
        var second = data.Left >= 4 ? Formula(ref data, context, row, column, FormulaPlace.Shared) : "";
        if (list != null)
            first = list;
        if (first.Length > 0)
            xml.Raw("<formula1>" + WorkbookPart.FormulaContent(first) + "</formula1>");
        if (second.Length > 0)
            xml.Raw("<formula2>" + WorkbookPart.FormulaContent(second) + "</formula2>");
        xml.End();
    }

    static void Filter(Markup xml, ref Fields data, int type, Stack<int> depths)
    {
        switch (type)
        {
            case Brt.BeginAFilter:
                depths.Push(xml.Depth);
                xml.Start("autoFilter").Attr("ref", Rfx(ref data));
                break;
            case Brt.BeginFilterColumn:
                {
                    depths.Push(xml.Depth);
                    var column = data.U32();
                    var flags = data.U16();
                    xml.Start("filterColumn").Attr("colId", column).Flag("hiddenButton", (flags & 1) != 0).Flag("showButton", (flags & 2) == 0, true);
                    break;
                }
            case Brt.BeginFilters:
                {
                    depths.Push(xml.Depth);
                    var blank = data.U32();
                    var calendar = data.Left >= 4 ? data.U32() : 0;
                    xml.Start("filters").Flag("blank", blank != 0);
                    if (calendar != 0)
                        xml.Attr("calendarType", Calendar((int)calendar));
                    break;
                }
            case Brt.Filter:
                xml.Start("filter").Escaped("val", data.Text()).End();
                break;
            case Brt.AFilterDateGroupItem:
                {
                    var year = data.U16();
                    var month = data.U16();
                    var day = data.U32();
                    var hour = data.U16();
                    var minute = data.U16();
                    var second = data.U16();
                    data.Skip(6);
                    var grouping = data.I32();
                    xml.Start("dateGroupItem").Attr("year", year);
                    if (grouping >= 1)
                        xml.Attr("month", month);
                    if (grouping >= 2)
                        xml.Attr("day", day);
                    if (grouping >= 3)
                        xml.Attr("hour", hour);
                    if (grouping >= 4)
                        xml.Attr("minute", minute);
                    if (grouping >= 5)
                        xml.Attr("second", second);
                    xml.Attr("dateTimeGrouping", grouping >= 0 && grouping < Groupings.Length ? Groupings[grouping] : "year").End();
                    break;
                }
            case Brt.BeginCustomFilters:
                depths.Push(xml.Depth);
                xml.Start("customFilters").Flag("and", data.U32() != 0);
                break;
            case Brt.CustomFilter:
                {
                    var kind = data.U8();
                    var sign = data.U8();
                    var number = data.F64();
                    var text = kind == 6 && data.Left >= 4 ? data.Text() : null;
                    xml.Start("customFilter");
                    var op = sign switch { 1 => "lessThan", 3 => "lessThanOrEqual", 4 => "greaterThan", 5 => "notEqual", 6 => "greaterThanOrEqual", _ => null };
                    xml.Attr("operator", op);
                    switch (kind)
                    {
                        case 4: xml.Attr("val", Number(number)); break;
                        case 6: xml.Escaped("val", text); break;
                        case 8: xml.Attr("val", BitConverter.DoubleToInt64Bits(number) != 0 ? "1" : "0"); break;
                        case 0x0E: xml.Attr("val", " "); break;
                        default: xml.Attr("val", ""); break;
                    }
                    xml.End();
                    break;
                }
            case Brt.Top10Filter:
                {
                    var flags = data.U8();
                    var value = data.F64();
                    var filter = data.F64();
                    xml.Start("top10").Flag("top", (flags & 1) != 0, true).Flag("percent", (flags & 2) != 0).Attr("val", Number(value));
                    if ((flags & 4) != 0)
                        xml.Attr("filterVal", Number(filter));
                    xml.End();
                    break;
                }
            case Brt.DynamicFilter:
                {
                    var kind = data.I32();
                    var flags = data.U8();
                    var value = data.F64();
                    var most = data.F64();
                    xml.Start("dynamicFilter").Attr("type", kind >= 0 && kind < DynamicFilters.Length && DynamicFilters[kind].Length > 0 ? DynamicFilters[kind] : "null");
                    if ((flags & 1) != 0)
                        xml.Attr("val", Number(value)).Attr("maxVal", kind is >= 8 and < 0x18 ? Number(most) : null);
                    xml.End();
                    break;
                }
            case Brt.ColorFilter:
                {
                    var dxf = data.U32();
                    var cell = data.U32();
                    xml.Start("colorFilter").Attr("dxfId", dxf).Flag("cellColor", cell != 0, true).End();
                    break;
                }
            case Brt.IconFilter:
                {
                    var set = data.I32();
                    var icon = data.I32();
                    xml.Start("iconFilter").Attr("iconSet", set >= 0 && set < IconSets.Length ? IconSets[set] : "3Arrows");
                    if (icon >= 0)
                        xml.Attr("iconId", icon);
                    xml.End();
                    break;
                }
            case Brt.BeginSortState:
                {
                    depths.Push(xml.Depth);
                    var flags = data.U16();
                    var reference = Rfx(ref data);
                    xml.Start("sortState").Flag("columnSort", (flags & 1) != 0).Flag("caseSensitive", (flags & 2) != 0);
                    if ((flags & 4) != 0)
                        xml.Attr("sortMethod", "stroke");
                    xml.Attr("ref", reference);
                    break;
                }
            case Brt.BeginSortCond:
                {
                    var flags = data.U16();
                    var reference = Rfx(ref data);
                    var a = data.I32();
                    var b = data.I32();
                    var list = data.Left >= 4 ? data.NullableText() : null;
                    var on = (flags >> 1) & 15;
                    xml.Start("sortCondition").Flag("descending", (flags & 1) != 0);
                    if (on != 0)
                        xml.Attr("sortBy", on switch { 1 => "cellColor", 2 => "fontColor", _ => "icon" });
                    xml.Attr("ref", reference).Escaped("customList", on == 0 ? list : null);
                    if (on is 1 or 2)
                        xml.Attr("dxfId", a);
                    if (on == 3)
                        xml.Attr("iconSet", a >= 0 && a < IconSets.Length ? IconSets[a] : "3Arrows").Attr("iconId", b);
                    xml.End();
                    break;
                }
            case Brt.EndSortCond:
                break;
        }
    }

    static string Calendar(int value) => value switch
    {
        1 => "gregorian",
        2 => "gregorianUs",
        3 => "japan",
        4 => "taiwan",
        5 => "korea",
        6 => "hijri",
        7 => "thai",
        8 => "hebrew",
        9 => "gregorianMeFrench",
        10 => "gregorianArabic",
        11 => "gregorianXlitEnglish",
        12 => "gregorianXlitFrench",
        _ => "none",
    };

    /// <summary>Records of the extensions after the sheet's content; false where the record is not one of them.</summary>
    static bool Extension(Markup xml, ref Fields data, int type, SheetContext context, List<string> extensions) => false;

    static string Text(int value) => value.ToString(CultureInfo.InvariantCulture);
}
