namespace FreeSlate.Xlsx.Xlsb;

/// <summary>What markup calls the numbers in the records of rules, validations and filters.</summary>
static class RuleNames
{
    public static readonly string[] Operators = ["", "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];

    public static readonly string[] TimePeriods = ["today", "yesterday", "last7Days", "thisWeek", "lastWeek", "lastMonth", "tomorrow", "nextWeek", "nextMonth", "thisMonth"];

    public static readonly string[] IconSets =
    [
        "3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray",
        "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters", "3Stars", "3Triangles", "5Boxes",
    ];

    /// <summary>The sets of icons as a field of a record names them.</summary>
    public static readonly string IconValues = "=" + string.Join('|', IconSets);

    public static readonly string[] ValueObjects = ["", "num", "min", "max", "percent", "percentile", "", "formula", "autoMin", "autoMax"];

    public static readonly string[] DynamicFilters =
    [
        "null", "aboveAverage", "belowAverage", "", "", "", "", "", "tomorrow", "today", "yesterday", "nextWeek", "thisWeek", "lastWeek", "nextMonth",
        "thisMonth", "lastMonth", "nextQuarter", "thisQuarter", "lastQuarter", "nextYear", "thisYear", "lastYear", "yearToDate", "Q1", "Q2", "Q3",
        "Q4", "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12",
    ];

    /// <summary>The value a rule compares with, by its number; a number where none is known.</summary>
    public static string ValueObject(int kind) => kind > 0 && kind < ValueObjects.Length && ValueObjects[kind].Length > 0 ? ValueObjects[kind] : "num";

    /// <summary>The attributes that say what a rule is, from its kind (CFType), its template (CFTemp), its parameter and its flags.</summary>
    /// <param name="place">Writes the rule's format and place among the others, which stand behind its type.</param>
    public static void Rule(Markup xml, int kind, int template, int parameter, int flags, string? text, Action<Markup>? place)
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
}
