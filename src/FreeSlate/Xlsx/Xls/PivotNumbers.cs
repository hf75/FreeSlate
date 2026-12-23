namespace FreeSlate.Xlsx.Xls;

/// <summary>What the records of pivot tables say by numbers, in the words an .xlsx has for it: the place of a word is its number.</summary>
static class PivotNumbers
{
    /// <summary>The storage with the data of pivot tables.</summary>
    public const string Storage = "_SX_DB_CUR";

    /// <summary>The place an item takes that is none: all items of a page, an empty place in a line; the items before and after the one a value is compared with.</summary>
    public const int AllItems = 0x7FFD, NoItem = 0x7FFF, Previous = 0x7FFB, Next = 0x7FFC;

    /// <summary>The kinds of totals in the order a field's marks count them ([MS-XLS] 2.4.314 Sxvd), after which its items are typed, too; the first is the one the data's own function gives.</summary>
    public static readonly string[] Totals = ["default", "sum", "countA", "avg", "max", "min", "product", "count", "stdDev", "stdDevP", "var", "varP"];

    /// <summary>The kinds of the lines of a pivot table ([MS-XLS] 2.5.259 SXLIItem).</summary>
    public static readonly string[] Lines = ["data", "default", "sum", "countA", "count", "avg", "max", "min", "product", "stdDev", "stdDevP", "var", "varP", "grand", "blank"];

    /// <summary>How data are shown ([MS-XLS] 2.4.278 SXDI).</summary>
    public static readonly string[] Shown = ["normal", "difference", "percent", "percentDiff", "runTotal", "percentOfRow", "percentOfCol", "percentOfTotal", "index"];

    /// <summary>The functions data are put together by.</summary>
    public static readonly string[] Functions = ["sum", "count", "average", "max", "min", "product", "countNums", "stdDev", "stdDevp", "var", "varp"];

    /// <summary>The kinds of areas of a pivot table.</summary>
    public static readonly string[] Areas = ["none", "normal", "data", "all", "origin", "button", "topRight"];

    /// <summary>What a field groups its values by.</summary>
    public static readonly string[] Steps = ["range", "seconds", "minutes", "hours", "days", "months", "quarters", "years"];

    /// <summary>The kinds of filters of pivot tables from number 1 on ([MS-XLS] 2.5.258 SxFT).</summary>
    public static readonly string[] FilterKinds = ["count", "percent", "sum", "captionEqual", "captionNotEqual", "captionBeginsWith", "captionNotBeginsWith", "captionEndsWith", "captionNotEndsWith",
        "captionContains", "captionNotContains", "captionGreaterThan", "captionGreaterThanOrEqual", "captionLessThan", "captionLessThanOrEqual", "captionBetween", "captionNotBetween",
        "valueEqual", "valueNotEqual", "valueGreaterThan", "valueGreaterThanOrEqual", "valueLessThan", "valueLessThanOrEqual", "valueBetween", "valueNotBetween",
        "dateEqual", "dateOlderThan", "dateNewerThan", "dateBetween", "tomorrow", "today", "yesterday", "nextWeek", "thisWeek", "lastWeek", "nextMonth", "thisMonth", "lastMonth",
        "nextQuarter", "thisQuarter", "lastQuarter", "nextYear", "thisYear", "lastYear", "yearToDate", "Q1", "Q2", "Q3", "Q4", "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12",
        "dateNotEqual", "dateOlderThanOrEqual", "dateNewerThanOrEqual", "dateNotBetween"];

    /// <summary>The classes of what versions since 2002 say of pivot tables ([MS-XLS] 2.5.260 SXAddlHdr).</summary>
    public const int OfView = 0x00, OfField2002 = 0x01, OfCache = 0x03, OfQuery = 0x06, OfRule = 0x0C, OfRuleFilter = 0x0D, OfAutoSort = 0x12, OfField = 0x17, OfFormats = 0x1A, OfFormat = 0x1B, OfFilters = 0x1C,
        OfFilter = 0x1D;

    /// <summary>What marks the version what follows is from, and the end of a class.</summary>
    public const int VersionMark = 0x01, EndMark = 0xFF;
}

/// <summary>What the formula of a calculated field or item names: a field, and of it perhaps an item, by its place or by how far it stands from the one the formula is for.</summary>
readonly record struct PivotTerm(int Field, int Item, bool Placed, bool Relative);
