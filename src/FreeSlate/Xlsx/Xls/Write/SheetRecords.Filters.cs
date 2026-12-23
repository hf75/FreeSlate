using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Filters and sorting.
    sealed partial class SheetRecords
    {
        /// <summary>The scope of a sort: of cells of the sheet, of a table, of the sheet's filter.</summary>
        const int SortOfCells = 0, SortOfTable = 1, SortOfFilter = 2;

        /// <summary>The filter of the sheet's cells, if its range lies on the sheet the format has; Excel drops one that reaches beyond.</summary>
        (XElement Markup, RangeRef Range)? OwnFilter =>
            Section("autoFilter") is { } filter && RangeRef.TryParse(Text(filter, "ref") ?? "", out var range) && range.LastRow < BookWriter.Rows && range.LastColumn < BookWriter.Columns ? (filter, range) : null;

        /// <summary>The range the sheet's filter is about, which in the format only the hidden name _FilterDatabase of the sheet says.</summary>
        public RangeRef? Filtered => OwnFilter?.Range;

        /// <summary>
        /// The cells with a button of the sheet's filter, and whether their column is filtered. The buttons are objects of
        /// the sheet's drawing (Obj of the kind 0x14), so that whoever writes the drawing writes them; without them the
        /// filter works in later versions and shows no buttons in the older ones.
        /// </summary>
        public IEnumerable<(CellRef Cell, bool Filtered)> FilterButtons()
        {
            if (OwnFilter is not var (filter, range))
                yield break;
            for (var c = range.Column; c <= range.LastColumn; c++)
            {
                var column = Children(filter, "filterColumn").FirstOrDefault(f => Whole(f, "colId") == c - range.Column);
                // Excel hides the button for showButton="0", not for hiddenButton="1".
                if (Flag(column, "showButton", true))
                    yield return (new CellRef(range.Row, c), column?.HasElements == true);
            }
        }

        void Filters()
        {
            if (Filtered is { } filtered)
                owner.links.Hidden(sheet, Sorting.Filtering.DatabaseName, filtered, shared: false);
            if (Section("sortState") is { } sort)
                SortRecords(sort, SortOfCells, 0);
            if (OwnFilter is not var (filter, range))
            {
                if (Section("autoFilter") is { } lost)
                    Lost(CompatibilityProblem.CellsBeyondSheet, CompatibilityLoss.Content, RangeRef.TryParse(Text(lost, "ref") ?? "", out var cells) ? cells : null);
                return;
            }
            if (Children(filter, "filterColumn").Any(c => c.HasElements))
                Output.Record(Rt.FilterMode);
            Output.Record(Rt.AutoFilterInfo, range.LastColumn - range.Column + 1);
            foreach (var column in Children(filter, "filterColumn"))
                FilterRecords(column, range, default);
            if (Child(filter, "sortState") is { } order)
                SortRecords(order, SortOfFilter, 0, headers: true);
        }

        // --------------------------------------------------------------------------------------------------------
        // Conditions

        /// <summary>
        /// A condition of a filter ([MS-XLS] 2.5.5 AFDOper): what a cell is compared with (a number 4, a text 6, a logical
        /// value or an error 8, blanks 0x0C, whatever is not blank 0x0E, nothing 0) and how (less 1, equal 2, less or equal 3,
        /// greater 4, not equal 5, greater or equal 6).
        /// </summary>
        readonly record struct Condition(int Kind, int Sign, double Number = 0, string Text = "", bool Error = false)
        {
            public static readonly Condition Blank = new(0x0C, 2);

            /// <summary>Whether the text holds signs that stand for others, or a ~ before one.</summary>
            bool Wild => Text.AsSpan().IndexOfAny('*', '?', '~') >= 0;

            /// <summary>Whether a program may compare without looking for such signs: only where a text is to be the same.</summary>
            public bool Simple => Kind is 0x0C or 0x0E || Kind == 6 && Sign == 2 && !Wild;

            /// <param name="later">Whether it stands in a record of later versions, which has the text's length at another place.</param>
            public void Write(BiffWriter output, bool later)
            {
                output.U8(Kind).U8(Sign);
                switch (Kind)
                {
                    case 4:
                        output.F64(Number);
                        break;
                    case 6 when later:
                        output.U8(Text.Length).U8(Wild ? 0 : 1).Zeros(6);
                        break;
                    case 6:
                        output.Zeros(4).U8(Text.Length).U8(Wild ? 0 : 1).U16(0);
                        break;
                    case 8:
                        output.U8((int)Number).U8(Error ? 1 : 0).Zeros(6);
                        break;
                    default:
                        output.Zeros(8);
                        break;
                }
            }

            public void WriteText(BiffWriter output)
            {
                if (Kind == 6)
                    output.Uncounted(Text);
            }
        }

        /// <summary>A value of the list of a filter: compared as a text, whatever it is.</summary>
        static Condition Equality(string text) => new(6, 2, Text: Cut(text, 255));

        /// <summary>
        /// A comparison as the markup has it. "Equal" compares texts, also of "3" and "TRUE"; the others compare with the
        /// number, the logical value or the error their text says (measured: notEqual "3" is a number, equal "TRUE" a text).
        /// </summary>
        static Condition Comparison(XElement element)
        {
            var text = XString.Decode(Text(element, "val") ?? "");
            var sign = Text(element, "operator") switch { "lessThan" => 1, "lessThanOrEqual" => 3, "greaterThan" => 4, "notEqual" => 5, "greaterThanOrEqual" => 6, _ => 2 };
            if (text is "" or " " && sign is 2 or 5)
                return sign == 2 ? Condition.Blank : new Condition(0x0E, 5);
            if (sign == 2)
                return Equality(text);
            if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number))
                return new Condition(4, sign, number);
            if (text is "TRUE" or "FALSE")
                return new Condition(8, sign, text == "TRUE" ? 1 : 0);
            if (CellErrors.TryParse(text, out var error))
                return new Condition(8, sign, LinkTable.BoolErr(error), Error: true);
            return new Condition(6, sign, Text: Cut(text, 255));
        }

        /// <summary>The kinds of filters that depend on the day or the average, by their numbers in the format.</summary>
        static int Dynamic(string? type) => type switch
        {
            "aboveAverage" => 0x01, "belowAverage" => 0x02, "tomorrow" => 0x08, "today" => 0x09, "yesterday" => 0x0A, "nextWeek" => 0x0B, "thisWeek" => 0x0C, "lastWeek" => 0x0D,
            "nextMonth" => 0x0E, "thisMonth" => 0x0F, "lastMonth" => 0x10, "nextQuarter" => 0x11, "thisQuarter" => 0x12, "lastQuarter" => 0x13, "nextYear" => 0x14, "thisYear" => 0x15,
            "lastYear" => 0x16, "yearToDate" => 0x17, "Q1" => 0x18, "Q2" => 0x19, "Q3" => 0x1A, "Q4" => 0x1B, "M1" => 0x1C, "M2" => 0x1D, "M3" => 0x1E, "M4" => 0x1F, "M5" => 0x20,
            "M6" => 0x21, "M7" => 0x22, "M8" => 0x23, "M9" => 0x24, "M10" => 0x25, "M11" => 0x26, "M12" => 0x27, _ => 0,
        };

        static readonly string[] IconSets =
        [
            "3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray", "4RedToBlack",
            "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters",
        ];

        /// <summary>The number of a set of icons; -1 for none and for the sets that came with Excel 2010, which the format does not know.</summary>
        static int IconSet(string? name) => name == null ? 3 : Array.IndexOf(IconSets, name);

        /// <summary>What a column of a filter lets through, as the records say it.</summary>
        /// <param name="Kind">The element that says it.</param>
        /// <param name="Conditions">What the cells are compared with.</param>
        /// <param name="Dates">The years, months … of a list.</param>
        /// <param name="Join">1 where one of two conditions is enough.</param>
        /// <param name="By">0 for values, 1 and 2 for the color of the cell and its text, 3 for an icon.</param>
        /// <param name="Custom">The number of a kind that depends on the day or the average.</param>
        /// <param name="First">Whether it is the first or last of the values.</param>
        readonly record struct ColumnFilter(XElement Kind, List<Condition> Conditions, List<XElement> Dates, int Join, int By, int Custom, bool First)
        {
            /// <summary>Whether the record of Excel 97 says it all: two conditions at most, or the first or last values.</summary>
            public bool Plain => First || Custom == 0 && By == 0 && Dates.Count == 0 && Conditions.Count <= 2;
        }

        /// <summary>Reads what a column of a filter lets through; null for everything.</summary>
        static ColumnFilter? Read(XElement? column)
        {
            if (column?.Elements().FirstOrDefault(e => e.Name.LocalName != "extLst") is not { } kind)
                return null;
            var conditions = new List<Condition>();
            var dates = new List<XElement>();
            var (join, by, custom, first) = (1, 0, 0, false);
            switch (kind.Name.LocalName)
            {
                case "filters":
                    conditions.AddRange(Children(kind, "filter").Select(f => Equality(XString.Decode(Text(f, "val") ?? ""))));
                    dates.AddRange(Children(kind, "dateGroupItem"));
                    // Blanks come first where two conditions are all, and last in a longer list, as Excel has them.
                    if (Flag(kind, "blank"))
                        conditions.Insert(conditions.Count == 1 && dates.Count == 0 ? 0 : conditions.Count, Condition.Blank);
                    break;
                case "customFilters":
                    conditions.AddRange(Children(kind, "customFilter").Take(2).Select(Comparison));
                    join = Flag(kind, "and") ? 0 : 1;
                    break;
                case "top10":
                    (join, first) = (0, true);
                    if (Number(kind, "filterVal") is { } last)
                        conditions.Add(new Condition(4, Flag(kind, "top", true) ? 6 : 3, last));
                    break;
                case "dynamicFilter":
                    (join, custom) = (0, Dynamic(Text(kind, "type")));
                    if (custom == 0)
                        return null;
                    if (Number(kind, "val") is { } value)
                        conditions.Add(new Condition(4, custom == 1 ? 4 : custom == 2 ? 1 : 6, value));
                    if (custom > 2 && Number(kind, "maxVal") is { } end)
                        conditions.Add(new Condition(4, 1, end));
                    break;
                case "colorFilter":
                    (join, by) = (0, Flag(kind, "cellColor", true) ? 1 : 2);
                    break;
                case "iconFilter":
                    (join, by) = (0, 3);
                    break;
                default:
                    return null;
            }
            var filter = new ColumnFilter(kind, conditions, dates, join, by, custom, first);
            return filter.Plain && !first && conditions.Count == 0 ? null : filter;
        }

        /// <summary>A filter as the record of Excel 97 has it ([MS-XLS] 2.4.31 AutoFilter): empty where only a later version's record can say it.</summary>
        static void OldFilter(BiffWriter output, int entry, in ColumnFilter filter)
        {
            output.U16(entry);
            var (first, second) = filter.Plain ? (filter.Conditions.ElementAtOrDefault(0), filter.Conditions.ElementAtOrDefault(1)) : default;
            if (filter.First)
                output.U16(0x10 | (Flag(filter.Kind, "top", true) ? 0x20 : 0) | (Flag(filter.Kind, "percent") ? 0x40 : 0) | (Whole(filter.Kind, "val", 1, 500) ?? 10) << 7);
            else
                output.U16(filter.Join | (first.Simple ? 4 : 0) | (second.Simple ? 8 : 0));
            first.Write(output, false);
            second.Write(output, false);
            first.WriteText(output);
            second.WriteText(output);
        }

        /// <summary>
        /// The filter of a column of the sheet's: two conditions at most in the record of Excel 97, everything else in one of
        /// later versions, before which an empty one of the old kind stands.
        /// </summary>
        /// <param name="column">The filterColumn element.</param>
        /// <param name="range">The range of the filter.</param>
        /// <param name="view">The number of the custom view that keeps the filter; none for the sheet as it is.</param>
        void FilterRecords(XElement column, in RangeRef range, Guid view)
        {
            if (Whole(column, "colId") is not { } entry || entry > range.LastColumn - range.Column || Read(column) is not { } filter)
                return;
            Output.Begin(Rt.AutoFilter);
            OldFilter(Output, entry, filter);
            Output.End();
            if (!filter.Plain)
                LaterFilter(column, entry, filter, range, null, view);
        }

        /// <summary>What only later versions know of a filter ([MS-XLS] 2.4.32 AutoFilter12): lists, dates, colors, icons, kinds that depend on the day.</summary>
        void LaterFilter(XElement column, int entry, in ColumnFilter filter, in RangeRef range, int? table, Guid view)
        {
            var (kind, conditions, dates, _, by, custom, _) = filter;
            if (view == default)
                Lost(CompatibilityProblem.LaterFilters, CompatibilityLoss.OtherPrograms, new RangeRef(new CellRef(range.Row, Math.Min(range.LastColumn, range.Column + entry))));
            Output.BeginFuture(Rt.AutoFilter12, range).U16(entry).I32(Flag(column, "hiddenButton") || !Flag(column, "showButton", true) ? 1 : 0).I32(by).I32(custom);
            Output.I32(by == 0 ? conditions.Count : 0).I32(by == 0 ? dates.Count : 0).U16(table == null ? 8 : 0).U32(0).U32(table is { } id ? (uint)id : 0xFFFFFFFF);
            Guid16(Output, view);
            switch (by)
            {
                case 1 or 2:
                    new DifferentialFormat(Differential(Whole(kind, "dxfId")), owner.styles).Write(Output, counted: false);
                    break;
                case 3:
                    var set = Text(kind, "iconSet") is { } name ? IconSet(name) : 0;
                    Output.I32(set).I32(set < 0 ? -1 : Whole(kind, "iconId", 0, 4) ?? -1);
                    break;
            }
            Output.End();
            if (by != 0)
                return;
            foreach (var condition in conditions)
            {
                Output.Begin(Rt.ContinueFrt12).Header(Rt.ContinueFrt12, range);
                condition.Write(Output, true);
                condition.WriteText(Output);
                Output.End();
            }
            foreach (var date in dates)
            {
                var part = Array.IndexOf(["year", "month", "day", "hour", "minute", "second"], Text(date, "dateTimeGrouping"));
                Output.Begin(Rt.ContinueFrt12).Header(Rt.ContinueFrt12, range);
                Output.U16(Whole(date, "year", 1000, 9999) ?? 1900).U16(Whole(date, "month", 1, 12) ?? 1).I32(Whole(date, "day", 1, 31) ?? 1);
                Output.U16(Whole(date, "hour", 0, 23) ?? 0).U16(Whole(date, "minute", 0, 59) ?? 0).U16(Whole(date, "second", 0, 59) ?? 0).Zeros(6).I32(Math.Max(0, part)).End();
            }
        }

        /// <summary>A differential format of the workbook by its number; null for none.</summary>
        XElement? Differential(int? number) => number is { } at && (uint)at < (uint)owner.Differential.Count ? owner.Differential[at] : null;

        // --------------------------------------------------------------------------------------------------------
        // Sorting

        /// <summary>
        /// How cells were sorted last ([MS-XLS] 2.4.264 SortData). Excel writes a sheet's own sort by up to three columns into
        /// the record of Excel 97 instead, which names the columns by a text in the language of the program ("Column A");
        /// this one every language reads.
        /// </summary>
        /// <param name="sort">The sortState element.</param>
        /// <param name="scope">What was sorted: cells, a table, what a filter shows.</param>
        /// <param name="table">The number of the table.</param>
        /// <param name="headers">Whether headings stand above the cells: the record of a table or a filter counts them, the markup does not (measured).</param>
        void SortRecords(XElement sort, int scope, int table, bool headers = false)
        {
            if (!RangeRef.TryParse(Text(sort, "ref") ?? "", out var whole) || Within(whole) is not { } range)
                return;
            if (headers && range.Row > 0)
                range = new RangeRef(range.Row - 1, range.Column, range.LastRow, range.LastColumn);
            var conditions = Children(sort, "sortCondition").Take(64)
                .Select(c => (Markup: c, Range: RangeRef.TryParse(Text(c, "ref") ?? "", out var cells) ? Within(cells) : null)).Where(c => c.Range != null).ToList();
            if (conditions.Count == 0)
                return;
            // Older versions sort by three columns, and by their values alone.
            if (conditions.Count > 3 || conditions.Exists(c => Text(c.Markup, "sortBy") is "cellColor" or "fontColor" or "icon"))
                Lost(CompatibilityProblem.LaterFilters, CompatibilityLoss.OtherPrograms, range);
            void Long(in RangeRef cells) => Output.I32(cells.Row).I32(cells.LastRow).I32(cells.Column).I32(cells.LastColumn);
            Output.BeginFuture(Rt.SortData).U16((Flag(sort, "columnSort") ? 1 : 0) | (Flag(sort, "caseSensitive") ? 2 : 0) | (Text(sort, "sortMethod") == "stroke" ? 4 : 0) | scope << 3);
            Long(range);
            Output.I32(conditions.Count).I32(table).End();
            foreach (var (condition, cells) in conditions)
            {
                var by = Text(condition, "sortBy") switch { "cellColor" => 1, "fontColor" => 2, "icon" => 3, _ => 0 };
                Output.BeginFuture(Rt.ContinueFrt12).U16((Flag(condition, "descending") ? 1 : 0) | by << 1);
                Long(cells!.Value);
                if (by == 3)
                {
                    var set = Text(condition, "iconSet") is { } name ? IconSet(name) : 0;
                    Output.I32(set).I32(set < 0 ? -1 : Whole(condition, "iconId", 0, 4) ?? -1);
                }
                else
                    Output.I32(by == 0 ? 0 : Whole(condition, "dxfId") ?? 0).I32(0);
                var list = XString.Decode(Text(condition, "customList") ?? "");
                list = Cut(list, 3000);
                Output.I32(list.Length);
                if (list.Length > 0)
                    Output.Uncounted(list);
                Output.End();
            }
        }
    }
}
