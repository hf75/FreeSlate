using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class LaterParts
{
    // The filters of tables and custom views, and how tables were sorted.
    sealed partial class SheetRecords
    {
        /// <summary>A value a column is compared with ([MS-XLS] 2.5.5 AFDOper): a number 4, a text 6, a logical value or an error 8, blanks 0x0C, whatever is not blank 0x0E, nothing 0.</summary>
        readonly record struct Test(int Kind, int Sign, double Number, string Text)
        {
            /// <summary>What the markup says of the value.</summary>
            public string Value => Kind switch { 4 => Number.ToString("R", CultureInfo.InvariantCulture), 6 or 8 => Text, _ => " " };
        }

        /// <summary>Reads a value; the length of a text, which stands behind, at a place that depends on the record.</summary>
        static (Test Test, int Length) Condition(BiffRecord record, int lengthAt)
        {
            var (kind, sign) = (record.U8(), record.U8());
            var start = record.Position;
            Test test = kind switch
            {
                2 => new(4, sign, Compact(record.U32()), ""),
                4 => new(4, sign, record.F64(), ""),
                8 => new(8, sign, 0, record.U8() is var code && record.U8() != 0 ? ((CellError)code).Text() : code != 0 ? "TRUE" : "FALSE"),
                _ => new(kind, sign, 0, ""),
            };
            var length = kind == 6 ? record.Peek(start + lengthAt) : 0;
            record.Position = start + 8;
            return (test, length);
        }

        /// <summary>A number of four bytes ([MS-XLS] 2.5.217 RkNumber): whole or the upper half of a double, and a hundredth of it.</summary>
        static double Compact(uint value)
        {
            var number = (value & 2) != 0 ? (int)value >> 2 : BitConverter.Int64BitsToDouble((long)(value & 0xFFFF_FFFC) << 32);
            return (value & 1) != 0 ? number / 100 : number;
        }

        static readonly string?[] Signs = [null, "lessThan", null, "lessThanOrEqual", "greaterThan", "notEqual", "greaterThanOrEqual"];

        /// <summary>
        /// The conditions of a column in a record of Excel 97 ([MS-XLS] 2.4.31 AutoFilter), from its number on; null where it lets
        /// everything through, which a table says of its columns, too.
        /// </summary>
        /// <param name="record">The record; null where a column has none.</param>
        /// <param name="place">The place of the column among those of the filter.</param>
        /// <param name="hidden">Whether the column shows no button to filter it by.</param>
        static XElement? FilterColumn(BiffRecord? record, int place, bool hidden)
        {
            var column = Element("filterColumn", ("colId", place), ("hiddenButton", hidden ? true : null));
            if (record == null)
                return hidden ? column : null;
            record.Skip(2);
            var flags = record.U16();
            var ((first, length1), (second, length2)) = (Condition(record, 4), Condition(record, 4));
            if (first.Kind == 6)
                first = first with { Text = record.XLUnicodeStringNoCch(length1) };
            if (second.Kind == 6)
                second = second with { Text = record.XLUnicodeStringNoCch(length2) };
            var tests = new[] { first, second }.Where(t => t.Kind != 0).ToList();
            if ((flags & 0x10) != 0)
                column.Add(Element("top10", ("top", Bit(flags, 0x20, true)), ("percent", Bit(flags, 0x40)), ("val", flags >> 7), ("filterVal", tests.Count > 0 ? tests[0].Value : null)));
            else if (tests.Count > 0 && ((flags & 3) == 1 || tests.Count == 1) && Listed(first, 4) && Listed(second, 8))
                column.Add(Values(tests, []));
            else if (tests.Count > 0)
            {
                column.Add(With(Element("customFilters", ("and", (flags & 3) == 1 ? null : true)),
                    tests.Select(t => Element("customFilter", ("operator", t.Kind == 0x0E ? "notEqual" : (uint)t.Sign < (uint)Signs.Length ? Signs[t.Sign] : null), ("val", t.Value)))));
            }
            return column.HasElements || hidden ? column : null;

            // Texts without signs that stand for others, and blanks, are values of the list a user picks from.
            bool Listed(Test test, int simple) => test.Kind == 0 || (flags & simple) != 0 && (test.Kind == 0x0C || test is { Kind: 6, Sign: 2 });
        }

        static XElement Values(List<Test> tests, IEnumerable<XElement> dates) =>
            With(Element("filters", ("blank", tests.Exists(t => t.Kind == 0x0C) ? true : null)), tests.Where(t => t.Kind != 0x0C).Select(t => Element("filter", ("val", t.Value))), dates);

        /// <summary>The kinds of filters that depend on the day or the average, by their numbers in the format.</summary>
        static string? Dynamic(int kind) => kind switch
        {
            0x01 => "aboveAverage", 0x02 => "belowAverage", 0x08 => "tomorrow", 0x09 => "today", 0x0A => "yesterday", 0x0B => "nextWeek", 0x0C => "thisWeek", 0x0D => "lastWeek",
            0x0E => "nextMonth", 0x0F => "thisMonth", 0x10 => "lastMonth", 0x11 => "nextQuarter", 0x12 => "thisQuarter", 0x13 => "lastQuarter", 0x14 => "nextYear", 0x15 => "thisYear",
            0x16 => "lastYear", 0x17 => "yearToDate", >= 0x18 and <= 0x1B => "Q" + Said(kind - 0x17), >= 0x1C and <= 0x27 => "M" + Said(kind - 0x1B), _ => null,
        };

        static readonly string[] IconSets =
        [
            "3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray", "4RedToBlack",
            "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters",
        ];

        static readonly string[] Groupings = ["year", "month", "day", "hour", "minute", "second"];

        /// <summary>Which table or custom view a filter of later versions belongs to.</summary>
        static (uint Table, Guid View) Owner(BiffRecord record)
        {
            record.Position = 12 + 2 + 4 + 4 + 4 + 4 + 4 + 2 + 4;
            return (record.U32(), new Guid(record.Bytes(16)));
        }

        /// <summary>What later versions know of a filter's column ([MS-XLS] 2.4.32 AutoFilter12): its values or dates stand in records of their own behind it.</summary>
        XElement? LaterFilter(List<BiffRecord> records, int at)
        {
            var record = records[at];
            record.Position = 12;
            var (place, hidden, by, dynamic, conditions, dates) = (record.U16(), record.U32() != 0, record.I32(), record.I32(), record.U32(), record.U32());
            record.Skip(2 + 4 + 4 + 16);
            var column = Element("filterColumn", ("colId", place), ("hiddenButton", hidden ? true : null));
            switch (by)
            {
                case 1 or 2:
                    column.Add(Element("colorFilter", ("dxfId", Format(record.Span[record.Position..]) is { } format ? owner.Differential(format) : null), ("cellColor", by == 2 ? false : null)));
                    return column;
                case 3:
                    var (set, icon) = (record.U32(), record.U32());
                    column.Add(Element("iconFilter", ("iconSet", set < IconSets.Length ? IconSets[set] : "NoIcons"), ("iconId", icon < 5 ? icon : null)));
                    return column;
            }
            var tests = new List<Test>();
            var groups = new List<XElement>();
            for (var i = at + 1; i < records.Count && records[i].Type == Rt.ContinueFrt12 && conditions + dates > 0; i++)
            {
                var more = records[i];
                more.Position = 12;
                if (conditions > 0)
                {
                    var (test, length) = Condition(more, 0);
                    tests.Add(test.Kind == 6 ? test with { Text = more.XLUnicodeStringNoCch(length) } : test);
                    conditions--;
                    continue;
                }
                int[] parts = [more.U16(), more.U16(), more.I32(), more.U16(), more.U16(), more.U16()];
                more.Skip(6);
                var level = Math.Clamp(more.I32(), 0, 5);
                var group = Element("dateGroupItem");
                for (var p = 0; p <= level; p++)
                    group.SetAttributeValue(Groupings[p], parts[p]);
                group.SetAttributeValue("dateTimeGrouping", Groupings[level]);
                groups.Add(group);
                dates--;
            }
            if (Dynamic(dynamic) is { } kind)
            {
                var bounds = tests.Where(t => t.Kind == 4).ToList();
                column.Add(Element("dynamicFilter", ("type", kind), ("val", bounds.Count > 0 ? bounds[0].Number : null), ("maxVal", bounds.Count > 1 ? bounds[1].Number : null)));
            }
            else if (tests.Count + groups.Count > 0)
                column.Add(Values(tests, groups));
            return column.HasElements || hidden ? column : null;
        }

        void TableFilter(int at)
        {
            var (number, view) = Owner(records[at]);
            if (view == default && number <= int.MaxValue && tables.TryGetValue((int)number, out var table) && table.Filter is { } filter && LaterFilter(records, at) is { } column)
                PutColumn(filter, column);
        }

        /// <summary>Puts the filter of a column among the others, in the place of what stands for it in the record of Excel 97.</summary>
        static void PutColumn(XElement filter, XElement column)
        {
            static int Place(XElement column) => (int)column.Attribute("colId")!;
            filter.Elements().Where(e => e.Name.LocalName == "filterColumn" && Place(e) == Place(column)).Remove();
            if (filter.Elements().LastOrDefault(e => e.Name.LocalName == "filterColumn" && Place(e) < Place(column)) is { } before)
                before.AddAfterSelf(column);
            else
                filter.AddFirst(column);
        }

        /// <summary>A range in numbers of four bytes ([MS-XLS] 2.5.227 RFX).</summary>
        static RangeRef Long(BiffRecord record)
        {
            var (row1, row2, column1, column2) = (Math.Min(record.U32(), 65535), Math.Min(record.U32(), 65535), Math.Min(record.U32(), 255), Math.Min(record.U32(), 255));
            return new RangeRef((int)row1, (int)column1, (int)Math.Max(row1, row2), (int)Math.Max(column1, column2));
        }

        /// <summary>How a table was sorted last ([MS-XLS] 2.4.264 SortData), itself (1) or by its filter (2).</summary>
        void TableSort(int at)
        {
            var record = records[at];
            record.Position = 12;
            var flags = record.U16();
            var range = Long(record);
            var (count, number) = (record.U32(), record.I32());
            var scope = flags >> 3 & 7;
            if (scope is not (1 or 2) || !tables.TryGetValue(number, out var table))
                return;
            // The headings, which the record counts among the cells (measured).
            if (table.Table.Attribute("headerRowCount") == null && range.Row < range.LastRow)
                range = new RangeRef(range.Row + 1, range.Column, range.LastRow, range.LastColumn);
            var sort = Element("sortState", ("columnSort", Bit(flags, 1)), ("caseSensitive", Bit(flags, 2)), ("sortMethod", (flags & 4) != 0 ? "stroke" : null), ("ref", range.ToString()));
            for (var i = at + 1; i < records.Count && records[i].Type == Rt.ContinueFrt12 && count > 0; i++, count--)
            {
                var more = records[i];
                more.Position = 12;
                var kind = more.U16();
                var cells = Long(more);
                var (first, second, length) = (more.U32(), more.U32(), more.I32());
                var by = kind >> 1 & 0xF;
                sort.Add(Element("sortCondition", ("descending", Bit(kind, 1)), ("sortBy", by switch { 1 => "cellColor", 2 => "fontColor", 3 => "icon", _ => null }), ("ref", cells.ToString()),
                    ("customList", by == 0 && length > 0 && length < more.Remaining ? more.XLUnicodeStringNoCch(length) : null), ("dxfId", by is 1 or 2 ? owner.Numbered(first) : null),
                    ("iconSet", by == 3 ? first < IconSets.Length ? IconSets[first] : "NoIcons" : null), ("iconId", by == 3 && second < 5 ? second : null)));
            }
            if (!sort.HasElements)
                return;
            if (scope == 2 && table.Filter is { } filter)
                filter.Add(sort);
            else if (scope == 1)
                table.Table.AddFirst(sort);
        }
    }
}
