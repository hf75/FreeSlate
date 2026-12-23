using System.Globalization;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xls;

/// <summary>The filter of a sheet and how it was sorted, as Excel writes them (measured).</summary>
sealed partial class XlsxParts
{
    /// <summary>The periods and averages a filter lets through, by their numbers (cft).</summary>
    static string? PeriodName(int period) => period switch
    {
        1 => "aboveAverage",
        2 => "belowAverage",
        8 => "tomorrow",
        9 => "today",
        10 => "yesterday",
        11 => "nextWeek",
        12 => "thisWeek",
        13 => "lastWeek",
        14 => "nextMonth",
        15 => "thisMonth",
        16 => "lastMonth",
        17 => "nextQuarter",
        18 => "thisQuarter",
        19 => "lastQuarter",
        20 => "nextYear",
        21 => "thisYear",
        22 => "lastYear",
        23 => "yearToDate",
        >= 24 and <= 27 => "Q" + (period - 23).ToString(CultureInfo.InvariantCulture),
        >= 28 and <= 39 => "M" + (period - 27).ToString(CultureInfo.InvariantCulture),
        _ => null,
    };

    static readonly string[] DateLevels = ["year", "month", "day", "hour", "minute", "second"];

    sealed partial class XlsxSheet
    {
        void AutoFilter(XmlOut markup)
        {
            // The cells filtered are those of the sheet's name _FilterDatabase.
            if (sheet.AutoFilterCount is not > 0
                || owner.book.Names.Find(n => n.Sheet == index + 1 && n.Name == "_xlnm._FilterDatabase") is not { } name
                || owner.decoder.Text(name.Formula, FormulaPlace.Name, index, 0, 0) is not { } area
                || !RangeRef.TryParse(area[(area.LastIndexOf('!') + 1)..].Replace("$", ""), out var range))
                return;
            markup.Raw("<autoFilter ref=\"").Raw(range.ToString()).Raw("\"");
            var columns = sheet.Filter.Where(c => c.Table == uint.MaxValue && c.Column <= range.LastColumn - range.Column).OrderBy(c => c.Column).ToList();
            var sort = sheet.Sorts.Find(s => s.Owner == 2);
            if (columns.Count == 0 && sort == null)
            {
                markup.Raw("/>");
                return;
            }
            markup.Raw(">");
            foreach (var column in columns)
                FilterColumn(markup, column);
            if (sort != null)
                SortState(markup, sort);
            markup.Raw("</autoFilter>");
        }

        void FilterColumn(XmlOut markup, XlsFilterColumn column)
        {
            markup.Raw("<filterColumn");
            markup.Attribute("colId", column.Column);
            if (column.ButtonHidden)
                markup.Raw(" hiddenButton=\"1\"");
            markup.Raw(">");
            if (column.Ranked)
            {
                markup.Raw("<top10").Raw(column.Top ? "" : " top=\"0\"").Raw(column.Percent ? " percent=\"1\"" : "");
                markup.Attribute("val", column.Count);
                if (column.Tests.Count > 0)
                    markup.Raw(" filterVal=\"").Raw(Value(column.Tests[0])).Raw("\"");
                markup.Raw("/>");
            }
            else if (column.Kind is 1 or 2 && column.Look is { } look)
            {
                var id = owner.styles.Dxf(Dxfn.Markup(look, owner.styles));
                markup.Raw("<colorFilter");
                markup.Attribute("dxfId", id);
                markup.Raw(column.Kind == 2 ? " cellColor=\"0\"/>" : "/>");
            }
            else if (column.Kind == 3 && column.Look is { Length: >= 8 } icon)
            {
                var (set, number) = (BitConverter.ToUInt32(icon, 0), BitConverter.ToUInt32(icon, 4));
                markup.Raw("<iconFilter iconSet=\"").Raw(set < IconSets.Length ? IconSets[set] : "NoIcons").Raw("\"");
                if (number < 5)
                    markup.Attribute("iconId", (int)number);
                markup.Raw("/>");
            }
            else if (PeriodName(column.Period) is { } period)
                markup.Raw("<dynamicFilter type=\"").Raw(period).Raw("\"/>");
            else if (column.Twelve || column.Tests.Count > 0 && (column.Any || column.Tests.Count == 1) && column.Tests.Select((t, i) => Listed(t, i == 0 ? column.Simple1 : column.Simple2)).All(l => l))
            {
                // Some values of a list.
                markup.Raw("<filters").Raw(column.Tests.Exists(t => t.Kind == XlsFilterTest.Blanks) ? " blank=\"1\"" : "").Raw(">");
                foreach (var test in column.Tests)
                {
                    if (test.Kind != XlsFilterTest.Blanks)
                        markup.Raw("<filter val=\"").Raw(Value(test)).Raw("\"/>");
                }
                foreach (var date in column.Dates)
                {
                    var level = Math.Clamp(date.Level, 0, 5);
                    int[] parts = [date.Year, date.Month, date.Day, date.Hour, date.Minute, date.Second];
                    markup.Raw("<dateGroupItem");
                    for (var i = 0; i <= level; i++)
                        markup.Attribute(DateLevels[i], parts[i]);
                    markup.Raw(" dateTimeGrouping=\"").Raw(DateLevels[level]).Raw("\"/>");
                }
                markup.Raw("</filters>");
            }
            else if (column.Tests.Count > 0)
            {
                markup.Raw("<customFilters").Raw(column.Any ? "" : " and=\"1\"").Raw(">");
                foreach (var test in column.Tests)
                {
                    var sign = test.Kind switch { XlsFilterTest.Blanks => 2, XlsFilterTest.NonBlanks => 5, _ => test.Sign };
                    markup.Raw("<customFilter").Raw(sign switch
                    {
                        1 => " operator=\"lessThan\"",
                        3 => " operator=\"lessThanOrEqual\"",
                        4 => " operator=\"greaterThan\"",
                        5 => " operator=\"notEqual\"",
                        6 => " operator=\"greaterThanOrEqual\"",
                        _ => "",
                    }).Raw(" val=\"").Raw(Value(test)).Raw("\"/>");
                }
                markup.Raw("</customFilters>");
            }
            markup.Raw("</filterColumn>");

            static bool Listed(XlsFilterTest test, bool simple) =>
                simple && (test.Kind == XlsFilterTest.Blanks || test is { Kind: XlsFilterTest.String, Sign: 2 });

            static string Value(XlsFilterTest test) => test.Kind switch
            {
                XlsFilterTest.Real => test.Number.ToString("R", CultureInfo.InvariantCulture),
                XlsFilterTest.String => XmlOut.Escape(Strings.XString.Encode(test.Text ?? ""), attribute: true),
                XlsFilterTest.BoolOrError => test.Code == 0 ? "FALSE" : test.Code < 0x100 ? "TRUE" : ((CellError)(test.Code & 0xFF)).Text(),
                _ => " ",
            };
        }

        /// <summary>How a range was sorted; that of a filter is told without the headings above it, though its record counts them (measured).</summary>
        void SortState(XmlOut markup, XlsSort sort)
        {
            var (row1, column1, row2, column2) = sort.Range;
            if (sort.Owner == 2)
                row1 = Math.Min(row1 + 1, 65535);
            markup.Raw("<sortState").Raw(sort.ByColumns ? " columnSort=\"1\"" : "").Raw(sort.CaseSensitive ? " caseSensitive=\"1\"" : "").Raw(sort.OtherMethod ? " sortMethod=\"stroke\"" : "")
                .Raw(" ref=\"").Raw(Range(row1, column1, Math.Max(row1, row2), column2)).Raw("\">");
            foreach (var (descending, by, range, set, icon, list) in sort.Conditions)
            {
                markup.Raw("<sortCondition").Raw(descending ? " descending=\"1\"" : "").Raw(by == 3 ? " sortBy=\"icon\"" : "")
                    .Raw(" ref=\"").Raw(Range(range.Row1, range.Column1, range.Row2, range.Column2)).Raw("\"");
                if (list != null)
                    markup.Raw(" customList=\"").Raw(XmlOut.Escape(Strings.XString.Encode(list), attribute: true)).Raw("\"");
                if (by == 3)
                {
                    markup.Raw(" iconSet=\"").Raw(set < IconSets.Length ? IconSets[set] : "NoIcons").Raw("\"");
                    if (icon < 5)
                        markup.Attribute("iconId", (int)icon);
                }
                markup.Raw("/>");
            }
            markup.Raw("</sortState>");
        }
    }
}
