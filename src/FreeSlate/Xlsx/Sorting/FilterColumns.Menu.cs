using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Sorting;

/// <summary>
/// What the menu of a filter's button lists. Excel's own menu cannot be read by a program: this goes by Microsoft's description of it (the
/// values in their formats, at most 10,000 of them, dates grouped by year, month and day, the commands by the kind of value there is most
/// of, each filter upon those of the other columns) and by what files say of filters made with it (the order of the tree of dates, its
/// groups down to the second, blanks around a text left out, letters in either case alike). Where neither says anything, the comments do.
/// </summary>
static partial class FilterColumns
{
    /// <summary>The most values the list has.</summary>
    const int MostChoices = 10_000;

    public static FilterChoices Menu(Worksheet sheet, RangeRef area, XElement? filter, int field)
    {
        if (field < 1 || field > area.Columns)
            throw new ArgumentOutOfRangeException(nameof(field), field, "The filter has no such column.");
        var column = area.Column + field - 1;
        // The tests are made on a copy: those that count from the data write what they counted.
        Func<int, bool>? own = null;
        var others = new List<Func<int, bool>>();
        foreach (var element in new XElement(filter ?? new XElement("autoFilter")).Elements().Where(e => e.Name.LocalName == "filterColumn"))
        {
            if (FilterReading.Whole(element, "colId") is not { } id || id >= area.Columns || Test(sheet, area, area.Column + id, element) is not { } test)
                continue;
            if (id == field - 1)
                own = test;
            else
                others.Add(test);
        }
        return new MenuReader(sheet, column).Read(area, others, own);
    }

    sealed class MenuReader(Worksheet sheet, int column)
    {
        readonly Asked asked = new(sheet, column, null);
        readonly Culture culture = sheet.Workbook.Culture;
        readonly bool date1904 = sheet.Workbook.Date1904;
        readonly bool grouped = sheet.Workbook.GroupsFilterDates;

        readonly Dictionary<string, FilterChoice> known = new(StringComparer.Ordinal);
        readonly List<FilterChoice> lines = [];
        readonly List<Dated> days = [];
        readonly Dictionary<long, Dated> times = [];
        FilterChoice? blanks;
        bool complete = true;

        /// <summary>A time that occurs, to the second, with the rows that hold it.</summary>
        sealed class Dated(int[] parts)
        {
            public readonly int[] Parts = parts;
            public int Count, Shown;
        }

        public FilterChoices Read(RangeRef area, List<Func<int, bool>> others, Func<int, bool>? own)
        {
            var (texts, numbers, dates) = (0, 0, 0);
            var (cells, fonts, icons) = (new List<uint?>(), new List<uint?>(), new List<CellIcon?>());
            var last = Filtering.Last(sheet, area);
            for (var row = area.Row + 1; row <= last; row++)
            {
                if (!others.TrueForAll(t => t(row)))
                    continue;
                Occurs(cells, Sorter.FillColor(sheet, row, column));
                Occurs(fonts, Sorter.FontColor(sheet, row, column, automatic: true));
                Occurs(icons, sheet.Conditions.IconAt(row, column));
                var shown = own == null || own(row);
                if (asked.IsBlank(row))
                {
                    Blank(1, shown);
                    continue;
                }
                var value = asked.Value(row) ?? default;
                var date = asked.Date(row) is { } serial && Dates(value, row) ? Parts(serial, date1904) : null;
                if (date != null)
                    dates++;
                else if (value.IsNumber)
                    numbers++;
                else if (value.IsText)
                    texts++;
                if (date != null && grouped)
                    Add(date, shown);
                else
                    Add(value, row, shown);
            }
            // The rows below all that holds anything are blank ones.
            if (area.LastRow > last && last >= area.Row && area.LastRow > area.Row && others.TrueForAll(t => t(area.LastRow)))
                Blank(area.LastRow - last, own == null || own(area.LastRow));
            var values = Tree();
            values.AddRange(lines.OrderBy(l => l, Comparer<FilterChoice>.Create(InOrder)));
            if (blanks != null)
                values.Add(blanks);
            // Texts and numbers alike many: text filters (decided; Microsoft says no more than that the kind that occurs most counts).
            var menu = dates > texts && dates >= numbers ? FilterMenu.Date : numbers > texts ? FilterMenu.Number : FilterMenu.Text;
            return new FilterChoices(values, complete, menu, Kept(cells), Kept(fonts), [.. Kept(icons).Select((CellIcon? i) => i is { } icon ? (icon.Set, icon.Index + 1) : ((string, int)?)null)]);
        }

        static void Occurs<T>(List<T> known, T one)
        {
            if (!known.Contains(one))
                known.Add(one);
        }

        /// <summary>What there is to choose from: nothing where no cell has any.</summary>
        static List<T> Kept<T>(List<T> known) => known.TrueForAll(k => k == null) ? [] : known;

        /// <summary>Whether a number is shown as a day: one that shows a time alone is listed as it looks (decided).</summary>
        bool Dates(in CellValue value, int row) => value.Number >= 1 && asked.Format(row).NumberSections is [{ ShowsDay: true }, ..];

        void Blank(int count, bool shown)
        {
            blanks ??= new FilterChoice(culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "(Leere)" : "(Blanks)", default, null, true);
            Count(blanks, count, shown);
        }

        static void Count(FilterChoice choice, int count, bool shown)
        {
            choice.Count += count;
            choice.shown += shown ? count : 0;
        }

        /// <summary>A value that is listed as it looks, without the blanks around it.</summary>
        void Add(in CellValue value, int row, bool shown)
        {
            var text = asked.Text(row)?.Trim(' ') ?? "";
            var key = Culture.Key(text);
            if (!known.TryGetValue(key, out var line))
            {
                if (lines.Count + times.Count >= MostChoices)
                {
                    complete = false;
                    return;
                }
                known[key] = line = new FilterChoice(text, value, null, false);
                lines.Add(line);
            }
            Count(line, 1, shown);
        }

        void Add(int[] parts, bool shown)
        {
            var key = parts.Aggregate(0L, (sum, part) => sum * 100 + part);
            if (!times.TryGetValue(key, out var time))
            {
                if (lines.Count + times.Count >= MostChoices)
                {
                    complete = false;
                    return;
                }
                times[key] = time = new Dated(parts);
                days.Add(time);
            }
            time.Count++;
            time.Shown += shown ? 1 : 0;
        }

        /// <summary>
        /// The dates as a tree: the latest year first, in it the months from January, the days, and below a day its hours, minutes and
        /// seconds, as far down as its times need it (decided: a day whose times are all midnight has no parts).
        /// </summary>
        List<FilterChoice> Tree()
        {
            days.Sort((a, b) => a.Parts[0] != b.Parts[0] ? b.Parts[0].CompareTo(a.Parts[0]) : a.Parts.AsSpan(1).SequenceCompareTo(b.Parts.AsSpan(1)));
            var years = new List<FilterChoice>();
            Grow(years, days, 0);
            return years;
        }

        void Grow(List<FilterChoice> into, List<Dated> dates, int level)
        {
            for (var i = 0; i < dates.Count;)
            {
                var part = dates[i].Parts[level];
                var same = dates.Skip(i).TakeWhile(d => d.Parts[level] == part).ToList();
                i += same.Count;
                var parts = same[0].Parts;
                var date = new DateTime(parts[0], parts[1], Math.Max(1, parts[2])).AddHours(level >= 3 ? parts[3] : 0).AddMinutes(level >= 4 ? parts[4] : 0).AddSeconds(level >= 5 ? parts[5] : 0);
                date = level switch { 0 => new DateTime(date.Year, 1, 1), 1 => new DateTime(date.Year, date.Month, 1), _ => date };
                var line = new FilterChoice(Said(part, level, date), default, new DateGroup((DateGrouping)level, date), false);
                foreach (var time in same)
                    (line.Count, line.shown) = (line.Count + time.Count, line.shown + time.Shown);
                into.Add(line);
                if (level < 2 || level < 5 && same.Exists(d => d.Parts.AsSpan(level + 1).ContainsAnyExcept(0)))
                    Grow(line.parts, same, level + 1);
            }
        }

        string Said(int part, int level, DateTime date) => level switch
        {
            0 => part.ToString("0000", CultureInfo.InvariantCulture),
            1 => NumberFormat.TryParse("mmmm", out var month) ? month.Format((double)DateSerial.FromDate(2024, date.Month, 1)!.Value, culture).Text : part.ToString(CultureInfo.InvariantCulture),
            2 or 3 => part.ToString("00", CultureInfo.InvariantCulture),
            _ => ":" + part.ToString("00", CultureInfo.InvariantCulture),
        };

        /// <summary>The order of a sort: numbers, texts, FALSE and TRUE, errors.</summary>
        int InOrder(FilterChoice a, FilterChoice b)
        {
            var (first, second) = (Rank(a.Value), Rank(b.Value));
            if (first != second)
                return first.CompareTo(second);
            return first switch
            {
                0 => a.Value.Number.CompareTo(b.Value.Number),
                2 => a.Value.Logical.CompareTo(b.Value.Logical),
                _ => culture.Compare(a.Text, b.Text) is var order and not 0 ? order : string.CompareOrdinal(a.Text, b.Text),
            };
        }

        static int Rank(in CellValue value) => value.IsNumber ? 0 : value.IsError ? 3 : value.Kind == ValueKind.Logical ? 2 : 1;
    }
}
