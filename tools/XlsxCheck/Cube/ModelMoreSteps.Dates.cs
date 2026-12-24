using System.Globalization;
using System.IO.Compression;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Cube;

// Filters that move with the day, and dates grouped by the model.
sealed partial class ModelMoreSteps
{
    /// <summary>What Excel asked the model for on 2026-12-24, a Thursday, and wrote into the file (asked by PivotFilters.Add2 for each kind there is).</summary>
    void Periods()
    {
        (DynamicFilter Period, string From, string To)[] asked =
        [
            (DynamicFilter.Tomorrow, "2026-12-25", "2026-12-26"), (DynamicFilter.Today, "2026-12-24", "2026-12-25"), (DynamicFilter.Yesterday, "2026-12-23", "2026-12-24"),
            (DynamicFilter.NextWeek, "2026-12-27", "2027-01-03"), (DynamicFilter.ThisWeek, "2026-12-20", "2026-12-27"), (DynamicFilter.LastWeek, "2026-12-13", "2026-12-20"),
            (DynamicFilter.NextMonth, "2027-01-01", "2027-02-01"), (DynamicFilter.ThisMonth, "2026-12-01", "2027-01-01"), (DynamicFilter.LastMonth, "2026-11-01", "2026-12-01"),
            (DynamicFilter.NextQuarter, "2027-01-01", "2027-04-01"), (DynamicFilter.ThisQuarter, "2026-10-01", "2027-01-01"), (DynamicFilter.LastQuarter, "2026-07-01", "2026-10-01"),
            (DynamicFilter.NextYear, "2027-01-01", "2028-01-01"), (DynamicFilter.ThisYear, "2026-01-01", "2027-01-01"), (DynamicFilter.LastYear, "2025-01-01", "2026-01-01"),
            (DynamicFilter.YearToDate, "2026-01-01", "2026-12-25"),
        ];
        const string day = "[Dates].[Date]", value = day + ".CurrentMember.MemberValue";
        foreach (var (period, from, to) in asked)
        {
            var (book, table) = Dated(period);
            Is($"{period}: asked", $"(SELECT Filter({day}.Levels(1).AllMembers, ({value}>=CDate(\"{from}\") AND {value}<CDate(\"{to}\"))) ON COLUMNS  FROM [Model])", Inner(table));
        }
        for (var quarter = 1; quarter <= 4; quarter++)
        {
            var (_, table) = Dated(DynamicFilter.Quarter1 + (quarter - 1));
            Is($"quarter {quarter}: asked", $"(SELECT Filter({day}.Levels(1).AllMembers, (Month({value})>={quarter * 3 - 2} AND Month({value})<={quarter * 3})) ON COLUMNS  FROM [Model])", Inner(table));
        }
        for (var month = 1; month <= 12; month++)
        {
            var (_, table) = Dated(DynamicFilter.January + (month - 1));
            Is($"month {month}: asked", $"(SELECT Filter({day}.Levels(1).AllMembers, (Month({value})={month})) ON COLUMNS  FROM [Model])", Inner(table));
        }

        Is("this week: written", "type=\"thisWeek\" val=\"46376\" maxVal=\"46383\"", Written(DynamicFilter.ThisWeek));
        Is("this month: written", "type=\"thisMonth\" val=\"46357\" maxVal=\"46388\"", Written(DynamicFilter.ThisMonth));
        Is("year to date: written", "type=\"yearToDate\" val=\"46023\" maxVal=\"46381\"", Written(DynamicFilter.YearToDate));
        Is("first quarter: written", "type=\"Q1\"", Written(DynamicFilter.Quarter1));
        Is("January: written", "type=\"M1\"", Written(DynamicFilter.January));

        // The table shows another month once the day is another one and it is refreshed.
        var (orders, sheet) = Orders(700);
        orders.Clock = () => new DateTime(2024, 11, 20, 9, 0, 0);
        var report = sheet.AddPivotTable("A3", orders.Model);
        report.AddRowField("Orders[Day]").FilterDates(DynamicFilter.ThisMonth);
        report.AddDataField("Orders[Amount]");
        Is("orders of a month", "Row Labels Sum of Amount|2024-11-03 10|2024-11-20 11|Grand Total 21", Told(sheet));
        orders.Clock = () => new DateTime(2025, 1, 2);
        Is("until it is refreshed", "Row Labels Sum of Amount|2024-11-03 10|2024-11-20 11|Grand Total 21", Told(sheet));
        report.Refresh();
        Is("orders of another month", "Row Labels Sum of Amount|2025-01-12 14|2025-01-29 15|Grand Total 29", Told(sheet));
        orders.Clock = () => new DateTime(2027, 5, 1);
        report.Refresh();
        Is("a month without orders", "Row Labels Sum of Amount|Grand Total ", Told(sheet));

        static string Inner(PivotTable table)
        {
            var asked = table.Mdx!;
            var from = asked.IndexOf("FROM (", StringComparison.Ordinal) + 5;
            return asked[from..(asked.IndexOf("[Model])", from, StringComparison.Ordinal) + 8)];
        }

        static (Workbook, PivotTable) Dated(DynamicFilter period)
        {
            var (book, sheet) = Shop();
            book.Clock = () => new DateTime(2026, 12, 24, 13, 30, 0);
            var table = sheet.AddPivotTable("A3", book.Model);
            table.AddRowField("Dates[Date]").FilterDates(period);
            table.AddDataField("[Total]");
            return (book, table);
        }

        static string Written(DynamicFilter period)
        {
            var (book, _) = Dated(period);
            using var file = new MemoryStream();
            book.Save(file);
            using var zip = new ZipArchive(file, ZipArchiveMode.Read);
            using var part = new StreamReader(zip.Entries.First(e => e.FullName.Contains("pivotTables/pivotTable", StringComparison.Ordinal) && !e.FullName.Contains("rels", StringComparison.Ordinal)).Open());
            return Regex.Match(part.ReadToEnd(), "<(?:x:)?dynamicFilter ([^>]*?) ?/>").Groups[1].Value;
        }
    }

    /// <summary>A table of 40 orders in so many days from 2024-11-03 on, in the model, and a sheet for tables.</summary>
    static (Workbook Book, Worksheet Sheet) Orders(int days)
    {
        var book = Workbook.Create("P");
        var data = book.AddSheet("Data");
        (data["A1"], data["B1"], data["C1"]) = ("Day", "Item", "Amount");
        for (var i = 0; i < 40; i++)
            (data[i + 1, 0], data[i + 1, 1], data[i + 1, 2]) = (45599 + i * days / 40, i % 3 == 0 ? "Pen" : "Ink", 10 + i);
        data.Format("A2:A41", new FormatChange { NumberFormat = "yyyy-mm-dd" });
        book.Model.AddTable(data.AddTable("A1:C41", "Orders"));
        return (book, book.Sheets[0]);
    }

    /// <summary>What two columns show: dates as yyyy-mm-dd, a row to each part.</summary>
    static string Told(Worksheet sheet, int rows = 60)
    {
        var lines = new List<string>();
        for (var r = 2; r < rows && (!sheet[r, 0].IsEmpty || !sheet[r, 1].IsEmpty); r++)
            lines.Add($"{Shown(sheet[r, 0])} {Shown(sheet[r, 1])}");
        return string.Join('|', lines);

        static string Shown(CellValue value) => !value.IsNumber ? value.ToString()
            : value.Number is > 45000 and < 47000 ? DateTime.FromOADate(value.Number).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : value.Number.ToString("G12", CultureInfo.InvariantCulture);
    }

    void Grouped()
    {
        var (book, sheet) = Orders(700);
        var model = book.Model;
        string Columns() => string.Join(", ", model.Tables.First(t => t.Name == "Orders").Columns.Select(c => c.Name + (c.Hidden ? "*" : "")));
        const string plain = "Day, Item, Amount";
        var table = sheet.AddPivotTable("A3", model);
        table.AddDataField("Orders[Amount]");
        book.History.Begin("Dates");
        var fields = table.AddDateFields("Orders[Day]");
        const string automatic = "Row Labels Sum of Amount|2024 46|2025 504|2026 630|Grand Total 1180";
        Is("grouped by themselves", automatic, Told(sheet));
        Is("the fields", "Day (Year), Day (Quarter), Day (Month)", string.Join(", ", fields.Select(f => f.Caption)));
        Is("the columns", plain + ", Day (Year), Day (Quarter), Day (Month Index)*, Day (Month)", Columns());
        Is("the month's formula", "FORMAT([Day], \"MMM\")", model.Tables.First(t => t.Name == "Orders").Columns.First(c => c.Name == "Day (Month)").Formula);
        fields[0].Items.First(i => i.UniqueName!.EndsWith("[2025]", StringComparison.Ordinal)).ShowDetail = true;
        Is("a year opened", "Row Labels Sum of Amount|2024 46|2025 504|Qtr1 80|Qtr2 105|Qtr3 130|Qtr4 189|2026 630|Grand Total 1180", Told(sheet));
        book.History.Undo();
        Is("undone: the table", "Sum of Amount |1180 ", Told(sheet));
        Is("undone: the columns", plain, Columns());
        book.History.Redo();
        Is("redone: the columns", plain + ", Day (Year), Day (Quarter), Day (Month Index)*, Day (Month)", Columns());

        // By hand, and other periods afterwards: what was there stays in the model, no longer chosen.
        table = sheet.PivotTables[0];
        var years = table.Fields.First(f => f.Caption == "Day (Year)");
        years.GroupDates(PivotGroupBy.Years, PivotGroupBy.Months);
        Is("grouped anew: the rows", "Day (Year), Day (Month)", string.Join(", ", table.RowFields.Select(f => f.Caption)));
        Is("grouped anew: the columns", plain + ", Day (Year), Day (Quarter), Day (Month Index)*, Day (Month)", Columns());

        // Another workbook, read from the file: the groups are known, and can be taken off.
        using var file = new MemoryStream();
        book.Save(file);
        var again = Workbook.Open(file.ToArray());
        var reopened = again.Sheets[0].PivotTables[0];
        Is("reopened: the table", Told(sheet), Told(again.Sheets[0]));
        reopened.RowFields[0].Ungroup();
        Is("ungrouped: the rows", "Day", string.Join(", ", reopened.RowFields.Select(f => f.Caption)));
        Is("ungrouped: the columns", plain, string.Join(", ", again.Model.Tables.First(t => t.Name == "Orders").Columns.Select(c => c.Name)));
        Is("ungrouped: the first day", "Row Labels Sum of Amount|2024-11-03 10|2024-11-20 11", string.Join('|', Told(again.Sheets[0]).Split('|')[..3]));

        Refused<InvalidOperationException>("group from a day on", () => reopened.RowFields[0].GroupDates(new DateTime(2025, 1, 1), null, PivotGroupBy.Years));
        Refused<InvalidOperationException>("group by seven days", () => reopened.RowFields[0].GroupDays(7));
        Refused<InvalidOperationException>("ungroup dates that are not grouped", () => reopened.RowFields[0].Ungroup());
        var item = reopened.AddRowField("Orders[Item]");
        Refused<InvalidOperationException>("group a text by months", () => item.GroupDates(PivotGroupBy.Months));
        Refused<InvalidOperationException>("group items of the model", () => item.GroupItems(null, "Pen", "Ink"));
        Refused<InvalidOperationException>("dates that are none", () => reopened.AddDateFields("Orders[Item]"));
        Is("after what was refused", plain, string.Join(", ", again.Model.Tables.First(t => t.Name == "Orders").Columns.Select(c => c.Name)));
    }
}
