using System.Globalization;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Queries;

namespace XlsxCheck.Queries;

/// <summary>
/// What the commands of the query editor write: the names of the steps and their formulas, in English and German, and that each
/// of them works in the engine, whose functions are compared with Excel's elsewhere.
/// </summary>
sealed class QueryEditorSteps : SmallSteps
{
    public override string Name => "queryeditor";

    /// <summary>The table the commands work on.</summary>
    const string Orders = """
        #table(type table [Name = text, City = text, Count = Int64.Type, Price = number, Day = date, At = datetime, Note = any], {
            {"Pens blue", "Berlin", 5, 1.5, #date(2026, 3, 14), #datetime(2026, 3, 14, 13, 5, 9), null}, {"Ink", "Paris", 2, 7.25, #date(2025, 12, 31), #datetime(2025, 12, 31, 23, 59, 59), "x"},
            {"Pens blue", "Berlin", 5, 1.5, #date(2026, 3, 14), #datetime(2026, 3, 14, 13, 5, 9), null}, {null, null, null, null, null, null, null}, {"Paper-A4", "Rome", 40, 0.03, #date(2024, 2, 29), #datetime(2024, 2, 29, 0, 0, 0), 3}})
        """;

    public override void Run(string folder)
    {
        Commands();
        German();
        Joining();
        Middle();
        Types();
        Tables();
        Refusals();
        Begin();
    }

    static Workbook Book(out Query query, string formula = Orders, bool isGerman = false)
    {
        var book = Workbook.Create(["Data"]);
        if (isGerman)
            book.Culture = Culture.DeDE;
        query = book.Queries.Add("Orders", $"let\r\n    {(isGerman ? "Quelle" : "Source")} = {formula.ReplaceLineEndings(" ")}\r\nin\r\n    {(isGerman ? "Quelle" : "Source")}");
        return book;
    }

    /// <summary>What a step gives, in short: its columns and its first rows.</summary>
    static string Given(QueryStep step, int rows = 2)
    {
        var preview = step.Preview(new() { Profile = PreviewProfile.None });
        return preview.Error is { } error ? $"{error}" : preview.Kind != QueryResult.Table ? $"{preview.Value}"
            : string.Join(' ', preview.Columns.Select(c => c.Name)) + " / " + string.Concat(preview.Rows.Take(rows).Select(r => string.Join('|', r.Select(c => c.Text)) + " / ")) + preview.Rows.Count;
    }

    /// <summary>A command on the table: the step's name, its formula and what it gives.</summary>
    void Writes(string name, string formula, string given, Func<QueryEditor, QueryStep> command, string from = Orders)
    {
        using var book = Book(out var query, from);
        var step = command(query.Edit());
        Is($"{name}: the name", name, step.Name);
        Is($"{name}: the formula", formula, step.Formula);
        Is($"{name}: what it gives", given, Given(step));
        Is($"{name}: the query gives the step", step.Name, query.Preview(new() { Rows = 0, Profile = PreviewProfile.None }).Step);
    }

    void Commands()
    {
        // Columns.
        Writes("Removed Columns", """Table.RemoveColumns(Source,{"At", "Note"})""", "Name City Count Price Day / Pens blue|Berlin|5|1.5|3/14/2026 / Ink|Paris|2|7.25|12/31/2025 / 5", e => e.RemoveColumns("At", "Note"));
        Writes("Removed Other Columns", """Table.SelectColumns(Source,{"Name", "Count"})""", "Name Count / Pens blue|5 / Ink|2 / 5", e => e.ChooseColumns("Name", "Count"));
        Writes("Renamed Columns", """Table.RenameColumns(Source,{{"Name", "Item"}})""", "Item City Count Price Day At Note / Pens blue|Berlin|5|1.5|3/14/2026|3/14/2026 1:05:09 PM|null / 5", e => e.RenameColumn("Name", "Item"), 1);
        Writes("Reordered Columns", """Table.ReorderColumns(Source,{"Name", "Price", "Count", "City", "Day", "At", "Note"})""", "Name Price Count City Day At Note / 5", e => e.MoveColumns(1, "Price", "Count"), 0);
        Writes("Duplicated Column", """Table.DuplicateColumn(Source, "City", "City - Copy")""", "Name City Count Price Day At Note City - Copy / 5", e => e.DuplicateColumn("City"), 0);

        // Headers and types.
        Writes("Promoted Headers", """Table.PromoteHeaders(Source, [PromoteAllScalars=true])""", "Pens blue Berlin 5 1.5 3/14/2026 3/14/2026 1:05:09 PM Column7 / Ink|Paris|2|7.25|12/31/2025|12/31/2025 11:59:59 PM|x / 4", e => e.PromoteHeaders(detectTypes: false), 1);
        Writes("Demoted Headers", """Table.DemoteHeaders(Source)""", "Column1 Column2 Column3 Column4 Column5 Column6 Column7 / Name|City|Count|Price|Day|At|Note / 6", e => e.DemoteHeaders(), 1);
        Writes("Changed Type", """Table.TransformColumnTypes(Source,{{"Count", type text}, {"Price", type text}})""", "Name City Count Price Day At Note / 5", e => e.ChangeType(QueryColumnType.Text, "Count", "Price"), 0);
        Writes("Changed Type with Locale", """Table.TransformColumnTypes(Source, {{"Price", type text}}, "de-DE")""", "Name City Count Price Day At Note / Pens blue|Berlin|5|1,5|3/14/2026|3/14/2026 1:05:09 PM|null / 5", e => e.ChangeTypeWithLocale(QueryColumnType.Text, "de-de", "Price"), 1);

        // Rows.
        Writes("Kept First Rows", "Table.FirstN(Source,2)", "Name City Count Price Day At Note / 2", e => e.KeepTopRows(2), 0);
        Writes("Kept Last Rows", "Table.LastN(Source, 1)", "Name City Count Price Day At Note / 1", e => e.KeepBottomRows(1), 0);
        Writes("Kept Range of Rows", "Table.Range(Source,1,3)", "Name City Count Price Day At Note / 3", e => e.KeepRange(2, 3), 0);
        Writes("Removed Top Rows", "Table.Skip(Source,4)", "Name City Count Price Day At Note / Paper-A4|Rome|40|0.03|2/29/2024|2/29/2024 12:00:00 AM|3 / 1", e => e.RemoveTopRows(4), 1);
        Writes("Removed Bottom Rows", "Table.RemoveLastN(Source,4)", "Name City Count Price Day At Note / 1", e => e.RemoveBottomRows(4), 0);
        Writes("Removed Alternate Rows", "Table.AlternateRows(Source,1,1,1)", "Name City Count Price Day At Note / 3", e => e.RemoveAlternateRows(2, 1, 1), 0);
        Writes("Removed Duplicates", "Table.Distinct(Source)", "Name City Count Price Day At Note / 4", e => e.RemoveDuplicates(), 0);
        Writes("Removed Duplicates", """Table.Distinct(Source, {"City", "Count"})""", "Name City Count Price Day At Note / 4", e => e.RemoveDuplicates("City", "Count"), 0);
        Writes("Kept Duplicates", """let columnNames = {"Name"}, addCount = Table.Group(Source, columnNames, {{"Count", Table.RowCount, type number}}), selectDuplicates = Table.SelectRows(addCount, each [Count] > 1), removeCount = Table.RemoveColumns(selectDuplicates, "Count") in Table.Join(Source, columnNames, removeCount, columnNames, JoinKind.Inner)""",
            "Name City Count Price Day At Note / 2", e => e.KeepDuplicates("Name"), 0);
        Writes("Removed Blank Rows", """Table.SelectRows(Source, each not List.IsEmpty(List.RemoveMatchingItems(Record.FieldValues(_), {"", null})))""", "Name City Count Price Day At Note / 4", e => e.RemoveBlankRows(), 0);
        const string Wrong = """#table({"a", "b"}, {{1, 2}, {error "x", 3}, {4, error "y"}})""";
        Writes("Removed Errors", """Table.RemoveRowsWithErrors(Source, {"a"})""", "a b / 1|2 / 4|Error / 2", e => e.RemoveErrors("a"), Wrong);
        Writes("Removed Errors", """Table.RemoveRowsWithErrors(Source)""", "a b / 1|2 / 1", e => e.RemoveErrors(), Wrong);
        Writes("Kept Errors", """Table.SelectRowsWithErrors(Source, {"a", "b"})""", "a b / Error|3 / 4|Error / 2", e => e.KeepErrors("a", "b"), Wrong);
        Writes("Replaced Errors", """Table.ReplaceErrorValues(Source, {{"a", 0}, {"b", 0}})""", "a b / 1|2 / 0|3 / 3", e => e.ReplaceErrors(0, "a", "b"), Wrong);
        Writes("Sorted Rows", """Table.Sort(Source,{{"City", Order.Ascending}, {"Price", Order.Descending}})""", "Name City Count Price Day At Note / 5", e => e.Sort(("City", false), ("Price", true)), 0);
        Writes("Reversed Rows", "Table.ReverseRows(Source)", "Name City Count Price Day At Note / Paper-A4|Rome|40|0.03|2/29/2024|2/29/2024 12:00:00 AM|3 / 5", e => e.ReverseRows(), 1);
        Writes("Transposed Table", "Table.Transpose(Source)", "Column1 Column2 Column3 Column4 Column5 / Pens blue|Ink|Pens blue|null|Paper-A4 / 7", e => e.Transpose(), 1);
        Writes("Counted Rows", "Table.RowCount(Source)", "5", e => e.CountRows());
        Writes("Filled Down", """Table.FillDown(Source,{"Name", "City"})""", "Name City Count Price Day At Note / 5", e => e.FillDown("Name", "City"), 0);
        Writes("Filled Up", """Table.FillUp(Source,{"Note"})""", "Name City Count Price Day At Note / Pens blue|Berlin|5|1.5|3/14/2026|3/14/2026 1:05:09 PM|x / 5", e => e.FillUp("Note"), 1);

        // Filters.
        const string All = "Name City Count Price Day At Note / ";
        Writes("Filtered Rows", """Table.SelectRows(Source, each ([City] = "Berlin" or [City] = "Rome"))""", All + 3, e => e.FilterValues("City", "Berlin", "Rome"), 0);
        Writes("Filtered Rows", """Table.SelectRows(Source, each ([City] <> null and [City] <> "Rome"))""", All + 3, e => e.FilterOutValues("City", StepValue.Null, "Rome"), 0);
        Writes("Filtered Rows", """Table.SelectRows(Source, each [Count] >= 2 and [Count] <= 5)""", All + 3, e => e.Filter("Count", StepCondition.Between(2, 5)), 0);
        Writes("Filtered Rows", """Table.SelectRows(Source, each [Price] > 1.5)""", All + 1, e => e.Filter("Price", StepCondition.Greater(1.5)), 0);
        Writes("Filtered Rows", """Table.SelectRows(Source, each [City] <> null and [City] <> "")""", All + 4, e => e.RemoveEmpty("City"), 0);
        Writes("Filtered Rows", """Table.SelectRows(Source, each [Day] >= #date(2026, 1, 1))""", All + 2, e => e.Filter("Day", StepCondition.GreaterOrEqual(new DateTime(2026, 1, 1))), 0);
        Writes("Filtered Rows", """Table.SelectRows(Source, each [At] < #datetime(2026, 1, 1, 0, 0, 0))""", All + 2, e => e.Filter("At", StepCondition.Less(new DateOnly(2026, 1, 1))), 0);
        Writes("Filtered Rows", """Table.SelectRows(Source, let latest = List.Max(Source[Day]) in each [Day] = latest)""", All + 2, e => e.Filter("Day", StepCondition.IsLatest), 0);
        Writes("Filtered Rows", """Table.SelectRows(Source, each [Count] = 2 or ([Count] > 4 and [Count] < 6))""", All + 3, e => e.Filter("Count", StepCondition.Is(2).Or(StepCondition.Greater(4).And(StepCondition.Less(6)))), 0);
        const string Texts = """#table(type table [t = text, d = datetime], {{"abc", DateTime.LocalNow()}, {"bcd", #datetime(2001, 1, 1, 0, 0, 0)}, {"cab", #datetime(2002, 1, 1, 0, 0, 0)}})""";
        Writes("Filtered Rows", """Table.SelectRows(Source, each Text.StartsWith([t], "a"))""", "t d / 1", e => e.Filter("t", StepCondition.BeginsWith("a")), 0, Texts);
        Writes("Filtered Rows", """Table.SelectRows(Source, each not Text.Contains([t], "a"))""", "t d / 1", e => e.Filter("t", StepCondition.DoesNotContain("a")), 0, Texts);
        Writes("Filtered Rows", """Table.SelectRows(Source, each Text.EndsWith([t], "b") or not Text.StartsWith([t], "a"))""", "t d / 2", e => e.Filter("t", StepCondition.EndsWith("b").Or(StepCondition.DoesNotBeginWith("a"))), 0, Texts);
        Writes("Filtered Rows", """Table.SelectRows(Source, each Date.IsInCurrentYear([d]))""", "t d / 1", e => e.Filter("d", StepCondition.InCurrent(StepPeriod.Year)), 0, Texts);
        Writes("Filtered Rows", """Table.SelectRows(Source, each Date.IsInPreviousNDays([d], 5))""", "t d / 0", e => e.Filter("d", StepCondition.InPrevious(StepPeriod.Day, 5)), 0, Texts);
        Writes("Filtered Rows", """Table.SelectRows(Source, each DateTime.IsInNextHour([d]))""", "t d / 0", e => e.Filter("d", StepCondition.InNext(StepPeriod.Hour)), 0, Texts);

        // Values.
        Writes("Replaced Value", """Table.ReplaceValue(Source,"Pens","Pencils",Replacer.ReplaceText,{"Name"})""", All + "Pencils blue|Berlin|5|1.5|3/14/2026|3/14/2026 1:05:09 PM|null / 5", e => e.ReplaceValues("Pens", "Pencils", "Name"), 1);
        Writes("Replaced Value", """Table.ReplaceValue(Source,"Berlin","Bonn",Replacer.ReplaceValue,{"City"})""", All + "Pens blue|Bonn|5|1.5|3/14/2026|3/14/2026 1:05:09 PM|null / 5", e => e.ReplaceValues("Berlin", "Bonn", true, "City"), 1);
        Writes("Replaced Value", """Table.ReplaceValue(Source,null,0,Replacer.ReplaceValue,{"Count", "Price"})""", All + "5", e => e.ReplaceValues(StepValue.Null, 0, "Count", "Price"), 0);
        Writes("Uppercased Text", """Table.TransformColumns(Source,{{"Name", Text.Upper, type text}, {"City", Text.Upper, type text}})""", All + "PENS BLUE|BERLIN|5|1.5|3/14/2026|3/14/2026 1:05:09 PM|null / 5", e => e.Transform(ColumnFunction.Uppercase, "Name", "City"), 1);
        Writes("Extracted First Characters", """Table.TransformColumns(Source, {{"Name", each Text.Start(_, 3), type text}})""", All + "Pen|Berlin|5|1.5|3/14/2026|3/14/2026 1:05:09 PM|null / 5", e => e.Transform(ColumnFunction.FirstCharacters(3), "Name"), 1);
        Writes("Added Prefix", """Table.TransformColumns(Source, {{"City", each "D-" & _, type text}, {"Count", each "D-" & Text.From(_, "en-US"), type text}})""", All + "Pens blue|D-Berlin|D-5|1.5|3/14/2026|3/14/2026 1:05:09 PM|null / 5", e => e.Transform(ColumnFunction.Prefix("D-"), "City", "Count"), 1);
        Writes("Extracted Text Before Delimiter", """Table.TransformColumns(Source, {{"Name", each Text.BeforeDelimiter(_, " ", {0, RelativePosition.FromEnd}), type text}})""", All + "Pens|Berlin|5|1.5|3/14/2026|3/14/2026 1:05:09 PM|null / 5", e => e.Transform(ColumnFunction.TextBefore(" ", 0, true), "Name"), 1);
        Writes("Multiplied Column", """Table.TransformColumns(Source, {{"Price", each _ * 2, type number}})""", All + "Pens blue|Berlin|5|3|3/14/2026|3/14/2026 1:05:09 PM|null / 5", e => e.Transform(ColumnFunction.Multiply(2), "Price"), 1);
        Writes("Rounded Up", """Table.TransformColumns(Source,{{"Price", Number.RoundUp, Int64.Type}})""", All + "Pens blue|Berlin|5|2|3/14/2026|3/14/2026 1:05:09 PM|null / 5", e => e.Transform(ColumnFunction.RoundUp, "Price"), 1);
        Writes("Rounded Off", """Table.TransformColumns(Source, {{"Price", each Number.Round(_, 1), type number}})""", All + "Pens blue|Berlin|5|1.5|3/14/2026|3/14/2026 1:05:09 PM|null / Ink|Paris|2|7.2|12/31/2025|12/31/2025 11:59:59 PM|x / 5", e => e.Transform(ColumnFunction.Round(1), "Price"), 2);
        Writes("Extracted Year", """Table.TransformColumns(Source,{{"Day", Date.Year, Int64.Type}})""", All + "Pens blue|Berlin|5|1.5|2026|3/14/2026 1:05:09 PM|null / 5", e => e.Transform(ColumnFunction.Year, "Day"), 1);
        Writes("Extracted Month Name", """Table.TransformColumns(Source, {{"Day", each Date.MonthName(_), type text}})""", All + "Pens blue|Berlin|5|1.5|March|3/14/2026 1:05:09 PM|null / 5", e => e.Transform(ColumnFunction.MonthName, "Day"), 1);
        Writes("Parsed Date", """Table.TransformColumns(Source,{{"At", each Date.From(DateTimeZone.From(_)), type date}})""", All + "Pens blue|Berlin|5|1.5|3/14/2026|3/14/2026|null / 5", e => e.Transform(ColumnFunction.ParseDate, "At"), 1);
        Writes("Extracted Date", """Table.TransformColumns(Source,{{"At", DateTime.Date, type date}})""", All + "Pens blue|Berlin|5|1.5|3/14/2026|3/14/2026|null / 5", e => e.Transform(ColumnFunction.DateOnly, "At"), 1);
        Writes("Calculated Sum", """List.Sum(Source[Count])""", "52", e => e.Calculate(ColumnStatistic.Sum, "Count"));
        Writes("Calculated Distinct Count", """List.NonNullCount(List.Distinct(Source[City]))""", "3", e => e.Calculate(ColumnStatistic.DistinctCount, "City"));
        Writes("Calculated Latest", """List.Max(Source[Day])""", "3/14/2026", e => e.Calculate(ColumnStatistic.Maximum, "Day"));

        // New columns.
        string New(string name, string value) => $"Name City Count Price Day At Note {name} / Pens blue|Berlin|5|1.5|3/14/2026|3/14/2026 1:05:09 PM|null|{value} / 5";
        Writes("Added Index", """Table.AddIndexColumn(Source, "Index", 1, 1, Int64.Type)""", New("Index", "1"), e => e.AddIndexColumn(1), 1);
        Writes("Added Custom", """Table.AddColumn(Source, "Sum", each [Count] * [Price])""", New("Sum", "7.5"), e => e.AddCustomColumn("Sum", "[Count] * [Price]"), 1);
        Writes("Added Custom", """Table.AddColumn(Source, "Sum", each [Count] * [Price], type number)""", New("Sum", "7.5"), e => e.AddCustomColumn("Sum", "[Count] * [Price]", QueryColumnType.Number), 1);
        Writes("Added Conditional Column", """Table.AddColumn(Source, "Size", each if [Count] = null then null else if [Count] > 10 then "big" else if Text.Contains([City], "B") then [City] else "small")""", New("Size", "Berlin"),
            e => e.AddConditionalColumn("Size", [("Count", StepCondition.Is(StepValue.Null), StepValue.Null), ("Count", StepCondition.Greater(10), "big"), ("City", StepCondition.Contains("B"), QueryEditor.FieldOf("City"))], "small"), 1);
        Writes("Inserted Merged Column", """Table.AddColumn(Source, "Merged", each Text.Combine({[Name], Text.From([Count], "en-US")}, ": "), type text)""", New("Merged", "Pens blue: 5"), e => e.AddMergedColumn(["Name", "Count"], ": "), 1);
        Writes("Inserted Text Length", """Table.AddColumn(Source, "Length", each Text.Length([Name]), Int64.Type)""", New("Length", "9"), e => e.AddColumn(ColumnFunction.Length, "Name"), 1);
        Writes("Inserted Text After Delimiter", """Table.AddColumn(Source, "Text After Delimiter", each Text.AfterDelimiter([Name], " "), type text)""", New("Text After Delimiter", "blue"), e => e.AddColumn(ColumnFunction.TextAfter(" "), "Name"), 1);
        Writes("Inserted Year", """Table.AddColumn(Source, "Year", each Date.Year([Day]), Int64.Type)""", New("Year", "2026"), e => e.AddColumn(ColumnFunction.Year, "Day"), 1);
        Writes("Inserted Day Name", """Table.AddColumn(Source, "Day Name", each Date.DayOfWeekName([Day]), type text)""", New("Day Name", "Saturday"), e => e.AddColumn(ColumnFunction.DayName, "Day"), 1);
        Writes("Inserted Hour", """Table.AddColumn(Source, "Hour", each Time.Hour([At]), Int64.Type)""", New("Hour", "13"), e => e.AddColumn(ColumnFunction.Hour, "At"), 1);
        Writes("Inserted Multiplication", """Table.AddColumn(Source, "Multiplication", each [Count] * [Price], type number)""", New("Multiplication", "7.5"), e => e.AddCalculation(ColumnCalculation.Multiplication, "Count", "Price"), 1);
        Writes("Inserted Date Subtraction", """Table.AddColumn(Source, "Subtraction", each Duration.Days([At] - [At2]), Int64.Type)""", "At At2 Subtraction / 1/2/2026 12:00:00 AM|1/1/2026 12:00:00 AM|1 / 1", e => e.AddCalculation(ColumnCalculation.DateDifference, "At", "At2"), 1,
            "#table(type table [At = datetime, At2 = datetime], {{#datetime(2026, 1, 2, 0, 0, 0), #datetime(2026, 1, 1, 0, 0, 0)}})");

        Writes("Inserted Sum", """Table.AddColumn(Source, "Sum", each List.Sum({[Count], [Price]}), type number)""", New("Sum", "6.5"), e => e.AddCalculation(ColumnStatistic.Sum, "Count", "Price"), 1);
        Writes("Merged Date and Time", """Table.CombineColumns(Source, {"d", "t"}, (columns) => List.First(columns) & List.Last(columns), "Merged")""", "Merged / 1/2/2026 3:04:05 AM / 1", e => e.MergeDateAndTime("d", "t"), 1, "#table(type table [d = date, t = time], {{#date(2026, 1, 2), #time(3, 4, 5)}})");

        // Splitting and merging.
        Writes("Split Column by Delimiter", """Table.SplitColumn(Source, "Name", Splitter.SplitTextByDelimiter(" ", QuoteStyle.Csv), {"Name.1", "Name.2"})""", "Name.1 Name.2 City Count Price Day At Note / Pens|blue|Berlin|5|1.5|3/14/2026|3/14/2026 1:05:09 PM|null / 5",
            e => e.SplitByDelimiter("Name", " ", detectTypes: false), 1);
        Writes("Split Column by Delimiter", """Table.SplitColumn(Table.TransformColumnTypes(Source, {{"Price", type text}}, "en-US"), "Price", Splitter.SplitTextByEachDelimiter({"."}, QuoteStyle.Csv, true), {"Price.1", "Price.2"})""",
            "Name City Count Price.1 Price.2 Day At Note / Pens blue|Berlin|5|1|5|3/14/2026|3/14/2026 1:05:09 PM|null / 5", e => e.SplitByDelimiter("Price", ".", SplitAt.Last, detectTypes: false), 1);
        Writes("Split Column by Delimiter", """Table.ExpandListColumn(Table.TransformColumns(Source, {{"a", Splitter.SplitTextByDelimiter(",", QuoteStyle.Csv), let itemType = (type nullable text) meta [Serialized.Text = true] in type {itemType}}}), "a")""",
            "a b / x|1 / y|1 / 3", e => e.SplitIntoRows("a", ",", detectTypes: false), """#table(type table [a = text, b = number], {{"x,y", 1}, {"z", 2}})""");
        Writes("Split Column by Position", """Table.SplitColumn(Source, "a", Splitter.SplitTextByRepeatedLengths(2), {"a.1", "a.2", "a.3"})""", "a.1 a.2 a.3 / ab|cd|e / f|null|null / 2", e => e.SplitByCharacters("a", 2, detectTypes: false), """#table(type table [a = text], {{"abcde"}, {"f"}})""");
        Writes("Split Column by Position", """Table.SplitColumn(Source, "a", Splitter.SplitTextByPositions({0, 2}, true), {"a.1", "a.2"})""", "a.1 a.2 / abc|de / 1", e => e.SplitByCharacters("a", 2, SplitAt.Last, detectTypes: false), """#table(type table [a = text], {{"abcde"}})""");
        Writes("Split Column by Character Transition", """Table.SplitColumn(Source, "a", Splitter.SplitTextByCharacterTransition((c) => not List.Contains({"0".."9"}, c), {"0".."9"}), {"a.1", "a.2"})""", "a.1 a.2 / ab|12 / 1", e => e.SplitByCharacterChange("a", CharacterChange.NonDigitToDigit, detectTypes: false), """#table(type table [a = text], {{"ab12"}})""");
        Writes("Merged Columns", """Table.CombineColumns(Table.TransformColumnTypes(Source, {{"Count", type text}}, "en-US"),{"Name", "Count"},Combiner.CombineTextByDelimiter("-", QuoteStyle.None),"Merged")""", "City Merged Price Day At Note / Berlin|Pens blue-5|1.5|3/14/2026|3/14/2026 1:05:09 PM|null / 5",
            e => e.MergeColumns(["Name", "Count"], "-"), 1);

        // Groups, pivots.
        Writes("Grouped Rows", """Table.Group(Source, {"City"}, {{"Rows", each Table.RowCount(_), Int64.Type}, {"Total", each List.Sum([Count]), type nullable number}, {"Last", each List.Max([Day]), type nullable date}})""", "City Rows Total Last / Berlin|2|10|3/14/2026 / Paris|1|2|12/31/2025 / 4",
            e => e.GroupBy(["City"], StepAggregate.CountRows("Rows"), StepAggregate.Sum("Total", "Count"), StepAggregate.Maximum("Last", "Day")));
        Writes("Grouped Rows", """Table.Group(Source, {"a"}, {{"All", each _, type table [a=nullable text, b=nullable number]}})""", "a All / x|Table / 1", e => e.GroupBy(["a"], StepAggregate.AllRows("All")), """#table(type table [a = text, b = number], {{"x", 1}, {"x", 2}})""");
        const string Long = """#table(type table [Id = text, Month = text, Value = number], {{"a", "Jan", 1}, {"a", "Feb", 2}, {"b", "Jan", 3}})""", Wide = """#table(type table [Id = text, Jan = number, Feb = number], {{"a", 1, 2}, {"b", 3, null}})""";
        Writes("Pivoted Column", """Table.Pivot(Source, List.Distinct(Source[Month]), "Month", "Value", List.Sum)""", "Id Jan Feb / a|1|2 / b|3|null / 2", e => e.Pivot("Month", "Value", ColumnStatistic.Sum), Long);
        Writes("Pivoted Column", """Table.Pivot(Table.TransformColumnTypes(Source, {{"Value", type text}}, "en-US"), List.Distinct(Table.TransformColumnTypes(Source, {{"Value", type text}}, "en-US")[Value]), "Value", "Month")""", "Id 1 2 3 / a|Jan|Feb|null / b|null|null|Jan / 2", e => e.Pivot("Value", "Month"), Long);
        Writes("Unpivoted Columns", """Table.UnpivotOtherColumns(Source, {"Id"}, "Attribute", "Value")""", "Id Attribute Value / a|Jan|1 / a|Feb|2 / 3", e => e.UnpivotColumns("Jan", "Feb"), Wide);
        Writes("Unpivoted Other Columns", """Table.UnpivotOtherColumns(Source, {"Id"}, "Attribute", "Value")""", "Id Attribute Value / a|Jan|1 / a|Feb|2 / 3", e => e.UnpivotOtherColumns("Id"), Wide);
        Writes("Unpivoted Only Selected Columns", """Table.Unpivot(Source, {"Jan"}, "Attribute", "Value")""", "Id Feb Attribute Value / a|2|Jan|1 / b|null|Jan|3 / 2", e => e.UnpivotOnlySelectedColumns("Jan"), Wide);

        // Every function is an expression that works.
        foreach (var (name, function) in Functions())
        {
            using var book = Book(out var query, """#table(type table [t = text, n = number, d = datetime, l = duration, j = text, z = datetimezone], {{"a b", 4, #datetime(2026, 3, 14, 13, 5, 9), #duration(400, 2, 3, 4), "[1]", #datetimezone(2026, 3, 14, 13, 5, 9, 1, 0)}})""");
            var column = name switch { "ParseJson" => "j", "ParseXml" => "t", _ => function.TakesColumnOf };
            var editor = query.Edit();
            var added = editor.AddColumn(function.Function, column);
            Is($"{name} as a new column", "", name == "ParseXml" ? "" : Errors(added));
            editor.Step = query.Steps[0];
            var changed = editor.Transform(function.Function, column);
            Is($"{name} in place", "", name == "ParseXml" ? "" : Errors(changed));
            Is($"{name}: the names of its steps", true, query.Steps.Count == 3 && query.Steps.All(s => s.Name.Length > 3 && s.Name[0] != ' '));
        }

        static string Errors(QueryStep step)
        {
            var preview = step.Preview();
            return preview.Error?.ToString() ?? string.Join(' ', preview.Rows[0].Where(c => c.Error != null).Select(c => c.Error));
        }
    }

    /// <summary>All functions there are, each with a column it can do something with.</summary>
    static IEnumerable<(string Name, (ColumnFunction Function, string TakesColumnOf) Function)> Functions()
    {
        foreach (var property in typeof(ColumnFunction).GetProperties(System.Reflection.BindingFlags.Static | System.Reflection.BindingFlags.Public))
        {
            var function = (ColumnFunction)property.GetValue(null)!;
            yield return (property.Name, (function, property.Name switch
            {
                "Lowercase" or "Uppercase" or "CapitalizeWords" or "Trim" or "Clean" or "Length" => "t",
                "Days" or "Hours" or "Minutes" or "Seconds" => "l",
                _ when property.Name.StartsWith("Total", StringComparison.Ordinal) => "l",
                "Age" or "DateOnly" or "ParseDate" or "TimeOnly" or "Hour" or "Minute" or "Second" or "Quarter" or "Month" or "Year" or "MonthName" or "DayName" or "DaysInMonth" => "d",
                "LocalTime" => "z",
                _ when property.Name.Contains("Of", StringComparison.Ordinal) => "d",
                _ => "n",
            }));
        }
        foreach (var (name, function, column) in new (string, ColumnFunction, string)[]
        {
            ("Suffix", ColumnFunction.Suffix("x"), "t"), ("LastCharacters", ColumnFunction.LastCharacters(1), "t"), ("TextRange", ColumnFunction.TextRange(1, 1), "t"), ("TextBetween", ColumnFunction.TextBetween("a", "b"), "t"), ("Add", ColumnFunction.Add(1), "n"),
            ("Subtract", ColumnFunction.Subtract(1), "n"), ("Divide", ColumnFunction.Divide(3), "n"), ("IntegerDivide", ColumnFunction.IntegerDivide(3), "n"), ("Modulo", ColumnFunction.Modulo(3), "n"), ("Percentage", ColumnFunction.Percentage(3), "n"), ("PercentOf", ColumnFunction.PercentOf(3), "n"),
            ("Power", ColumnFunction.Power(3), "n"), ("a text of a number", ColumnFunction.LastCharacters(1), "n"),
        })
            yield return (name, (function, column));
    }

    void Writes(string name, string formula, string given, Func<QueryEditor, QueryStep> command, int rows, string from = Orders)
    {
        using var book = Book(out var query, from);
        var step = command(query.Edit());
        Is($"{name}: the name", name, step.Name);
        Is($"{name}: the formula", formula, step.Formula);
        Is($"{name}: what it gives", given, Given(step, rows));
    }

    void German()
    {
        using var book = Book(out var query, isGerman: true);
        var editor = query.Edit();
        editor.RemoveColumns("Note");
        editor.AddColumn(ColumnFunction.MonthName, "Day");
        editor.AddColumn(ColumnFunction.Prefix("Nr. "), "Price");
        editor.ChangeType(QueryColumnType.Text, "Count");
        editor.Filter("Count", StepCondition.Is("5"));
        editor.GroupBy(["City"], StepAggregate.CountRows("Anzahl"));
        Is("the steps in German", """
            let
                Quelle = …,
                #"Entfernte Spalten" = Table.RemoveColumns(Quelle,{"Note"}),
                #"Monatsname eingefügt" = Table.AddColumn(#"Entfernte Spalten", "Monatsname", each Date.MonthName([Day]), type text),
                #"Präfix eingefügt" = Table.AddColumn(#"Monatsname eingefügt", "Präfix", each "Nr. " & Text.From([Price], "de-DE"), type text),
                #"Geänderter Typ" = Table.TransformColumnTypes(#"Präfix eingefügt",{{"Count", type text}}),
                #"Gefilterte Zeilen" = Table.SelectRows(#"Geänderter Typ", each [Count] = "5"),
                #"Gruppierte Zeilen" = Table.Group(#"Gefilterte Zeilen", {"City"}, {{"Anzahl", each Table.RowCount(_), Int64.Type}})
            in
                #"Gruppierte Zeilen"
            """.ReplaceLineEndings("\n"), query.Formula.Replace("\r\n", "\n").Replace(Orders.ReplaceLineEndings(" "), "…"));
        Is("what they give", "City Anzahl / Berlin|2 / 1", Given(query.Steps[^1]));
        using (var again = Workbook.Open(book.ToArray()))
            Is("in the file", $"{query.Formula} / {Given(query.Steps[^1])}", $"{again.Queries["Orders"]!.Formula} / {Given(again.Queries["Orders"]!.Steps[^1])}");
        editor.Step = query.Steps["Präfix eingefügt"];
        Is("the month in German, the number with a comma", "März Nr. 1,5", string.Join(' ', editor.Look().Rows[0].TakeLast(2).Select(c => c.Text)));

        using var other = Workbook.Create(["Data"]);
        other.Culture = Culture.DeDE;
        var plain = other.Queries.Add("Zahl", "{1, 2}");
        plain.Edit().ConvertToTable();
        Is("a formula without steps becomes the first", "let\r\n    Quelle = {1, 2},\r\n    #\"In Tabelle konvertiert\" = Table.FromList(Quelle, Splitter.SplitByNothing(), null, null, ExtraValues.Error)\r\nin\r\n    #\"In Tabelle konvertiert\"", plain.Formula);
    }

    void Joining()
    {
        using var book = Book(out var query);
        var editor = query.Edit();
        editor.RenameColumn("Name", "Item");
        editor.RenameColumn("City", "Town");
        Is("two columns renamed are one step", """Table.RenameColumns(Source,{{"Name", "Item"}, {"City", "Town"}})""", query.Steps[^1].Formula);
        editor.FilterValues("Town", "Berlin");
        editor.Filter("Count", StepCondition.Greater(3));
        editor.FilterValues("Item", "Pens blue", "Ink");
        Is("filters of several columns are one step", """Table.SelectRows(#"Renamed Columns", each ([Town] = "Berlin") and ([Count] > 3) and ([Item] = "Pens blue" or [Item] = "Ink"))""", query.Steps[^1].Formula);
        editor.Filter("Count", StepCondition.Less(9));
        Is("one more of the same column is a new one", "Filtered Rows1 2", $"{query.Steps[^1].Name} {editor.Look().Rows.Count}");
        editor.Sort("Town");
        editor.Sort("Price", descending: true);
        Is("two sorts are one step", """Table.Sort(#"Filtered Rows1",{{"Town", Order.Ascending}, {"Price", Order.Descending}})""", query.Steps[^1].Formula);
        editor.ChangeType(QueryColumnType.Text, "Count");
        editor.ChangeType(QueryColumnType.Currency, "Price");
        editor.ChangeType(QueryColumnType.Number, "Count");
        Is("types too, the last counting", """Table.TransformColumnTypes(#"Sorted Rows",{{"Count", type number}, {"Price", Currency.Type}})""", query.Steps[^1].Formula);
        editor.RemoveColumns("At");
        editor.RemoveColumns("Note");
        editor.ChangeType(QueryColumnType.WholeNumber, "Count");
        Is("names get numbers", "Source, Renamed Columns, Filtered Rows, Filtered Rows1, Sorted Rows, Changed Type, Removed Columns, Removed Columns1, Changed Type1", string.Join(", ", query.Steps.Select(s => s.Name)));
        Is("what all of them give", "Item Town Count Price Day / Pens blue|Berlin|5|1.50|3/14/2026 / Pens blue|Berlin|5|1.50|3/14/2026 / 2", Given(query.Steps[^1]));
    }

    void Middle()
    {
        using var book = Book(out var query);
        var editor = query.Edit();
        editor.RemoveColumns("Note");
        editor.Filter("Count", StepCondition.Greater(1));
        editor.Step = query.Steps["Removed Columns"];
        editor.AddIndexColumn(1);
        Is("a step in the middle", "Source, Removed Columns, Added Index, Filtered Rows", string.Join(", ", query.Steps.Select(s => s.Name)));
        Is("what followed works on it", """Table.SelectRows(#"Added Index", each [Count] > 1)""", query.Steps[^1].Formula);
        Is("the new one is chosen", "Added Index", editor.Step!.Name);
        editor.AddCustomColumn("Twice", "[Index] * 2");
        Is("the next stands behind it", """Table.SelectRows(#"Added Custom", each [Count] > 1)""", query.Steps[^1].Formula);
        query.Steps["Added Index"]!.Name = "Numbers";
        Is("another name", """Table.AddColumn(Numbers, "Twice", each [Index] * 2)""", query.Steps["Added Custom"]!.Formula);
        query.Steps["Filtered Rows"]!.Index = 1;
        Is("moved to the front", """Source, Filtered Rows, Removed Columns, Numbers, Added Custom | Table.SelectRows(Source, each [Count] > 1) | Table.RemoveColumns(#"Filtered Rows",{"Note"})""",
            $"{string.Join(", ", query.Steps.Select(s => s.Name))} | {query.Steps[1].Formula} | {query.Steps[2].Formula}");
        query.Steps["Removed Columns"]!.Delete();
        Is("taken out", """Table.AddIndexColumn(#"Filtered Rows", "Index", 1, 1, Int64.Type)""", query.Steps["Numbers"]!.Formula);
        Is("all of it works", "Name City Count Price Day At Note Index Twice / 4", Given(query.Steps[^1], 0));

        editor.Step = query.Steps["Numbers"];
        var first = editor.ExtractPrevious("Base");
        Is("the steps before make a query", "Source, Filtered Rows / Source, Numbers, Added Custom / Base", $"{string.Join(", ", first.Steps.Select(s => s.Name))} / {string.Join(", ", query.Steps.Select(s => s.Name))} / {query.Steps[0].Formula}");
        Is("which gives the same", "Name City Count Price Day At Note Index Twice / 4", Given(query.Steps[^1], 0));
        editor.DeleteUntilEnd();
        Is("gone until the end", "let\r\n    Source = Base\r\nin\r\n    Source", query.Formula);
        Refused<InvalidOperationException>("the first step stays", editor.DeleteUntilEnd);
        Refused<InvalidOperationException>("nothing before the first", () => editor.ExtractPrevious("More"));

        // Undone step by step.
        var before = query.Formula;
        book.History.Clear();
        book.History.Begin("first");
        editor.RemoveTopRows(1);
        book.History.Begin("second");
        editor.RemoveTopRows(1);
        Is("two steps", 3, query.Steps.Count);
        book.History.Undo();
        Is("one undone", 2, query.Steps.Count);
        book.History.Undo();
        Is("both", before, query.Formula);
        book.History.Redo();
        Is("done again", "Removed Top Rows", query.Steps[^1].Name);
    }

    void Types()
    {
        string Of(string values, string type = "any")
        {
            using var book = Book(out var query, $$"""#table(type table [a = {{type}}], { {{string.Join(", ", values.Split(';').Select(v => $"{{{v.Trim()}}}"))}} })""");
            var step = query.Edit().DetectTypes();
            return step.Formula["""Table.TransformColumnTypes(Source,{{"a", """.Length..^3];
        }
        Is("whole numbers", "Int64.Type", Of("1; 2; null"));
        Is("decimals", "type number", Of("1; 2.5"));
        Is("texts", "type text", Of("\"a\"; \"1\""));
        Is("dates", "type date", Of("#date(2026, 1, 1)"));
        Is("dates and times", "type datetime", Of("#datetime(2026, 1, 1, 0, 0, 0)"));
        Is("logical values", "type logical", Of("true; false"));
        Is("lengths of time", "type duration", Of("#duration(1, 0, 0, 0)"));
        Is("times", "type time", Of("#time(1, 0, 0)"));
        Is("of several sorts", "type any", Of("1; \"a\""));
        Is("nothing", "type any", Of("null"));
        Is("texts that are whole numbers", "Int64.Type", Of("\"1\"; \"20\"; \"\"", "text"));
        Is("that are decimals", "type number", Of("\"1\"; \"2.50\"", "text"));
        Is("that are dates", "type date", Of("\"3/14/2026\"; \"12/1/2026\"", "text"));
        Is("that are moments", "type datetime", Of("\"3/14/2026 13:05\"; \"12/1/2026\"", "text"));
        Is("that are times", "type time", Of("\"13:05\"; \"9:00:10\"", "text"));
        Is("that are percentages", "Percentage.Type", Of("\"5%\"; \"7.5 %\"", "text"));
        Is("that are money", "Currency.Type", Of("\"$5\"; \"$7.50\"", "text"));
        Is("that are logical", "type logical", Of("\"TRUE\"; \"false\"", "text"));
        Is("that are nothing of it", "type text", Of("\"1\"; \"3/14/2026\"", "text"));
        Is("a type with a name stays", "Currency.Type", Of("1; 2", "Currency.Type"));
        using var book = Book(out var query, "Table.FromColumns({List.Repeat({1}, 200) & {1.5}, List.Repeat({1}, 199) & {1.5}})");
        Is("two hundred rows are looked at", """{{"Column1", Int64.Type}, {"Column2", type number}}""", query.Edit().DetectTypes().Formula[34..^1]);
        using var other = Book(out var headed, """#table(1, {{"n"}, {"1"}, {"2"}})""");
        Is("names in the first row, and their types", """Changed Type / Source, Promoted Headers, Changed Type / Table.TransformColumnTypes(#"Promoted Headers",{{"n", Int64.Type}})""",
            $"{headed.Edit().PromoteHeaders().Name} / {string.Join(", ", headed.Steps.Select(s => s.Name))} / {headed.Steps[^1].Formula}");
        using var split = Book(out var parted, """#table(type table [a = text], {{"x 1"}, {"y 2"}})""");
        Is("parts get types", """Changed Type / Table.TransformColumnTypes(#"Split Column by Delimiter",{{"a.1", type text}, {"a.2", Int64.Type}})""", $"{parted.Edit().SplitByDelimiter("a", " ").Name} / {parted.Steps[^1].Formula}");
    }

    void Tables()
    {
        using var book = Book(out var query);
        var towns = book.Queries.Add("Towns 2", """#table(type table [Town = text, Land = text, People = number], {{"Berlin", "D", 3.7}, {"Paris", "F", 2.1}, {"Paris", "USA", 0.02}})""");
        var editor = query.Edit();
        editor.ChooseColumns("City", "Count");
        editor.RemoveDuplicates();
        editor.MergeQuery(towns, ["City"], ["Town"]);
        Is("queries merged", """Merged Queries / Table.NestedJoin(#"Removed Duplicates", {"City"}, #"Towns 2", {"Town"}, "Towns 2", JoinKind.LeftOuter)""", $"{editor.Step!.Name} / {editor.Step.Formula}");
        editor.ExpandColumn("Towns 2");
        Is("all columns of it", """Expanded Towns 2 / Table.ExpandTableColumn(#"Merged Queries", "Towns 2", {"Town", "Land", "People"}, {"Towns 2.Town", "Towns 2.Land", "Towns 2.People"})""", $"{editor.Step.Name} / {editor.Step.Formula}");
        Is("what it gives", "City Count Towns 2.Town Towns 2.Land Towns 2.People / Berlin|5|Berlin|D|3.7 / Paris|2|Paris|F|2.1 / 5", Given(editor.Step));
        editor.Step.Delete();
        editor.Step = null;
        editor.ExpandColumn("Towns 2", ["Land"], prefix: false);
        Is("one of them, without the name before it", """Table.ExpandTableColumn(#"Merged Queries", "Towns 2", {"Land"}, {"Land"})""", query.Steps[^1].Formula);
        query.Steps[^1].Delete();
        editor.Step = null;
        editor.AggregateColumn("Towns 2", ("People", ColumnStatistic.Sum, null), ("Land", ColumnStatistic.Count, "Lands"));
        Is("worked out of the tables", """Aggregated Towns 2 / Table.AggregateTableColumn(#"Merged Queries", "Towns 2", {{"People", List.Sum, "Sum of Towns 2.People"}, {"Land", List.NonNullCount, "Lands"}})""", $"{query.Steps[^1].Name} / {query.Steps[^1].Formula}");
        Is("what they give", "City Count Sum of Towns 2.People Lands / Berlin|5|3.7|1 / Paris|2|2.12|2 / 4", Given(query.Steps[^1]));
        Refused<InvalidOperationException>("a query that uses this one", () =>
        {
            towns.Formula = "Orders";
            query.Edit().AppendQueries(towns);
        });
        var more = book.Queries.Add("More", "#table({\"City\"}, {{\"Oslo\"}})");
        query.Edit().AppendQueries(more, query);
        Is("rows of others beneath", """Appended Query / Table.Combine({#"Aggregated Towns 2", More, #"Aggregated Towns 2"})""", $"{query.Steps[^1].Name} / {query.Steps[^1].Formula}");
        var twice = book.Queries.Add("Twice", "(n) => n * 2");
        more.Formula = "let Source = Table.FromRecords({[a = 1, r = [x = 1, y = 2], l = {1, 2}], [a = 2, r = [x = 3, z = 4], l = {}]}) in Source";
        editor = more.Edit();
        Is("a function for each row", """Table.AddColumn(Source, "Twice", each Twice([a])) / 2""", $"{editor.InvokeFunction(twice, null, QueryEditor.FieldOf("a")).Formula} / {editor.Look().Rows[0][^1]}");
        Is("the fields of records", """Table.ExpandRecordColumn(#"Invoked Custom Function", "r", {"x", "y", "z"}, {"r.x", "r.y", "r.z"})""", editor.ExpandColumn("r").Formula);
        Is("the items of lists", """Table.ExpandListColumn(#"Expanded r", "l") / a r.x r.y r.z l Twice / 1|1|2|null|1|2 / 1|1|2|null|2|2 / 3""", $"{editor.ExpandColumn("l").Formula} / {Given(editor.Step!)}");
        more.Formula = "let Source = [a = {1, 2}, b = #table({\"c\"}, {{5}})] in Source";
        editor = more.Edit();
        editor.ConvertToTable();
        editor.DrillInto(1, "Value");
        Is("a record to a table and into a cell", """Source, Converted to Table, Value / Record.ToTable(Source) / #"Converted to Table"{1}[Value] / c / 5 / 1""", $"{string.Join(", ", more.Steps.Select(s => s.Name))} / {more.Steps[1].Formula} / {more.Steps[2].Formula} / {Given(more.Steps[2])}");
        more.Formula = "let Source = {5, 6} in Source";
        Is("an item of a list", "Source1 Source{1} 6", $"{more.Edit().DrillInto(1).Name} {more.Steps[1].Formula} {Given(more.Steps[1])}");
        Is("a value to a table", "#table(1, {{Source1}}) / Column1 / 6 / 1", $"{more.Edit().ConvertToTable().Formula} / {Given(more.Steps[^1])}");
        more.Formula = "let Source = #table({\"a\"}, {{{1, \"b\"}}}) in Source";
        Is("the items of a list in one text", """Table.TransformColumns(Source, {"a", each Text.Combine(List.Transform(_, Text.From), "; "), type text}) / a / 1; b / 1""", $"{more.Edit().ExtractValues("a", "; ").Formula} / {Given(more.Steps[^1])}");
        Is("a step of one's own", "Custom Source{0}[a]", $"{more.Edit(more.Steps[0]).AddStep("Source{0}[a]").Name} {more.Steps[1].Formula}");
    }

    void Refusals()
    {
        using var book = Book(out var query);
        var editor = query.Edit();
        var before = query.Formula;
        Refused<InvalidOperationException>("a column there is none", () => editor.RemoveColumns("None"));
        Refused<InvalidOperationException>("no column", () => editor.RemoveColumns());
        Refused<InvalidOperationException>("a column twice", () => editor.RemoveColumns("Name", "Name"));
        Refused<InvalidOperationException>("a name that is taken", () => editor.RenameColumn("Name", "City"));
        Refused<InvalidOperationException>("a new column with one", () => editor.AddCustomColumn("City", "1"));
        Refused<InvalidOperationException>("a formula that is none", () => editor.AddCustomColumn("New", "1 +"));
        Refused<InvalidOperationException>("a value that is none", () => StepValue.Expression("1, 2"));
        Refused<ArgumentOutOfRangeException>("fewer than no rows", () => editor.KeepTopRows(-1));
        Refused<InvalidOperationException>("a region there is none", () => editor.ChangeTypeWithLocale(QueryColumnType.Date, "xx-YY-ZZ", "Name"));
        Refused<InvalidOperationException>("lists of a column without", () => editor.ExpandColumn("Name"));
        Refused<InvalidOperationException>("a table of a table", () => editor.ConvertToTable());
        Refused<InvalidOperationException>("positions that fall", () => editor.SplitByPositions("Name", 3, 1));
        Refused<InvalidOperationException>("a group with two columns of a name", () => editor.GroupBy(["City"], StepAggregate.CountRows("City")));
        Is("nothing changed", before, query.Formula);
        query.Formula = "let Source = File.Contents(\"C:\\none\"), Data = Csv.Document(Source) in Data";
        Is("a step that cannot be evaluated is written to all the same", """Table.RemoveColumns(Data,{"a"})""", query.Edit().RemoveColumns("a").Formula);
        Refused<InvalidOperationException>("but not where its columns are needed", () => query.Edit().MoveColumns(0, "a"));
        query.Formula = "let a = ";
        Refused<InvalidOperationException>("a formula that is none", () => query.Edit().CountRows());
        Refused<ArgumentException>("a step of another query", () => query.Edit(book.Queries.Add("Other", "let a = 1 in a").Steps[0]));
    }

    void Begin()
    {
        using var book = Workbook.Create(["Data"]);
        var sheet = book.Sheets[0];
        foreach (var (row, (name, count, day)) in new (string, double, string)[] { ("Pens", 5, "3/14/2026"), ("Ink", 2, "12/31/2025") }.Index())
        {
            sheet.SetValue(row + 1, 0, name);
            sheet.SetValue(row + 1, 1, count);
            sheet.Enter(row + 1, 2, day);
        }
        foreach (var (column, name) in new[] { "Item", "Count", "Day" }.Index())
            sheet.SetValue(0, column, name);
        book.Names.Set("Cells", "Data!$A$1:$C$3");
        var table = sheet.AddTable("A1:C3", "Orders");
        var query = book.Queries.AddFromTable(table);
        Is("of a table", """Orders let Source = Excel.CurrentWorkbook(){[Name="Orders"]}[Content], #"Changed Type" = Table.TransformColumnTypes(Source,{{"Item", type text}, {"Count", Int64.Type}, {"Day", type datetime}}) in #"Changed Type" """, $"{query.Name} {Flat(query)} ");
        Is("again", "Orders (2)", book.Queries.AddFromTable(table).Name);
        query = book.Queries.AddFromName("Cells");
        Is("of a name", """Cells let Source = Excel.CurrentWorkbook(){[Name="Cells"]}[Content], #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]), #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"Item", type text}, {"Count", Int64.Type}, {"Day", type datetime}}) in #"Changed Type" """, $"{query.Name} {Flat(query)} ");
        Is("a reference", "Cells (2) let Source = Cells in Source", $"{book.Queries.AddReference(query).Name} {Flat(book.Queries["Cells (2)"]!)}");
        Is("a copy", true, book.Queries.Duplicate(query) is { Name: "Cells (3)" } copy && copy.Formula == query.Formula);
        Refused<InvalidOperationException>("a name there is none", () => book.Queries.AddFromName("None"));

        var loop = new WaitingSteps.Loop();
        var source = new Files(loop);
        book.Connections.Sources.Add(source);
        source.All[@"C:\in\a.b.csv"] = Encoding.UTF8.GetBytes("Item;Count;Price\r\nPens;5;1.50\r\nInk;2;7\r\n");
        query = loop.Run(() => book.Queries.AddFromTextAsync(@"C:\in\a.b.csv"));
        Is("of a file", """a b let Source = Csv.Document(File.Contents("C:\in\a.b.csv"),[Delimiter=";", Columns=3, Encoding=65001, QuoteStyle=QuoteStyle.None]), #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]), #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"Item", type text}, {"Count", Int64.Type}, {"Price", type number}}) in #"Changed Type" """,
            $"{query.Name} {Flat(query)} ");
        source.All[@"C:\in\b.txt"] = [.. "1\t"u8, 0xFC, .. "\r\n2\ty\r\n"u8];
        query = loop.Run(() => book.Queries.AddFromTextAsync(@"C:\in\b.txt"));
        Is("without names, in Latin letters", """let Source = Csv.Document(File.Contents("C:\in\b.txt"),[Delimiter="#(tab)", Columns=2, Encoding=1252, QuoteStyle=QuoteStyle.None]), #"Changed Type" = Table.TransformColumnTypes(Source,{{"Column1", Int64.Type}, {"Column2", type text}}) in #"Changed Type" """, Flat(query) + " ");
        using (var other = Workbook.Create(["My Sheet"]))
        {
            other.Sheets[0].SetValue(0, 0, "n");
            other.Sheets[0].SetValue(1, 0, 1.5);
            other.Sheets[0].SetValue(0, 2, "t");
            other.Sheets[0].SetValue(1, 2, "x");
            other.Sheets[0].AddTable("C1:C2", "Words");
            source.All[@"C:\in\c.xlsx"] = other.ToArray();
        }
        query = loop.Run(() => book.Queries.AddFromWorkbookAsync(@"C:\in\c.xlsx", "My Sheet"));
        Is("of a sheet of another workbook", """My Sheet let Source = Excel.Workbook(File.Contents("C:\in\c.xlsx"), null, true), #"My Sheet_Sheet" = Source{[Item="My Sheet",Kind="Sheet"]}[Data], #"Promoted Headers" = Table.PromoteHeaders(#"My Sheet_Sheet", [PromoteAllScalars=true]), #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"n", type number}, {"Column2", type any}, {"t", type text}}) in #"Changed Type" """,
            $"{query.Name} {Flat(query)} ");
        query = loop.Run(() => book.Queries.AddFromWorkbookAsync(@"C:\in\c.xlsx", "Words", "Table"));
        Is("of a table of it", """let Source = Excel.Workbook(File.Contents("C:\in\c.xlsx"), null, true), Words_Table = Source{[Item="Words",Kind="Table"]}[Data], #"Changed Type" = Table.TransformColumnTypes(Words_Table,{{"t", type text}}) in #"Changed Type" """, Flat(query) + " ");
        query = loop.Run(() => book.Queries.AddFromWorkbookAsync(@"C:\in\c.xlsx", null));
        var list = loop.Run(() => query.PreviewAsync());
        Is("the list of what is in it", "c 2 My Sheet Words Source{[Item=\"Words\",Kind=\"Table\"]}[Data]", $"{query.Name} {list.Rows.Count} {string.Join(' ', list.Rows.Select(r => r[0].Text))} {list.Link(1, 1)}");
        Is("a click there writes the same step", "Words_Table", loop.Run(async () =>
        {
            var editor = query.Edit();
            await editor.LookAsync();
            return editor.DrillInto(1, "Data").Name;
        }));
        source.All[@"C:\in\d.pdf"] = File.ReadAllBytes(Path.Combine(Mashup.MashupFiles.Folder, "tables.pdf"));
        query = loop.Run(() => book.Queries.AddFromPdfAsync(@"C:\in\d.pdf", "Table001"));
        Is("of a table of a PDF", """Table001 let Source = Pdf.Tables(File.Contents("C:\in\d.pdf"), [Implementation="1.3"]), Table001 = Source{[Id="Table001"]}[Data], #"Promoted Headers" = Table.PromoteHeaders(Table001, [PromoteAllScalars=true]), #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"Name", type text}, {"City", type text}, {"Amount", Int64.Type}}) in #"Changed Type" """,
            $"{query.Name} {Flat(query)} ");
        query = loop.Run(() => book.Queries.AddFromPdfAsync(@"C:\in\d.pdf", null));
        list = loop.Run(() => query.PreviewAsync());
        Is("the list of its pages and tables", "d Page001 Table001 Source{[Id=\"Table001\"]}[Data]", $"{query.Name} {string.Join(' ', list.Rows.Take(2).Select(r => r[0].Text))} {list.Link(1, 3)}");
        Is("of a folder", """in let Source = Folder.Files("C:\in") in Source""", $"{book.Queries.AddFromFolder(@"C:\in").Name} {Flat(book.Queries["in"]!)}");
        query = book.Queries.AddFromValues(["Name", "How many"], [["Pens", "5"], ["\"Ink\" ä", null]]);
        Is("of values", "Table Pens|5 \"Ink\" ä|null Int64.Type", $"{query.Name} {Cells(query)} {(query.Formula.Contains("{\"How many\", Int64.Type}", StringComparison.Ordinal) ? "Int64.Type" : "")}");
        Is("which stand in its formula", true, query.Formula.Contains("let _t = ((type nullable text) meta [Serialized.Text = true]) in type table [Name = _t, #\"How many\" = _t])", StringComparison.Ordinal));
        Refused<ArgumentException>("rows of another length", () => book.Queries.AddFromValues(["a"], [["1", "2"]]));

        // The files of a folder in one table.
        var host = new Folder(book);
        book.Queries.Host = host;
        host.All[@"C:\in\files\a.csv"] = "Item;Count\r\nPens;5\r\nInk;2\r\n"u8.ToArray();
        host.All[@"C:\in\files\b.csv"] = "Item;Count\r\nCups;7\r\n"u8.ToArray();
        query = book.Queries.AddFromFiles(@"C:\in\files");
        Is("of the files of a folder", "files a.csv|Pens|5 a.csv|Ink|2 b.csv|Cups|7", $"{query.Name} {Cells(query)}");
        Is("its steps", """Source, Filtered Hidden Files1, Invoke Custom Function1, Renamed Columns1, Removed Other Columns1, Expanded Table Column1, Changed Type""", string.Join(", ", query.Steps.Select(s => s.Name)));
        Is("what helps it", "Sample File, Parameter1, Transform Sample File, Transform File", string.Join(", ", book.Queries.Skip(book.Queries.Count - 4).Select(q => q.Name)));
        Is("in groups", "Transform File from files: Transform Sample File; Helper Queries: Sample File, Parameter1, Transform File", string.Join("; ", book.Queries.Groups.Select(g => $"{g.Name}: {string.Join(", ", g.Queries.Select(q => q.Name))}")));
        Is("the example", """let Source = Csv.Document(Parameter1,[Delimiter=";", Columns=2, Encoding=65001, QuoteStyle=QuoteStyle.None]), #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]) in #"Promoted Headers" """, Flat(book.Queries["Transform Sample File"]!) + " ");
        var before = book.Queries.Count;
        host.All.Clear();
        host.All[@"C:\in\files\x.pdf"] = File.ReadAllBytes(Path.Combine(Mashup.MashupFiles.Folder, "tables.pdf"));
        query = book.Queries.AddFromFiles(@"C:\in\files", null, "Papers");
        Is("of PDFs", "x.pdf|Anna|Berlin|12 x.pdf|Bert|Hamburg|345 x.pdf|Carla|Munich|6", Cells(query));
        Is("with a parameter of its own", "Sample File (2), Parameter2, Transform Sample File (2), Transform File (2)", string.Join(", ", book.Queries.Skip(book.Queries.Count - 4).Select(q => q.Name)));
        host.All.Clear();
        Refused<InvalidOperationException>("an empty folder", () => book.Queries.AddFromFiles(@"C:\in\files"));
        Is("leaves nothing behind", before + 5, book.Queries.Count);
        book.Queries.Host = null;

        // Texts that are only alike.
        var left = book.Queries.AddFromValues(["Fruit"], [["Apple"], ["aple"], ["Pear"], ["Plum"]], "Left");
        var right = book.Queries.AddFromValues(["Name", "Price"], [["apple", "1"], ["pear", "2"]], "Right");
        var fuzzy = left.Edit();
        fuzzy.Look();
        fuzzy.MergeQuery(right, ["Fruit"], ["Name"], fuzzy: new() { Threshold = 0.6 });
        Is("merged by likeness", """Table.FuzzyNestedJoin(#"Changed Type", {"Fruit"}, Right, {"Name"}, "Right", JoinKind.LeftOuter, [IgnoreCase=true, IgnoreSpace=true, Threshold=0.6])""", fuzzy.Step!.Formula);
        fuzzy.Look();
        fuzzy.ExpandColumn("Right", ["Price"]);
        Is("what it finds", "Apple|1 aple|1 Pear|2 Plum|null", Cells(left));
        fuzzy = book.Queries.AddReference(right, "Groups").Edit();
        fuzzy.Look();
        fuzzy.GroupBy(["Name"], new FuzzyMatching { CombinesParts = false }, StepAggregate.CountRows("Count"));
        Is("grouped by likeness", """Table.FuzzyGroup(Source, {"Name"}, {{"Count", each Table.RowCount(_), Int64.Type}}, [IgnoreCase=true, IgnoreSpace=false])""", fuzzy.Step!.Formula);
        fuzzy.Look();
        fuzzy.AddClusterColumn("Name");
        Is("clusters", "apple|1|apple pear|1|pear", Cells(fuzzy.Query));

        Refused<InvalidOperationException>("a file nobody gives", () => loop.Run(() => book.Queries.AddFromTextAsync(@"C:\none.csv")));
        Is("nothing ran on another thread", false, source.IsElsewhere);

        static string Flat(Query query) => string.Join(' ', query.Formula.Split("\r\n").Select(l => l.Trim()));
    }

    static string Cells(Query query) => query.Preview() is { Error: null } table ? string.Join(' ', table.Rows.Select(r => string.Join('|', r.Select(c => c.Text)))) : query.Preview().Error!.ToString();

    /// <summary>A folder of files that are there at once.</summary>
    sealed class Folder(Workbook book) : QueryHost(book)
    {
        public SortedDictionary<string, byte[]> All { get; } = new(StringComparer.Ordinal);

        public override ValueTask<byte[]> ReadFile(string path, CancellationToken cancel) => new(All[path]);

        public override ValueTask<IReadOnlyList<FreeSlate.Mashup.MashupFile>> ReadFolder(string path, CancellationToken cancel) =>
            new([.. All.Where(f => f.Key.StartsWith(path + "\\", StringComparison.Ordinal)).Select(f => new FreeSlate.Mashup.MashupFile(f.Key) { Size = f.Value.Length })]);
    }

    /// <summary>Files that come late.</summary>
    sealed class Files(WaitingSteps.Loop loop) : IConnectionSource
    {
        public Dictionary<string, byte[]> All { get; } = [];
        public bool IsElsewhere { get; private set; }

        public ValueTask<SourceTable?> Read(ConnectionRequest request, CancellationToken cancel) => new((SourceTable?)null);

        public async ValueTask<byte[]?> Fetch(ConnectionRequest request, CancellationToken cancel)
        {
            var coming = new TaskCompletionSource();
            loop.Later(coming.SetResult);
            await coming.Task;
            IsElsewhere |= !loop.IsHere;
            return All.GetValueOrDefault(request.ConnectionString);
        }
    }
}
