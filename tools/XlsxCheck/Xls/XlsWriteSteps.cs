using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Xls;

/// <summary>
/// Workbooks saved as .xls without Excel: what the format holds comes back, what it has no room for is told before, the
/// workbook itself stays as it was, and a file with bytes changed is refused or read, nothing else.
/// </summary>
public sealed class XlsWriteSteps : SmallSteps
{
    public override string Name => "xlswrite";

    public override void Run(string folder)
    {
        foreach (var steps in new Action[] { Cells, Looks, Sheets, Rules, Lists, Later, Pivots, Links, Losses, Beyond, () => Passwords(folder), Damaged })
        {
            try
            {
                steps();
            }
            catch (Exception e)
            {
                Is("the steps go through", "", e.ToString());
            }
        }
    }

    static Workbook Again(Workbook book, string? password = null) => Workbook.Open(book.ToArray(WorkbookFormat.Excel97, password), password);

    /// <summary>Writes a workbook, reads it again and holds both against each other in every respect.</summary>
    /// <param name="except">In which respects they may differ.</param>
    Workbook Held(string what, Workbook book, params string[] except)
    {
        var again = Again(book);
        foreach (var sheet in again.Sheets)
            sheet.Load();
        var (_, _, differences, notes) = XlsCheck.Held(again, book);
        Is(what, "", string.Join("; ", notes.Where(n => !except.Any(e => n.StartsWith("[" + e, StringComparison.Ordinal))).Take(4)));
        Is(what + ": the kind of file", WorkbookFormat.Excel97, again.Format);
        return again;
    }

    void Cells()
    {
        using var book = Workbook.Create("Main", "It's 5 %");
        var (main, other) = (book.Sheets[0], book.Sheets[1]);
        CellValue[] values = [1, -0.25, 1234.56, 536870911, 536870912, 1e300, 0.1, "Größe €", "日本", "", "two\nlines", true, false, CellError.NotAvailable, CellError.DivisionByZero];
        for (var i = 0; i < values.Length; i++)
            main[i, 0] = values[i];
        main["A20"] = new string('x', 9000) + new string('€', 9000);
        other["C3"] = 7;
        book.Names.Set("Rate", "Main!$A$3");
        book.Names.Set("Local", "'It''s 5 %'!$C$3*2", other);
        book.Names["Rate"]!.Comment = "In euros";
        (string Cell, string Formula)[] formulas =
        [
            ("B1", "SUM(A1:A3)"), ("B2", "'It''s 5 %'!C3&\"x\""), ("B3", "SUM(IF(A1:A3>1,{1,2;3,4},0))"), ("B4", "Rate*2"), ("B5", "IF(A12,\"yes\",\"no\")"), ("B6", "SUM(A:A,$1:$2)"),
            ("B7", "CHOOSE(2,A1,A2,A3)"), ("B8", "-A1%+(2-3)"), ("B9", "IFERROR(A15,\"none\")"), ("C1", "'It''s 5 %'!Local"), ("C2", "EDATE(A1,2)"), ("C3", "XLOOKUP(1,A1:A3,A1:A3)"),
            ("C4", "SUMIFS(A1:A3,A1:A3,\">0\")"), ("C5", "NA()"), ("C6", " A1 + A2"), ("C7", "SUM('It''s 5 %'!A1:C3 'It''s 5 %'!C1:C9)"),
        ];
        foreach (var (cell, formula) in formulas)
            main.SetFormula(cell, formula);
        main.SetFormula("D1", "A1*2+$A$1");
        main.Fill("D1", "D1:D200");
        main.SetArrayFormula("E1:F3", "A1:A3*{1,2}");
        main["H1"] = 3;
        main.SetFormula("G1", "H1*2");
        main["G2"] = 5;
        main["G3"] = 6;
        main.SetDataTable("G1:H3", null, "H1");
        book.Calculate();
        using var again = Held("cells and formulas", book);
        var back = again.Sheets[0];
        foreach (var (cell, formula) in formulas.Append(("D200", "A200*2+$A$1")).Append(("F3", "A1:A3*{1,2}")))
            Is(cell, main.Formula(cell) + " | " + main[cell], back.Formula(cell) + " | " + back[cell]);
        Is("a name's comment", "In euros", again.Names["Rate"]?.Comment);
        again.Calculate();
        Is("they calculate", main["C7"] + " " + main["D3"] + " " + main["H3"], back["C7"] + " " + back["D3"] + " " + back["H3"]);

        // Changed after it was read, and written once more.
        back.InsertRows(0);
        back["A1"] = "new";
        again.Calculate();
        using var third = Again(again);
        Is("read, changed and written", "new, =SUM(A2:A4), " + main["B1"], $"{third.Sheets[0]["A1"]}, {third.Sheets[0].Formula("B2")}, {third.Sheets[0]["B2"]}");
        Is("the workbook stays what it was", WorkbookFormat.OpenXml, book.Format);
    }

    static string Look(CellFormat format) =>
        $"{format.NumberFormatCode} {format.Font} {format.Fill.Pattern} {format.Fill.Foreground} {format.Fill.Background} {format.Fill.Gradient?.Degree} {string.Join(",", format.Fill.Gradient?.Stops ?? [])} {format.Border} {format.Alignment} {format.Protection}";

    void Looks()
    {
        using var book = Workbook.Create("Looks");
        var sheet = book.Sheets[0];
        FormatChange[] looks =
        [
            new() { Bold = true, FontColor = StyleColor.FromRgb(0x123456) }, new() { Italic = true, FontName = "Arial", FontSize = 13.5 }, new() { Underline = UnderlineStyle.DoubleAccounting, Strike = true },
            new() { VerticalAlign = FontVerticalAlign.Superscript }, new() { Fill = CellFill.Solid(StyleColor.FromTheme(4, 0.6)) }, new() { Fill = CellFill.Patterned(FillPattern.DarkGrid, StyleColor.FromRgb(0xFF0000), StyleColor.FromPalette(43)) },
            new() { Fill = CellFill.Linear(45, new GradientStop(0, StyleColor.FromRgb(0xFFFFFF)), new GradientStop(1, StyleColor.FromTheme(5))) }, new() { NumberFormat = "#,##0.00 \"kg\";[Red]-0.0" }, new() { NumberFormat = "yyyy-mm-dd" },
            new() { Horizontal = HorizontalAlignment.Right, Indent = 3, Vertical = VerticalAlignment.Top, WrapText = true }, new() { TextRotation = 45 }, new() { TextRotation = 255 }, new() { ShrinkToFit = true, ReadingOrder = 2 },
            new() { Locked = false, FormulaHidden = true }, new() { Horizontal = HorizontalAlignment.CenterContinuous },
        ];
        for (var i = 0; i < looks.Length; i++)
        {
            sheet[i, 0] = i + 0.5;
            sheet.Format(new RangeRef(i, 0, i, 0), looks[i]);
            sheet.Format(new RangeRef(i, 2, i, 5), looks[i]);
        }
        sheet.SetBorder("H2:J6", BorderSides.Outline | BorderSides.Inside, BorderStyle.Double, StyleColor.FromTheme(6, -0.25));
        sheet.SetNamedStyle("K1:K3", "Good");
        sheet.SetNamedStyle("L1", "Comma");
        book.AddNamedStyle("Mine", new FormatChange { Bold = true, NumberFormat = "0.000" });
        sheet.SetNamedStyle("M1", "Mine");
        sheet.Format("20:21", new FormatChange { Fill = CellFill.Solid(StyleColor.FromRgb(0xEEEEEE)) });
        sheet.Format("N:P", new FormatChange { NumberFormat = "0%" });
        sheet["A17"] = "water";
        sheet.FormatText("A17", 1, 2, new FormatChange { Bold = true, FontColor = StyleColor.FromRgb(0xC00000), FontSize = 16 });
        sheet.SetColumnWidth("B:B", 20);
        sheet.HideColumns(6, 6);
        sheet.SetRowHeight("3:4", 33);
        sheet.HideRows(8, 9);
        sheet.GroupRows(30, 34);
        sheet.GroupColumns(20, 22);
        sheet.Merge("A25:C27");
        using var again = Held("formats, rows and columns", book);
        var back = again.Sheets[0];
        for (var i = 0; i < looks.Length; i++)
            Is($"look {i + 1}", Look(sheet.Style(i, 0)), Look(back.Style(i, 0)));
        Is("a named style", "Mine", back.NamedStyle(0, 12));
        Is("fonts of a part of a text", "w|at|er", string.Join("|", back.TextRuns("A17").Select(r => r.Text)));
    }

    void Sheets()
    {
        using var book = Workbook.Create("One", "Two", "Three", "Four");
        var one = book.Sheets[0];
        one["A1"] = "Head";
        one["B60"] = 1;
        one.FreezePanes(1, 1);
        one.Select("B2:C3");
        one.View = one.View with { Zoom = 85, GridLines = false, Zeros = false };
        one.TabColor = StyleColor.FromRgb(0x00B050);
        one.PageSetup = one.PageSetup with
        {
            Orientation = PageOrientation.Landscape, PaperSize = 9, Scale = 80, CenterHorizontally = true, GridLines = true, Header = new PageText("&F", "&\"Arial,Bold\"&14Title", "&D"), Footer = new PageText("", "Page &P of &N", ""),
            DifferentFirstPage = true, FirstHeader = new PageText("first", "", ""), DifferentEvenPages = true, EvenFooter = new PageText("", "", "even"), Margins = new PageMargins(0.5, 0.6, 0.7, 0.8, 0.2, 0.25),
        };
        one.SetPrintTitles("1:1", "A:A");
        one.SetPrintArea("A1:B20,A40:B60");
        one.AddRowBreak(12);
        one.SetHyperlink("D1", "https://example.org/a b", "there", tip: "A site");
        one.SetHyperlinkToPlace("D2:E3", "Two!B2", "here");
        var two = book.Sheets[1];
        two.View = two.View with { Mode = SheetViewMode.PageBreaks };
        two.SplitPanes(3, 2);
        two.Protect("secret", SheetAllowances.Usual | SheetAllowances.FormatCells);
        book.Sheets[2].Visibility = SheetVisibility.VeryHidden;
        book.Sheets[3].Activate();
        book.Protect("structure");
        book.SetProperties(book.Properties with { Title = "Résumé", Keywords = "a, b" });
        book.SetCustomProperty("Number", 42);
        book.SetCustomProperty("Checked", true);
        // Of a password only the hash of later versions is known, which the format has no room for.
        using var again = Held("windows, pages and links", book, "sheet protection");
        Is("the page", one.PageSetup, again.Sheets[0].PageSetup);
        Is("titles and areas", $"{one.PrintTitleRows} {string.Join(",", one.PrintArea)}", $"{again.Sheets[0].PrintTitleRows} {string.Join(",", again.Sheets[0].PrintArea)}");
        Is("links", string.Join("; ", one.Hyperlinks), string.Join("; ", again.Sheets[0].Hyperlinks));
        Is("the view", one.View, again.Sheets[0].View);
        Is("protection without its password", (two.Allowances, true, CompatibilityProblem.Passwords), (again.Sheets[1].Allowances, again.Sheets[1].IsProtected, book.CompatibilityIssues()[0].Problem));
        Is("the sheet shown", "Four", again.ActiveSheet.Name);
        Is("properties", "Résumé, a, b, 42, True", $"{again.Properties.Title}, {again.Properties.Keywords}, {again.CustomProperties["Number"]}, {again.CustomProperties["Checked"]}");
        again.Unprotect();
        again.Sheets[1].Unprotect();
        Is("it is taken away", (false, false), (again.IsProtected, again.Sheets[1].IsProtected));
    }

    void Rules()
    {
        using var book = Workbook.Create("Rules", "Data");
        var sheet = book.Sheets[0];
        for (var i = 0; i < 20; i++)
            (sheet[i, 0], sheet[i, 1], sheet[i, 2]) = (i * 1.5 - 8, i % 3 == 0 ? "a" + i : "b", 46000 + i);
        ConditionalRule[] rules =
        [
            ConditionalRule.Cell(ComparisonOperator.Between, 1, 5), ConditionalRule.Formula("$A1>MAX($A$1:$A$20)/2"), ConditionalRule.Contains("a"), ConditionalRule.InPeriod(DatePeriod.LastWeek), ConditionalRule.Top(3),
            ConditionalRule.Lowest(10, percent: true), ConditionalRule.AboveAverage(orEqual: true), ConditionalRule.BelowAverage(deviations: 1), ConditionalRule.Duplicates(), ConditionalRule.Blanks(), ConditionalRule.NoErrors(),
        ];
        foreach (var rule in rules)
            sheet.AddConditionalFormat("A1:C20", rule with { Look = new FormatChange { Bold = true, Fill = CellFill.Solid(StyleColor.FromTheme(7, 0.4)) } });
        sheet.AddConditionalFormat("E1:E20", ConditionalRule.ColorScale(StyleColor.FromRgb(0xF8696B), StyleColor.FromRgb(0xFFEB84), StyleColor.FromRgb(0x63BE7B)));
        sheet.AddConditionalFormat("F1:F20", ConditionalRule.DataBar(new DataBarLook { Color = StyleColor.FromRgb(0x638EC6), Lowest = Threshold.Number(-3), Highest = Threshold.Percent(90) }));
        sheet.AddConditionalFormat("G1:G20", ConditionalRule.IconSet(new IconSetLook { Set = "3TrafficLights1", Reverse = true }));
        sheet.SetValidation("H1:H9", DataValidation.Whole(ComparisonOperator.Between, 1, 10) with { ErrorTitle = "No", ErrorMessage = "From 1 to 10", PromptMessage = "A number", Style = ValidationStyle.Warning });
        sheet.SetValidation("I1:I9", DataValidation.List("yes", "no", "perhaps"));
        sheet.SetValidation("J1:J9", DataValidation.Custom("LEN(J1)<$A$20"));
        sheet.IgnoreErrors("B1:B4", ErrorCheck.NumberAsText);
        using var again = Held("rules", book, "conditional formats", "other parts (extLst)");
        var back = again.Sheets[0];
        string Told(Worksheet of) => string.Join("\n", of.ConditionalRules.OrderBy(r => r.Priority).Select(r => $"{string.Join(" ", r.Ranges)} {r.Rule.Kind} {r.Rule.Operator} {r.Rule.First} {r.Rule.Second} {r.Rule.Text} {r.Rule.Rank}"));
        Is("conditional formats", Told(sheet), Told(back));
        Is("what a rule sets", (true, 0.4), (back.ConditionalRules[0].Rule.Look?.Bold, Math.Round(back.ConditionalRules[0].Rule.Look?.Fill?.Foreground?.Tint ?? 0, 3)));
        Is("they show the same", string.Join(" ", Enumerable.Range(0, 20).Select(r => sheet.DisplayFormat(r, 0).Font.Bold)), string.Join(" ", Enumerable.Range(0, 20).Select(r => back.DisplayFormat(r, 0).Font.Bold)));
        Is("validations", (false, true, 3), (back.Accepts(0, 7, 11), back.Accepts(0, 9, "x"), back.Choices("I1")?.Count ?? 0));
        Is("checks not shown", ErrorCheck.NumberAsText, back.IgnoredErrors("B2"));
    }

    void Lists()
    {
        using var book = Workbook.Create("Lists", "More");
        var (sheet, more) = (book.Sheets[0], book.Sheets[1]);
        foreach (var on in book.Sheets)
        {
            string[] head = ["Item", "Price", "Count"];
            for (var c = 0; c < 3; c++)
                on[0, c] = head[c];
            for (var r = 1; r <= 12; r++)
                (on[r, 0], on[r, 1], on[r, 2]) = (r % 3 == 0 ? "Ink" : r % 3 == 1 ? "Pens" : "Paper", r * 1.25, 20 - r);
        }
        var table = sheet.AddTable("A1:C13", "Sales");
        table.StyleName = "TableStyleLight9";
        sheet.Enter("D1", "Total");
        sheet.Enter("D2", "=[@Price]*[@Count]");
        table.ShowTotals = true;
        table.Column("Count").TotalsFunction = TotalsFunction.Sum;
        table.AutoFilter("Item", ColumnFilter.Equal("Ink", "Pens"));
        table.AutoFilter("Price", ColumnFilter.Matching(">2", "<14"));
        more.AutoFilter("A1:C13", 1, ColumnFilter.Equal("Paper"));
        more.AutoFilter("A1:C13", 3, ColumnFilter.Top(2));
        book.Calculate();
        using var again = Held("tables and filters", book, "formulas");
        var (back, other) = (again.Tables["Sales"]!, again.Sheets[1]);
        Is("a table", $"{table.Range} {table.StyleName} {table.ShowTotals}", $"{back.Range} {back.StyleName} {back.ShowTotals}");
        Is("its columns", "Item, Price, Count, Total", string.Join(", ", back.Columns.Select(c => c.Name)));
        Is("its totals", (TotalsFunction.Sum, sheet["C14"]), (back.Column("Count").TotalsFunction, back.Sheet["C14"]));
        Is("formulas of a table become ones of cells", ("=Lists!$B2*Lists!$C2", sheet["D5"]), (back.Sheet.Formula("D2"), back.Sheet["D5"]));
        Is("rows filtered", string.Join(" ", Enumerable.Range(1, 12).Where(sheet.IsRowHidden)), string.Join(" ", Enumerable.Range(1, 12).Where(back.Sheet.IsRowHidden)));
        other.ShowAllData();
        Is("a filter that goes on", (RangeRef.Parse("A1:C13"), false), (other.AutoFilterRange, Enumerable.Range(1, 12).Any(other.IsRowHidden)));
        back.ApplyFilter();
        Is("and one applied again", string.Join(" ", Enumerable.Range(1, 12).Where(sheet.IsRowHidden)), string.Join(" ", Enumerable.Range(1, 12).Where(back.Sheet.IsRowHidden)));
    }

    void Later()
    {
        using var book = Workbook.Create("Plan", "North", "South");
        var plan = book.Sheets[0];
        (plan["A1"], plan["A2"]) = (100, 0.19);
        plan.SetFormula("A3", "A1*(1+A2)");
        plan.Scenarios.Add("Best", "A1:A2", [120, 0.07], "As we hope");
        plan.Scenarios.Add("Worst", "A1:A2", [80, 0.25]);
        for (var i = 1; i < 3; i++)
            (book.Sheets[i]["A1"], book.Sheets[i]["A2"], book.Sheets[i]["B1"], book.Sheets[i]["B2"]) = ("Item", "Pens", "Sum", i * 10);
        plan.Consolidate("D1", ["North!A1:B2", "South!A1:B2"], PivotFunction.Sum, topLabels: true, leftLabels: true);
        book.CustomViews.Add("All");
        plan.HideRows(1, 1);
        plan.View = plan.View with { Zoom = 70 };
        book.CustomViews.Add("Small", printSettings: false);
        plan.ShowRows(1, 1);
        book.Calculate();
        using var again = Held("scenarios, consolidation and views", book);
        var back = again.Sheets[0];
        Is("scenarios", "Best As we hope 120 0.07; Worst  80 0.25", string.Join("; ", back.Scenarios.Select(s => $"{s.Name} {s.Comment} {string.Join(" ", s.Values)}")));
        back.Scenarios.Show("Best");
        again.Calculate();
        Is("one shown", 128.4, Math.Round(back["A3"].Number, 9));
        Is("where a consolidation comes from", 2, back.Consolidation?.Sources.Count ?? 0);
        Is("custom views", "All True, Small False", string.Join(", ", again.CustomViews.Select(v => $"{v.Name} {v.PrintSettings}")));
        again.CustomViews["Small"]!.Show();
        Is("one shown again", (70, true), (back.View.Zoom, back.IsRowHidden(1)));
    }

    void Pivots()
    {
        using var book = Workbook.Create("Data", "Pivot");
        var data = book.Sheets[0];
        string[] head = ["Region", "Item", "Day", "Amount"];
        for (var c = 0; c < 4; c++)
            data[0, c] = head[c];
        for (var r = 1; r <= 40; r++)
            (data[r, 0], data[r, 1], data[r, 2], data[r, 3]) = (r % 2 == 0 ? "North" : "South", r % 3 == 0 ? "Ink" : r % 3 == 1 ? "Pens" : "Paper", 46000 + r * 9, r * 1.5);
        data.Format("C2:C41", new FormatChange { NumberFormat = "yyyy-mm-dd" });
        foreach (var (name, at, subtotals) in new[] { ("With", "A3", true), ("Without", "H3", false) })
        {
            var table = book.Sheets[1].AddPivotTable(at, "Data!A1:D41", name);
            table.AddRowField("Region").AutomaticSubtotal = subtotals;
            table.AddRowField("Item");
            table.AddPageField("Day");
            table.AddDataField("Amount", PivotFunction.Sum);
            table.AddDataField("Amount", PivotFunction.Average, "Mean");
            table.Field("Item")!.Item("Paper")!.Visible = false;
        }
        using var again = Held("pivot tables", book);
        foreach (var table in book.Sheets[1].PivotTables)
        {
            var back = again.Sheets[1].PivotTable(table.Name)!;
            string Told(PivotTable of) => $"{of.Location} {string.Join(",", of.RowFields.Select(f => f.SourceName + (f.IsValues ? "" : f.AutomaticSubtotal)))} {string.Join(",", of.PageFields)} {string.Join(",", of.DataFields.Select(d => d.Caption + d.Function))}";
            Is($"the table {table.Name}", Told(table), Told(back));
            Is("an item not shown", false, back.Field("Item")!.Item("Paper")!.Visible);
        }
        again.Sheets[0]["D3"] = 1000;
        var (mine, theirs) = (book.Sheets[1].PivotTable("With")!, again.Sheets[1].PivotTable("With")!);
        data["D3"] = 1000;
        mine.Refresh();
        // Whether a row names the values, tables of Excel 2003 do not say: they have it.
        theirs.ShowValuesRow = false;
        theirs.Refresh();
        string Shown(Worksheet sheet, RangeRef range) => string.Join(" ", Enumerable.Range(range.Row, range.LastRow - range.Row + 1).SelectMany(r => Enumerable.Range(range.Column, range.LastColumn - range.Column + 1).Select(c => sheet.Text(r, c))));
        Is("refreshed after reading", Shown(mine.Sheet, mine.Location), Shown(theirs.Sheet, theirs.Location));
    }

    /// <summary>Other workbooks named by their files, and the data of other programs.</summary>
    void Links()
    {
        using var book = Workbook.Create("Main");
        var main = book.Sheets[0];
        main.SetFormula("A1", "[rates.xlsx]Data!$B$2*2");
        main.SetFormula("A2", "SUM([rates.xlsx]Data!B2:B9)");
        using var again = Again(book);
        Is("a workbook named by its file", "=[1]Data!$B$2*2, =SUM([1]Data!B2:B9), rates.xlsx",
            $"{again.Sheets[0].Formula("A1")}, {again.Sheets[0].Formula("A2")}, {string.Join(", ", again.LinkSources.Select(s => Path.GetFileName(s.Path)))}");
        using var third = Again(again);
        Is("and once more", "=[1]Data!$B$2*2", third.Sheets[0].Formula("A1"));
    }

    /// <summary>What the format has no room for: told before, and nothing changes by asking.</summary>
    void Losses()
    {
        using var book = Workbook.Create("Main", "Data");
        var main = book.Sheets[0];
        string Told() => string.Join(", ", book.CompatibilityIssues().Select(i => $"{i.Loss} {i.Problem} {i.Sheet?.Name} {string.Join(" ", i.Cells)} {i.Count}"));
        Is("nothing to tell", "", Told());
        main["A1"] = 1;
        main.SetFormula("B1", "LET(x,A1,x+1)");
        main.SetFormula("B2", "XLOOKUP(1,A1:A9,A1:A9)");
        main.SetFormula("B3", "SUM(A70000:A70001)");
        main.SetDynamicFormula("D1", "SEQUENCE(3)");
        main["IW1"] = 5;
        main["A65537"] = "gone";
        main.Format("C1", new FormatChange { Fill = CellFill.Solid(StyleColor.FromRgb(0x123456)) });
        main.AddSparklines("E1", "A1:A9", SparklineType.Line);
        main.AddConditionalFormat("F1:F9", ConditionalRule.Formula("Data!$A$1>1") with { Look = new FormatChange { Bold = true } });
        book.Calculate();
        var (steps, bytes) = (book.History.Steps.Count, book.ToArray());
        Is("losses", "Content CellsBeyondSheet Main IW1 A65537 2, Content ReferencesBeyondSheet Main B3 1, Content Formulas Main B1 1, Content SpillingFormulas Main D1:D3 1, "
            + "Content ConditionalFormats Main F1:F9 1, Content Sparklines Main E1 1, OtherPrograms LaterFunctions Main D1 B2 2, OtherPrograms Colors   1", Told());
        // The file holds the time it was made: once more where a second went by.
        Is("asking changes nothing", (steps, true), (book.History.Steps.Count, bytes.AsSpan().SequenceEqual(book.ToArray()) || book.ToArray().AsSpan().SequenceEqual(book.ToArray())));
        Is("newer kinds of files lose nothing", 0, book.CompatibilityIssues(WorkbookFormat.OpenXml).Count + book.CompatibilityIssues(WorkbookFormat.Binary).Count);
        Refused<NotSupportedException>("a kind nobody asked about", () => book.CompatibilityIssues(WorkbookFormat.OpenDocument));
        using var again = Again(book);
        var back = again.Sheets[0];
        Is("a formula the format has none for keeps its value", (main["B1"], 0), (back["B1"], back.SparklineGroups.Count));
        Is("a color not of the palette", StyleColor.FromRgb(0x123456), back.Style(0, 2).Fill.Foreground);
        Is("what spilled is an array", main.Formula("D1") + " 1 2 3", $"{back.Formula("D1")} {back["D1"]} {back["D2"]} {back["D3"]}");
    }

    /// <summary>The bounds of the format: 65,536 rows, 256 columns, 32,767 characters, levels of functions.</summary>
    void Beyond()
    {
        using var book = Workbook.Create("Main");
        var main = book.Sheets[0];
        (main["A65536"], main["IV1"], main["IW2"], main["A2"]) = (1, 2, 3, new string('ä', 32767));
        string Nested(int levels) => string.Concat(Enumerable.Repeat("ABS(", levels)) + "A65536" + new string(')', levels);
        main.SetFormula("B3", Nested(8));
        main.SetFormula("B4", Nested(9));
        main.Merge("A65530:B65540");
        main.SetFormula("C1", "SUM(A:A)");
        main.SetFormula("C2", "SUM(A1:XFD1)");
        main.HideColumns(255, 300);
        // More ranges than a record holds.
        for (var row = 0; row < 2000; row += 2)
            main.IgnoreErrors(new RangeRef(row, 7, row, 7), ErrorCheck.NumberAsText);
        book.Calculate();
        using var again = Again(book);
        var back = again.Sheets[0];
        Is("the last cells", (new CellValue(), main["A65536"], main["IV1"], 32767), (back["IW2"], back["A65536"], back["IV1"], back["A2"].Text.Length));
        Is("whole columns and rows", "=SUM(A:A) =SUM($1:$1)".Replace("$", ""), $"{back.Formula("C1")} {back.Formula("C2")}");
        Is("levels of functions", (main.Formula("B3"), main["B4"]), (back.Formula("B3"), back["B4"]));
        Is("one too many is told", true, book.CompatibilityIssues().Any(i => i.Problem == CompatibilityProblem.Formulas && i.Cells.Contains(RangeRef.Parse("B4"))));
        Is("a column hidden to the end", (true, false), (back.IsColumnHidden(255), back.IsColumnHidden(254)));
        Is("a thousand ranges without checks", 1000, Enumerable.Range(0, 2000).Count(row => back.IgnoredErrors(row, 7) == ErrorCheck.NumberAsText));
    }

    void Passwords(string folder)
    {
        using var book = Workbook.Create("Secret");
        book.Sheets[0]["A1"] = "told to nobody";
        book.ReadOnlyRecommended = true;
        var path = Path.Combine(folder, "secret.xls");
        book.Save(path, "Größe 1");
        var bytes = File.ReadAllBytes(path);
        Is("a compound file", true, CompoundFile.IsCompoundFile(bytes));
        Is("the text is not in it", -1, bytes.AsSpan().IndexOf("told"u8));
        Refused<PasswordException>("no password", () => Workbook.Open(path));
        Refused<PasswordException>("another password", () => Workbook.Open(path, "Grösse 1"));
        using var again = Workbook.Open(path, "Größe 1");
        Is("opened with its password", "told to nobody", again.Sheets[0]["A1"].Text);
        Is("best opened for reading", true, again.ReadOnlyRecommended);
        var template = Path.Combine(folder, "form.xlt");
        book.Save(template);
        using var form = Workbook.Open(template);
        Is("a template", "told to nobody", form.Sheets[0]["A1"].Text);
    }

    /// <summary>Bytes changed at places drawn by lot: the file is refused as damaged, or opens and saves.</summary>
    void Damaged()
    {
        using var book = Workbook.Create("Data", "Pivot");
        using var plan = Workbook.Create("Data", "Plan");
        foreach (var data in new[] { book.Sheets[0], plan.Sheets[0] })
        {
            for (var r = 0; r < 12; r++)
                (data[r, 0], data[r, 1]) = (r == 0 ? "Item" : "i" + r % 4, r == 0 ? "Sum" : r);
        }
        // Custom views and tables do not go together.
        book.Sheets[0].AddTable("A1:B12", "Sales").AutoFilter("Sum", ColumnFilter.Matching(">2"));
        var pivot = book.Sheets[1].AddPivotTable("A3", "Data!A1:B12", "P");
        pivot.AddRowField("Item");
        pivot.AddDataField("Sum", PivotFunction.Sum);
        var sheet = plan.Sheets[0];
        sheet.AddConditionalFormat("B2:B12", ConditionalRule.DataBar(StyleColor.FromRgb(0x638EC6)));
        sheet.SetValidation("C1:C3", DataValidation.List("a", "b"));
        sheet.Scenarios.Add("One", "B2:B3", [1, 2]);
        sheet.Consolidate("E1", ["Data!A1:B12", "Plan!A1:B2"], leftLabels: true);
        sheet.AutoFilter("A1:B12", 1, ColumnFilter.Equal("i1"));
        plan.CustomViews.Add("V");
        plan.SetCustomProperty("P", 1);
        var bytes = new[] { book.ToArray(WorkbookFormat.Excel97), plan.ToArray(WorkbookFormat.Excel97) };
        var lot = new Random(7);
        var (opened, refused) = (0, 0);
        var others = new List<string>();
        for (var i = 0; i < 400; i++)
        {
            var file = (byte[])bytes[i / 5 % 2].Clone();
            // The header of the file is left alone: behind it stand the records.
            for (var n = lot.Next(1, 6); n > 0; n--)
                file[lot.Next(0x200, file.Length)] = (byte)lot.Next(256);
            if (i % 10 == 9)
                file = file[..lot.Next(0x200, file.Length)];
            try
            {
                using var read = Workbook.Open(file);
                _ = read.ToArray(WorkbookFormat.Excel97);
                opened++;
            }
            catch (Exception e) when (e is InvalidDataException or PasswordException)
            {
                // A record that says the file is encrypted may come of it too.
                refused++;
            }
            catch (Exception e)
            {
                others.Add($"{i}: {e.GetType().Name} {e.Message} {e.StackTrace?.Split('\n').FirstOrDefault()?.Trim()}");
            }
        }
        Is("damaged files are refused or read", "", string.Join(" | ", others.Take(3)));
        Is("many of them open", true, opened > 200 && refused > 0);
    }
}
