using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;
using FreeSlate.Xlsx.Xlsb;
using XlsxCheck.Checks;

namespace XlsxCheck.Binary;

/// <summary>
/// The steps of `small` about .xlsb: a workbook with a little of everything is written as a binary one and read again,
/// kinds of files and passwords, what has no tokens, and files with damaged records.
/// </summary>
sealed class BinarySteps : SmallSteps
{
    public override string Name => "xlsbwrite";

    public override void Run(string folder)
    {
        // As a file it says what a workbook made here says only when it is saved.
        using var book = Workbook.Open(Everything());
        var written = book.ToArray(WorkbookFormat.Binary);
        foreach (var line in BackCheck.Differences(book, written))
            Is("read again", "", line);
        using (var again = Workbook.Open(written))
        {
            Is("the format of a binary workbook", WorkbookFormat.Binary, again.Format);
            Is("its sheets", "Sales, Notes, Hidden, Pivot", string.Join(", ", again.Sheets.Select(s => s.Name)));
            Is("a formula's value", 60d, again.Sheets[0]["B5"].Number);
            Is("a formula", "=SUM(B2:B4)", again.Sheets[0].Formula(4, 1));
            // Once more, from what was read.
            foreach (var line in BackCheck.Differences(again, again.ToArray(WorkbookFormat.Binary)))
                Is("read twice", "", line);
        }

        // The name says what the file is, a password closes it.
        var path = Path.Combine(folder, "a.xlsb");
        book.Save(path);
        Is("the kind .xlsb says", WorkbookFormat.Binary, Workbook.Open(path).Format);
        book.Save(path, "wide open");
        Refused<PasswordException>("a binary workbook without its password", () => Workbook.Open(path));
        using (var opened = Workbook.Open(path, "wide open"))
            Is("a binary workbook with its password", "Sales", opened.Sheets[0].Name);

        // A formula the format has no tokens for leaves its cell the value.
        using (var plain = Workbook.Create())
        {
            var sheet = plain.Sheets[0];
            sheet.SetValue(0, 0, 3);
            sheet.SetFormula(0, 1, "A1+LEN(\"" + new string('x', 300) + "\")");
            sheet.SetFormula(1, 1, "A1*2");
            plain.Calculate();
            using var read = Workbook.Open(plain.ToArray(WorkbookFormat.Binary));
            Is("the value of a formula with a text too long for tokens", 303d, read.Sheets[0]["B1"].Number);
            Is("a formula with a text too long for tokens", null, read.Sheets[0].Formula(0, 1));
            Is("the formula behind it", "=A1*2", read.Sheets[0].Formula(1, 1));
        }

        // Damaged records are refused or read around.
        var (whole, refused) = (0, 0);
        for (var seed = 0; seed < 400; seed++)
        {
            try
            {
                using var damaged = Workbook.Open(DamageCheck.Damaged(written, seed)!);
                foreach (var sheet in damaged.Sheets)
                    sheet.Load();
                damaged.ToArray();
                whole++;
            }
            catch (Exception e) when (e is InvalidDataException or FormatException)
            {
                refused++;
            }
        }
        Is("damaged files read or refused", 400, whole + refused);
    }

    /// <summary>A workbook with a little of everything the binary format has records for.</summary>
    public static byte[] Everything()
    {
        using var book = Workbook.Create("Sales", "Notes", "Hidden");
        var (sheet, notes, hidden) = (book.Sheets[0], book.Sheets[1], book.Sheets[2]);
        sheet.PasteText("A1", "Item\tPrice\tCount\tSince\nPaper\t10.5\t4\t2026-05-01\nPens\t20\t3\t2026-06-15\nInk\t29.5\t0\t2026-07-31");
        sheet.SetFormula("B5", "SUM(B2:B4)");
        sheet.SetFormula("E2", "IF(B2>MAX(Rates,$C$2),\"much\"&\" \"&A2,Notes!$A$1)");
        sheet.SetFormula("E3", "IFERROR(VLOOKUP(A3,$A$2:$C$4,{2,3},FALSE)/0,#N/A)");
        sheet.SetArrayFormula("F2:F4", "B2:B4*C2:C4");
        sheet.SetDynamicFormula("H1", "SORT(A2:C4,2,-1)");
        sheet.SetFormula("H5", "SUM(_xlfn.ANCHORARRAY(I1))");
        sheet.SetFormula("G2", "_xlfn.LET(_xlpm.x,B2,_xlpm.x*2)");
        for (var r = 1; r < 8; r++)
            sheet.SetFormula(r, 12, $"ROW(A{r + 1})*2");
        sheet["N1"] = 0.1 + 0.2;
        sheet["N2"] = -123456.78;
        sheet["N3"] = 1e-300;
        sheet["N4"] = true;
        sheet["N5"] = CellError.DivisionByZero;
        sheet["N6"] = " two\nlines \u4E2D\uD83D\uDE00_x0041_\u0001";
        sheet.SetTextRuns("N7", new RichTextRun("bold", new CellFont { Bold = true }), new RichTextRun(" and red", new CellFont { Color = StyleColor.FromRgb(0xC00000) }));
        book.Names.Set("Rates", "Sales!$B$2:$B$4");
        book.Names.Set("Local", "Notes!A1*2", notes);
        book.Names.Set("Twice", "_xlfn.LAMBDA(_xlpm.n,_xlpm.n*2)");
        sheet.SetFormula("G3", "Twice(B3)");

        // Formats, rules, validation.
        sheet.Format("A1:F1", new FormatChange { Bold = true, FontName = "Arial", FontSize = 14, Fill = CellFill.Solid(StyleColor.FromTheme(4, 0.6)), Horizontal = HorizontalAlignment.Center, WrapText = true });
        sheet.Format("B2:B5", new FormatChange { NumberFormat = "#,##0.00 \"EUR\";[Red]-#,##0.00" });
        sheet.Format("C2:C4", new FormatChange { Locked = false, TextRotation = 45, Underline = UnderlineStyle.Double });
        sheet.SetBorder("A1:F5", BorderSides.Outline | BorderSides.Inside, BorderStyle.Thin, StyleColor.FromRgb(0x336699));
        sheet.SetBorder("A1:F5", BorderSides.Bottom, BorderStyle.Double);
        sheet.SetNamedStyle("N1", "Good");
        sheet.AddConditionalFormat("B2:B4", ConditionalRule.Cell(ComparisonOperator.Between, 15, 25) with { Look = new FormatChange { Bold = true, FontColor = StyleColor.FromRgb(0x9C0006) } });
        sheet.AddConditionalFormat("B2:B4", ConditionalRule.DataBar(StyleColor.FromRgb(0x638EC6)));
        sheet.AddConditionalFormat("C2:C4", ConditionalRule.IconSet("3Stars"));
        sheet.AddConditionalFormat("C2:C4", ConditionalRule.ColorScale(StyleColor.FromRgb(0xF8696B), StyleColor.FromRgb(0xFFEB84), StyleColor.FromRgb(0x63BE7B)));
        sheet.AddConditionalFormat("A2:A4 E2:E4", ConditionalRule.Formula("LEN($A2)>Notes!$A$2") with { Look = new FormatChange { Fill = CellFill.Solid(StyleColor.FromRgb(0xFFFF00)) } });
        sheet.AddConditionalFormat("D2:D4", ConditionalRule.InPeriod(DatePeriod.LastWeek) with { Look = new FormatChange { Italic = true } });
        sheet.SetValidation("C2:C4", DataValidation.Whole(ComparisonOperator.GreaterThan, 0.0));
        sheet.SetValidation("A2:A4", DataValidation.List("Paper", "Pens", "Ink"));
        sheet.SetValidation("D2:D4", DataValidation.Custom("D2>Notes!$A$2") with { PromptTitle = "When?", PromptMessage = "A day of this year" });

        // What lies on the sheet and around it.
        sheet.Merge("A8:C9");
        sheet.SetHyperlink("A8", "https://example.com/?a=1&b=2", "a link", tip: "to nowhere");
        sheet.SetHyperlinkToPlace("A10", "Notes!A1", "inside");
        sheet.SetNote("A2", "Count again\nin May", "Ann");
        sheet.AddComment("A3", "Is this right?", "Ann").Reply("Yes", "Ben");
        sheet.AddSparklines("I7:I8", "B2:C3", SparklineType.Column);
        sheet.AddChart(ChartKind.Column, "A1:B4", "P2:U14");
        sheet.AddShape("rect", 600, 300, 80, 40, "a box");
        sheet.SetColumnWidth("A:A", 18.5);
        sheet.SetRowHeight("2:3", 24);
        sheet.HideColumns(20, 22);
        sheet.GroupRows(2, 3);
        sheet.FreezePanes(1, 1);
        sheet.PageSetup = sheet.PageSetup with { Orientation = PageOrientation.Landscape, Footer = new PageText("&F", "", "Page &P of &N") };
        sheet.SetPrintTitles("1:1", null);
        sheet.SetPrintArea("A1:N20");
        sheet.AddRowBreak(12);

        // The second sheet: a table with its filter, a data table, protection; and a pivot table on a sheet of its own.
        notes["A1"] = 5;
        notes["A2"] = 3;
        notes.PasteText("A4", "Kind\tCount\tShare\nold\t1\t0.25\nnew\t3\t0.75\nold\t7\t0.5");
        var table = notes.AddTable("A4:C7", "Kinds");
        table.ShowTotals = true;
        notes.SetFormula("E5", "SUM(Kinds[Count])+Kinds[[#Totals],[Share]]");
        notes["G1"] = 1;
        notes.SetFormula("H1", "A1*G1");
        notes["G2"] = 2;
        notes["G3"] = 4;
        notes.SetDataTable("G1:H3", null, "A1");
        notes.Protect("nobody", SheetAllowances.Usual | SheetAllowances.Sort);
        hidden.Visibility = SheetVisibility.Hidden;
        var pivot = book.AddSheet("Pivot").AddPivotTable("A3", "Kinds");
        pivot.AddRowField("Kind");
        pivot.AddDataField("Count", PivotFunction.Sum);
        book.SetProperties(book.Properties with { Title = "A bit of everything" });
        book.SetCustomProperty("Checked", true);
        book.Protect("nobody");
        book.Calculate();
        return book.ToArray();
    }
}
