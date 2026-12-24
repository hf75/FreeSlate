using System.Globalization;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;
using FreeSlate.Xlsx.Xlsb;
using XlsxCheck.Checks;
using XlsxCheck.Model;
using XlsxCheck.Shared;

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

        Heights();
        Views();
        Histories();
        Models();
        Leftovers();
        OldDrawings();
        CheckBoxes();
        Controls();
        Scripts();
    }

    /// <summary>Check boxes in cells: a cell format names a bag of properties, in records only Excel tells of.</summary>
    void CheckBoxes()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        sheet["B2"] = true;
        sheet.AddCheckBoxes("B2:B4");
        using var again = Back("check boxes", book.ToArray());
        Is("check boxes in a binary workbook", "None CheckBox CheckBox CheckBox None",
            string.Join(' ', new[] { "B1", "B2", "B3", "B4", "B5" }.Select(c => again.Sheets[0].Style(c).Control)));
        again.Sheets[0].RemoveCheckBoxes("B3:B4");
        using var once = Workbook.Open(again.ToArray(WorkbookFormat.Binary));
        Is("check boxes after a change", "None CheckBox None None", string.Join(' ', new[] { "B1", "B2", "B3", "B4" }.Select(c => once.Sheets[0].Style(c).Control)));
    }

    /// <summary>A strict file refers to the old drawing of its notes in an alternative for those who know it; the binary file does plainly.</summary>
    void OldDrawings()
    {
        using var book = Workbook.Create();
        book.Sheets[0].SetNote("B2", "a note");
        using var file = new MemoryStream();
        file.Write(book.ToArray());
        using (var archive = new System.IO.Compression.ZipArchive(file, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true))
        {
            var part = archive.GetEntry("xl/worksheets/sheet1.xml")!;
            string markup;
            using (var reader = new StreamReader(part.Open()))
                markup = reader.ReadToEnd();
            var at = markup.IndexOf("<legacyDrawing ", StringComparison.Ordinal);
            var end = markup.IndexOf("/>", at, StringComparison.Ordinal) + 2;
            markup = markup[..at] + "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:v=\"urn:schemas-microsoft-com:vml\"><mc:Choice Requires=\"v\">"
                + markup[at..end] + "</mc:Choice></mc:AlternateContent>" + markup[end..];
            part.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("xl/worksheets/sheet1.xml").Open());
            writer.Write(markup);
        }
        using var strict = Workbook.Open(file.ToArray());
        using var again = Workbook.Open(strict.ToArray(WorkbookFormat.Binary));
        again.Sheets[0].Load();
        Is("the old drawing of a strict file", "legacyDrawing", string.Join(' ', again.Sheets[0].Sections.Select(s => s.Name).Where(n => n is "legacyDrawing" or "AlternateContent")));
    }

    /// <summary>Controls of forms, on a sheet of cells and on a dialog sheet made here: the format holds them in the old drawing alone.</summary>
    void Controls()
    {
        using var book = Workbook.Create("Data");
        var data = book.Sheets[0];
        for (var i = 0; i < 4; i++)
            data[i, 0] = "Entry " + (i + 1);
        var check = data.AddControl(ControlKind.CheckBox, 100, 30, 90, 18);
        check.LinkedCell = "$C$1";
        var list = data.AddControl(ControlKind.ListBox, 100, 60, 80, 60);
        list.InputRange = "$A$1:$A$4";
        var dialog = book.AddDialogSheet();
        dialog.AddControl(ControlKind.EditBox, 80, 50, 90, 18).Text = "typed";
        var told = string.Join(" | ", book.Sheets.Select(Told));
        using var again = Workbook.Open(book.ToArray(WorkbookFormat.Binary));
        Is("controls in a binary workbook", told, string.Join(" | ", again.Sheets.Select(Told)));

        static string Told(Worksheet sheet) => sheet.Name + ": " + string.Join("; ", sheet.Controls.Select(c => FormattableString.Invariant($"{c.Name} {c.Kind} '{c.Text}' {c.LinkedCell} {c.InputRange} {c.Drawing.Left:0.#},{c.Drawing.Top:0.#} {c.Drawing.Width:0.#}x{c.Drawing.Height:0.#}")));
    }

    /// <summary>Folders and other entries of the archive that are no parts stay behind: Excel refuses a binary workbook that lists them.</summary>
    void Leftovers()
    {
        using var file = new MemoryStream();
        file.Write(Everything());
        using (var archive = new System.IO.Compression.ZipArchive(file, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true))
        {
            archive.CreateEntry("xl/").ExternalAttributes = 16;
            using var thrown = archive.CreateEntry("[trash]/0000.dat").Open();
            thrown.WriteByte(1);
        }
        using var again = Back("a workbook with folders", file.ToArray());
        Is("parts of no type", "", string.Join(' ', again.Package.PartNames.Where(p => !p.EndsWith(".rels", StringComparison.Ordinal) && again.Package.ContentType(p) == "application/octet-stream")));
        using var package = OpcPackage.Open(again.ToArray(WorkbookFormat.Binary));
        Is("entries that are no parts", "", string.Join(' ', package.PartNames.Where(p => p.EndsWith('/') || p.Contains("trash", StringComparison.Ordinal))));
    }

    /// <summary>
    /// What the format says, or leaves unsaid, otherwise than the markup though it is the same. The controls of forms stand in
    /// the old drawing alone: Excel writes neither their list nor their parts of settings, and a frame instead of their hidden shape.
    /// </summary>
    static readonly string[] same = ["sheetView@zoomScalePageLayoutView: more", "sheetView@zoomScaleSheetLayoutView: more", "sparklineGroup@manualMin: missing",
        "ctrlProp: a part is missing", "worksheet worksheet AlternateContent: missing", "AlternateContent Choice twoCellAnchor sp: missing", "AlternateContent Choice twoCellAnchor graphicFrame: more"];

    /// <summary>
    /// Of what the scripts of `made` make (every feature of the engine has some) nothing is lost on the way: a tenth of the
    /// blocks, and those that found something once; "made --keep" and "xlsbwrite back --books" take them all.
    /// </summary>
    void Scripts()
    {
        string[] chosen = ["new icons: fields", "kinds of labels", "a misleading format", "widths", "a name", "kept", "no items kept, but for a calculated one"];
        foreach (var script in XlsxCheck.Make.MakeCheck.Scripts([]))
        {
            foreach (var (at, block) in XlsxCheck.Make.MakeBlock.Read(script).Index())
            {
                if (at % 10 != 4 && !chosen.Contains(block.Name))
                    continue;
                using var book = Workbook.Open(XlsxCheck.Make.MakeEngine.Make(block).File);
                foreach (var sheet in book.Sheets)
                    sheet.Load();
                book.TouchAll();
                var lines = BackCheck.Differences(book, book.ToArray(WorkbookFormat.Binary)).Where(l => !same.Any(l.Contains));
                Is($"{Path.GetFileNameWithoutExtension(script)}/{block.Name} as a binary workbook", "", string.Join('\n', lines));
            }
        }
    }

    /// <summary>What a workbook is after the way into a binary file and back, and that nothing else is otherwise than before.</summary>
    Workbook Back(string what, byte[] file)
    {
        using var book = Workbook.Open(file);
        var written = book.ToArray(WorkbookFormat.Binary);
        foreach (var line in BackCheck.Differences(book, written))
            Is(what, "", line);
        return Workbook.Open(written);
    }

    /// <summary>
    /// A sheet that sets the height of its rows keeps it for all of them as long as the file says none; where it says one,
    /// Excel fits the others as it opens the file.
    /// </summary>
    void Heights()
    {
        byte[] file;
        using (var book = Workbook.Create())
        {
            book.Sheets[0].PasteText("A1", "one\ntwo\nthree");
            file = book.ToArray();
        }
        foreach (var said in (string[])["", " ht=\"30\" customHeight=\"1\""])
        {
            using var package = OpcPackage.Open(file);
            var part = package.PartNames.Single(p => p.EndsWith("sheet1.xml", StringComparison.Ordinal));
            var markup = package.ReadXml(part);
            var main = markup.Root!.Name.Namespace;
            markup.Root.Element(main + "sheetFormatPr")?.Remove();
            markup.Root.Element(main + "sheetData")!.AddBeforeSelf(new XElement(main + "sheetFormatPr", new XAttribute("defaultRowHeight", "21.75"), new XAttribute("customHeight", "1")));
            foreach (var row in markup.Descendants(main + "row"))
            {
                row.Attribute("ht")?.Remove();
                if (said.Length > 0 && (string?)row.Attribute("r") == "2")
                    row.Add(new XAttribute("ht", "30"), new XAttribute("customHeight", "1"));
            }
            package.Replace(part, PackageParts.Bytes(markup));
            using var output = new MemoryStream();
            package.Save(output);
            using var book = Workbook.Open(output.ToArray());
            using var again = Back("heights of rows" + said, output.ToArray());
            var fitted = said.Length > 0 ? "15 30 15 21.75" : "21.75 21.75 21.75 21.75";
            foreach (var sheet in (Worksheet[])[book.Sheets[0], again.Sheets[0]])
                Is($"heights of rows{said} in {sheet.Workbook.Format}", fitted, string.Join(' ', Enumerable.Range(0, 4).Select(r => sheet.RowHeight(r).ToString(CultureInfo.InvariantCulture))));
        }
    }

    /// <summary>The rows the filter of an entered view hides are hidden for the one who looks, not in the file.</summary>
    void Views()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        sheet.PasteText("A1", "Kind\na\nb\na");
        sheet.HideRows(6, 6);
        sheet.AutoFilter("A1:A4");
        sheet.NamedSheetViews.EnterTemporary();
        sheet.AutoFilter("A1:A4", 1, ColumnFilter.Equal("a"));
        Is("a row an entered view hides", (true, true), (sheet.IsRowHidden(2), sheet.IsRowHidden(6)));
        using var again = Workbook.Open(book.ToArray(WorkbookFormat.Binary));
        Is("the row in the file", (false, true), (again.Sheets[0].IsRowHidden(2), again.Sheets[0].IsRowHidden(6)));
    }

    /// <summary>The histories of shared workbooks: those the engine keeps of the changes in questions/history.</summary>
    void Histories()
    {
        var changes = 0;
        foreach (var script in HistoryBlock.Scripts())
        {
            foreach (var block in HistoryBlock.Read(script))
            {
                var (file, _) = HistoryEngine.Make(block, HistoryEngine.Base(block));
                using var book = Workbook.Open(file);
                if (!book.IsShared)
                    continue;
                using var again = Back($"history {Path.GetFileNameWithoutExtension(script)}/{block.Name}", file);
                Is($"history {Path.GetFileNameWithoutExtension(script)}/{block.Name}: shared", true, again.IsShared);
                changes += again.TrackedChanges().Count;
            }
        }
        Is("changes in the histories", true, changes > 100);
    }

    /// <summary>A data model with its tables, relationships and queries; the model itself is the same bytes in both formats.</summary>
    void Models()
    {
        foreach (var name in (string[])["star", "levels", "calendar"])
        {
            using var made = ModelMade.Of(name);
            var file = made.Book.ToArray();
            using var before = OpcPackage.Open(file);
            using var again = Back("model " + name, file);
            var part = before.PartNames.Single(p => p.EndsWith("item.data", StringComparison.Ordinal));
            Is($"model {name}: its part", true, before.ReadBytes(part).AsSpan().SequenceEqual(again.Package.ReadBytes(part)));
            Is($"model {name}: its tables", string.Join(", ", made.Model.Tables.Select(t => t.Name)), string.Join(", ", again.ReadModel()!.Tables.Select(t => t.Name)));
        }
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
