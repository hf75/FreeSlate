using System.IO.Compression;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>Check boxes in cells: what the commands, the keys and a click do to them, and what the file says, all as measured with Excel.</summary>
sealed class CheckBoxSteps : SmallSteps
{
    public override string Name => "boxes";

    /// <summary>The cells of a range row by row: T and F for TRUE and FALSE, "-" for an empty one, in brackets where the format has a check box.</summary>
    static string State(Worksheet sheet, string range)
    {
        var area = RangeRef.Parse(range);
        var text = new StringBuilder();
        for (var r = area.Row; r <= area.LastRow; r++)
        {
            for (var c = area.Column; c <= area.LastColumn; c++)
            {
                var value = sheet[r, c];
                var said = value.IsEmpty ? "-" : value.IsLogical ? value.Logical ? "T" : "F" : value.IsNumber ? value.Number.ToString(System.Globalization.CultureInfo.InvariantCulture) : value.ToString();
                text.Append(text.Length > 0 ? " " : "").Append(sheet.Style(r, c).Control == CellControl.CheckBox ? $"[{said}]" : said);
            }
        }
        return text.ToString();
    }

    static (Workbook Book, Worksheet Sheet) New(params string[] cells)
    {
        var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        foreach (var cell in cells)
        {
            var at = cell.IndexOf('=');
            var (place, said) = (cell[..at], cell[(at + 1)..]);
            if (said.StartsWith('='))
                sheet.SetFormula(place, said);
            else
                sheet[place] = said is "TRUE" or "FALSE" ? said == "TRUE" : double.TryParse(said, out var number) ? (CellValue)number : said;
        }
        book.Recalculate();
        return (book, sheet);
    }

    public override void Run(string folder)
    {
        Made();
        Toggled();
        Deleted();
        Whole();
        Guarded();
        Inserted();
        Carried();
        Saved(folder);
        Fitted();
        Pointed();
    }

    void Made()
    {
        var (book, sheet) = New("A2=5", "A3=x", "A4=TRUE", "A5==1=2");
        using var _ = book;
        sheet.SetNumberFormat("A1", "@");
        sheet.AddCheckBoxes("A1:A5");
        Is("made", "[F] [5] [x] [T] [F]", State(sheet, "A1:A5"));
        Is("a logical value shows no word", "", sheet.Text("A1") + sheet.Text("A4") + sheet.Text("A5"));
        Is("a number shows", "5", sheet.Text("A2"));
        Is("found by its word", "A4", sheet.Find("TRUE")?.ToString());
        Is("the number format stays", "@", sheet.Style("A1").NumberFormatCode);
        sheet.Merge("C1:D2");
        sheet.AddCheckBoxes("C1:D2");
        Is("merged", "[F] [-] [-] [-]", State(sheet, "C1:D2"));
        sheet.RemoveCheckBoxes("A1:A5");
        Is("taken away", "F 5 x T F", State(sheet, "A1:A5"));
        Is("words again", "TRUE", sheet.Text("A4"));
    }

    void Toggled()
    {
        var (book, sheet) = New("A2=5", "A3=x", "A4=TRUE", "A5==1=2", "C1=7", "C3=TRUE");
        using var _ = book;
        sheet.AddCheckBoxes("A1:A5");
        sheet.HideRows(3, 3);
        Is("ticked", true, sheet.Toggle("A1:C5"));
        Is("the active cell decides, hidden rows change too", "[T] - 7 [5] - - [x] - T [T] - - [F] - -", State(sheet, "A1:C5"));
        Is("unticked", true, sheet.Toggle("A1:A5"));
        Is("all unticked", "[F] [5] [x] [F] [F]", State(sheet, "A1:A5"));
        Is("a number is edited", false, sheet.Toggle("A2:A4"));
        Is("a cell without a box is edited", false, sheet.Toggle([RangeRef.Parse("A1:C1")], CellRef.Parse("C1")));
        Is("a formula is edited", false, sheet.Toggle("A5"));
        Is("nothing changed", "[F] [5] [x] [F] [F]", State(sheet, "A1:A5"));
        sheet.ClearCells("A1", CellClear.Contents);
        Is("an empty box", "[-]", State(sheet, "A1"));
        Is("counts as unticked", true, sheet.Toggle([RangeRef.Parse("A4"), RangeRef.Parse("A1")], CellRef.Parse("A1")));
        Is("several ranges", "[T] [5] [x] [T]", State(sheet, "A1:A4"));
        // The box by the column's format alone.
        sheet.Restyle(RangeRef.Parse("E:E"), index => book.Styles.EnsureCheckBox(index, true));
        Is("a column's format", true, sheet.Toggle("E3:E4"));
        Is("makes its cells", "[-] [-] [T] [T] [-]", State(sheet, "E1:E5"));
        // Undone in one step each.
        book.History.Begin("Toggle");
        sheet.Toggle("A1:A4");
        Is("before undoing", "[F] [5] [x] [F]", State(sheet, "A1:A4"));
        book.History.Undo();
        Is("undone", "[T] [5] [x] [T]", State(sheet, "A1:A4"));
        book.History.Redo();
        Is("done again", "[F] [5] [x] [F]", State(sheet, "A1:A4"));
        book.History.Begin("Boxes");
        sheet.RemoveCheckBoxes("A1:A4");
        sheet.AddCheckBoxes("H1:H2");
        book.History.Undo();
        Is("boxes undone", "[F] [5] [x] [F]|- -", State(sheet, "A1:A4") + "|" + State(sheet, "H1:H2"));
    }

    /// <summary>A whole sheet selected: only what is on it takes time.</summary>
    void Whole()
    {
        var (_, sheet) = New("A1=TRUE", "C3=5", "F1048576=x");
        var all = RangeRef.Parse("A1:XFD1048576");
        sheet.AddCheckBoxes("A1:B2");
        Is("the whole sheet unticked", true, sheet.Toggle(all));
        Is("only boxes", "[F] [F] - [F] [F] - - - 5", State(sheet, "A1:C3"));
        sheet.Toggle(all);
        sheet.DeleteContents(all);
        Is("the whole sheet deleted", "[F] [F] - [F] [F] - - - -", State(sheet, "A1:C3"));
        Is("its last row, too", "-", State(sheet, "F1048576"));
        sheet.DeleteContents(all);
        Is("deleted again", "- - - - - - - - -", State(sheet, "A1:C3"));
        sheet.AddCheckBoxes("B:B");
        sheet.DeleteContents("B:B");
        Is("a column's boxes are gone from its cells", "- -", State(sheet, "B1:B2"));
        var (book, boxed) = New("A1=TRUE");
        boxed.Restyle(all, index => book.Styles.EnsureCheckBox(index, true));
        Refused<InvalidOperationException>("more boxes than one command changes", () => boxed.Toggle(all));
        Refused<InvalidOperationException>("deleting them", () => boxed.DeleteContents(all));
        Is("they stay", "[T] [-]", State(boxed, "A1:B1"));
    }

    void Deleted()
    {
        var (book, sheet) = New("B1=TRUE", "D1=x");
        using var _ = book;
        sheet.AddCheckBoxes("A1:C1");
        sheet.DeleteContents("A1:D1");
        Is("boxes are unticked, the others emptied", "[F] [F] [F] -", State(sheet, "A1:D1"));
        sheet.DeleteContents("A1:D1");
        Is("boxes that hold nothing but FALSE go", "- - - -", State(sheet, "A1:D1"));
        sheet.Restyle(RangeRef.Parse("E:E"), index => book.Styles.EnsureCheckBox(index, true));
        sheet.AddCheckBoxes("E1:E2");
        sheet.DeleteContents("E1:E4");
        Is("those of the column's format stay where the sheet has no cell", "- - [-] [-]", State(sheet, "E1:E4"));
        sheet.AddCheckBoxes("H1");
        sheet.ClearCells("H1", CellClear.Contents);
        Is("clearing contents keeps the box", "[-]", State(sheet, "H1"));
        sheet.AddCheckBoxes("H1");
        sheet.ClearCells("H1", CellClear.Formats);
        Is("clearing formats takes it", "F", State(sheet, "H1"));
    }

    void Guarded()
    {
        var (book, sheet) = New("A1=TRUE", "A2=TRUE");
        using var _ = book;
        sheet.AddCheckBoxes("A1:A2");
        sheet.Format("A2", new FormatChange { Locked = false });
        sheet.Protect();
        Refused<InvalidOperationException>("a locked box", () => sheet.Toggle("A1"));
        Refused<InvalidOperationException>("a selection with a locked cell", () => sheet.Toggle([RangeRef.Parse("A1:A2")], CellRef.Parse("A2")));
        Is("an unlocked one", true, sheet.Toggle("A2"));
        Refused<InvalidOperationException>("making boxes", () => sheet.AddCheckBoxes("B1"));
        Refused<InvalidOperationException>("taking them away", () => sheet.RemoveCheckBoxes("A2"));
        Refused<InvalidOperationException>("deleting a locked one", () => sheet.DeleteContents("A1"));
        Is("only that changed", "[T] [F] -", State(sheet, "A1:A2") + " " + State(sheet, "B1"));
    }

    void Inserted()
    {
        var (book, sheet) = New("B1=5");
        using var _ = book;
        sheet.AddCheckBoxes("A1:A2");
        sheet.Toggle("A2");
        sheet.InsertRows(2);
        Is("a row put in below a box has one", "[F] [T] [F]", State(sheet, "A1:A3"));
        sheet.InsertColumns(1);
        Is("a column beside boxes has them", "[F] [F] [T] [F] [F] [F]", State(sheet, "A1:B3"));
        sheet.InsertRows(0);
        Is("a row above them has none", "- -", State(sheet, "A1:B1"));

        var (other, list) = New("A1=Name", "B1=Done", "A2=a", "A3=b");
        using var __ = other;
        list.AddCheckBoxes("B2:B3");
        var table = list.AddTable("A1:B3");
        table.AddRow();
        Is("a table's new row", "- [F]", State(list, "A4:B4"));
        table.AddColumn();
        Is("and column", "[F] [F] [F]", State(list, "C2:C4"));
        Is("whose head is none", CellControl.None, list.Style("C1").Control);
    }

    void Carried()
    {
        var (book, sheet) = New("B1=TRUE", "D1=x");
        using var _ = book;
        sheet.AddCheckBoxes("A1");
        sheet.Toggle("A1");
        sheet.CopyCells("A1", "A2");
        sheet.FillDown("A2:A4");
        Is("copied and filled", "[T] [T] [T] [T]", State(sheet, "A1:A4"));
        sheet.CopyCells("D1", "A3");
        Is("a cell copied onto it", "[T] [T] x [T]", State(sheet, "A1:A4"));
        sheet.SetFormula("B2", "=A1");
        book.Recalculate();
        Is("a formula does not take it along", "T", State(sheet, "B2"));
        sheet.SetNamedStyle("A1", "Normal");
        sheet.SetNumberFormat("A2", "0.00");
        Is("named styles and number formats keep it", "[T] [T]", State(sheet, "A1:A2"));
        sheet.Enter("A1", "7");
        Is("so does what is typed", "[7]", State(sheet, "A1"));
        Is("in a CSV file the words", "7;TRUE;;x|TRUE;TRUE;;|x;;;|TRUE;;;|", Encoding.UTF8.GetString(sheet.ToCsv(new CsvOptions { Separator = ';' })).Trim('\uFEFF').Replace("\r\n", "|"));
    }

    void Saved(string folder)
    {
        var (book, sheet) = New("A2=5");
        using var _ = book;
        sheet.AddCheckBoxes("A1:B2");
        sheet.Format("B1", new FormatChange { FontSize = 20, Horizontal = HorizontalAlignment.Left });
        var bytes = book.ToArray();
        using (var zip = new ZipArchive(new MemoryStream(bytes)))
        {
            string Part(string name)
            {
                using var reader = new StreamReader(zip.GetEntry(name)!.Open());
                return reader.ReadToEnd();
            }
            Is("the part of property bags", """<FeaturePropertyBags xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"><bag type="Checkbox"/><bag type="XFControls"><bagId k="CellControl">0</bagId></bag><bag type="XFComplement"><bagId k="XFControls">1</bagId></bag><bag type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags"><bagId>2</bagId></a></bag></FeaturePropertyBags>""",
                Part("xl/featurePropertyBag/featurePropertyBag.xml").Split("?>")[^1].Trim().Replace(" />", "/>"));
            Is("the formats that name it", 2, Part("xl/styles.xml").Split("xfComplement i=\"0\"").Length - 1);
        }
        using var again = Workbook.Open(bytes);
        Is("read again", "[F] [F] [5] [F]", State(again.Sheets[0], "A1:B2"));
        Is("the same after saving", true, Same(bytes, again.ToArray()));
        // Copied into another workbook the box goes along; a workbook without boxes has no such part.
        using var other = Workbook.Create("Sheet1");
        Is("a workbook without", false, new ZipArchive(new MemoryStream(other.ToArray())).Entries.Any(e => e.FullName.Contains("featurePropertyBag")));
    }

    static bool Same(byte[] one, byte[] two)
    {
        using var first = new ZipArchive(new MemoryStream(one));
        using var second = new ZipArchive(new MemoryStream(two));
        byte[] Bytes(ZipArchiveEntry entry)
        {
            using var stream = entry.Open();
            using var copy = new MemoryStream();
            stream.CopyTo(copy);
            return copy.ToArray();
        }
        return first.Entries.Count == second.Entries.Count && first.Entries.All(e => second.GetEntry(e.FullName) is { } o && Bytes(e).AsSpan().SequenceEqual(Bytes(o)));
    }

    /// <summary>The widths Excel's AutoFit gives columns whose cells are check boxes of a font's size, in pixels at 100 percent.</summary>
    void Fitted()
    {
        foreach (var (points, pixels) in new[] { (6, 16), (7, 17), (8, 19), (9, 19), (10, 19), (11, 23), (12, 23), (13, 25), (14, 29), (15, 30), (16, 31), (18, 33), (20, 39), (22, 41), (24, 43), (36, 63) })
        {
            var (book, sheet) = New();
            using var _ = book;
            sheet.AddCheckBoxes("B2");
            sheet.Format("B2", new FormatChange { FontSize = points });
            sheet.AutoFitColumns("B:B");
            Is($"the width of a box of {points} points", pixels, (int)Math.Round(sheet.ColumnWidth(1) * 7 + 5));
        }
    }

    /// <summary>Which places of a window toggle a check box: the box, and a pixel more at its right and below it.</summary>
    void Pointed()
    {
        var (book, sheet) = New("A3=5");
        using var _ = book;
        sheet.AddCheckBoxes("B2:B4");
        sheet[3, 1] = 7;
        sheet.Merge("D2:E3");
        sheet.AddCheckBoxes("D2:E3");
        var window = new SheetWindow(sheet, 800, 400) { ShowSelection = false };
        (int Left, int Top, int Right, int Bottom)? Box(string range)
        {
            var bounds = window.Bounds(RangeRef.Parse(range))!.Value;
            (int, int, int, int)? found = null;
            for (var y = (int)bounds.Y; y < bounds.Bottom; y++)
            {
                for (var x = (int)bounds.X; x < bounds.Right; x++)
                {
                    if (window.HitTest(x, y) is { Part: WindowPart.CheckBox } hit && hit.Cell == RangeRef.Parse(range).First)
                        found = found is var (l, t, r, b) ? (Math.Min(l, x), Math.Min(t, y), Math.Max(r, x), Math.Max(b, y)) : (x, y, x, y);
                }
            }
            return found is var (left, top, right, bottom) ? (left - (int)bounds.X, top - (int)bounds.Y, right - (int)bounds.X, bottom - (int)bounds.Y) : null;
        }
        Is("a box of 15 pixels", (23, 2, 38, 17), Box("B2") ?? default);
        Is("a cell with a number has none", null, Box("B4"));
        Is("a cell without a box", null, Box("A3"));
        Is("merged cells", (55, 23, 70, 38), Box("D2:E3") ?? default);
        // From right to left a box is found where it is drawn, as a mirror shows it.
        sheet.View = sheet.View with { RightToLeft = true };
        window = new SheetWindow(sheet, 800, 400) { ShowSelection = false };
        Is("a box from right to left", (26, 2, 41, 17), Box("B2") ?? default);
    }
}
