using System.IO.Compression;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Mashup;

/// <summary>
/// The files questions of M read (tests/corpus/xlsx/questions/m/files), all made here. In questions and answers the path of
/// their folder is written %FILES%.
/// </summary>
static class MashupFiles
{
    const string Sign = "%FILES%";

    public static string Folder => Path.GetFullPath(Path.Combine(Repo.Corpus, "questions", "m", "files"));

    /// <summary>A question with the path the folder has on this machine, and the address of the site that answers here.</summary>
    public static string With(string text) => MashupWeb.With(text.Replace(Sign, Folder, StringComparison.Ordinal));

    /// <summary>An answer without them.</summary>
    public static string Without(string text) => MashupWeb.Without(text)
        .Replace(Folder.Replace(@"\", @"\\"), Sign, StringComparison.OrdinalIgnoreCase)
        .Replace(Folder, Sign, StringComparison.OrdinalIgnoreCase)
        .Replace(Folder.Replace('\\', '/'), Sign, StringComparison.OrdinalIgnoreCase);

    public static void Make()
    {
        Directory.CreateDirectory(Folder);
        Kinds().Save(Path.Combine(Folder, "kinds.xlsx"));
        Columns().Save(Path.Combine(Folder, "columns.xlsx"));
        Columns().Save(Path.Combine(Folder, "columns-1904.xlsx"));
        Change(Path.Combine(Folder, "columns-1904.xlsx"), "xl/workbook.xml", text => text.Replace("<bookViews>", "<workbookPr date1904=\"1\"/><bookViews>", StringComparison.Ordinal));
        Names().Save(Path.Combine(Folder, "names.xlsx"));
        Sizes(Path.Combine(Folder, "sizes.xlsx"));
        More().Save(Path.Combine(Folder, "more.xlsx"));
        MashupPdfs.Make(Folder);
        var inner = Directory.CreateDirectory(Path.Combine(Folder, "folder", "inner")).FullName;
        File.WriteAllText(Path.Combine(Folder, "folder", "one.txt"), "one\r\ntwo\r\n", new UTF8Encoding(false));
        File.WriteAllText(Path.Combine(Folder, "folder", "Two.CSV"), "a,b\r\n1,2\r\n3,4\r\n", new UTF8Encoding(false));
        File.WriteAllText(Path.Combine(Folder, "folder", "no-extension"), "", new UTF8Encoding(false));
        File.WriteAllText(Path.Combine(inner, "three.json"), "{\"a\": [1, 2]}", new UTF8Encoding(false));
    }

    static void Put(Worksheet sheet, string cell, CellValue value, string? format = null)
    {
        sheet[cell] = value;
        if (format != null)
            sheet.Format(cell, new FormatChange { NumberFormat = format });
    }

    /// <summary>A sheet for each kind of thing a sheet can hold.</summary>
    static Workbook Kinds()
    {
        var book = Workbook.Create("Kinds", "Offset", "Empty", "Hidden", "Very hidden", "Headers", "Merged", "Formats", "Formulas");
        var sheet = book.Sheets[0];
        string[] names = ["Whole", "Real", "Text", "Mixed", "Logical", "Date", "Moment", "Time", "Percent", "Money", "Blank", "Error", "Long"];
        for (var i = 0; i < names.Length; i++)
            sheet[0, i] = names[i];
        for (var i = 1; i <= 3; i++)
        {
            var row = i + 1;
            Put(sheet, $"A{row}", i);
            Put(sheet, $"B{row}", i + 0.25);
            Put(sheet, $"C{row}", "text " + i);
            Put(sheet, $"D{row}", i switch { 1 => 1, 2 => "two", _ => true });
            Put(sheet, $"E{row}", i % 2 == 1);
            Put(sheet, $"F{row}", 45000 + i, "yyyy-mm-dd");
            Put(sheet, $"G{row}", 45000.5 + i, "yyyy-mm-dd hh:mm");
            Put(sheet, $"H{row}", i / 8.0, "hh:mm:ss");
            Put(sheet, $"I{row}", i / 10.0, "0%");
            Put(sheet, $"J{row}", i * 1000.5, "#,##0.00 \"€\"");
            Put(sheet, $"M{row}", 1234567890123456 * i);
        }
        Put(sheet, "L2", CellError.DivisionByZero);
        Put(sheet, "L3", CellError.NotAvailable);
        Put(sheet, "L4", 1);

        // Rows and columns before, between and behind what there is; a cell with a format alone.
        var offset = book.Sheets[1];
        Put(offset, "C4", "x");
        Put(offset, "E4", "y");
        Put(offset, "C6", 1);
        Put(offset, "E7", 2);
        Put(offset, "G9", CellValue.Empty, "0.00");

        Put(book.Sheets[3], "A1", "hidden");
        book.Sheets[3].Visibility = SheetVisibility.Hidden;
        Put(book.Sheets[4], "A1", "very hidden");
        book.Sheets[4].Visibility = SheetVisibility.VeryHidden;

        // What names of columns are made of.
        var headers = book.Sheets[5];
        CellValue[] heads = ["a", "a", CellValue.Empty, 5, 1.5, true, 45000, "Column3", " b ", "A", CellError.DivisionByZero, "x\ny"];
        for (var i = 0; i < heads.Length; i++)
        {
            headers[0, i] = heads[i];
            headers[1, i] = i;
        }
        headers.Format("G1", new FormatChange { NumberFormat = "yyyy-mm-dd" });

        var merged = book.Sheets[6];
        Put(merged, "A1", "over two");
        Put(merged, "C1", "alone");
        Put(merged, "A2", 1);
        Put(merged, "B2", 2);
        Put(merged, "C2", 3);
        merged.Merge("A1:B1");
        merged.Merge("A2:A3");

        // Which formats of numbers make a date of one.
        var formats = book.Sheets[7];
        string[] codes =
        [
            "General", "0.00", "yyyy", "m", "d", "h", "s", "mm:ss", "[h]:mm", "[mm]", "[ss].00", "h:mm AM/PM", "yyyy-mm-dd", "yyyy-mm-dd hh:mm:ss", "d. mmmm yyyy", "[$-407]d. mmmm yyyy",
            "\"year\" 0", "\\y0", "0 \"d\"", "@", "General;[Red]-General", "[Red]yyyy", "yyyy;0", "0;yyyy", "# ?/?", "0.00E+00", "ge", "aaaa", "mmm-yy", "hh:mm:ss.000", "[$-F800]dddd, mmmm dd, yyyy",
            "[$-F400]h:mm:ss AM/PM", "\"\"", ";;;", "_-* #,##0.00 €_-", "[<1]h:mm;0", "[h]", "dddd",
        ];
        for (var i = 0; i < codes.Length; i++)
        {
            formats[i, 0] = codes[i];
            foreach (var (column, number) in new[] { ("B", 45000.0), ("C", 45000.25), ("D", 0.25), ("E", 1.0) })
                Put(formats, $"{column}{i + 1}", number, codes[i]);
        }

        var formulas = book.Sheets[8];
        formulas.SetFormula("A1", "1+1");
        formulas.SetFormula("A2", "\"a\"&\"b\"");
        formulas.SetFormula("A3", "TRUE");
        formulas.SetFormula("A4", "1/0");
        formulas.SetFormula("A5", "\"\"");
        formulas.SetFormula("A6", "DATE(2024,2,29)");
        formulas.Format("A6", new FormatChange { NumberFormat = "yyyy-mm-dd" });
        Put(formulas, "B1", "");
        Put(formulas, "B2", " ");
        Put(formulas, "B3", "'");
        Put(formulas, "B4", "line\nbreak");
        Put(formulas, "B5", "tab\tand \"quotes\"");
        Put(formulas, "B6", "_x0041_");
        book.Calculate();
        return book;
    }

    /// <summary>Columns without a heading, each of values that say something of its type.</summary>
    static Workbook Columns()
    {
        const string date = "yyyy-mm-dd", moment = "yyyy-mm-dd hh:mm", time = "hh:mm";
        (CellValue Value, string? Format)[][] columns =
        [
            [(1, null), (2, null), (3, null)],
            [(1, null), (2.5, null), (CellValue.Empty, null)],
            [("a", null), ("b", null), (CellValue.Empty, null)],
            [(true, null), (false, null), (true, null)],
            [(45000, date), (45001, date), (45002, date)],
            [(45000, date), (45001.5, moment), (45002, date)],
            [(0.25, time), (0.5, time), (0.75, time)],
            [(1, null), ("a", null), (2, null)],
            [(45000, date), (1, null), (2, null)],
            [(CellError.NotAvailable, null), (1, null), (2, null)],
            [(CellValue.Empty, null), (CellValue.Empty, null), (1, null)],
            [(1, "0%"), (0.5, "0%"), (0.25, "0%")],
            [(true, null), (1, null), (0, null)],
            [(0.25, time), (45000, date), (45000.25, moment)],
            [(1.25, "[h]:mm"), (2, "[h]:mm"), (0, "[h]:mm")],
            [(60, date), (59, date), (61, date)],
            [(0, date), (1, date), (2, date)],
            [(-1, date), (2958465, date), (2958466, date)],
            [("1", null), ("2", null), ("3", null)],
            [(1e20, null), (1e-20, null), (0.1, null)],
            [(CellError.NotAvailable, null), (CellError.DivisionByZero, null), (CellError.Name, null)],
            [(12.5, "#,##0.00 \"€\""), (1, "$#,##0"), (2, "[$$-409]#,##0.00")],
        ];
        var book = Workbook.Create("Columns");
        var sheet = book.Sheets[0];
        for (var c = 0; c < columns.Length; c++)
        {
            for (var r = 0; r < columns[c].Length; r++)
            {
                sheet[r, c] = columns[c][r].Value;
                if (columns[c][r].Format is { } format)
                    sheet.Format(new RangeRef(r, c, r, c), new FormatChange { NumberFormat = format });
            }
        }
        return book;
    }

    /// <summary>Tables, and names of every sort.</summary>
    static Workbook Names()
    {
        var book = Workbook.Create("Data", "Other data", "Zero");
        var sheet = book.Sheets[0];
        string[] heads = ["Item", "Price", "Day"];
        for (var i = 0; i < 3; i++)
            sheet[1, i + 1] = heads[i];
        for (var i = 1; i <= 3; i++)
        {
            sheet[i + 1, 1] = "item " + i;
            sheet[i + 1, 2] = i * 1.5;
            sheet[i + 1, 3] = 45000 + i;
        }
        sheet.Format("D3:D5", new FormatChange { NumberFormat = "yyyy-mm-dd" });
        sheet.AddTable("B2:D5", "Sales").ShowTotals = true;
        for (var i = 0; i < 3; i++)
        {
            sheet[i, 7] = i;
            sheet[i, 8] = "x" + i;
        }
        sheet.AddTable("H1:I3", "Bare", headers: false);
        var other = book.Sheets[1];
        for (var r = 0; r < 4; r++)
        {
            for (var c = 0; c < 3; c++)
                other[r, c] = 10 * r + c;
        }
        book.Names.Set("Box", "'Other data'!$A$1:$B$3");
        book.Names.Set("One", "'Other data'!$C$2");
        book.Names.Set("Constant", "5");
        book.Names.Set("Moving", "OFFSET('Other data'!$A$1,0,0,2,2)");
        book.Names.Set("Two_areas", "'Other data'!$A$1:$A$2,'Other data'!$C$1:$C$2");
        book.Names.Set("Column", "'Other data'!$B:$B");
        book.Names.Set("Nowhere", "#REF!");
        book.Names.Set("Unused", "Zero!$A$1:$B$2");
        book.Names.Set("Local", "Data!$B$3:$C$4", sheet);
        book.Names.Set("Local", "'Other data'!$A$1", other);
        book.Names.Set("Secret", "Data!$B$3").Hidden = true;
        book.Names.Set("ab", "Data!$B$2:$B$3");
        other.AutoFilter("A1:C4");
        book.Calculate();
        return book;
    }

    /// <summary>What the other files leave open: more formats and dates, columns whose kind changes far down, ranges beyond what there is.</summary>
    static Workbook More()
    {
        var book = Workbook.Create("Block", "Formats", "Numbers", "Deep", "Heads", "Tables");
        var block = book.Sheets[0];
        for (var r = 0; r < 3; r++)
        {
            for (var c = 0; c < 3; c++)
                block[r + 2, c + 2] = 10 * r + c;
        }

        var formats = book.Sheets[1];
        string[] codes =
        [
            "[h]:mm:ss", "[mm]:ss", "yyyy h", "d h", "yy", "mmmm", "mmmmm", "mm-dd", "d/m", "yyyy/m", "m s", "h s", "ss.0", "m:ss", "mm:ss.0", "dd ddd", "d d", "yyyy yy", "hh AM/PM", "\"d\"-m",
            "\\d-m", "e/m", "yyyy\"-\"m\"-\"", "d. m", "[Blue]d-m", "[$€-407]d-m", "d-m;@", "0;d-m", "d-m;0", ";d-m", "m/d/yyyy", "d-mmm-yy", "d-mmm", "h:mm", "h:mm:ss", "m/d/yyyy h:mm", "mm:ss",
            "yyyy mmmm dddd", "h:mm;@", "dddd h", "d.", "[h]:mm;@", "yyyy-mm-dd;;", "[s]", "[h] m s", "y", "ddd m", "h m", "m h", "m d h",
        ];
        for (var i = 0; i < codes.Length; i++)
        {
            formats[i, 0] = codes[i];
            foreach (var (column, number) in new[] { ("B", 45000.0), ("C", 45000.25), ("D", 0.25), ("E", -1.5) })
                Put(formats, $"{column}{i + 1}", number, codes[i]);
        }

        // Numbers as days, as texts and as they are.
        var numbers = book.Sheets[2];
        double[] some = [-0.5, -1.25, -657434, -657435, -657434.5, 2958465.5, 2958465.99999999, 60.5, 60.99, 45000.123456789, 45000.9999999, 45000.99999999999, 1e20, 1e-20, 1234567.891, 1.0 / 3, 123456789012345678, 0.1 + 0.2];
        for (var i = 0; i < some.Length; i++)
        {
            Put(numbers, $"A{i + 1}", some[i], "yyyy-mm-dd");
            Put(numbers, $"B{i + 1}", some[i], "@");
            Put(numbers, $"C{i + 1}", some[i]);
        }

        // In each column one text among numbers, each further down.
        var deep = book.Sheets[3];
        int[] places = [10, 50, 51, 100, 101, 200, 201, 500, 501, 1000, 1001, 1100];
        for (var c = 0; c < places.Length; c++)
        {
            for (var r = 1; r <= 1200; r++)
                deep[r - 1, c] = r == places[c] ? "text" : r;
        }

        var heads = book.Sheets[4];
        CellValue[] names = [1e20, 1e-20, 1e30, 0.1, 1.0 / 3, 123456789012, -5, 1e15, "x", "x", "x1", "x", "", " ", "", "Column17", true, false, 1e-5, 1.5e300, 0, 1234567.891, 1e16, 12345678901234567];
        for (var i = 0; i < names.Length; i++)
        {
            heads[0, i] = names[i];
            heads[1, i] = i;
        }

        var tables = book.Sheets[5];
        for (var r = 0; r < 3; r++)
        {
            for (var c = 0; c < 8; c++)
                tables[r, c] = r == 0 ? "h" + c : r * c;
        }
        tables.AddTable("D1:E3", "Second");
        tables.AddTable("A1:B3", "First");
        tables[0, 9] = "alone";
        tables.AddTable("J1:J2", "NoRows");
        block.AddTable("C3:E5", "Whole", headers: false);
        book.Names.Set("Rows", "Block!$3:$4");
        book.Names.Set("Beyond", "Block!$D$4:$G$9");
        book.Names.Set("Before", "Block!$A$1:$C$4");
        book.Names.Set("Under", "Block!$A$20:$B$21");
        book.Names.Set("All", "Block!$A:$XFD");
        book.Names.Set("Formats", $"Formats!$A$1:$E${codes.Length}");
        book.Names.Set("Numbers", $"Numbers!$A$1:$C${some.Length}");
        book.Names.Set("Heads", "Heads!$A$1:$X$2");
        book.Names.Set("Written", "Block!$D$4", block);
        book.Calculate();
        return book;
    }

    /// <summary>Sheets whose parts say another size than they have.</summary>
    static void Sizes(string path)
    {
        var book = Workbook.Create("Small", "Large", "None", "Away");
        foreach (var sheet in book.Sheets)
        {
            for (var r = 0; r < 4; r++)
            {
                for (var c = 0; c < 3; c++)
                    sheet[sheet.Name == "Away" ? r + 5 : r, sheet.Name == "Away" ? c + 3 : c] = 10 * r + c;
            }
        }
        book.Save(path);
        string[] said = ["A1:B2", "A1:E9", "", "B2:F7"];
        for (var i = 0; i < said.Length; i++)
        {
            var dimension = said[i].Length == 0 ? "" : $"<dimension ref=\"{said[i]}\"/>";
            Change(path, $"xl/worksheets/sheet{i + 1}.xml", text =>
            {
                var at = text.IndexOf("<dimension", StringComparison.Ordinal);
                var end = at < 0 ? text.IndexOf("<sheetData", StringComparison.Ordinal) : text.IndexOf("/>", at, StringComparison.Ordinal) + 2;
                return text[..(at < 0 ? end : at)] + dimension + text[end..];
            });
        }
    }

    static void Change(string path, string part, Func<string, string> change)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update);
        var entry = zip.GetEntry(part) ?? throw new InvalidOperationException("There is no part " + part);
        string text;
        using (var reader = new StreamReader(entry.Open(), Encoding.UTF8))
            text = reader.ReadToEnd();
        entry.Delete();
        using var writer = new StreamWriter(zip.CreateEntry(part).Open(), new UTF8Encoding(false));
        writer.Write(change(text));
    }
}
