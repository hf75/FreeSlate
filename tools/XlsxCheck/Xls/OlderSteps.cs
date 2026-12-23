using System.Buffers.Binary;
using System.Diagnostics;
using System.Text;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Xls;

namespace XlsxCheck.Xls;

/// <summary>
/// Files from before Excel 97 without Excel, put together here record by record: sheets of Excel 2, 3 and 4, a workbook of
/// Excel 4 and one of Excel 5.0 with names, a note, objects and a chart, one obfuscated with a password, files cut short and
/// with bytes changed.
/// </summary>
public sealed class OlderSteps : SmallSteps
{
    public override string Name => "older";

    public override void Run(string folder)
    {
        foreach (var steps in new[] { Oldest, Third, Fourth, () => FourthWorkbook(folder), () => Fifth(folder), () => Module(folder), () => Dialog(folder), Obfuscated, Damaged })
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

    // ------------------------------------------------------------------------------------------------------------
    // Records

    /// <summary>A stream of records.</summary>
    sealed class Records
    {
        readonly List<byte> bytes = [];

        public int Length => bytes.Count;

        public Records Add(int type, params ReadOnlySpan<byte[]> parts)
        {
            var size = 0;
            foreach (var part in parts)
                size += part.Length;
            bytes.AddRange(W(type, size));
            foreach (var part in parts)
                bytes.AddRange(part);
            return this;
        }

        public Records Add(byte[] stream)
        {
            bytes.AddRange(stream);
            return this;
        }

        public byte[] ToArray() => [.. bytes];
    }

    static byte[] B(params ReadOnlySpan<byte> bytes) => bytes.ToArray();

    static byte[] W(params ReadOnlySpan<int> words)
    {
        var bytes = new byte[words.Length * 2];
        for (var i = 0; i < words.Length; i++)
            BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(i * 2), (ushort)words[i]);
        return bytes;
    }

    static byte[] I(int value) => BitConverter.GetBytes(value);
    static byte[] D(double value) => BitConverter.GetBytes(value);

    /// <summary>Characters behind their number in one byte.</summary>
    static byte[] T(string text) => [(byte)text.Length, .. Encoding.Latin1.GetBytes(text)];

    static byte[] Zeros(int count) => new byte[count];

    // ------------------------------------------------------------------------------------------------------------
    // Sheets of Excel 2, 3 and 4

    /// <summary>The attributes of a cell of Excel 2: locked, the number format and the font, the look.</summary>
    static byte[] Attributes(int format = 0, int font = 0, int look = 0) => [0x40, (byte)(format | font << 6), (byte)look];

    static byte[] SheetOfExcel2() => new Records()
        .Add(0x0009, W(2, 0x10))
        .Add(0x0042, W(1251))
        .Add(0x0031, W(200, 0), T("Arial")).Add(0x0031, W(240, 1), T("Times"))
        .Add(0x001E, T("General")).Add(0x001E, T("0")).Add(0x001E, T("0.00"))
        .Add(0x0024, B(1, 2), W(20 * 256))
        .Add(0x0002, W(0, 0), Attributes(), W(7))
        .Add(0x0003, W(0, 1), Attributes(format: 2, font: 1, look: 0x03), D(2.5))
        .Add(0x0004, W(1, 0), Attributes(), B(1, 0xC6))
        .Add(0x0005, W(1, 1), Attributes(), B(1, 0))
        .Add(0x0005, W(1, 2), Attributes(), B(0x2A, 1))
        // =A1+B1, =A2&"!" with its text, =SUM(A1:B1)
        .Add(0x0006, W(2, 0), Attributes(), D(9.5), B(0, 9, 0x44, 0x00, 0xC0, 0, 0x44, 0x00, 0xC0, 1, 0x03))
        .Add(0x0006, W(2, 1), Attributes(), B(0, 0, 0, 0, 0, 0, 0xFF, 0xFF), B(0, 8, 0x44, 0x01, 0xC0, 0, 0x17, 1, 0x21, 0x08))
        .Add(0x0007, B(2, 0xC6, 0x21))
        .Add(0x0006, W(2, 2), Attributes(), D(9.5), B(0, 10, 0x25, 0x00, 0xC0, 0x00, 0xC0, 0, 1, 0x42, 1, 4))
        .Add(0x000A).ToArray();

    static string Cells(Worksheet sheet, params ReadOnlySpan<string> cells)
    {
        var said = new StringBuilder();
        foreach (var cell in cells)
        {
            var value = sheet[cell];
            said.Append(said.Length > 0 ? " | " : "").Append(value.IsText ? value.Text : value.IsError ? value.Error.Text() : value.IsLogical ? value.Logical ? "TRUE" : "FALSE" : value.IsEmpty ? "-" : value.Number.ToString("R", System.Globalization.CultureInfo.InvariantCulture));
            if (sheet.Formula(cell) is { } formula)
                said.Append(' ').Append(formula);
        }
        return said.ToString();
    }

    void Oldest()
    {
        using var book = Workbook.Open(SheetOfExcel2());
        var sheet = book.Sheets[0];
        Is("Excel 2: the kind of file", WorkbookFormat.OlderExcel, book.Format);
        Is("Excel 2: values, in the file's code page", "7 | 2.5 | Ж | TRUE | #N/A", Cells(sheet, "A1", "B1", "A2", "B2", "C2"));
        Is("Excel 2: formulas", "9.5 =A1+B1 | Ж! =A2&\"!\" | 9.5 =SUM(A1:B1)", Cells(sheet, "A3", "B3", "C3"));
        var look = sheet.Style(0, 1);
        Is("Excel 2: a cell's look", ("Times", 12.0, true, "0.00"), (look.Font.Name, look.Font.Size, look.Font.Bold, look.NumberFormatCode));
        Is("Excel 2: the width of columns", (19.29, 19.29, 8.43), (Math.Round(sheet.ColumnWidth(1), 2), Math.Round(sheet.ColumnWidth(2), 2), Math.Round(sheet.ColumnWidth(3), 2)));
        sheet.SetValue(0, 0, 1);
        book.Calculate();
        Is("Excel 2: it calculates", 3.5, sheet["A3"].Number);
        using var again = Workbook.Open(book.ToArray(WorkbookFormat.OpenXml));
        Is("Excel 2: saved as a package", "3.5 =A1+B1", Cells(again.Sheets[0], "A3"));
        Refused<NotSupportedException>("Excel 2: written as such a file", () => book.ToArray(WorkbookFormat.OlderExcel));
    }

    /// <summary>A sheet of Excel 3 or 4: the same records but for their numbers and a few sizes.</summary>
    static byte[] SheetOfExcel3Or4(bool fourth)
    {
        var records = new Records().Add(fourth ? 0x0409 : 0x0209, W(fourth ? 0x0400 : 0x0300, 0x10, 0));
        Lists(records, fourth);
        Usual(records, fourth);
        // A cell's own format: the second font, 0.00, wrapped, filled with yellow.
        records.Add(fourth ? 0x0443 : 0x0243, B(1, 2), W(fourth ? 0x0001 : 0x4C01), fourth ? B(0x28, 0x4C) : W(0x0008), W(1 | 13 << 6 | 25 << 11), I(1));
        records.Add(0x007D, W(1, 1, 15 * 256, 1, 2, 0))
            .Add(0x0203, W(0, 0, 2), D(-1.25))
            .Add(0x0204, W(0, 1, 1, 4), Encoding.Latin1.GetBytes("Käse"))
            // 1234 as a whole number, and a hundredth of it.
            .Add(0x027E, W(1, 0, 1), I(1234 << 2 | 2)).Add(0x027E, W(1, 1, 1), I(1234 << 2 | 3));
        // =IF(A1<0,"low",2): the functions' numbers have one byte in Excel 3, two in Excel 4.
        byte[] tokens = [0x44, 0x00, 0xC0, 0, 0x1E, 0, 0, 0x09, 0x17, 3, .. "low"u8, 0x1E, 2, 0, 0x42, 3, .. fourth ? W(1) : B(1)];
        records.Add(fourth ? 0x0406 : 0x0206, W(2, 0, 1), B(0, 0, 0, 0, 0, 0, 0xFF, 0xFF), W(0, tokens.Length), tokens).Add(0x0207, W(3), "low"u8.ToArray());
        return records.Add(0x000A).ToArray();
    }

    static void Lists(Records records, bool fourth)
    {
        records.Add(0x0231, W(200, 0, 0x7FFF), T("Arial")).Add(0x0231, W(320, 0x02, 10), T("Times"));
        foreach (var code in new[] { "General", "0", "0.00" })
        {
            if (fourth)
                records.Add(0x041E, W(0), T(code));
            else
                records.Add(0x001E, T(code));
        }
    }

    /// <summary>The style Normal and the format of cells of that style.</summary>
    static void Usual(Records records, bool fourth)
    {
        records.Add(fourth ? 0x0443 : 0x0243, B(0, 0), W(0xFFF5), fourth ? B(0x20, 0) : W(0xFFF0), W(0xCE00), I(0));
        records.Add(fourth ? 0x0443 : 0x0243, B(0, 0), W(1), fourth ? B(0x20, 0) : W(0), W(0xCE00), I(0));
    }

    void Third() => Newer("Excel 3", SheetOfExcel3Or4(false));
    void Fourth() => Newer("Excel 4", SheetOfExcel3Or4(true));

    void Newer(string name, byte[] file)
    {
        using var book = Workbook.Open(file);
        var sheet = book.Sheets[0];
        Is(name + ": values and a formula", "-1.25 | Käse | 1234 | 12.34 | low =IF(A1<0,\"low\",2)", Cells(sheet, "A1", "B1", "A2", "B2", "A3"));
        var look = sheet.Style(0, 0);
        Is(name + ": the font of a cell", ("Times", 16.0, true, (int?)10), (look.Font.Name, look.Font.Size, look.Font.Italic, look.Font.Color?.Index));
        Is(name + ": the rest of its look", ("0.00", true), (look.NumberFormatCode, look.Alignment.WrapText));
        Is(name + ": the width of a column", 14.29, Math.Round(sheet.ColumnWidth(1), 2));
    }

    /// <summary>A workbook of Excel 4: what its sheets share, then each sheet's stream behind its length and name. The second has fonts and formats of its own.</summary>
    static byte[] WorkbookOfExcel4()
    {
        var records = new Records().Add(0x0409, W(0x0400, 0x0100, 0));
        Lists(records, true);
        Usual(records, true);
        records.Add(0x008E, I(0));
        var plain = new Records().Add(0x0409, W(0x0400, 0x10, 0)).Add(0x0203, W(0, 0, 1), D(5)).Add(0x000A).ToArray();
        foreach (var (name, sheet) in new[] { ("One", plain), ("Two", SheetOfExcel3Or4(true)) })
            records.Add(0x008F, I(sheet.Length), T(name)).Add(sheet);
        return records.Add(0x000A).ToArray();
    }

    void FourthWorkbook(string folder)
    {
        var path = Path.Combine(folder, "older.xlw");
        File.WriteAllBytes(path, WorkbookOfExcel4());
        using var book = Workbook.Open(path);
        Is("a workbook of Excel 4: its sheets", "One Two", string.Join(" ", book.Sheets.Select(s => s.Name)));
        Is("a workbook of Excel 4: their cells", ("5", "-1.25 | low =IF(A1<0,\"low\",2)"), (Cells(book.Sheets[0], "A1"), Cells(book.Sheets[1], "A1", "A3")));
        Is("a workbook of Excel 4: the fonts of its second sheet", ("Arial", "Times"), (book.Sheets[0].Style(0, 0).Font.Name, book.Sheets[1].Style(0, 0).Font.Name));
    }

    // ------------------------------------------------------------------------------------------------------------
    // Excel 5.0

    static Records Begin(int kind) => new Records().Add(0x0809, W(0x0500, kind, 0x096C, 0x07C9));

    /// <summary>An object: its kind, its number, its corners (column, part of 1024 of it, row, part of 256 of it, twice), what follows the head.</summary>
    static byte[] Object(int kind, int id, int[] corners, string name, params ReadOnlySpan<byte[]> rest)
    {
        byte[] head = [.. I(1), .. W(kind, id, 0x6010 | 2), .. W(corners), .. W(0, 0), (byte)name.Length, .. Zeros(3)];
        var all = new List<byte>(head);
        foreach (var part in rest)
            all.AddRange(part);
        return [.. all];
    }

    static byte[] Named(string name) => name.Length % 2 == 0 ? [.. T(name), 0] : T(name);

    /// <summary>A reference of Excel 5.0 to cells of the second sheet: absolute, with the place of the sheet twice behind eight bytes that say nothing.</summary>
    static byte[] Area(int row1, int row2, int column1, int column2) => [0x3B, .. W(-1), .. Zeros(8), .. W(1, 1, row1, row2), (byte)column1, (byte)column2];

    static byte[] Chart()
    {
        byte[] Source(int kind, byte[] area) => [(byte)kind, 2, .. W(0, 0, area.Length), .. area];
        var records = Begin(0x20).Add(0x1001, W(0)).Add(0x1002, I(0), I(0), I(300 << 16), I(200 << 16)).Add(0x1033)
            .Add(0x1003, W(1, 1, 2, 2, 0, 0)).Add(0x1033)
            .Add(0x1051, B(0, 1), W(0, 0, 0)).Add(0x100D, W(0), T("Sold"))
            .Add(0x1051, Source(1, Area(0, 1, 1, 1))).Add(0x1051, Source(2, Area(0, 1, 0, 0))).Add(0x1045, W(0))
            .Add(0x1034)
            .Add(0x1044, B(2, 0, 0, 0)).Add(0x1046, W(1))
            .Add(0x1041, W(0), I(0), I(0), I(0), I(0)).Add(0x1033)
            .Add(0x101D, W(0), Zeros(16)).Add(0x1033).Add(0x1020, W(1, 1, 1, 1)).Add(0x1034)
            .Add(0x101D, W(1), Zeros(16)).Add(0x1033).Add(0x101F, Zeros(40), W(0x011F)).Add(0x1034)
            .Add(0x1014, Zeros(16), W(0, 0)).Add(0x1033).Add(0x1017, W(0, 150, 0)).Add(0x1034)
            .Add(0x1034)
            .Add(0x1034);
        return records.Add(0x000A).ToArray();
    }

    /// <summary>The records of a workbook with two sheets, the second hidden: a formula from sheet to sheet, a name, a note, merged words, a rectangle, a text and a chart.</summary>
    static byte[] WorkbookOfExcel5()
    {
        Records Globals(int first, int second)
        {
            var records = Begin(0x05).Add(0x0042, W(1252));
            for (var i = 0; i < 4; i++)
                records.Add(0x0031, W(200, i == 1 ? 0x08 : 0, i == 1 ? 12 : 0x7FFF, i == 1 ? 700 : 400, 0), B(0, 0, 0, 0), T("Arial"));
            records.Add(0x041E, W(164), T("0.0\" kg\""));
            // The style Normal, the format of cells, one with the struck font and the format of weights.
            records.Add(0x00E0, W(0, 0, 0xFFF5, 0x0020, 0x20C0, 0, 0, 0)).Add(0x00E0, W(0, 0, 0x0001, 0x0020, 0x20C0, 0, 0, 0)).Add(0x00E0, W(1, 164, 0x0001, 0x0C22, 0x20C0, 0, 0, 0));
            records.Add(0x0293, W(0x8000), B(0, 0xFF)).Add(0x0085, I(first), W(0), T("Main")).Add(0x0085, I(second), W(1), T("Data"));
            // A name for the cells of the second sheet: flags, no key, the lengths of name and formula, no sheet of its own.
            var area = Area(0, 1, 1, 1);
            records.Add(0x0018, W(0), B(0, 6), W(area.Length, 0, 0), Zeros(4), "Weight"u8.ToArray(), area);
            return records.Add(0x000A);
        }
        // =Data!B2*2 and =SUM(Weight)
        byte[] twice = [0x5A, .. W(-1), .. Zeros(8), .. W(1, 1, 1), 1, 0x1E, 2, 0, 0x05], sum = [0x23, .. W(1), .. Zeros(12), 0x42, 1, .. W(4)];
        const string note = "Größe";
        byte[] frame = [9, 13, 1, 0, 8, 0, 1, 0, .. W(1)], plain = [9, 65, 1, 0, 8, 0, 1, 1, .. W(0)];
        const string words = "Two\nlines";
        var main = Begin(0x10).Add(0x0208, W(0, 0, 3, 510, 0, 0, 0x01C0, 15))
            .Add(0x0006, W(0, 0, 2), D(5), W(0), I(0), W(twice.Length), twice)
            .Add(0x0006, W(1, 0, 1), D(4), W(0), I(0), W(sum.Length), sum)
            // Text whose second part has another font.
            .Add(0x00D6, W(0, 1, 1, 6), "bitter"u8.ToArray(), B(1, 3, 1))
            .Add(0x001C, W(1, 0, note.Length), Encoding.Latin1.GetBytes(note))
            .Add(0x005D, Object(2, 1, [1, 512, 3, 128, 3, 0, 6, 0], "Box", frame, Named("Box")))
            .Add(0x005D, Object(6, 2, [4, 0, 3, 0, 6, 0, 6, 0], "", plain, W(words.Length, 0, 0, 0, 0, 0x0214, 0), Zeros(12), Encoding.ASCII.GetBytes(words + "\0")))
            .Add(0x005D, Object(5, 3, [1, 0, 8, 0, 6, 0, 20, 0], "", plain, Zeros(18)))
            .Add(Chart())
            .Add(0x023E, W(0x06B6, 0, 0, 0, 0)).Add(0x000A).ToArray();
        var data = Begin(0x10).Add(0x0204, W(0, 0, 1, 1), "a"u8.ToArray()).Add(0x0203, W(0, 1, 1), D(1.5)).Add(0x0204, W(1, 0, 1, 1), "b"u8.ToArray()).Add(0x0203, W(1, 1, 1), D(2.5))
            .Add(0x023E, W(0x00B6, 0, 0, 0, 0)).Add(0x000A).ToArray();
        var length = Globals(0, 0).Length;
        return Globals(length, length + main.Length).Add(main).Add(data).ToArray();
    }

    /// <summary>
    /// The records of a workbook whose second of three sheets is a module: later versions keep programs elsewhere and show
    /// no such sheet, but the numbers of the sheets in formulas, names and windows count it.
    /// </summary>
    static byte[] WorkbookWithModule()
    {
        static Records Globals(int first, int second, int third)
        {
            byte[] cell = [0x3A, .. W(-1), .. Zeros(8), .. W(2, 2, 0), 1];
            var records = Begin(0x05).Add(0x0042, W(1252)).Add(0x003D, W(0, 0, 9000, 6000, 0x38, 2, 1, 1, 600));
            for (var i = 0; i < 4; i++)
                records.Add(0x0031, W(200, 0, 0x7FFF, 400, 0), B(0, 0, 0, 0), T("Arial"));
            return records.Add(0x00E0, W(0, 0, 0xFFF5, 0x0020, 0x20C0, 0, 0, 0)).Add(0x00E0, W(0, 0, 0x0001, 0x0020, 0x20C0, 0, 0, 0)).Add(0x0293, W(0x8000), B(0, 0xFF))
                .Add(0x0085, I(first), W(0), T("Main")).Add(0x0085, I(second), B(0, 6), T("Module1")).Add(0x0085, I(third), W(0), T("Data"))
                .Add(0x0018, W(0), B(0, 6), W(cell.Length, 3, 3), Zeros(4), "Weight"u8.ToArray(), cell).Add(0x000A);
        }
        byte[] other = [0x5A, .. W(-1), .. Zeros(8), .. W(2, 2, 0), 1];
        var main = Begin(0x10).Add(0x0006, W(0, 0, 1), D(7), W(0), I(0), W(other.Length), other).Add(0x023E, W(0x00B6, 0, 0, 0, 0)).Add(0x000A).ToArray();
        var module = Begin(0x06).Add(0x000A).ToArray();
        var data = Begin(0x10).Add(0x0203, W(0, 1, 1), D(7)).Add(0x023E, W(0x06B6, 0, 0, 0, 0)).Add(0x000A).ToArray();
        var length = Globals(0, 0, 0).Length;
        return Globals(length, length + main.Length, length + main.Length + module.Length).Add(main).Add(module).Add(data).ToArray();
    }

    /// <summary>The records of a workbook with a sheet and a dialog, whose button is the one Enter presses and closes it.</summary>
    static byte[] WorkbookWithDialog()
    {
        static Records Globals(int first, int second)
        {
            var records = Begin(0x05).Add(0x0042, W(1252));
            for (var i = 0; i < 4; i++)
                records.Add(0x0031, W(200, 0, 0x7FFF, 400, 0), B(0, 0, 0, 0), T("Arial"));
            return records.Add(0x00E0, W(0, 0, 0xFFF5, 0x0020, 0x20C0, 0, 0, 0)).Add(0x00E0, W(0, 0, 0x0001, 0x0020, 0x20C0, 0, 0, 0)).Add(0x0293, W(0x8000), B(0, 0xFF))
                .Add(0x0085, I(first), W(0), T("Main")).Add(0x0085, I(second), W(0), T("Dialog1")).Add(0x000A);
        }
        var main = Begin(0x10).Add(0x0203, W(0, 1, 1), D(7)).Add(0x023E, W(0x06B6, 0, 0, 0, 0)).Add(0x000A).ToArray();
        byte[] look = [0x43, 0x43, 1, 0, 8, 0, 1, 0, 0, 0];
        // Behind the turn of the text six bytes, then what the button does and its key.
        var dialog = Begin(0x10).Add(0x0081, W(0x04D1))
            .Add(0x005D, Object(7, 1, [10, 0, 4, 0, 14, 0, 6, 0], "", look, W(2, 0, 0, 0, 0, 0x0224, 0, 0, 0, 0, 0x09, 0, 0), "OK"u8.ToArray()))
            .Add(0x023E, W(0x00B6, 0, 0, 0, 0)).Add(0x000A).ToArray();
        var length = Globals(0, 0).Length;
        return Globals(length, length + main.Length).Add(main).Add(dialog).ToArray();
    }

    void Dialog(string folder)
    {
        var path = Path.Combine(folder, "dialog.xls");
        File.WriteAllBytes(path, CompoundFileWriter.Write(("Book", WorkbookWithDialog())));
        using var book = Workbook.Open(path);
        using var zip = new System.IO.Compression.ZipArchive(new MemoryStream(book.ToArray()));
        string Part(string name) => zip.Entries.FirstOrDefault(e => e.FullName.StartsWith(name, StringComparison.Ordinal)) is { } entry ? new StreamReader(entry.Open()).ReadToEnd() : "";
        var (sheet, controls) = (Part("xl/dialogsheets/sheet"), Part("xl/drawings/vmlDrawing"));
        Is("Excel 5.0: a dialog", (true, false, true, true), (sheet.Contains("<dialogsheet ", StringComparison.Ordinal), sheet.Contains("<sheetData", StringComparison.Ordinal),
            controls.Contains(">OK</font>", StringComparison.Ordinal), controls.Contains("<x:Default/><x:Dismiss/>", StringComparison.Ordinal)));
    }

    void Module(string folder)
    {
        var path = Path.Combine(folder, "module.xls");
        File.WriteAllBytes(path, CompoundFileWriter.Write(("Book", WorkbookWithModule())));
        using var book = Workbook.Open(path);
        Is("Excel 5.0: a module is no sheet", ("Main, Data", "Data", "7 =Data!$B$1", "=Data!$B$1 on Data"),
            (string.Join(", ", book.Sheets.Select(s => s.Name)), book.ActiveSheet.Name, Cells(book.Sheets[0], "A1"), string.Join(", ", book.Names.Select(n => n.Formula + " on " + n.Sheet?.Name))));
    }

    void Fifth(string folder)
    {
        var path = Path.Combine(folder, "older.xls");
        File.WriteAllBytes(path, CompoundFileWriter.Write(("Book", WorkbookOfExcel5())));
        using var book = Workbook.Open(path);
        var sheet = book.Sheets[0];
        Is("Excel 5.0: the kind of file and its sheets", (WorkbookFormat.OlderExcel, "Main Visible, Data Hidden"), (book.Format, string.Join(", ", book.Sheets.Select(s => s.Name + " " + s.Visibility))));
        Is("Excel 5.0: formulas from sheet to sheet and by name", "5 =Data!$B$2*2 | 4 =SUM(Weight)", Cells(sheet, "A1", "A2"));
        Is("Excel 5.0: the name", "=Data!$B$1:$B$2", book.Names["Weight"]?.Formula);
        var look = sheet.Style(0, 0);
        Is("Excel 5.0: a cell's look", (true, true, "0.0\" kg\""), (look.Font.Bold, look.Font.Strike, look.NumberFormatCode));
        Is("Excel 5.0: a text of two fonts", ("bitter", 2), (sheet.RichText(0, 1)?.Text, sheet.RichText(0, 1)?.Runs(look.Font, book.Styles.DefaultFont).Count ?? 0));
        Is("Excel 5.0: a note", "Größe", sheet.Note(1, 0)?.Text);
        Is("Excel 5.0: its objects", "Shape Box, Shape, Chart", string.Join(", ", sheet.Drawings.Select(d => d.Kind + (d.Name == "Box" ? " Box" : ""))));
        Is("Excel 5.0: the words of a text", words, sheet.Drawings.ElementAtOrDefault(1)?.Text?.ReplaceLineEndings("\n"));
        var chart = sheet.Charts.FirstOrDefault();
        Is("Excel 5.0: a chart", (1, "Data!$B$1:$B$2", "Data!$A$1:$A$2"), (chart?.Series.Count ?? 0, chart?.Series[0].Values, chart?.Series[0].Categories));
        book.Sheets[1].SetValue(1, 1, 10);
        book.Calculate();
        Is("Excel 5.0: it calculates", (20.0, 11.5), (sheet["A1"].Number, sheet["A2"].Number));
        using var again = Workbook.Open(book.ToArray());
        Is("Excel 5.0: saved as a package", ("20 =Data!$B$2*2", 3), (Cells(again.Sheets[0], "A1"), again.Sheets[0].Drawings.Count));
    }

    const string words = "Two\nlines";

    // ------------------------------------------------------------------------------------------------------------
    // Passwords and damage

    /// <summary>The records of a workbook obfuscated with a password: the head of each record and what tells where things stand stay as they are.</summary>
    static byte[] Hide(byte[] stream, string password)
    {
        var letters = Encoding.ASCII.GetBytes(password);
        var key = XlsCrypto.XorKey(letters);
        var mask = XlsCrypto.Mask(letters, key);
        // The record that tells of the password stands behind the first one, and everything after it moves by its length.
        var first = 4 + BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(2));
        byte[] tells = [.. W(0x002F, 4, key, XlsCrypto.XorHash(letters))];
        byte[] hidden = [.. stream[..first], .. tells, .. stream[first..]];
        for (var at = first + tells.Length; at + 4 <= hidden.Length;)
        {
            int type = BinaryPrimitives.ReadUInt16LittleEndian(hidden.AsSpan(at)), size = BinaryPrimitives.ReadUInt16LittleEndian(hidden.AsSpan(at + 2));
            var from = at + 4;
            if (type == 0x0085)
            {
                BinaryPrimitives.WriteInt32LittleEndian(hidden.AsSpan(from), BinaryPrimitives.ReadInt32LittleEndian(hidden.AsSpan(from)) + tells.Length);
                from += 4;
            }
            if (type != 0x0809)
            {
                for (var i = from; i < at + 4 + size; i++)
                    hidden[i] = (byte)(byte.RotateLeft(hidden[i], 5) ^ mask[(i + size) % 16]);
            }
            at += 4 + size;
        }
        return hidden;
    }

    void Obfuscated()
    {
        var file = CompoundFileWriter.Write(("Book", Hide(WorkbookOfExcel5(), "secret")));
        using (var book = Workbook.Open(file, "secret"))
            Is("a file with a password", "5 =Data!$B$2*2 | 4 =SUM(Weight)", Cells(book.Sheets[0], "A1", "A2"));
        Refused<PasswordException>("a wrong password", () => Workbook.Open(file, "Secret").Dispose());
        Refused<PasswordException>("no password", () => Workbook.Open(file).Dispose());
    }

    /// <summary>Every kind of file cut after each of its bytes and with each of its bytes changed: it opens, or it is said to be damaged.</summary>
    void Damaged()
    {
        var clock = Stopwatch.StartNew();
        foreach (var (name, file) in new[] { ("Excel 2", SheetOfExcel2()), ("Excel 3", SheetOfExcel3Or4(false)), ("Excel 4", SheetOfExcel3Or4(true)), ("a workbook of Excel 4", WorkbookOfExcel4()), ("Excel 5.0", WorkbookOfExcel5()) })
        {
            var wrong = new HashSet<string>();
            void Try(byte[] bytes)
            {
                try
                {
                    XlsxParts.Write(XlsReader.Read(bytes, "Sheet1"));
                }
                catch (Exception e) when (e is InvalidDataException or FormatException or NotSupportedException or PasswordException)
                {
                    // Said to be damaged.
                }
                catch (Exception e)
                {
                    wrong.Add(e.GetType().Name + " " + (e.StackTrace ?? "").Split('\n')[0].Trim());
                }
            }
            for (var i = 0; i < file.Length; i++)
            {
                Try(file[..i]);
                foreach (var value in new byte[] { 0xFF, 0x00 })
                {
                    var changed = (byte[])file.Clone();
                    changed[i] = value;
                    Try(changed);
                }
            }
            Is("damaged files of " + name, "", string.Join("; ", wrong));
        }
        Is("none of the damaged files hangs", true, clock.Elapsed < TimeSpan.FromMinutes(2));
        Refused<InvalidDataException>("a file with the version of none", () => Workbook.Open(new Records().Add(0x0009, W(7)).ToArray()).Dispose());
    }
}
