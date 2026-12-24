using System.IO.Compression;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Styles;
using FreeSlate.Xlsx.Xlsb;

namespace XlsxCheck.Cube;

// What Excel's files leave out or hold in records: the names of members that follow from their values, and the values of tables without a sheet.
sealed partial class ModelMoreSteps
{
    /// <summary>A workbook's file with the markup of some parts changed.</summary>
    static byte[] Edited(byte[] file, string part, Func<string, string> edit)
    {
        using var stream = new MemoryStream();
        stream.Write(file);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            foreach (var entry in archive.Entries.Where(e => e.FullName.StartsWith(part, StringComparison.Ordinal)).ToList())
            {
                using var content = entry.Open();
                var text = new StreamReader(content).ReadToEnd();
                content.SetLength(0);
                content.Write(System.Text.Encoding.UTF8.GetBytes(edit(text)));
            }
        }
        return stream.ToArray();
    }

    /// <summary>
    /// Excel 16 lists no names for the members of these columns (cachedUniqueNames), and PivotItem.Name says what they are: the texts here. For whole
    /// numbers, days with a time and the levels of hierarchies it lists them.
    /// </summary>
    void Unlisted()
    {
        var book = Workbook.Create("P");
        var data = book.AddSheet("Data");
        (data["A1"], data["B1"], data["C1"], data["D1"], data["E1"]) = ("Part", "Paid", "Day", "Note", "Amount");
        string[] notes = ["n0", "n1", "", "a]b & c", "n4", "n5"];
        for (var i = 0; i < 6; i++)
        {
            (data[i + 1, 0], data[i + 1, 1], data[i + 1, 2], data[i + 1, 4]) = (i % 3 * 2.5 + 0.1 * (i % 2), i % 2 == 0, 45599 + i % 2, 10 + i);
            if (notes[i].Length > 0)
                data[i + 1, 3] = notes[i];
        }
        data.Format("C2:C7", new FormatChange { NumberFormat = "yyyy-mm-dd" });
        book.Model.AddTable(data.AddTable("A1:E7", "Orders"));
        var sheet = book.Sheets[0];
        string[] columns = ["Part", "Paid", "Day", "Note"];
        foreach (var (at, column) in columns.Index())
        {
            var table = sheet.AddPivotTable(new CellRef(2, at * 3).ToString(), book.Model);
            table.AddRowField($"Orders[{column}]");
            table.AddDataField("Orders[Amount]");
        }
        var listed = 0;
        var file = Edited(book.ToArray(), "xl/pivotCache/pivotCacheDefinition", text => Regex.Replace(text, "<ext uri=\"\\{4F2E5C28.*?</ext>", _ =>
        {
            listed++;
            return "";
        }, RegexOptions.Singleline));
        Is("lists taken out", 4, listed);
        using var again = Workbook.Open(file);
        sheet = again.Sheets[0];
        string[] names =
        [
            "[Orders].[Part].&[0] [Orders].[Part].&[1.E-1] [Orders].[Part].&[2.5] [Orders].[Part].&[2.6] [Orders].[Part].&[5.] [Orders].[Part].&[5.1]",
            "[Orders].[Paid].&[False] [Orders].[Paid].&[True]",
            "[Orders].[Day].&[2024-11-03T00:00:00] [Orders].[Day].&[2024-11-04T00:00:00]",
            "[Orders].[Note].& [Orders].[Note].&[a]]b & c] [Orders].[Note].&[n0] [Orders].[Note].&[n1] [Orders].[Note].&[n4] [Orders].[Note].&[n5]",
        ];
        for (var i = 0; i < columns.Length; i++)
            Is("the names of " + columns[i], names[i], string.Join(' ', sheet.PivotTables[i].RowFields[0].Items.Select(item => item.UniqueName)));
        var last = sheet.PivotTables[3];
        var cell = new CellRef(last.Location.LastRow - 1, last.Location.Column + 1).ToString();
        const string asks = "GETPIVOTDATA(\"[Measures].[Sum of Amount]\",$J$3,\"[Orders].[Note]\",\"[Orders].[Note].&[n5]\")";
        Is("the formula for a cell", asks, last.DataFormula(cell)?.TrimStart('='));
        sheet.SetFormula("Z1", asks);
        again.Calculate();
        Is("its value", 15.0, sheet["Z1"].Number);
        last.Field("Orders[Note]")!.Item("n5")!.Visible = false;
        Is("an item left out", 60.0, sheet[last.Location.LastRow, last.Location.Column + 1].Number);
    }

    /// <summary>The values of a table without a sheet in a binary workbook, one of each kind with a format and one without: the records are those Excel 16 writes.</summary>
    void AsBinary()
    {
        var (book, sheet) = Orders(700);
        var table = sheet.AddPivotChart(ChartKind.Column, book.Model, "B2").PivotTable!;
        table.AddRowField("Orders[Item]");
        table.AddDataField("Orders[Amount]");
        const string rows = "<x15:pivotRow count=\"6\"><x15:c><x15:v>12.5</x15:v></x15:c><x15:c t=\"str\"><x15:v>a &amp; b</x15:v></x15:c><x15:c t=\"b\"><x15:v>1</x15:v></x15:c>"
            + "<x15:c t=\"e\"><x15:v>#DIV/0!</x15:v></x15:c><x15:c t=\"d\"><x15:v>2024-11-06T06:00:00.000</x15:v></x15:c><x15:c t=\"bl\"><x15:v/></x15:c></x15:pivotRow>"
            + "<x15:pivotRow count=\"5\"><x15:c><x15:v>160</x15:v><x15:x in=\"1\"/></x15:c><x15:c t=\"str\"><x15:v/><x15:x in=\"0\"/></x15:c><x15:c t=\"b\"><x15:v>0</x15:v><x15:x in=\"0\"/></x15:c>"
            + "<x15:c t=\"e\"><x15:v/><x15:x in=\"0\"/></x15:c><x15:c t=\"d\"><x15:v>2024-11-08T06:00:00.000</x15:v><x15:x in=\"0\"/></x15:c></x15:pivotRow>";
        using var given = Workbook.Open(Edited(book.ToArray(), "xl/pivotTables/pivotTable", text => Regex.Replace(text, "(<x15:pivotTableData[^>]*>).*(?=</x15:pivotTableData>)", m => m.Groups[1].Value + rows, RegexOptions.Singleline)));
        var written = given.ToArray(WorkbookFormat.Binary);
        Is("read again", "", string.Join('\n', Binary.BackCheck.Differences(given, written)));
        using var package = FreeSlate.Opc.OpcPackage.Open(written);
        var reader = new RecordReader(package.ReadBytes(package.PartNames.First(p => p.Contains("/pivotTables/pivotTable", StringComparison.Ordinal) && !p.EndsWith(".rels", StringComparison.Ordinal))));
        var cells = new List<string>();
        while (reader.Read())
        {
            if (reader.Type is >= Brt.SxvcellNum and <= Brt.SxvcellNil)
                cells.Add($"{reader.Type}:{Convert.ToHexString(reader.Bytes)}");
        }
        Is("the records", "65:00000000000000000000294000 66:000000000500000061002000260020006200" + "00 67:0100 68:0700 69:00000000000000004844E64000 70:00 "
            + "65:000000000000000000006440" + "0101000000 66:00000000000000000100000000 67:00000000000100000000 68:000000003A0100000000 69:00000000000000008844E6400100000000", string.Join(' ', cells));
    }
}
