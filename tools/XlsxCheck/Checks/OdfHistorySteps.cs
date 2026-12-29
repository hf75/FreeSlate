using System.Globalization;
using System.IO.Compression;
using System.Text;
using FreeSlate;
using FreeSlate.Odf;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Sharing;

namespace XlsxCheck.Checks;

/// <summary>
/// The history of changes in OpenDocument spreadsheets: what was done to a shared workbook is saved, read back, accepted and taken back;
/// and histories as LibreOffice writes them (their markup made by hand), which stay in their file with all else it says.
/// </summary>
public sealed class OdfHistorySteps : SmallSteps
{
    public override string Name => "odfhistory";

    public override void Run(string folder)
    {
        Made();
        Given();
        Cut();
        Hostile();
    }

    static Workbook Again(Workbook book) => Workbook.Open(book.ToArray(WorkbookFormat.OpenDocument));

    static string Told(Workbook book) => string.Join(" / ", book.TrackedChanges().Select(c =>
        $"{c.Number} {c.Kind} {c.Place}{(c.Old.Length + c.New.Length > 0 ? $" {c.Old}->{c.New}" : "")}{(c.Outcome == TrackedChangeOutcome.None ? "" : " " + c.Outcome)}{(c.Reviewed ? " reviewed" : "")}"));

    static string Shown(Worksheet sheet) => string.Join("|", Enumerable.Range(0, 9).Select(r => string.Join(",", Enumerable.Range(0, 5).Select(c => sheet.Text(r, c))).TrimEnd(',')));

    /// <summary>A workbook with numbers that say where they were at first, with its history on.</summary>
    static Workbook Shared()
    {
        var time = new DateTime(2026, 3, 4, 5, 6, 0);
        var book = Workbook.Create("One", "Two");
        book.Clock = () => time = time.AddMinutes(1);
        book.UserName = "Somebody";
        for (var r = 0; r < 6; r++)
        {
            for (var c = 0; c < 3; c++)
                book.Sheets[0][r, c] = r * 10 + c;
        }
        book.Sheets[0].SetFormula(0, 4, "=SUM(A1:A6)");
        book.Share();
        return book;
    }

    void Made()
    {
        (string Name, Action<Workbook> Do)[] kinds =
        [
            ("a cell", b => b.Sheets[0][1, 1] = "new"),
            ("a cell twice", b => { b.Sheets[0][1, 1] = "new"; b.Sheets[0][1, 1] = 5; }),
            ("a cell emptied", b => b.Sheets[0].SetValue(1, 1, CellValue.Empty)),
            ("a formula", b => b.Sheets[0].SetFormula(3, 4, "=A1+B2*2")),
            ("rows put in", b => { b.Sheets[0].InsertRows(2, 2); b.Sheets[0][2, 0] = "in it"; }),
            ("rows taken out", b => b.Sheets[0].DeleteRows(1, 2)),
            ("rows taken out one after the other", b => { b.Sheets[0].DeleteRows(3); b.Sheets[0].DeleteRows(2); b.Sheets[0].DeleteRows(2); }),
            ("a column put in and one taken out", b => { b.Sheets[0].InsertColumns(1); b.Sheets[0].DeleteColumns(3); }),
            ("a changed cell in a row that goes", b => { b.Sheets[0][2, 1] = "was here"; b.Sheets[0].DeleteRows(2); }),
            ("rows put in of which one goes", b => { b.Sheets[0].InsertRows(2, 3); b.Sheets[0].DeleteRows(3); }),
            ("cells moved", b => b.Sheets[0].MoveCells(RangeRef.Parse("A2:B3"), CellRef.Parse("D5"))),
            ("cells moved and a row through them taken out", b => { b.Sheets[0].MoveCells(RangeRef.Parse("A2:B3"), CellRef.Parse("D5")); b.Sheets[0].DeleteRows(5); }),
            ("a sheet more", b => { b.AddSheet("Three"); b.Sheets[2][0, 0] = "there"; }),
        ];
        foreach (var (name, change) in kinds)
        {
            using var book = Shared();
            var before = Shown(book.Sheets[0]);
            change(book);
            // The history gets its records as the workbook is saved.
            using var other = Workbook.Open(book.ToArray());
            var (told, shown) = (Told(other), Shown(book.Sheets[0]));
            using var back = Again(book);
            Is(name + ": the history", told, Told(back));
            Is(name + ": the cells", shown, Shown(back.Sheets[0]));
            back.UserName = "Somebody";
            using (var kept = Workbook.Open(Saved(back)))
                Is(name + ": the history of the file saved once more", told, Told(kept));
            var changes = back.TrackedChanges().Count;
            back.RejectChanges();
            Is(name + ": taken back", before, Shown(back.Sheets[0]));
            told = Told(back);
            using var last = Workbook.Open(Saved(back));
            Is(name + ": the history with what was taken back", told, Told(last));
            Is(name + ": there is more to tell now", true, last.TrackedChanges().Count > changes);
            other.RejectChanges();
            Is(name + ": taken back in Excel's format", before, Shown(other.Sheets[0]));
        }
        using (var book = Shared())
        {
            book.Sheets[0][0, 0] = 7;
            book.Sheets[0][0, 1] = 8;
            book.AcceptChanges(new TrackedChangeFilter { Ranges = [RangeRef.Parse("A1")], Sheet = book.Sheets[0] });
            using var back = Again(book);
            using (var other = Workbook.Open(book.ToArray()))
                Is("one of two accepted", Told(other), Told(back));
            Is("one left to look at", 1, back.TrackedChanges(new TrackedChangeFilter { NotReviewed = true }).Count);
            back.StopSharing();
            using var plain = Workbook.Open(Saved(back));
            Is("no history any more", (false, 0), (plain.IsShared, plain.TrackedChanges().Count));
        }
        using (var book = Shared())
        {
            using var back = Again(book);
            Is("a history without any change yet", (true, 0), (back.IsShared, back.TrackedChanges().Count));
            back.ProtectSharing();
            using var locked = Workbook.Open(Saved(back));
            Is("a history that is protected", (true, true), (locked.IsShared, locked.IsSharingProtected));
        }
    }

    static byte[] Saved(Workbook book) => book.ToArray(WorkbookFormat.OpenDocument);

    const string Info = "<office:change-info><dc:creator>Somebody</dc:creator><dc:date>2026-03-04T05:06:07.500000000</dc:date></office:change-info>";

    static string Held(string value) => value.Length == 0 ? "<table:change-track-table-cell/>" : $"<table:change-track-table-cell office:value-type=\"float\" office:value=\"{value}\"/>";
    static string Place(int row, int column) => $"<table:cell-address table:column=\"{column}\" table:row=\"{row}\" table:table=\"0\"/>";
    static string Lost(int row, int column, string value) => $"<table:cell-content-deletion>{Place(row, column)}{Held(value)}</table:cell-content-deletion>";

    /// <summary>A file with a history and things no program knows of.</summary>
    static byte[] File(string changes, params string[] rows) => Encoding.UTF8.GetBytes("""
        <office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
        xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:own="urn:own" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:body><office:spreadsheet>
        """ + $"<table:tracked-changes own:kept=\"yes\">{changes}</table:tracked-changes><table:table table:name=\"S\" own:kept=\"too\"><table:table-column table:number-columns-repeated=\"4\"/>"
        + string.Concat(rows.Select(r => "<table:table-row>" + string.Concat(r.Split(',').Select(v => v.Length == 0 ? "<table:table-cell/>" : $"<table:table-cell office:value-type=\"float\" office:value=\"{v}\"><text:p>{v}</text:p></table:table-cell>")) + "</table:table-row>"))
        + "</table:table></office:spreadsheet></office:body></office:document>");

    /// <summary>Histories with the words LibreOffice has for them: places are those of now, and only what was there before is said.</summary>
    void Given()
    {
        // A cell written twice, two rows taken out together (of which one held the cell written then), one put in.
        var file = File("<table:cell-content-change table:id=\"ct1\">" + Place(0, 1) + Info + "<table:previous>" + Held("1") + "</table:previous></table:cell-content-change>"
            + "<table:cell-content-change table:id=\"ct2\">" + Place(0, 1) + Info + "<table:previous table:id=\"ct1\">" + Held("100") + "</table:previous></table:cell-content-change>"
            + "<table:cell-content-change table:id=\"ct3\">" + Place(1, 0) + Info + "<table:previous>" + Held("20") + "</table:previous></table:cell-content-change>"
            + "<table:deletion table:id=\"ct4\" table:type=\"row\" table:position=\"1\" table:table=\"0\" table:multi-deletion-spanned=\"2\">" + Info + "<table:deletions>" + Lost(1, 0, "10") + Lost(1, 1, "11") + "</table:deletions></table:deletion>"
            + "<table:deletion table:id=\"ct5\" table:type=\"row\" table:position=\"1\" table:table=\"0\">" + Info + "<table:deletions><table:change-deletion table:id=\"ct4\"/><table:cell-content-deletion table:id=\"ct3\">" + Held("200")
            + "</table:cell-content-deletion>" + Lost(1, 1, "21") + "</table:deletions></table:deletion>"
            + "<table:insertion table:id=\"ct6\" table:acceptance-state=\"accepted\" table:type=\"row\" table:position=\"2\" table:table=\"0\">" + Info + "</table:insertion>", "0,101", "30,31", "", "40,41");
        using (var book = Workbook.Open(file))
        {
            Is("given: shared", true, book.IsShared);
            Is("given: the changes", "1 Cell B1 1->100 / 2 Cell B1 100->101 / 3 Cell #REF! 20->200 / 4 RowsDeleted 2:2 / 5 RowsDeleted 2:2 / 6 RowsInserted 3:3 reviewed", Told(book));
            Is("given: when and by whom", ("Somebody", new DateTime(2026, 3, 4, 5, 6, 7)), (book.TrackedChanges()[0].Who, book.TrackedChanges()[0].Time));
            Is("given: as it was", true, OdfFlat.Package(file).AsSpan().SequenceEqual(Saved(book)));
            book.UserName = "Another";
            book.Sheets[0][3, 0] = 400;
            var text = Said(Saved(book));
            Is("given: one more", true, text.Contains("own:kept=\"yes\"", StringComparison.Ordinal) && text.Contains("own:kept=\"too\"", StringComparison.Ordinal) && text.Contains("table:id=\"ct7\"", StringComparison.Ordinal));
            using (var back = Workbook.Open(Saved(book)))
                Is("given: the changes with it", Told(book), Told(back));
            book.RejectChanges();
            Is("given: all taken back but what was accepted", "0,1|10,11|20,21|30,31||40,41", Shown(book.Sheets[0]).TrimEnd('|'));
            using var last = Workbook.Open(Saved(book));
            Is("given: and what became of them", Told(book), Told(last));
        }

        file = File("<table:movement table:id=\"ct1\"><table:source-range-address table:start-column=\"0\" table:start-row=\"0\" table:start-table=\"0\" table:end-column=\"1\" table:end-row=\"0\" table:end-table=\"0\"/>"
            + "<table:target-range-address table:start-column=\"2\" table:start-row=\"2\" table:start-table=\"0\" table:end-column=\"3\" table:end-row=\"2\" table:end-table=\"0\"/>" + Info
            + "<table:deletions>" + Lost(2, 2, "9") + "</table:deletions></table:movement>", ",,5", "10,11", "20,21,1,2");
        using (var book = Workbook.Open(file))
        {
            Is("given: a move", "1 CellsMoved A1:B1, C3:D3", Told(book));
            book.RejectChanges();
            Is("given: a move taken back", "1,2,5|10,11|20,21,9", Shown(book.Sheets[0]).TrimEnd('|'));
        }
        using (var book = Workbook.Open(Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(file).Replace("<table:tracked-changes ", "<table:tracked-changes table:track-changes=\"false\" ", StringComparison.Ordinal))))
            Is("given: a history that is not kept on", false, book.IsShared);
    }

    static string Said(byte[] file)
    {
        using var package = new ZipArchive(new MemoryStream(file));
        using var reader = new StreamReader(package.GetEntry("content.xml")!.Open());
        return reader.ReadToEnd().Split("<office:body>")[1].Split("</office:body>")[0];
    }

    /// <summary>Rows put in and cells moved of which rows went later: the file says how many, and where they were.</summary>
    void Cut()
    {
        // Three rows put in behind the first; the last of them and the row behind it went.
        var file = File("<table:insertion table:id=\"ct1\" table:type=\"row\" table:position=\"1\" table:count=\"2\" table:table=\"0\">" + Info + "</table:insertion>"
            + "<table:deletion table:id=\"ct2\" table:type=\"row\" table:position=\"3\" table:table=\"0\" table:multi-deletion-spanned=\"2\">" + Info + "<table:cut-offs><table:insertion-cut-off table:id=\"ct1\" table:position=\"-1\"/></table:cut-offs></table:deletion>"
            + "<table:deletion table:id=\"ct3\" table:type=\"row\" table:position=\"3\" table:table=\"0\">" + Info + "<table:deletions><table:change-deletion table:id=\"ct2\"/>" + Lost(3, 0, "10") + "</table:deletions></table:deletion>", "0", "", "", "20");
        using (var book = Workbook.Open(file))
        {
            Is("cut: what is left of the rows", "1 RowsInserted 2:3 / 2 RowsDeleted 4:4 / 3 RowsDeleted 4:4", Told(book));
            using (var back = Again(book))
                Is("cut: written and read", Told(book), Told(back));
            book.RejectChanges();
            Is("cut: taken back", "0|10|20", Shown(book.Sheets[0]).TrimEnd('|'));
        }
        // Two rows moved whose first place went row by row.
        using (var book = Shared())
        {
            book.Sheets[0].MoveCells(RangeRef.Parse("A2:B3"), CellRef.Parse("D5"));
            book.Sheets[0].DeleteRows(1);
            book.Sheets[0].DeleteRows(1);
            using var other = Workbook.Open(book.ToArray());
            using var back = Again(book);
            Is("cut: cells whose first place is gone", Told(other), Told(back));
            back.RejectChanges();
            other.RejectChanges();
            Is("cut: they find it again in Excel's format", "0,1,2|10,11,12|20,21,22|30,31,32|40,41,42|50,51,52", Shown(other.Sheets[0]).TrimEnd('|'));
            Is("cut: they find it again", "0,1,2|10,11,12|20,21,22|30,31,32|40,41,42|50,51,52", Shown(back.Sheets[0]).TrimEnd('|'));
            Is("cut: and so do formulas", "=SUM(A1:A6)", back.Sheets[0].Formula(0, 4));
        }
        // One cell moved whose first row went, and the next with it: LibreOffice says of both that they cut it off.
        const string Off = "<table:cut-offs><table:movement-cut-off table:id=\"ct1\" table:start-position=\"1\" table:end-position=\"0\"/></table:cut-offs>";
        file = File("<table:movement table:id=\"ct1\"><table:source-range-address table:start-column=\"0\" table:start-row=\"1\" table:start-table=\"0\" table:end-column=\"0\" table:end-row=\"0\" table:end-table=\"0\"/>"
            + "<table:target-range-address table:column=\"0\" table:row=\"2\" table:table=\"0\"/>" + Info + "<table:deletions>" + Lost(2, 0, "9") + "</table:deletions></table:movement>"
            + "<table:deletion table:id=\"ct2\" table:type=\"row\" table:position=\"1\" table:table=\"0\" table:multi-deletion-spanned=\"2\">" + Info + Off + "</table:deletion>"
            + "<table:deletion table:id=\"ct3\" table:type=\"row\" table:position=\"1\" table:table=\"0\">" + Info + "<table:deletions><table:change-deletion table:id=\"ct2\"/>" + Lost(1, 0, "20") + "</table:deletions>" + Off + "</table:deletion>", "0", "30", "10");
        using (var book = Workbook.Open(file))
        {
            book.Sheets[0].InsertRows(2, 2);
            var saved = Saved(book);
            Is("cut: where the cell went now", true, Said(saved).Contains("<table:target-range-address table:column=\"0\" table:row=\"4\" table:table=\"0\" />", StringComparison.Ordinal));
            using var back = Workbook.Open(saved);
            back.RejectChanges();
            Is("cut: the cell in the first row that went", "0|10|20|30|9", Shown(back.Sheets[0]).TrimEnd('|'));
        }
    }

    /// <summary>Histories that tell of what is not there, and those that go round in circles.</summary>
    void Hostile()
    {
        string[] odd =
        [
            "<table:cell-content-change table:id=\"ct1\">" + Info + "</table:cell-content-change>",
            "<table:cell-content-change table:id=\"ct1\">" + Place(-5, 99999) + Info + "<table:previous table:id=\"ct1\">" + Held("x") + "</table:previous></table:cell-content-change>",
            "<table:insertion table:id=\"ct1\" table:type=\"row\" table:position=\"1048570\" table:count=\"2147483647\" table:table=\"7\">" + Info + "</table:insertion>",
            "<table:insertion table:id=\"ct1\" table:type=\"column\" table:position=\"-3\" table:count=\"-9\" table:table=\"0\"/>",
            "<table:deletion table:id=\"ct1\" table:type=\"row\" table:position=\"0\" table:table=\"0\" table:multi-deletion-spanned=\"99999999\">" + Info + "<table:deletions><table:change-deletion table:id=\"ct1\"/><table:change-deletion table:id=\"ct2\"/></table:deletions></table:deletion>"
                + "<table:deletion table:id=\"ct2\" table:type=\"row\" table:position=\"0\" table:table=\"0\">" + Info + "<table:deletions><table:change-deletion table:id=\"ct1\"/></table:deletions><table:cut-offs><table:insertion-cut-off table:id=\"ct2\" table:position=\"1\"/></table:cut-offs></table:deletion>",
            "<table:movement table:id=\"ct1\"><table:source-range-address/><table:target-range-address table:start-row=\"5\" table:end-row=\"1\"/>" + Info + "</table:movement>",
            "<table:cell-content-change table:id=\"ct1\" table:rejecting-change-id=\"ct1\">" + Place(0, 0) + "<table:previous/></table:cell-content-change>",
        ];
        for (var i = 0; i < odd.Length; i++)
        {
            using var book = Workbook.Open(File(odd[i], "1,2", "3,4"));
            Is($"hostile {i + 1}: the cells are read", "1,2|3,4", Shown(book.Sheets[0]).TrimEnd('|'));
            using var back = Workbook.Open(Saved(book));
            Is($"hostile {i + 1}: saved as it was", "1,2|3,4", Shown(back.Sheets[0]).TrimEnd('|'));
        }
        var many = string.Concat(Enumerable.Range(1, 5000).Select(i => string.Create(CultureInfo.InvariantCulture,
            $"<table:deletion table:id=\"ct{i}\" table:type=\"row\" table:position=\"1\" table:table=\"0\">{Info}<table:deletions><table:change-deletion table:id=\"ct{i - 1}\"/></table:deletions></table:deletion>")));
        var watch = System.Diagnostics.Stopwatch.StartNew();
        using var long1 = Workbook.Open(File(many, "1,2", "3,4"));
        Is("hostile: thousands of rows gone from one place", (5000, true), (long1.TrackedChanges().Count, watch.Elapsed.TotalSeconds < 10));
    }
}
