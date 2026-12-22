namespace XlsxCheck.Edits;

/// <summary>A workbook and the edits made to it, each on a fresh copy of it.</summary>
public sealed record EditCase(string Name, string FileName, Func<byte[]> Bytes, List<EditOp> Ops);

/// <summary>
/// The workbooks and edits Excel is asked about: small workbooks of our own, written for the purpose (see
/// <see cref="BookBuilder"/>), named "own/…", and a choice of the corpus's workbooks (see <see cref="CorpusEdits"/>).
/// </summary>
public static partial class EditCases
{
    public static List<EditCase> All(IReadOnlyList<string> filters) =>
        Own().Where(c => Wanted(c.Name, filters)).Concat(CorpusEdits.Cases(name => Wanted(name, filters))).ToList();

    /// <summary>The names of all cases, without the edits (those of the corpus are found by reading each workbook).</summary>
    public static HashSet<string> Names() => Own().Select(c => c.Name).Concat(CorpusEdits.Names).ToHashSet(StringComparer.Ordinal);

    static bool Wanted(string name, IReadOnlyList<string> filters) =>
        filters.Count == 0 || filters.Any(f => name.Contains(f, StringComparison.OrdinalIgnoreCase));

    /// <summary>Lists the cases with their edits, without asking Excel.</summary>
    public static int List(IReadOnlyList<string> filters)
    {
        var (books, edits) = (0, 0);
        foreach (var edit in All(filters))
        {
            books++;
            edits += edit.Ops.Count;
            Console.WriteLine(edit.Name);
            foreach (var op in edit.Ops)
                Console.WriteLine($"  {op.ToString().Replace('\t', ' ')}");
        }
        Console.WriteLine($"{books} workbooks, {edits} edits");
        return 0;
    }

    /// <summary>Writes the workbooks of the cases into a folder, for a look at them, and says whether the engine reads them.</summary>
    public static int Write(IReadOnlyList<string> filters, string folder)
    {
        Directory.CreateDirectory(folder);
        foreach (var edit in All(filters).Where(c => c.Name.StartsWith("own/", StringComparison.Ordinal)))
        {
            var bytes = edit.Bytes();
            File.WriteAllBytes(Path.Combine(folder, edit.FileName), bytes);
            using var book = FreeSlate.Workbook.Open(bytes);
            Console.WriteLine($"  {edit.Name}: {bytes.Length} bytes, {book.Sheets.Count} sheets, {edit.Ops.Count} edits");
        }
        return 0;
    }

    static EditOp Op(params string[] parts) => new(parts[0], parts[1..]);

    static IEnumerable<EditCase> Own()
    {
        yield return new EditCase("own/refs", "refs.xlsx", () => Refs().Build(), RefsOps());
        yield return new EditCase("own/parts", "parts.xlsx", () => Parts().Build(), PartsOps());
        yield return new EditCase("own/edges", "edges.xlsx", () => Edges().Build(), EdgesOps());
        yield return new EditCase("own/arrays", "arrays.xlsx", () => Arrays().Build(), ArraysOps());
        yield return new EditCase("own/sheets", "sheets.xlsx", () => SheetsBook().Build(), SheetsOps());
        yield return new EditCase("own/moves", "moves.xlsx", () => Moves().Build(), MovesOps());
        yield return new EditCase("own/fills", "fills.xlsx", () => Fills().Build(), FillsOps());
        yield return new EditCase("own/lists", "lists.xlsx", () => Lists().Build(), ListsOps());
        yield return new EditCase("own/pastes", "pastes.xlsx", () => Lists().Build(), PastesOps());
        yield return new EditCase("own/tabs", "tabs.xlsx", () => Tabs().Build(), TabsOps());
        yield return new EditCase("own/tabs-refs", "tabs-refs.xlsx", () => TabsRefs().Build(), TabsRefsOps());
        yield return new EditCase("own/tabs-more", "tabs-more.xlsx", () => TabsMore().Build(), TabsMoreOps());
        yield return new EditCase("own/tabs-rest", "tabs-rest.xlsx", () => TabsRest().Build(), TabsRestOps());
        yield return new EditCase("own/tabs-last", "tabs-last.xlsx", () => TabsLast().Build(), TabsLastOps());
        yield return new EditCase("own/naming", "naming.xlsx", () => Naming().Build(), NamingOps());
        yield return new EditCase("own/formats", "formats.xlsx", () => Formats().Build(), FormatsOps());
        yield return new EditCase("own/ranges", "ranges.xlsx", () => Ranges().Build(), RangesOps());
    }

    /// <summary>References of every kind to a sheet's cells, from the sheet itself, from others, and in names.</summary>
    static BookBuilder Refs()
    {
        var book = new BookBuilder();
        var one = book.Add("Sheet1").Numbers("A1:J20");
        string[] formulas =
        [
            "=A1", "=B5", "=$B$5", "=SUM(A1:A10)", "=SUM(A5:A10)", "=SUM(A3:B12)", "=SUM($A$3:$B$12)", "=SUM(A$3:$B12)",
            "=SUM(A:A)", "=SUM(A:C)", "=SUM(3:5)", "=SUM($5:$7)", "=SUM(Sheet2!A5:B8)", "=SUM(Sheet1:Sheet3!A5:B6)",
            "=SUM(Sheet2:Sheet3!C3)", "=A1048576", "=SUM(A1:A1048576)", "=XFD1", "=SUM(A1:XFD1)", "=INDIRECT(\"A5\")",
            "=OFFSET(A5,1,1)", "=SUM(Total)", "=SUM(A5,B7:C9,D2)", "=SUM(A5:B6 B5:C9)", "=SUM(A5:A7:B9)", "=ROW(A7)",
            "=COLUMN(C1)", "=SUM(A6:A6)", "=Sheet1!A5", "=SUM(Sheet1!A5:A9)", "=SUM(B:B)", "=SUM(B:D)", "=SUM(6:6)",
            "=SUM(A20:J20)", "=J20", "=SUM(A21:A30)", "=A5+L1", "=SUM(L1:L3)", "=Rel", "=SUM(Local)", "=SUM(A5:A10)/COUNT(A5:A10)",
            "=SUM(Part)", "=SUM(Tri)", "=SUM(Cols)", "=SUM(RowsName)", "=Const*2", "=Calc", "=SUM(Sheet1!$A$5:$A$10)",
            "=SUM(C5:D6)", "=SUM(B6:C7)", "=SUM(A5:J5)", "=SUM(B5:B6)", "=COUNTIF(A1:A20,\">5\")", "=SUM(Sheet3!A1:A10)",
        ];
        for (var i = 0; i < formulas.Length; i++)
            one.Set($"L{i + 1}", formulas[i]);
        var two = book.Add("Sheet2").Numbers("A1:E10");
        string[] others =
        [
            "=Sheet1!A5", "=SUM(Sheet1!A1:A10)", "=SUM(Sheet1!A5:A10)", "=SUM(Sheet1!5:7)", "=SUM(Sheet1!B:B)", "=Sheet1!$B$6",
            "=A5", "=SUM(Sheet1:Sheet3!B6)", "=SUM(Sheet1!A6:B7)", "=Sheet1!L4", "=SUM(Sheet1!A3:A20)", "=SUM(Sheet1!B5:C6)",
            "=Sheet1!A1048576", "=SUM(A1:A3)",
        ];
        for (var i = 0; i < others.Length; i++)
            two.Set($"G{i + 1}", others[i]);
        book.Add("Sheet3").Numbers("A1:C10").Set("E1", "=SUM(Sheet1!A5:B9)").Set("E2", "=Sheet2!A5");
        book.Add("Sheet4").Set("E1", "=SUM(Sheet1:Sheet3!A1:B10)").Set("E2", "=SUM(Sheet2:Sheet3!A1)");
        book.Name("Total", "Sheet1!$A$1:$A$10").Name("Part", "Sheet1!$A$5:$A$10").Name("Rel", "Sheet1!A5")
            .Name("Local", "Sheet1!$B$5:$B$9", "Sheet1").Name("Const", "5").Name("Calc", "SUM(Sheet1!$A$1:$A$3)")
            .Name("Tri", "Sheet1:Sheet3!$A$1:$A$5").Name("Cols", "Sheet1!$B:$C").Name("RowsName", "Sheet1!$5:$7")
            .Name("Other", "Sheet2!$A$1:$A$5").Name("Mixed", "Sheet1!$A5:B$9")
            .Name("_xlnm.Print_Area", "Sheet1!$A$1:$J$20", "Sheet1").Name("_xlnm.Print_Titles", "Sheet1!$1:$2", "Sheet1")
            .Name("_xlnm.Print_Area", "Sheet2!$A$1:$E$10,Sheet2!$G$1:$G$14", "Sheet2");
        return book;
    }

    static List<EditOp> RefsOps() =>
    [
        Op("insert-rows", "Sheet1", "1", "1"), Op("insert-rows", "Sheet1", "5", "1"), Op("insert-rows", "Sheet1", "6", "2"),
        Op("insert-rows", "Sheet1", "10", "1"), Op("insert-rows", "Sheet1", "11", "1"), Op("insert-rows", "Sheet1", "21", "3"),
        Op("insert-rows", "Sheet1", "3", "1"),
        Op("delete-rows", "Sheet1", "5", "1"), Op("delete-rows", "Sheet1", "1", "3"), Op("delete-rows", "Sheet1", "5", "6"),
        Op("delete-rows", "Sheet1", "4", "8"), Op("delete-rows", "Sheet1", "3", "4"), Op("delete-rows", "Sheet1", "10", "3"),
        Op("delete-rows", "Sheet1", "6", "1"), Op("delete-rows", "Sheet1", "1048576", "1"), Op("delete-rows", "Sheet1", "2", "1"),
        Op("insert-columns", "Sheet1", "A", "1"), Op("insert-columns", "Sheet1", "B", "2"), Op("insert-columns", "Sheet1", "K", "1"),
        Op("insert-columns", "Sheet1", "D", "1"),
        Op("delete-columns", "Sheet1", "A", "1"), Op("delete-columns", "Sheet1", "B", "1"), Op("delete-columns", "Sheet1", "B", "3"),
        Op("delete-columns", "Sheet1", "C", "1"), Op("delete-columns", "Sheet1", "XFD", "1"), Op("delete-columns", "Sheet1", "A", "2"),
        Op("insert-cells", "Sheet1", "B5:C6", "down"), Op("insert-cells", "Sheet1", "A5:B5", "down"), Op("insert-cells", "Sheet1", "A5", "right"),
        Op("insert-cells", "Sheet1", "B6:C7", "right"), Op("insert-cells", "Sheet1", "A5:J5", "down"), Op("insert-cells", "Sheet1", "A3:A12", "right"),
        Op("insert-cells", "Sheet1", "B5:B6", "down"), Op("insert-cells", "Sheet1", "A1:A20", "down"),
        Op("delete-cells", "Sheet1", "B5:C6", "up"), Op("delete-cells", "Sheet1", "A5:A10", "up"), Op("delete-cells", "Sheet1", "A6:B6", "left"),
        Op("delete-cells", "Sheet1", "A5:J5", "up"), Op("delete-cells", "Sheet1", "B5:B6", "up"), Op("delete-cells", "Sheet1", "A3:A12", "left"),
        Op("delete-cells", "Sheet1", "A7", "up"), Op("delete-cells", "Sheet1", "C6:D6", "left"),
        Op("insert-rows", "Sheet2", "3", "2"), Op("delete-columns", "Sheet2", "A", "1"), Op("insert-rows", "Sheet3", "2", "1"),
        Op("delete-rows", "Sheet3", "1", "2"),
        Op("rename-sheet", "Sheet2", "My Data"), Op("rename-sheet", "Sheet1", "1st"), Op("rename-sheet", "Sheet3", "A1"),
        Op("delete-sheet", "Sheet2"), Op("delete-sheet", "Sheet1"), Op("delete-sheet", "Sheet3"), Op("delete-sheet", "Sheet4"),
        Op("move-sheet", "Sheet3", "before", "Sheet1"), Op("move-sheet", "Sheet1", "after", "Sheet3"), Op("move-sheet", "Sheet2", "after", "Sheet4"),
        Op("move-sheet", "Sheet4", "before", "Sheet2"), Op("move-sheet", "Sheet1", "after", "Sheet4"),
        Op("copy-sheet", "Sheet1", "after", "Sheet4"), Op("copy-sheet", "Sheet2", "before", "Sheet1"), Op("copy-sheet", "Sheet1", "after", "Sheet1"),
        Op("add-sheet", "after", "Sheet1"), Op("add-sheet", "end", ""), Op("add-sheet", "before", "Sheet1"),
        Op("copy-range", "Sheet1", "L1:L56", "Sheet1", "N1"), Op("copy-range", "Sheet1", "L1:L12", "Sheet2", "I1"),
        Op("copy-range", "Sheet1", "L4:L8", "Sheet1", "L60"), Op("copy-range", "Sheet1", "L1:L3", "Sheet1", "A1"),
        Op("move-range", "Sheet1", "A5:B8", "Sheet1", "E30"), Op("move-range", "Sheet1", "A1:A10", "Sheet1", "N1"),
        Op("move-range", "Sheet1", "L1:L10", "Sheet2", "K1"), Op("move-range", "Sheet1", "A3:A4", "Sheet1", "A5"),
        Op("move-range", "Sheet1", "A5:A10", "Sheet3", "F1"), Op("move-range", "Sheet1", "L4:L6", "Sheet1", "M4"),
        Op("clear", "Sheet1", "A5:B6", "contents"), Op("clear", "Sheet1", "L1:L5", "all"), Op("clear", "Sheet1", "A1:B2", "formats"),
    ];

    /// <summary>Everything else that refers to cells: merged cells, formats by condition, validations, links, a table, drawings, notes.</summary>
    static BookBuilder Parts()
    {
        var book = new BookBuilder();
        var data = book.Add("Data").Numbers("A1:E30");
        data.Set("G1", "Item").Set("H1", "Qty").Set("I1", "Total");
        for (var r = 2; r <= 8; r++)
            data.Set($"G{r}", "x" + r).Set($"H{r}", r.ToString(System.Globalization.CultureInfo.InvariantCulture)).Set($"I{r}", "=Sales[[#This Row],[Qty]]*2");
        data.Set("K1", "=SUM(Sales[Qty])").Set("K2", "=Sales[[#Headers],[Qty]]").Set("K3", "=SUM(Sales[[Qty]:[Total]])").Set("K4", "=COUNTA(Sales[#All])");
        data.Merges.AddRange(["A35:B36", "D35:E35", "A40:A42"]);
        data.Conditions.Add(("A1:A10", "cellIs", "greaterThan", ["5"]));
        data.Conditions.Add(("B2:B20", "expression", null, ["B2>A2"]));
        data.Conditions.Add(("C1:C30", "expression", null, ["$C1>MAX($A$1:$A$10)"]));
        data.Conditions.Add(("D5:E9 G20:G25", "cellIs", "between", ["$A$1", "$A$5"]));
        data.Validations.Add(("B1:B10", "list", null, "$K$10:$K$14", null));
        data.Validations.Add(("C1:C5", "whole", "between", "1", "A1"));
        data.Validations.Add(("D1", "custom", null, "D1>A1", null));
        data.Links.Add(("C3", "Data!A10"));
        data.Links.Add(("D4", "Other!B2"));
        data.Links.Add(("E5", "https://example.com/"));
        data.Links.Add(("A20", "Sales"));
        data.Columns.Add((2, 3, 15));
        data.Columns.Add((5, 5, 20));
        data.Rows.Add((3, 30));
        data.Rows.Add((12, 25));
        data.RowBreaks.Add(10);
        data.ColumnBreaks.Add(3);
        data.Shapes.Add(("Box 1", "twoCell", 1, 11, 3, 15));
        data.Shapes.Add(("Box 2", "oneCell", 5, 11, 7, 15));
        data.Shapes.Add(("Box 3", "absolute", 1, 19, 3, 23));
        data.Charts.Add(("Chart 1", 10, 9, 15, 24, ["Data!$A$1|Data!$A$2:$A$10|Data!$B$2:$B$10", "||Data!$C$2:$C$10"]));
        data.Notes.AddRange(["B3", "D12", "A40"]);
        data.Tables.Add(("Sales", "G1:I8", ["Item", "Qty", "Total"], [null, null, "Sales[[#This Row],[Qty]]*2"]));
        var other = book.Add("Other");
        other.Set("A1", "Key").Set("B1", "Value").Set("C1", "Flag");
        for (var r = 2; r <= 20; r++)
            other.Set($"A{r}", "k" + r).Set($"B{r}", r.ToString(System.Globalization.CultureInfo.InvariantCulture)).Set($"C{r}", "=B" + r + ">5");
        other.Set("E1", "=SUM(Sales[Qty])").Set("E2", "=SUM(Data!A1:A10)").Set("E3", "=Data!B5").Set("E4", "=Sales[[#Totals],[Qty]]");
        other.AutoFilter = "A1:C20";
        book.Name("_xlnm.Print_Area", "Data!$A$1:$E$30", "Data").Name("_xlnm.Print_Titles", "Data!$1:$1", "Data")
            .Name("_xlnm._FilterDatabase", "Other!$A$1:$C$20", "Other").Name("Quantities", "Sales[Qty]");
        return book;
    }

    static List<EditOp> PartsOps() =>
    [
        Op("insert-rows", "Data", "1", "1"), Op("insert-rows", "Data", "3", "2"), Op("insert-rows", "Data", "5", "1"),
        Op("insert-rows", "Data", "12", "2"), Op("insert-rows", "Data", "35", "1"), Op("insert-rows", "Data", "36", "1"),
        Op("insert-rows", "Data", "41", "1"), Op("insert-rows", "Data", "8", "1"), Op("insert-rows", "Data", "9", "1"),
        Op("delete-rows", "Data", "2", "1"), Op("delete-rows", "Data", "3", "1"), Op("delete-rows", "Data", "35", "1"),
        Op("delete-rows", "Data", "35", "2"), Op("delete-rows", "Data", "12", "3"), Op("delete-rows", "Data", "10", "1"),
        Op("delete-rows", "Data", "1", "1"), Op("delete-rows", "Data", "5", "2"), Op("delete-rows", "Data", "8", "1"),
        Op("delete-rows", "Data", "1", "8"),
        Op("insert-columns", "Data", "A", "1"), Op("insert-columns", "Data", "C", "1"), Op("insert-columns", "Data", "E", "1"),
        Op("insert-columns", "Data", "H", "1"), Op("insert-columns", "Data", "G", "1"), Op("insert-columns", "Data", "J", "1"),
        Op("delete-columns", "Data", "B", "1"), Op("delete-columns", "Data", "H", "1"), Op("delete-columns", "Data", "D", "2"),
        Op("delete-columns", "Data", "A", "1"), Op("delete-columns", "Data", "G", "3"), Op("delete-columns", "Data", "K", "1"),
        Op("insert-cells", "Data", "A35:B35", "down"), Op("insert-cells", "Data", "G3:I3", "down"), Op("insert-cells", "Data", "B2:B3", "right"),
        Op("insert-cells", "Data", "A36", "right"), Op("insert-cells", "Data", "G9:I9", "down"), Op("insert-cells", "Data", "C14:D16", "down"),
        Op("delete-cells", "Data", "C5:C6", "up"), Op("delete-cells", "Data", "A35:B36", "up"), Op("delete-cells", "Data", "G4:I4", "up"),
        Op("delete-cells", "Data", "A40", "left"), Op("delete-cells", "Data", "B13:C13", "up"),
        Op("insert-rows", "Other", "5", "1"), Op("delete-rows", "Other", "1", "1"), Op("delete-rows", "Other", "20", "1"),
        Op("insert-columns", "Other", "B", "1"), Op("delete-columns", "Other", "C", "1"),
        Op("rename-sheet", "Data", "Data 2"), Op("delete-sheet", "Other"), Op("delete-sheet", "Data"), Op("copy-sheet", "Data", "after", "Other"),
        Op("copy-sheet", "Other", "before", "Data"), Op("move-sheet", "Data", "after", "Other"),
        Op("copy-range", "Data", "A1:C5", "Data", "M30"), Op("copy-range", "Data", "G1:I8", "Other", "H1"), Op("copy-range", "Data", "A35:B36", "Data", "M40"),
        Op("move-range", "Data", "A1:B3", "Data", "M40"), Op("move-range", "Data", "A35:B36", "Data", "D50"), Op("move-range", "Data", "G1:I8", "Data", "M1"),
        Op("move-range", "Data", "B12:D16", "Data", "B50"), Op("move-range", "Data", "C3:D4", "Other", "H5"),
        Op("clear", "Data", "A1:C3", "all"), Op("clear", "Data", "C3:D4", "formats"), Op("clear", "Data", "A35:B36", "contents"),
    ];

    /// <summary>References to the sheet's edges, and cells there that an insertion would push off the sheet.</summary>
    static BookBuilder Edges()
    {
        var book = new BookBuilder();
        var one = book.Add("Sheet1").Numbers("A1:B5");
        string[] formulas =
        [
            "=A1048576", "=SUM(A1048570:A1048576)", "=XFD1", "=SUM(XFA1:XFD1)", "=SUM(A:A)", "=SUM(1:1)", "=SUM(1048576:1048576)",
            "=SUM(A1:XFD1048576)", "=SUM(A2:A1048576)", "=SUM(B1:XFD1)", "=SUM(XFD:XFD)", "=SUM(A1048575:B1048576)", "=SUM($A$1048576)",
            "=SUM(A1:B1048575)", "=SUM(2:1048576)", "=SUM(B:XFD)", "=SUM(A1048576:XFD1048576)",
        ];
        for (var i = 0; i < formulas.Length; i++)
            one.Set($"D{i + 1}", formulas[i]);
        book.Add("Sheet2").Set("A1", "1").Set("A1048576", "7").Set("XFD5", "3").Set("C3", "=A1048576+XFD5");
        book.Name("Bottom", "Sheet1!$A$1048570:$A$1048576").Name("Right", "Sheet1!$XFA$1:$XFD$1");
        return book;
    }

    static List<EditOp> EdgesOps() =>
    [
        Op("insert-rows", "Sheet1", "1", "1"), Op("insert-rows", "Sheet1", "1048576", "1"), Op("insert-rows", "Sheet1", "1048572", "2"),
        Op("delete-rows", "Sheet1", "1048576", "1"), Op("delete-rows", "Sheet1", "1", "1"), Op("delete-rows", "Sheet1", "1048575", "2"),
        Op("insert-columns", "Sheet1", "A", "1"), Op("insert-columns", "Sheet1", "XFD", "1"), Op("delete-columns", "Sheet1", "XFD", "1"),
        Op("delete-columns", "Sheet1", "A", "1"), Op("delete-columns", "Sheet1", "XFC", "2"),
        Op("insert-rows", "Sheet2", "1", "1"), Op("insert-rows", "Sheet2", "1048576", "1"), Op("insert-columns", "Sheet2", "A", "1"),
        Op("insert-cells", "Sheet2", "A5:A6", "down"), Op("insert-cells", "Sheet2", "B5:B6", "down"), Op("insert-cells", "Sheet2", "A5", "right"),
        Op("insert-cells", "Sheet2", "A6", "right"), Op("delete-rows", "Sheet2", "1048576", "1"), Op("delete-columns", "Sheet2", "XFD", "1"),
    ];

    /// <summary>Array formulas, shared formulas and merged cells, which some edits must not cut.</summary>
    static BookBuilder Arrays()
    {
        var book = new BookBuilder();
        var one = book.Add("Sheet1").Numbers("A1:A10");
        one.Arrays.Add(("D1:D3", "A1:A3*2"));
        one.Arrays.Add(("E5:F6", "A5:A6*B5:B6"));
        one.Shared.Add(("B1:B10", "A1*2"));
        one.Shared.Add(("C1:C10", "SUM($A$1:A1)"));
        one.Shared.Add(("H2:K2", "A1+B1"));
        one.Merges.AddRange(["F10:G11", "H5:I5"]);
        one.Set("M1", "=SUM(D1:D3)").Set("M2", "=SUM(B1:B10)").Set("M3", "=F10");
        return book;
    }

    static List<EditOp> ArraysOps() =>
    [
        Op("insert-rows", "Sheet1", "1", "1"), Op("insert-rows", "Sheet1", "2", "1"), Op("insert-rows", "Sheet1", "4", "1"),
        Op("insert-rows", "Sheet1", "6", "1"), Op("insert-rows", "Sheet1", "11", "1"), Op("insert-rows", "Sheet1", "5", "2"),
        Op("delete-rows", "Sheet1", "2", "1"), Op("delete-rows", "Sheet1", "1", "3"), Op("delete-rows", "Sheet1", "4", "1"),
        Op("delete-rows", "Sheet1", "5", "1"), Op("delete-rows", "Sheet1", "10", "1"), Op("delete-rows", "Sheet1", "1", "6"),
        Op("insert-columns", "Sheet1", "E", "1"), Op("insert-columns", "Sheet1", "F", "1"), Op("insert-columns", "Sheet1", "I", "1"),
        Op("delete-columns", "Sheet1", "D", "1"), Op("delete-columns", "Sheet1", "F", "1"), Op("delete-columns", "Sheet1", "A", "1"),
        Op("delete-columns", "Sheet1", "I", "1"), Op("delete-columns", "Sheet1", "H", "2"),
        Op("insert-cells", "Sheet1", "D2:E2", "down"), Op("insert-cells", "Sheet1", "D1:D3", "right"), Op("insert-cells", "Sheet1", "F11:G11", "down"),
        Op("insert-cells", "Sheet1", "F10:F11", "right"), Op("insert-cells", "Sheet1", "B4:C4", "down"), Op("insert-cells", "Sheet1", "D4", "down"),
        Op("delete-cells", "Sheet1", "D2", "up"), Op("delete-cells", "Sheet1", "F10:F11", "left"), Op("delete-cells", "Sheet1", "B4:C4", "up"),
        Op("delete-cells", "Sheet1", "D1:D3", "left"), Op("delete-cells", "Sheet1", "H5", "left"),
        Op("copy-range", "Sheet1", "B1:C10", "Sheet1", "O1"), Op("copy-range", "Sheet1", "D1:D3", "Sheet1", "O20"), Op("copy-range", "Sheet1", "D2", "Sheet1", "O30"),
        Op("move-range", "Sheet1", "D1:D3", "Sheet1", "P1"), Op("move-range", "Sheet1", "D2", "Sheet1", "P10"), Op("move-range", "Sheet1", "B3:C4", "Sheet1", "Q3"),
        Op("move-range", "Sheet1", "F10:G11", "Sheet1", "Q20"), Op("move-range", "Sheet1", "F10", "Sheet1", "Q30"),
        Op("clear", "Sheet1", "D2", "contents"), Op("clear", "Sheet1", "D1:D3", "all"), Op("clear", "Sheet1", "F10", "all"),
    ];

    /// <summary>Cells with everything a fill takes along: formats by condition, validations, links, notes, merged cells, arrays, a table.</summary>
    /// <summary>A list with formats, notes, links, rules and formulas over it, for what sorts out, splits and sums up lists.</summary>
    static BookBuilder Lists()
    {
        var book = new BookBuilder();
        var data = book.Add("Data");
        string[] heads = ["Place", "Kind", "Count", "Price", "Sum"];
        for (var c = 0; c < heads.Length; c++)
            data.Set($"{(char)('A' + c)}1", heads[c]);
        (string Place, string Kind, int Count, int Price)[] rows = [("East", "a", 1, 10), ("East", "a", 1, 10), ("East", "b", 3, 30), ("West", "a", 4, 40), ("West", "b", 5, 50), ("West", "b", 5, 50), ("North", "a", 7, 70)];
        for (var r = 0; r < rows.Length; r++)
            data.Set($"A{r + 2}", rows[r].Place).Set($"B{r + 2}", rows[r].Kind).Set($"C{r + 2}", $"{rows[r].Count}").Set($"D{r + 2}", $"{rows[r].Price}").Set($"E{r + 2}", $"=C{r + 2}*D{r + 2}");
        data.Bold.AddRange(["A1", "C4", "D8"]);
        data.BoldRows.Add(6);
        data.Rows.Add((4, 30));
        data.Conditions.Add(("C2:C8", "cellIs", "greaterThan", ["3"]));
        data.Validations.Add(("D2:D8", "whole", "between", "1", "100"));
        data.Links.Add(("A5", "Data!A10"));
        data.Notes.AddRange(["B3", "B7"]);
        data.Set("G1", "=SUM(C2:C8)").Set("G5", "=C5").Set("G8", "=SUM(Counts)").Set("A12", "1,x,y").Set("A13", "2,z").Set("B12", "7").Set("C13", "8").Set("D13", "9").Set("A15", "text a").Set("A16", "=B12&\" a\"");
        data.Bold.Add("C13");
        data.Merges.Add("G2:H3");
        book.Add("Other").Set("A1", "=SUM(Data!C2:C8)").Set("A2", "=Data!B5");
        book.Name("Counts", "Data!$C$2:$C$8");
        return book;
    }

    /// <summary>The sheet whose cells' values the answers to operations keep.</summary>
    public const string TablesSheet = "Tabs";

    /// <summary>Tables with room below them, with cells right below and with another table further down, and formulas that name them.</summary>
    static BookBuilder Tabs()
    {
        var book = new BookBuilder();
        var tabs = book.Add(TablesSheet);
        string[] items = ["Apple", "Pear", "Plum", "Fig", "Kiwi"];
        tabs.Set("A2", "Item").Set("B2", "Qty").Set("C2", "Price").Set("D2", "Total");
        for (var i = 0; i < items.Length; i++)
            tabs.Set($"A{i + 3}", items[i]).Set($"B{i + 3}", (i + 1).ToString(System.Globalization.CultureInfo.InvariantCulture)).Set($"C{i + 3}", (10 * i + 5).ToString(System.Globalization.CultureInfo.InvariantCulture)).Set($"D{i + 3}", "=Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]");
        tabs.Tables.Add(("Sales", "A2:D7", ["Item", "Qty", "Price", "Total"], [null, null, null, "Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]"]));
        tabs.Set("A10", "Note").Set("B10", "99").Set("A19", "5");
        tabs.Set("F2", "One").Set("G2", "Two").Set("F3", "1").Set("G3", "2").Set("F4", "3").Set("G4", "4").Set("F5", "5").Set("G5", "6").Set("F6", "7").Set("G6", "8").Set("F8", "9");
        tabs.Tables.Add(("Tight", "F2:G5", ["One", "Two"], [null, null]));
        tabs.Set("I2", "Key").Set("J2", "Val").Set("I3", "1").Set("J3", "2").Set("I4", "3").Set("J4", "4");
        tabs.Tables.Add(("Plain", "I2:J4", ["Key", "Val"], [null, null]));
        tabs.Set("B14", "L1").Set("C14", "L2").Set("B15", "1").Set("C15", "2").Set("B16", "3").Set("C16", "4").Set("B17", "5").Set("C17", "6").Set("D16", "side");
        tabs.Tables.Add(("Low", "B14:C17", ["L1", "L2"], [null, null]));
        tabs.Bold.AddRange(["D4", "B7"]);
        tabs.Conditions.Add(("B3:B7", "cellIs", "greaterThan", ["3"]));
        tabs.Validations.Add(("C3:C7", "whole", "between", "0", "100"));
        var calc = book.Add("Calc");
        string[] formulas =
        [
            "=SUM(Sales[Qty])", "=SUM(Sales[Total])", "=COUNTA(Sales[#All])", "=SUM(Tabs!B3:B7)", "=Tabs!D4", "=SUM(Sales[[Qty]:[Price]])", "=COUNTA(Sales[#Headers])", "=SUM(Sales)",
            "=SUM(Low[L2])", "=SUM(Tabs!F2:F6)", "=SUM(Tabs!A2:D7)", "=Tabs!B10", "=SUM(Tabs!B15:B17)", "=SUM(Tight[One])", "=Sales[[#Headers],[Price]]", "=SUM(Amounts)", "=SUM(Plain[Val])", "=Tabs!F7", "=Tabs!C15",
        ];
        for (var i = 0; i < formulas.Length; i++)
            calc.Set($"A{i + 1}", formulas[i]);
        book.Name("Amounts", "Sales[Total]").Name("Qtys", "Tabs!$B$3:$B$7");
        return book;
    }

    static List<EditOp> TabsOps() =>
    [
        .. new[]
        {
            "Sales resize A2:D9", "Sales resize A2:D5", "Sales resize A2:E7", "Sales resize A2:F7", "Sales resize A2:C7", "Sales resize A3:D8", "Sales resize A2:D12", "Sales resize A2:D15",
            "Sales resize B2:D7", "Sales resize B2:E9", "Sales resize A2:D2", "Sales resize A2:D3", "Sales resize E2:E7", "Tight resize F2:G8", "Tight resize F2:H5", "Plain resize I2:K6", "Plain resize G2:J4",
            "Sales totals on", "Sales totals on ; Sales total 2 sum", "Sales totals on ; Sales total 2 average ; Sales total 3 count ; Sales total 4 countnums",
            "Sales totals on ; Sales total 2 max ; Sales total 3 min ; Sales total 4 stddev", "Sales totals on ; Sales total 2 var ; Sales total 4 none", "Sales totals on ; Sales total 1 count",
            "Sales totals on ; B8 type 12", "Sales totals on ; B8 type \"=SUMME([Qty])\"", "Sales totals on ; A8 type Sum", "Sales totals on ; B8 type \"=TEILERGEBNIS(109;[Qty])\"",
            "Tight totals on", "Low totals on", "Plain totals on", "Sales totals on ; Sales total 2 sum ; Sales totals off", "Sales totals on ; Sales total 2 sum ; Sales totals off ; Sales totals on",
            "Tight totals on ; Tight totals off", "Sales totals on ; Sales resize A2:D10", "Sales totals on ; Sales resize A2:D5", "Sales totals on ; Sales addrow", "Sales totals on ; Sales resize A2:E8", "Sales totals on ; Sales addcolumn",
            "Sales addrow", "Sales addrow 1", "Sales addrow 3", "Sales delrow 2", "Sales delrow 5", "Tight addrow", "Tight addrow 1", "Low addrow", "Plain addrow", "Tight delrow 1", "Low delrow 2",
            "Low delrow 1 ; Low delrow 1 ; Low delrow 1", "Sales addcolumn", "Sales addcolumn 2", "Sales delcolumn 2", "Sales delcolumn 4", "Plain addcolumn", "Tight addcolumn", "Tight addcolumn 1", "Low addcolumn", "Low delcolumn 1",
            "Sales headers off", "Sales headers off ; Sales headers on", "Sales headers off ; Sales totals on", "Low headers off ; Low addrow", "Tight headers off",
            "Sales rename Umsatz", "Sales rename Low",
            "Sales unlist", "Sales totals on ; Sales unlist", "Tight unlist", "Sales delete", "Tight delete", "Low delete",
            "A8 type Lime", "B8 type 4", "D8 type 4", "E4 type 5", "E2 type New", "E3 type \"=D3*2\"", "E8 type 5", "I5 type 9", "J5 type 9", "K3 type 1", "K2 type 1", "J3 type \"=I3*2\"",
            "J3 type \"=I3*2\" ; I5 type 7", "F7 type 1", "D4 type 100", "D4 type \"=[@Qty]*2\"", "D4 type 100 ; A8 type Lime", "C2 type Preis", "B2 type 5", "B2 type Price", "B18 type 5", "D15 type 5",
            "Sales totals on ; A9 type Lime", "H3 type 1", "I5 type \"=I4+1\"", "K4 type \"=J4+1\"",
        }.Select(o => Op("op", TablesSheet, o)),
    ];

    /// <summary>References of many shapes to the cells of a table and beside it.</summary>
    static BookBuilder TabsRefs()
    {
        var book = new BookBuilder();
        var tabs = book.Add(TablesSheet).Numbers("B2:E7");
        tabs.Set("B2", "Item").Set("C2", "Qty").Set("D2", "Price").Set("E2", "Total").Set("B12", "3").Set("H12", "3");
        tabs.Tables.Add(("Sales", "B2:E7", ["Item", "Qty", "Price", "Total"], [null, null, null, null]));
        var calc = book.Add("Calc");
        string[] areas =
        [
            "C3:C7", "C3:C6", "C4:C7", "C7:C7", "C7", "C3", "C2", "C2:C7", "C1:C7", "C1:C3", "C3:F7", "B3:E7", "C3:D7", "C3:C8", "B7:E7", "C2:C6", "3:7", "2:7", "B2:E2", "B3:E3", "A3:E7", "A2:F7", "B2:F2", "D2:F7",
            "E3:E7", "E3:F7", "E2:E7", "B3:B7", "B4:E4", "C4:E4", "C4:F4", "E4:F4", "E4", "E:E", "B:E", "C6:C7", "C5:D7", "B8:E8", "C8", "F3:F7", "F4", "B2:E7", "$C$3:$C$7", "C$3:C7", "C2:C3", "C3:C3", "D3:E3",
        ];
        for (var i = 0; i < areas.Length; i++)
            calc.Set($"A{i + 1}", areas[i].Contains(':') ? $"=SUM(Tabs!{areas[i]})" : $"=Tabs!{areas[i]}");
        tabs.Conditions.Add(("C3:C7", "cellIs", "greaterThan", ["C7"]));
        tabs.Conditions.Add(("D4:D7", "cellIs", "greaterThan", ["3"]));
        tabs.Conditions.Add(("B3:E7", "cellIs", "greaterThan", ["99"]));
        tabs.Conditions.Add(("E3:E6", "cellIs", "greaterThan", ["99"]));
        tabs.Conditions.Add(("A1:F7", "cellIs", "greaterThan", ["98"]));
        tabs.Conditions.Add(("B7:E7", "cellIs", "greaterThan", ["97"]));
        book.Name("Data", "Tabs!$B$3:$E$7").Name("Last", "Tabs!$C$7").Name("Part", "Tabs!$C$5:$C$7");
        tabs.Bold.AddRange(["C3", "D7", "E5"]);
        return book;
    }

    static List<EditOp> TabsRefsOps() =>
    [
        .. new[]
        {
            "Sales resize B2:E9", "Sales resize B2:E5", "Sales resize B2:F7", "Sales resize B2:G7", "Sales resize B2:D7", "Sales resize C2:E7", "Sales resize A2:E7", "Sales resize A2:F9", "Sales resize C2:D5", "Sales addrow", "Sales addrow 1", "Sales addrow 2", "Sales addrow 5",
            "Sales delrow 1", "Sales delrow 5", "Sales addcolumn", "Sales addcolumn 1", "Sales addcolumn 4", "Sales delcolumn 1", "Sales delcolumn 4", "C8 type 5", "F4 type 5", "Sales totals on", "Sales totals on ; Sales totals off",
            "Sales headers off", "Sales headers off ; Sales headers on", "Sales unlist", "Sales delete",
        }.Select(o => Op("op", TablesSheet, o)),
    ];

    /// <summary>Tables of other kinds: with names that go on in a series, with texts, dates and formats, with cells right beside and below.</summary>
    static BookBuilder TabsMore()
    {
        var book = new BookBuilder();
        var tabs = book.Add(TablesSheet);
        tabs.Set("A1", "Jan").Set("B1", "Feb").Set("A2", "1").Set("B2", "x").Set("A3", "3").Set("B3", "y");
        tabs.Tables.Add(("Months", "A1:B3", ["Jan", "Feb"], [null, null]));
        tabs.Set("E1", "Q1").Set("F1", "Q3").Set("E2", "1").Set("F2", "2").Set("E3", "3").Set("F3", "x");
        tabs.Tables.Add(("Quarters", "E1:F3", ["Q1", "Q3"], [null, null]));
        tabs.Set("I1", "Only").Set("I2", "4").Set("I3", "5");
        tabs.Tables.Add(("Single", "I1:I3", ["Only"], [null]));
        // Cells right below and beside, some of them.
        tabs.Set("A8", "K1").Set("B8", "K2").Set("A9", "1").Set("B9", "=A9*2").Set("A10", "2").Set("B10", "=A10*2").Set("A11", "3").Set("C10", "7").Set("B12", "8");
        tabs.Tables.Add(("Beside", "A8:B11", ["K1", "K2"], [null, null]));
        tabs.Set("E8", "N1").Set("F8", "N2").Set("G8", "N3").Set("E9", "1").Set("F9", "2").Set("E10", "3").Set("F10", "4").Set("G9", "=E9+F9").Set("G10", "=E10+F10").Set("G12", "=SUM(G9:G10)");
        tabs.Tables.Add(("Sums", "E8:G10", ["N1", "N2", "N3"], [null, null, "E9+F9"]));
        tabs.Set("I8", "T1").Set("J8", "T2").Set("I9", "1").Set("J9", "x").Set("I10", "2").Set("J10", "y").Set("I11", "").Set("J11", "");
        tabs.Tables.Add(("Empty", "I8:J11", ["T1", "T2"], [null, null]));
        var calc = book.Add("Calc");
        calc.Set("A1", "=SUM(Beside[K1])").Set("A2", "=SUM(Tabs!G9:G10)").Set("A3", "=SUM(Sums[[N1]:[N3]])").Set("A4", "=Tabs!G12").Set("A5", "=SUM(Single)").Set("A6", "=SUM(Single[#Data],Quarters[Q3])").Set("A7", "=COUNTA(Empty[T2])");
        return book;
    }

    static List<EditOp> TabsMoreOps() =>
    [
        .. new[]
        {
            "Months addcolumn", "Months addcolumn 2", "Months resize A1:D3", "Months totals on", "Quarters addcolumn", "Quarters addcolumn 2", "Quarters totals on", "Quarters resize E1:G3", "Single totals on", "Single addcolumn", "Single delrow 1 ; Single delrow 1", "Single delcolumn 1",
            "Single resize I1:J5", "Beside totals on", "Beside resize A8:C11", "Beside resize A8:B12", "Beside resize A8:B14", "Beside addrow", "Beside addcolumn", "B12 type 9", "A12 type 9", "C9 type 9", "C11 type 9", "B9 type \"=A9*3\"", "B11 type \"=A11*2\"", "B10 type \"=A9*5\"", "B10 type 5",
            "Sums totals on", "G11 type \"=SUMME(G9:G10)\"", "E11 type 5", "E11 type \"=1+1\"", "E11 type \"=E10\"", "E11 type \"=SUMME(E9:E10)\"", "F11 type \"=SUMME(E9:E10)\"", "G11 type \"=E11+F11\"", "F9 type \"=E9*2\"", "G9 type \"=E9*2\"", "G9 type 5 ; G10 type 5", "Sums addrow", "Sums addrow 1",
            "Sums resize E8:G9", "Sums resize E8:H12", "Sums unlist", "Empty totals on", "J11 type \"=I11\"", "I12 type 5", "Empty addrow", "K9 type \"=I9\"", "K9 type 3 ; K10 type \"=I10\"", "K8 type \"\"", "K8 type T2", "K10 type \"=I10\" ; K9 type 5", "I8 type \"\"", "J8 type \"=1+1\"",
            "Months rename Monate", "Sums delcolumn 1", "Sums delcolumn 3", "Sums headers off", "Single unlist", "Months delete", "D2 type 5", "C2 type 5", "C1 type 5", "C3 type 5", "A4 type x", "H9 type \"=E9\"", "H9 type \"=N1\"", "I4 type \"=SUMME(I2:I3)\"", "J2 type 1", "D9 type 1", "Sums totals on ; E11 type \"=SUMME(E9:E10)\"",
            "Months totals on ; Months totals off", "Beside totals on ; Beside totals off", "Sums totals on ; Sums totals off", "Quarters totals on ; Quarters total 1 sum ; Quarters totals off ; F4 type 5",
        }.Select(o => Op("op", TablesSheet, o)),
    ];

    /// <summary>Tables with last columns of every kind, names of columns that go on, an exception in a calculated column.</summary>
    static BookBuilder TabsRest()
    {
        var book = new BookBuilder();
        var tabs = book.Add(TablesSheet);
        tabs.Set("A1", "Name").Set("B1", "None").Set("A2", "a").Set("A3", "b");
        tabs.Tables.Add(("Blank", "A1:B3", ["Name", "None"], [null, null]));
        tabs.Set("D1", "Year 2023").Set("E1", "Is 7").Set("D2", "TRUE").Set("E2", "=1=1").Set("E3", "=2=1");
        tabs.Tables.Add(("Logic", "D1:E3", ["Year 2023", "Is 7"], [null, null]));
        tabs.Set("H1", "1st").Set("H2", "=\"x\"").Set("H3", "=\"y\"");
        tabs.Tables.Add(("Texts", "H1:H3", ["1st"], [null]));
        tabs.Set("A10", "Item").Set("B10", "Qty").Set("C10", "Twice").Set("A11", "u").Set("B11", "1").Set("C11", "=Odd[[#This Row],[Qty]]*2").Set("A12", "v").Set("B12", "2").Set("C12", "7").Set("A13", "w").Set("B13", "3").Set("C13", "=Odd[[#This Row],[Qty]]*2")
            .Set("A14", "z").Set("B14", "4").Set("C14", "=Odd[[#This Row],[Qty]]*2").Set("A17", "far").Set("B18", "below").Set("E12", "beside");
        tabs.Tables.Add(("Odd", "A10:C14", ["Item", "Qty", "Twice"], [null, null, "Odd[[#This Row],[Qty]]*2"]));
        var calc = book.Add("Calc");
        calc.Set("A1", "=SUM(Odd[Twice])").Set("A2", "=SUM(Tabs!C11:C14)").Set("A3", "=Tabs!A17").Set("A4", "=SUM(Odd[[#Totals],[Qty]])").Set("A5", "=SUM(Odd[#All])").Set("A6", "=Tabs!E12");
        return book;
    }

    static List<EditOp> TabsRestOps() =>
    [
        .. new[]
        {
            "Blank totals on", "Logic totals on", "Texts totals on", "Blank addcolumn", "Logic addcolumn", "Logic addcolumn 2", "Texts addcolumn", "Texts addcolumn 1", "C2 type 1", "F2 type 1", "I2 type 1",
            "Odd totals on", "Odd totals on ; Odd total 2 sum ; Odd totals off", "Odd totals on ; Odd resize A10:C17", "Odd totals on ; Odd resize A10:C16", "Odd totals on ; Odd resize A10:C14", "Odd totals on ; Odd resize A10:C15", "Odd totals on ; Odd resize A10:C13", "Odd totals on ; Odd resize A10:C12",
            "Odd resize A10:C18", "Odd resize A10:C15", "C13 type \"=[@Qty]*3\"", "C12 type \"=[@Qty]*2\"", "C12 type \"=[@Qty]*3\"", "B12 type \"=C12\"", "C12 type \"=[@Qty]*2\" ; C13 type \"=[@Qty]*5\"", "C15 type \"=[@Qty]*2\"", "C15 type \"=B15*2\"", "D12 type 5", "D15 type 5",
            "Odd totals on ; D15 type 5", "Odd totals on ; D15 type \"=1+1\"", "Odd totals on ; D11 type 5", "Odd totals on ; Odd delrow 4", "Odd totals on ; Odd delrow 1", "Odd totals on ; Odd delcolumn 2", "Odd totals on ; Odd delcolumn 3", "Odd totals on ; Odd delcolumn 1", "Odd totals on ; Odd addcolumn 1", "Odd totals on ; Odd addrow 1", "Odd totals on ; Odd addrow",
            "Odd totals on ; C15 type \"\"", "Odd totals on ; A15 type \"\"", "Odd totals on ; B15 type \"=A15\"", "Odd totals on ; Odd total 2 sum ; B15 type \"\"", "Odd totals on ; B15 type \"=SUMME(B11:B14)\"", "Odd totals on ; B15 type \"=TEILERGEBNIS(109;Odd[Qty])\"", "Odd totals on ; B15 type \"=TEILERGEBNIS(109;[Twice])\"",
            "Odd totals on ; B15 type \"=TEILERGEBNIS(9;[Qty])\"", "Odd totals on ; B15 type \"=TEILERGEBNIS(109;B11:B14)\"", "Odd headers off ; A15 type s", "Odd headers off ; D12 type 5", "Odd headers off ; Odd addcolumn", "Odd headers off ; Odd resize A11:C15", "Odd headers off ; Odd resize A10:C14", "Odd headers off ; Odd delcolumn 1", "Odd headers off ; Odd headers on ; Odd delete",
            "Odd delrow 1", "Odd delrow 2", "Odd delcolumn 2", "Odd delcolumn 3", "Odd addrow 4", "Odd unlist", "Odd totals on ; Odd unlist", "Odd totals on ; Odd delete", "A10 type Qty", "A10 type \"Item \"", "C10 type \"a[b]#'c\"", "Odd totals on ; Odd rename Even",
            "Odd total 2 sum", "Odd total 2 sum ; Odd totals on", "Blank resize A1:B2 ; Blank delrow 1", "Blank delrow 1 ; Blank delrow 1", "Texts delcolumn 1", "Blank delcolumn 1 ; Blank delcolumn 1",
        }.Select(o => Op("op", TablesSheet, o)),
    ];

    /// <summary>Tables that begin in the first rows and further down, for headers that come again; what is typed of tables' names and columns.</summary>
    static BookBuilder TabsLast()
    {
        var book = new BookBuilder();
        var tabs = book.Add(TablesSheet);
        for (var i = 0; i < 5; i++)
        {
            var (name, row) = (((char)('A' + 2 * i)).ToString(), i + 1);
            tabs.Set($"{name}{row}", "Head").Set($"{name}{row + 1}", "1").Set($"{name}{row + 2}", "2").Set($"{name}14", "9");
            tabs.Tables.Add(($"Nr{i + 1}_", $"{name}{row}:{name}{row + 2}", ["Head"], [null]));
        }
        tabs.Set("A10", "Left").Set("B10", "Val").Set("A11", "3").Set("B11", "4").Set("A12", "5").Set("B12", "6");
        tabs.Tables.Add(("Deep", "A10:B12", ["Left", "Val"], [null, null]));
        tabs.Set("D10", "One").Set("E10", "Two").Set("D11", "1").Set("D12", "2").Set("D13", "3").Set("E11", "").Set("E12", "").Set("E13", "");
        tabs.Tables.Add(("Wide", "D10:E13", ["One", "Two"], [null, null]));
        var calc = book.Add("Calc");
        calc.Set("A1", "=SUM(Tabs!A2:A3)").Set("A2", "=SUM(Tabs!A11:B12)").Set("A3", "=SUM(Tabs!A10:B12)").Set("A4", "=SUM(Tabs!D11:D13)").Set("A5", "=SUM(Tabs!D11:E13)").Set("A6", "=SUM(Tabs!D11:F13)").Set("A7", "=SUM(Tabs!D10:E13)");
        return book;
    }

    static List<EditOp> TabsLastOps() =>
    [
        .. new[]
        {
            "Nr1_ headers off ; Nr1_ headers on", "Nr2_ headers off ; Nr2_ headers on", "Nr3_ headers off ; Nr3_ headers on", "Nr4_ headers off ; Nr4_ headers on", "Nr5_ headers off ; Nr5_ headers on", "Deep headers off ; Deep headers on",
            "Deep headers off ; B10 type 7 ; Deep headers on", "Nr5_ headers off ; I5 type 7 ; Nr5_ headers on", "Nr5_ headers off ; I4 type 7 ; Nr5_ headers on", "Nr5_ headers off ; I3 type 7 ; Nr5_ headers on", "Deep headers off ; A9 type 7 ; Deep headers on",
            "G12 type \"=SUMME(deep)\"", "G12 type \"=SUMME(DEEP[val])\"", "G12 type \"=SUMME(Foo[Val])\"", "G12 type \"=SUMME(Deep[Foo])\"", "G12 type \"=SUMME([Val])\"", "G12 type \"=Deep[@Val]\"", "B11 type \"=[@left]*2\"", "B11 type \"=[@Foo]\"", "B11 type \"=deep[@left]\"",
            "E11 enter \"=SEQUENZ(2)\"", "E11 enter \"=SEQUENZ(1)\"", "E11 enter \"=D11:D12\"", "E11 enter \"=D11:D12*2\"", "E11 enter \"=SUMME(D11:D12*2)\"", "E11 enter \"=@D11:D12\"", "E11 enter \"=EINDEUTIG([One])\"", "F11 enter \"=SEQUENZ(2)\"", "B11 enter \"=[left]\"",
            "G8 enter \"=SEQUENZ(1;3)\"", "D16 enter \"=SEQUENZ(2)\"", "D9 enter \"=SEQUENZ(2)\"", "C11 enter \"=SEQUENZ(1;2)\"", "C15 enter \"=SEQUENZ(1;2)\"",
            "Wide resize D10:F12", "Wide resize D10:F15", "Wide resize D10:D15", "Wide resize D10:D11", "Wide resize E10:F12", "Deep unlist", "Nr1_ unlist", "Deep totals on ; Deep unlist",
        }.Select(o => Op("op", TablesSheet, o)),
    ];

    static List<EditOp> PastesOps() =>
    [
        .. new[]
        {
            ("A1", "J1:J5"), ("A1:B1", "J1:J3"), ("A1:A2", "J1:J4"), ("A1:A2", "J1:J3"), ("A1:B2", "J1:K4"), ("A1:B2", "J1:L4"), ("A1:B2", "J1:J4"), ("A1:B2", "J1:K1"),
            ("C2:E3", "J1:L6"), ("A2:E8", "J1:N14"), ("A1:A2", "A1:A8"), ("C4", "C4:C8"), ("C2:C3", "C2:C7"), ("C3:C4", "C4:C9"), ("A1:A2", "J1:K1"),
            ("D2:E3", "D10:G13"), ("G2:H3", "J2:K5"), ("G2:H3", "J2:J7"), ("B3", "J1:K2"), ("D3:D4", "K2:L5"), ("C2:C8", "K2:M8"), ("E2", "E2:E8"), ("G1", "G5:G8"),
        }.Select(p => Op("copy-range", "Data", p.Item1, "Data", p.Item2)),
        Op("copy-range", "Data", "C4", "Other", "C1:E3"), Op("copy-range", "Data", "A5:B5", "Other", "C1:C3"), Op("copy-range", "Data", "D2:E8", "Other", "C1:F7"),
    ];

    static List<EditOp> ListsOps() =>
    [
        .. new[]
        {
            "A1:E8 subtotal 1 sum 3,5", "A1:E8 subtotal 1 sum 3 above", "A1:E8 subtotal 1 count 2 breaks", "A1:E8 subtotal 1 sum 3 breaks above", "A1:E8 subtotal 2 average 3,4", "A1:E8 subtotal 1 sum 1",
            "A1:E8 subtotal 1 sum 3 ; A1:E12 subtotal 2 sum 3 add", "A1:E8 subtotal 1 sum 3,4 ; A1:E12 unsubtotal", "A1:E8 subtotal 2 count 2", "A1:E8 subtotal 3 sum 2,3",
            "A1:E8 subtotal 1 sum 3 breaks ; A1:E12 subtotal 2 max 3", "A1:E8 subtotal 1 sum 3 above ; A1:E12 subtotal 2 sum 3 add above", "A1:E8 subtotal 1 sum 3 ; A1:E12 subtotal 1 average 4 add", "A1:E8 subtotal 1 sum 3 above breaks ; A1:E12 subtotal 1 average 4 add above",
            "A1:E8 dedupe 1,2,3 header", "A1:E8 dedupe 1 header", "A1:C8 dedupe 1 header", "A1:E8 dedupe 1,2,3,4,5 header",
            "A12:A13 split A12 comma", "A12:A13 split B12 comma", "A12:A13 split C12 comma fields text general skip", "A12:A13 split G2 comma", "A2:A8 split G10 other s",
            "A1:E8 replace \"a\" \"q\"", "A1:G8 replace \"C\" \"D\" case", "A1:E16 replace \"East\" \"\"", "A12:E16 replace \"\" \"new\"",
        }.Select(o => Op("op", "Data", o)),
    ];

    static BookBuilder Fills()
    {
        var book = new BookBuilder();
        var data = book.Add("Data");
        data.Set("A3", "1").Set("A4", "2").Set("B3", "=A3*2").Set("B4", "=SUM($A$3:A4)").Set("C3", "Item 1").Set("C4", "x").Set("D3", "=Rows+A3");
        data.Conditions.Add(("A3:A4", "cellIs", "greaterThan", ["5"]));
        data.Conditions.Add(("B3", "expression", null, ["B3>$A3"]));
        data.Conditions.Add(("C3:D4", "expression", null, ["$A3>MAX($A$1:$A$10)"]));
        data.Validations.Add(("A3:A4", "whole", "between", "1", "B3"));
        data.Validations.Add(("C3", "list", null, "$K$10:$K$14", null));
        data.Links.Add(("C3", "Data!A10"));
        data.Links.Add(("D4", "https://example.com/"));
        data.Notes.AddRange(["A3", "D3"]);
        data.Bold.Add("B3");
        data.Merges.AddRange(["F3:G3", "I3:I4"]);
        data.Set("F3", "5").Set("F4", "6").Set("I3", "7").Set("I5", "8");
        data.Arrays.Add(("L3:L4", "A3:A4*2"));
        data.Arrays.Add(("M3", "SUM(A3:A4*2)"));
        data.Set("O1", "Item").Set("P1", "Qty").Set("Q1", "Total").Set("O2", "a").Set("O3", "b").Set("O4", "c").Set("P2", "1").Set("P3", "2").Set("P4", "3");
        for (var r = 2; r <= 4; r++)
            data.Set($"Q{r}", "=Sales[[#This Row],[Qty]]*2");
        data.Tables.Add(("Sales", "O1:Q4", ["Item", "Qty", "Total"], [null, null, "Sales[[#This Row],[Qty]]*2"]));
        data.Set("S1", "=SUM(A3:A4)").Set("S2", "=COUNTA(Sales[#All])");
        book.Add("Other").Set("A1", "=SUM(Data!A3:A20)").Set("A2", "=Data!B5");
        book.Name("Rows", "Data!$A$3:$A$4");
        return book;
    }

    static List<EditOp> FillsOps() =>
    [
        Op("fill", "Data", "A3:A4", "A3:A10", "default"), Op("fill", "Data", "A3:D4", "A3:D9", "default"), Op("fill", "Data", "A3:D4", "A1:D4", "default"),
        Op("fill", "Data", "B3", "B3:B8", "default"), Op("fill", "Data", "A3:B4", "A3:E4", "default"), Op("fill", "Data", "C3:D3", "C3:D7", "default"),
        Op("fill", "Data", "A3:D4", "A3:D9", "formats"), Op("fill", "Data", "A3:D4", "A3:D9", "values"), Op("fill", "Data", "A3:D4", "A3:D9", "copy"),
        Op("fill", "Data", "F3:G4", "F3:G9", "default"), Op("fill", "Data", "F3:G3", "F3:G8", "series"), Op("fill", "Data", "I3:I4", "I3:I9", "series"),
        Op("fill", "Data", "L3:L4", "L3:L8", "default"), Op("fill", "Data", "L3", "L3:L6", "default"), Op("fill", "Data", "M3", "M3:M6", "default"),
        Op("fill", "Data", "P2:P3", "P2:P4", "default"), Op("fill", "Data", "O3:P4", "O3:P7", "default"), Op("fill", "Data", "Q2", "Q2:Q4", "default"),
        Op("fill", "Data", "O4:Q4", "O4:Q7", "default"), Op("fill", "Data", "P1:Q1", "P1:R1", "default"), Op("fill", "Data", "K3", "K3:M3", "default"),
        Op("fill", "Data", "F6:F7", "F3:F7", "default"), Op("fill", "Data", "A3:A4", "A3:A4", "default"), Op("fill", "Data", "S1", "S1:S4", "default"),
        Op("fill-lines", "Data", "A3:D7", "down"), Op("fill-lines", "Data", "A4:D4", "down"), Op("fill-lines", "Data", "A1:D3", "up"), Op("fill-lines", "Data", "B3:E4", "right"),
        Op("fill", "Data", "E3:G3", "E3:G8", "copy"), Op("fill", "Data", "I1:I2", "I1:I6", "copy"), Op("fill", "Data", "I3:J4", "I3:J8", "copy"),
        Op("fill-lines", "Data", "A3:B4", "left"), Op("fill-lines", "Data", "F3:G5", "down"), Op("fill-lines", "Data", "O4:Q6", "down"),
    ];

    static readonly string[] Months = ["Jan", "Feb", "Mar", "Apr", "May"];

    /// <summary>Sheets that formulas, names, links and a chart refer to, alone and as spans (3-D references).</summary>
    static BookBuilder SheetsBook()
    {
        var book = new BookBuilder();
        for (var i = 1; i <= 5; i++)
            book.Add(Months[i - 1]).Numbers("A1:C5");
        var one = book.Sheets[0];
        string[] formulas =
        [
            "=SUM(Jan:Mar!A1)", "=SUM(Feb:Apr!A1:B2)", "=Mar!A1", "=SUM(Feb!A1:A5)", "=SUM(May!A1,Mar!B2)", "=Here", "=SUM(Mar:May!A1)",
            "=SUM(Jan:May!C3)", "=Feb!A1+Apr!A1", "=SUM('Feb:Mar'!A1)", "=Span", "=There",
        ];
        for (var i = 0; i < formulas.Length; i++)
            one.Set($"E{i + 1}", formulas[i]);
        book.Sheets[2].Set("E1", "=Jan!A1+May!A1").Set("E2", "=SUM(Jan:Feb!A1)").Set("E3", "=Here").Set("E4", "=Mar!A1");
        book.Sheets[3].Links.Add(("A1", "Mar!B2"));
        book.Sheets[3].Links.Add(("A2", "'Jan'!A1"));
        book.Sheets[0].Charts.Add(("Chart 1", 6, 1, 12, 15, ["Jan!$A$1|Feb!$A$1:$A$5|Mar!$B$1:$B$5"]));
        book.Name("Here", "Mar!$A$1", "Feb").Name("Here", "Jan!$B$1", "Mar").Name("Here", "Apr!$C$1").Name("Span", "SUM(Feb:Apr!$A$1)")
            .Name("There", "Mar!$A$1:$C$5").Name("_xlnm.Print_Area", "Feb!$A$1:$C$5", "Feb").Name("Local", "Feb!$A$2", "Feb");
        return book;
    }

    static List<EditOp> SheetsOps() =>
    [
        Op("delete-sheet", "Jan"), Op("delete-sheet", "Feb"), Op("delete-sheet", "Mar"), Op("delete-sheet", "Apr"), Op("delete-sheet", "May"),
        Op("move-sheet", "Jan", "after", "May"), Op("move-sheet", "Mar", "before", "Jan"), Op("move-sheet", "Feb", "after", "Mar"),
        Op("move-sheet", "Apr", "before", "Feb"), Op("move-sheet", "May", "before", "Mar"), Op("move-sheet", "Feb", "after", "May"),
        Op("move-sheet", "Apr", "after", "May"), Op("move-sheet", "Mar", "after", "May"),
        Op("rename-sheet", "Mar", "Sheet 3"), Op("rename-sheet", "Feb", "A1"), Op("rename-sheet", "Feb", "TRUE"), Op("rename-sheet", "Apr", "x'y"),
        Op("rename-sheet", "Jan", "R1C1"), Op("rename-sheet", "May", "Übersicht"), Op("rename-sheet", "Mar", "mar"),
        Op("copy-sheet", "Feb", "after", "May"), Op("copy-sheet", "Feb", "before", "Mar"), Op("copy-sheet", "Mar", "after", "Mar"),
        Op("copy-sheet", "Jan", "before", "Jan"),
        Op("add-sheet", "after", "Feb"), Op("add-sheet", "before", "Jan"), Op("add-sheet", "end", ""),
    ];

    /// <summary>References around a block of cells that is moved: inside it, along its edges, across it, onto another sheet.</summary>
    static BookBuilder Moves()
    {
        var book = new BookBuilder();
        var one = book.Add("Sheet1").Numbers("A1:F12");
        string[] formulas =
        [
            "=SUM(B5:C6)", "=SUM(B3:C10)", "=SUM(B5:C10)", "=SUM(B1:C6)", "=SUM(A5:C6)", "=SUM(B5:E6)", "=SUM(B5:B6)", "=SUM(A4:D7)",
            "=SUM(B5:D8)", "=SUM(C6:D7)", "=B5", "=C6", "=SUM(B5:C5)", "=SUM(B4:C5)", "=SUM(B6:C8)", "=SUM(B:C)", "=SUM(5:6)",
            "=SUM(B7:C8)", "=SUM(B8:C9)", "=SUM(E5:F6)", "=B8", "=SUM(B2:C3)", "=SUM(A5:A6)", "=SUM(B5:C6,B8)",
        ];
        for (var i = 0; i < formulas.Length; i++)
            one.Set($"H{i + 1}", formulas[i]);
        book.Add("Sheet2").Numbers("A1:C3").Set("E1", "=SUM(Sheet1!B5:C6)").Set("E2", "=SUM(Sheet1!B3:C10)").Set("E3", "=SUM(Sheet1!B5:C10)")
            .Set("E4", "=Sheet1!B5").Set("E5", "=SUM(B5:C6)").Set("E6", "=SUM(Sheet1!A5:C6)");
        book.Name("Block", "Sheet1!$B$5:$C$6").Name("Band", "Sheet1!$B$5:$C$10").Name("Wide", "Sheet1!$A$5:$C$6");
        return book;
    }

    static List<EditOp> MovesOps() =>
    [
        Op("move-range", "Sheet1", "B5:C6", "Sheet1", "B8"), Op("move-range", "Sheet1", "B5:C6", "Sheet1", "B6"),
        Op("move-range", "Sheet1", "B5:C6", "Sheet1", "E5"), Op("move-range", "Sheet1", "B5:C6", "Sheet1", "B2"),
        Op("move-range", "Sheet1", "B5:C6", "Sheet1", "F20"), Op("move-range", "Sheet1", "B5:C6", "Sheet2", "B5"),
        Op("move-range", "Sheet1", "B5:C6", "Sheet2", "F20"), Op("move-range", "Sheet1", "B5:C6", "Sheet1", "C5"),
        Op("move-range", "Sheet1", "B5:C6", "Sheet1", "A5"), Op("move-range", "Sheet1", "B5:C6", "Sheet1", "B4"),
        Op("move-range", "Sheet1", "B5:B6", "Sheet1", "B8"), Op("move-range", "Sheet1", "B9:C10", "Sheet1", "B12"),
        Op("move-range", "Sheet1", "B9:C10", "Sheet1", "E20"), Op("move-range", "Sheet1", "B5:C5", "Sheet1", "B4"),
        Op("move-range", "Sheet1", "B1:C4", "Sheet1", "B3"), Op("move-range", "Sheet1", "H1:H3", "Sheet1", "J1"),
        Op("copy-range", "Sheet1", "H1:H24", "Sheet1", "J3"), Op("copy-range", "Sheet1", "H1:H24", "Sheet2", "H1"),
        Op("copy-range", "Sheet1", "B5:C6", "Sheet1", "B8"),
    ];

    /// <summary>Sheets named as Excel names new ones and their copies: which name a new sheet and a copy get.</summary>
    static BookBuilder Naming()
    {
        var book = new BookBuilder();
        foreach (var name in new[] { "Tabelle1", "Tabelle3", "Sheet7", "Data (2)", "Data", "Tabelle10" })
            book.Add(name).Set("A1", "1");
        book.Sheets[4].Set("B1", "=A1+Data!A1+'Data (2)'!A1");
        return book;
    }

    static List<EditOp> NamingOps() =>
    [
        Op("add-sheet", "end", ""), Op("add-sheet", "before", "Tabelle1"), Op("copy-sheet", "Data", "after", "Data"),
        Op("copy-sheet", "Tabelle1", "after", "Data"), Op("copy-sheet", "Data (2)", "after", "Data"), Op("rename-sheet", "Sheet7", "Tabelle2"),
        Op("rename-sheet", "Sheet7", "History"), Op("rename-sheet", "Sheet7", "a[b"), Op("rename-sheet", "Sheet7", "data"),
        Op("rename-sheet", "Sheet7", "ABCDEFGHIJKLMNOPQRSTUVWXYZABCDEFG"), Op("rename-sheet", "Sheet7", "'quoted"), Op("rename-sheet", "Sheet7", ""),
    ];
}

public static partial class EditCases
{
    /// <summary>
    /// What cells put in take from their neighbours (heights, formats, conditional formats and validations), and what
    /// becomes of page breaks and drawings at the very line of an edit.
    /// </summary>
    static BookBuilder Formats()
    {
        var book = new BookBuilder();
        var sheet = book.Add("F").Numbers("A1:E30");
        sheet.Rows.Add((3, 30));
        sheet.Rows.Add((20, 25));
        sheet.BoldRows.AddRange([6, 20]);
        sheet.Bold.AddRange(["B2:B4", "D10"]);
        sheet.Columns.Add((3, 3, 15));
        sheet.BoldColumns.Add(5);
        sheet.Conditions.Add(("A1:A10", "cellIs", "greaterThan", ["5"]));
        sheet.Conditions.Add(("C2:C8", "expression", null, ["C2>B2"]));
        sheet.Validations.Add(("B1:B10", "list", null, "$K$1:$K$3", null));
        sheet.Validations.Add(("D1:D5", "whole", "between", "1", "10"));
        sheet.RowBreaks.Add(10);
        sheet.ColumnBreaks.Add(3);
        sheet.Shapes.Add(("Box 1", "twoCell", 1, 11, 3, 15));
        sheet.Shapes.Add(("Box 2", "oneCell", 5, 11, 7, 15));
        sheet.Notes.Add("B3");
        return book;
    }

    /// <summary>Ranges copied, moved and cleared where tables, merged cells, notes, links and formats of rows and columns meet them.</summary>
    static BookBuilder Ranges()
    {
        var book = new BookBuilder();
        var data = book.Add("Data").Numbers("A1:F20");
        data.Set("M1", "One").Set("N1", "Two").Set("M10", "Three").Set("N10", "Four");
        for (var r = 2; r <= 6; r++)
            data.Set($"M{r}", r.ToString(System.Globalization.CultureInfo.InvariantCulture)).Set($"N{r}", $"=M{r}*2");
        for (var r = 11; r <= 15; r++)
            data.Set($"M{r}", r.ToString(System.Globalization.CultureInfo.InvariantCulture)).Set($"N{r}", $"=M{r}+1");
        data.Set("P1", "=SUM(Upper[One])").Set("P2", "=SUM(B5:C6)").Set("P3", "=Data!M3");
        data.Tables.Add(("Upper", "M1:N6", ["One", "Two"], [null, null]));
        data.Tables.Add(("Lower", "M10:N15", ["Three", "Four"], [null, null]));
        data.Set("U10", "Base").Set("V10", "Twice").Set("W10", "Note");
        for (var r = 11; r <= 14; r++)
            data.Set($"U{r}", r.ToString(System.Globalization.CultureInfo.InvariantCulture)).Set($"V{r}", "=Calc[[#This Row],[Base]]*2").Set($"W{r}", "w" + r);
        data.Set("P4", "=SUM(Calc[Twice])").Set("P5", "=SUM(Calc[Base])");
        data.Tables.Add(("Calc", "U10:W14", ["Base", "Twice", "Note"], [null, "Calc[[#This Row],[Base]]*2", null]));
        data.Merges.AddRange(["J1:K2", "J5:K5"]);
        data.Notes.AddRange(["B5", "J10"]);
        data.Links.Add(("C6", "Data!A1"));
        data.Links.Add(("J12", "Other!A1"));
        data.Conditions.Add(("A1:A20", "cellIs", "greaterThan", ["5"]));
        data.Validations.Add(("B1:B20", "whole", "between", "1", "10"));
        data.Bold.AddRange(["B2:B3"]);
        data.BoldRows.Add(25);
        data.BoldColumns.Add(8);
        book.Add("Other").Numbers("A20:B22").Set("D1", "=SUM(Data!M2:M6)");
        return book;
    }

    static List<EditOp> RangesOps() =>
    [
        Op("move-range", "Data", "A1:B3", "Data", "M3"), Op("copy-range", "Data", "A1:B3", "Data", "M3"),
        Op("copy-range", "Data", "M1:N6", "Data", "M12"), Op("copy-range", "Data", "M1:N6", "Data", "R1"),
        Op("move-range", "Data", "M1:N6", "Data", "M12"), Op("move-range", "Data", "M1:N6", "Other", "A1"),
        Op("clear", "Data", "J1", "formats"), Op("clear", "Data", "J1:J2", "formats"), Op("clear", "Data", "J5:K6", "formats"),
        Op("copy-range", "Data", "D1:E3", "Data", "B5"), Op("copy-range", "Data", "H1:H3", "Data", "J20"),
        Op("copy-range", "Data", "A24:C26", "Data", "A30"), Op("copy-range", "Data", "J20:J22", "Data", "H30"),
        Op("move-range", "Data", "H5:H6", "Data", "J25"), Op("move-range", "Data", "B5:C6", "Other", "D10"),
        Op("move-range", "Data", "B5:C6", "Data", "E30"), Op("copy-range", "Data", "B5:C6", "Other", "D10"),
        Op("clear", "Data", "A24:C26", "formats"), Op("clear", "Data", "H1:H3", "formats"), Op("clear", "Data", "B2:C6", "contents"),
        Op("clear", "Data", "B4:C7", "all"), Op("copy-range", "Data", "J5:K5", "Data", "J30"), Op("move-range", "Data", "J1:K2", "Data", "R10"),
        Op("move-range", "Data", "M3:N4", "Data", "R20"), Op("move-range", "Data", "N1:N6", "Data", "R30"), Op("move-range", "Data", "N5:N7", "Data", "T1"),
        Op("move-range", "Data", "M5:N11", "Data", "Y1"), Op("move-range", "Data", "N6:N10", "Data", "Y20"), Op("move-range", "Data", "M1:N2", "Data", "Y30"),
        Op("move-range", "Data", "V12:V13", "Data", "Y40"), Op("move-range", "Data", "U10:V10", "Data", "Y50"), Op("clear", "Data", "U10", "contents"),
        Op("clear", "Data", "V10:W10", "all"), Op("move-range", "Data", "V11:V14", "Data", "Y60"), Op("copy-range", "Data", "A1:A2", "Data", "V10"),
        Op("move-range", "Data", "U14:W16", "Data", "Y70"), Op("clear", "Data", "V11:V14", "contents"),
        Op("clear", "Data", "L9:M10", "all"), Op("clear", "Data", "M9:N10", "contents"), Op("move-range", "Data", "A1:A2", "Data", "K1"),
        Op("move-range", "Data", "A5", "Data", "K5"),
    ];

    static List<EditOp> FormatsOps() =>
    [
        Op("insert-rows", "F", "4", "1"), Op("insert-rows", "F", "7", "1"), Op("insert-rows", "F", "21", "1"), Op("insert-rows", "F", "3", "1"),
        Op("insert-rows", "F", "11", "1"), Op("insert-rows", "F", "9", "1"), Op("insert-rows", "F", "16", "1"), Op("insert-rows", "F", "12", "1"),
        Op("insert-rows", "F", "1", "1"), Op("delete-rows", "F", "11", "1"), Op("delete-rows", "F", "10", "1"), Op("delete-rows", "F", "16", "1"),
        Op("insert-columns", "F", "D", "1"), Op("insert-columns", "F", "F", "1"), Op("insert-columns", "F", "C", "2"), Op("delete-columns", "F", "D", "1"),
        Op("delete-columns", "F", "C", "1"),
        Op("insert-cells", "F", "A11:A12", "down"), Op("insert-cells", "F", "C9", "down"), Op("insert-cells", "F", "B5:B6", "right"),
        Op("insert-cells", "F", "C3:C4", "right"), Op("insert-cells", "F", "B5", "down"), Op("insert-cells", "F", "A11:C11", "down"),
        Op("delete-cells", "F", "B5:B6", "left"), Op("delete-cells", "F", "A3:A4", "up"),
    ];
}
