using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Calc;

namespace XlsxCheck.Excel;

/// <summary>
/// Asks Excel how files write the name of each function the engine knows: the newer ones with a prefix (_xlfn.,
/// _xlfn._xlws.), the names LET and LAMBDA give with _xlpm.; and how they keep formulas typed as today's Excel takes
/// them. Excel takes each in a formula of its own cell, saves the workbook, and the sheet's markup tells how each was
/// written and whether it is a dynamic array formula. The answers go to tests/corpus/xlsx/questions/stored.tsv, which
/// `XlsxCheck typed` holds the engine against: a line for each function (its name, the formula Excel kept, how it kept
/// it) and one for each typed formula ("typed", the formula, the formula Excel kept, how it kept it).
/// </summary>
public static class Prefixes
{
    /// <summary>
    /// Formulas typed as today's Excel takes them, below the functions: how files keep the at sign, the hash, a function
    /// named without its parentheses, and which formulas they keep as dynamic arrays (cell metadata) or of the older kind.
    /// </summary>
    static readonly string[] Typed =
    [
        "=@A1:A3", "=@A1", "=SUM(@A1:A3)", "=A1:A3", "=SUM(A1:A3)", "=SUM(A1:A3*2)", "=A1:A3*2", "=SEQUENCE(3)", "=@SEQUENCE(3)",
        "=A1#", "=SUM(A1#)", "=@A1#", "={1,2,3}", "=@{1,2,3}", "=INDEX(A1:A3,2)", "=@INDEX(A1:A3,2)", "=ABS(A1:A3)", "=ABS(@A1:A3)",
        "=GROUPBY(A1:A2,B1:B2,SUM)", "=MAP(A1:A2,ABS)", "=BYROW(A1:B2,SUM)", "=LAMBDA(x,x+1)(2)", "=LET(f,LAMBDA(x,x+1),f(2))",
        "=ROW()", "=ROW(A1:A3)", "=@ROW(A1:A3)", "=IF(A1:A3>1,1,0)", "=SUMPRODUCT(A1:A3*2)", "=VLOOKUP(A1:A3,A1:B3,2,FALSE)",
        "=INDIRECT(\"A1\")", "=OFFSET(A1,0,0,3)", "=@OFFSET(A1,0,0,3)", "=TODAY()", "=RAND()",
        "=SUMPRODUCT(A1:A3)", "=SUMPRODUCT(A1:A3,B1:B3)", "=SUMPRODUCT(A1:A3*B1:B3)", "=SUMPRODUCT((A1:A3>1)*1)",
        "=SUMPRODUCT(ABS(A1:A3))", "=SUM({1,2}*2)", "=SUMPRODUCT({1,2}*2)", "=SUM({1,2})", "={1,2}*2", "=INDEX(A1:A3*2,1)",
        "=MAX(A1:A3*2)", "=MATCH(1,A1:A3*1,0)", "=LOOKUP(1,A1:A3*1)", "=COUNTIF(A1:A3,\">1\")", "=AND(A1:A3>1)",
        "=TEXTJOIN(\",\",1,A1:A3)", "=CONCAT(A1:A3)", "=MMULT(A1:B2,A1:B2)", "=TRANSPOSE(A1:A3)", "=SUM(INDEX(A1:A3,0))",
        "=N(A1:A3)", "=ROWS(A1:A3)", "=SUM(ROW(A1:A3))", "=SUM(LEN(A1:A3))", "=SUMPRODUCT(LEN(A1:A3))",
        "=AVERAGE(IF(A1:A3>1,A1:A3))", "=FREQUENCY(A1:A3,B1:B3)", "=INDEX(LINEST(A1:A3),1)", "=1+{1,2}", "=SUM(1+{1,2})",
        "=SUMPRODUCT(1+{1,2})", "=MAX(INDEX(A1:A3*2,0))", "=SUMPRODUCT(--(A1:A3>1))", "=COUNT(A1:A3*1)", "=SUM(A1:A3,B1:B3)",
        "=MIN(IF(A1:A3,1))", "=SUMIFS(A1:A3,B1:B3,\">1\")", "=SUMPRODUCT(SUMIF(A1:A3,B1:B3))", "=XLOOKUP(1,A1:A3,B1:B3)",
        "=XLOOKUP(A1:A2,A1:A3,B1:B3)", "=INDEX(A1:B3,1,0)", "=INDEX(A1:B3,0,1)", "=SUM(INDEX(A1:B3,0,1))", "=AGGREGATE(14,6,A1:A3/(B1:B3>1),1)",
        "=SUMPRODUCT(MAX(A1:A3*2))", "=PRODUCT(A1:A3*2)", "=IFERROR(A1/B1,0)", "=IFERROR(A1:A3,0)", "=SUM(IFERROR(A1:A3,0))",
        // Names LET and LAMBDA give that are cells elsewhere: every cell of the formula is a name then. (Of a whole column
        // Excel makes B:(B) there, of another sheet's cell a link to a hidden name.)
        "=LET(x1,1,x1+1)", "=LET(x1,1,x2,2,x1+x2)", "=LET(X1,1,x1+1)", "=LET(x1,A1,x2,A2,x2-x1)", "=LET(x1,A1:A3,SUM(x1))", "=LET(a1,2,SUM(a1,b2))",
        "=LET(a1,2,SUM(a1,b2:b3))", "=LET(x1,1,x1)+x1", "=B9+LET(x1,1,x1)", "=LET(x1,1,LET(y1,2,x1+y1+z1))", "=LET(x,1,x+y2)", "=LAMBDA(x1,x1+1)(2)", "=LAMBDA(x1,[y1],x1)(2)",
        "=LAMBDA(x1,y1,x1*y1)(A1,A2)", "=LAMBDA([x1],1)(2)", "=LET(f1,LAMBDA(x1,x1+1),f1(2))", "=LET(z,1,z+1)", "=LET(r,1,c,2,r+c)",
    ];

    [SupportedOSPlatform("windows")]
    public static int Run(string? output)
    {
        var functions = Functions.All.Where(f => !f.Is(FunctionFlags.Foreign)).OrderBy(f => f.Name, StringComparer.Ordinal).ToList();
        var folder = Path.Combine(Path.GetTempPath(), "FreeSlate-prefixes-" + Environment.ProcessId);
        Directory.CreateDirectory(folder);
        var path = Path.Combine(folder, "prefixes.xlsx");
        var refused = new List<string>();
        // Runs of several working trees ask in turn.
        using var turn = new ExcelTurn();
        if (!turn.WaitOne(TimeSpan.FromMinutes(20)))
        {
            Console.Error.WriteLine("prefixes: another run has held Excel for 20 minutes; try again.");
            return 1;
        }
        try
        {
            using var excel = new ExcelSession();
            excel.Step(() =>
            {
                dynamic book = excel.Application.Workbooks.Add();
                try
                {
                    dynamic sheet = book.Worksheets[1];
                    for (var i = 0; i < functions.Count; i++)
                    {
                        dynamic cell = sheet.Cells[i + 1, 1];
                        var taken = false;
                        foreach (var formula in Tries(functions[i]))
                        {
                            try
                            {
                                cell.Formula2 = formula;
                                taken = true;
                                break;
                            }
                            catch (COMException)
                            {
                            }
                        }
                        if (!taken)
                            refused.Add(functions[i].Name);
                    }
                    for (var i = 0; i < Typed.Length; i++)
                    {
                        dynamic cell = sheet.Cells[functions.Count + 2 + i, 1];
                        try
                        {
                            cell.Formula2 = Typed[i];
                        }
                        catch (COMException)
                        {
                            refused.Add(Typed[i]);
                        }
                    }
                    book.SaveAs(path, 51);
                }
                finally
                {
                    ExcelSession.Close(book);
                }
                return 0;
            });
        }
        finally
        {
            turn.Release();
        }

        var written = new Dictionary<int, string>();
        var kinds = new Dictionary<int, string>();
        using (var zip = ZipFile.OpenRead(path))
        {
            var entry = zip.GetEntry("xl/worksheets/sheet1.xml") ?? throw new InvalidDataException("The saved workbook has no first sheet.");
            using var stream = entry.Open();
            var root = XDocument.Load(stream).Root!;
            var main = root.Name.Namespace;
            foreach (var cell in root.Descendants(main + "c"))
            {
                // The functions stand in the first column; a result of several values spills beside them.
                if (cell.Element(main + "f") is { } formula && FreeSlate.Xlsx.CellRef.TryParse((string?)cell.Attribute("r"), out var place) && place.Column == 0)
                {
                    written[place.Row] = formula.Value;
                    kinds[place.Row] = $"t={(string?)formula.Attribute("t") ?? "-"} ref={(string?)formula.Attribute("ref") ?? "-"} cm={(string?)cell.Attribute("cm") ?? "-"}";
                }
            }
        }
        Directory.Delete(folder, recursive: true);

        var lines = new StringBuilder();
        for (var i = 0; i < functions.Count; i++)
        {
            if (!written.TryGetValue(i, out var formula))
                continue;
            lines.Append(functions[i].Name).Append('\t').Append(formula).Append('\t').Append(kinds[i]).Append('\n');
        }
        for (var i = 0; i < Typed.Length; i++)
        {
            var row = functions.Count + 1 + i;
            lines.Append("typed\t").Append(Typed[i]).Append('\t').Append(written.GetValueOrDefault(row, "?")).Append('\t').Append(kinds.GetValueOrDefault(row, "")).Append('\n');
        }
        File.WriteAllText(output ?? Path.Combine(Repo.Root, "tests", "corpus", "xlsx", "questions", "stored.tsv"), lines.ToString(), new UTF8Encoding(false));
        Console.Error.WriteLine($"prefixes: {written.Count} functions written, {refused.Count} refused{(refused.Count > 0 ? ": " + string.Join(", ", refused) : "")}");
        return 0;
    }

    /// <summary>Formulas that call a function with as few arguments as it takes, ones, cells or names, until Excel takes one.</summary>
    static IEnumerable<string> Tries(Function function)
    {
        var name = function.Name;
        if (name.Equals("LET", StringComparison.OrdinalIgnoreCase))
            yield return "=LET(x,1,x)";
        if (name.Equals("LAMBDA", StringComparison.OrdinalIgnoreCase))
            yield return "=LAMBDA(x,x)";
        var least = Math.Max(function.Least, 0);
        foreach (var argument in new[] { "1", "A2", "\"a\"", "A2:B3" })
            yield return $"={name}({string.Join(",", Enumerable.Repeat(argument, least))})";
        if (function.Most > least)
            yield return $"={name}({string.Join(",", Enumerable.Repeat("1", least + 1))})";
    }
}
