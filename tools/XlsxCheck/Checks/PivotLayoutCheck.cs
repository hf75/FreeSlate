using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;
using FreeSlate;

namespace XlsxCheck.Checks;

// XlsxCheck pivot layout: the engine lays out the caches Excel refreshed and is held against Excel's cells.
public static partial class PivotCheck
{
    /// <summary>What the engine and Excel agree on, table by table.</summary>
    sealed class Tally
    {
        public int Books, Tables, Failed, Location, RowItems, ColItems, CellsSame, CellsClose, CellsDifferent, Styles, Whole;
        public long Cells, Same, Close, Different, Missing, More;

        public void Print(string what)
        {
            Console.WriteLine($"  {what}: {Books} workbooks, {Tables} tables ({Failed} failed): {Whole} laid out as Excel lays them out");
            Console.WriteLine($"    location {Location}, rowItems {RowItems}, colItems {ColItems}, styles {Styles} the same; cells: {CellsSame} tables the same, {CellsClose} close, {CellsDifferent} otherwise");
            Console.WriteLine($"    {Cells} cells: {Same} the same, {Close} close, {Different} other values, {Missing} missing, {More} more");
        }
    }

    static int Layout(List<string> filters, bool verbose)
    {
        Console.WriteLine("pivot layout: the engine lays out the tables of the caches Excel refreshed");
        var corpus = new Tally();
        var folder = Path.Combine(Repo.Corpus, "questions", "pivot", "corpus");
        foreach (var answer in Directory.GetFiles(folder, "*.json").Order(StringComparer.Ordinal))
        {
            var node = JsonNode.Parse(File.ReadAllText(answer))!;
            var name = (string)node["name"]!;
            // Workbooks whose caches Excel could not refresh show what their producers wrote, not Excel's layout.
            if (node["facts"] is not { } facts || !Chosen(filters, name) || node["errors"] is JsonArray { Count: > 0 })
                continue;
            var refreshed = Path.Combine(Repo.Artifacts, "pivot", "refreshed", name.Replace('/', Path.DirectorySeparatorChar));
            if (!File.Exists(refreshed))
                continue;
            HoldLayout(name, File.ReadAllBytes(refreshed), facts.Deserialize<PivotFacts>(PivotFacts.Json)!, hashTexts: true, corpus, verbose);
        }
        var own = new Tally();
        foreach (var script in PivotScript.All(filters))
        {
            var answer = Path.ChangeExtension(script.Path, ".json");
            if (!File.Exists(answer))
                continue;
            var node = JsonNode.Parse(File.ReadAllText(answer))!;
            if (node["facts"] is not { } facts || node["error"] != null)
                continue;
            var made = Path.Combine(Repo.Artifacts, "pivot", "own", script.Name + ".xlsx");
            if (!File.Exists(made))
                continue;
            HoldLayout(script.Name, File.ReadAllBytes(made), facts.Deserialize<PivotFacts>(PivotFacts.Json)!, hashTexts: false, own, verbose);
        }
        corpus.Print("corpus");
        own.Print("own");
        return corpus.Failed + own.Failed;
    }

    static bool Chosen(List<string> filters, string name) => filters.Count == 0 || filters.Any(f => name.Contains(f, StringComparison.OrdinalIgnoreCase));

    /// <summary>Lays out each table of a workbook Excel refreshed and holds the engine's facts against Excel's.</summary>
    static void HoldLayout(string name, byte[] file, PivotFacts excel, bool hashTexts, Tally tally, bool verbose)
    {
        PivotFacts engine;
        byte[] laid;
        try
        {
            using var book = Workbook.Open(file);
            book.Culture = FreeSlate.Xlsx.Culture.DeDE;
            foreach (var table in book.PivotTables)
                table.Layout();
            laid = book.ToArray();
            engine = PivotFacts.Read(laid, hashTexts);
        }
        catch (Exception e) when (e is InvalidDataException or InvalidOperationException or FormatException or ArgumentException or KeyNotFoundException or IndexOutOfRangeException or NullReferenceException)
        {
            tally.Books++;
            tally.Failed += excel.Tables.Count;
            tally.Tables += excel.Tables.Count;
            Console.WriteLine($"  {name}: {e.GetType().Name}: {e.Message}");
            if (verbose)
                Console.WriteLine(e.StackTrace);
            return;
        }
        Hold(name, laid, engine, file, excel, tally, verbose);
    }

    /// <summary>Holds the facts of a workbook of the engine's against Excel's.</summary>
    static void Hold(string name, byte[] laid, PivotFacts engine, byte[] file, PivotFacts excel, Tally tally, bool verbose)
    {
        tally.Books++;
        foreach (var want in excel.Tables)
        {
            tally.Tables++;
            var have = engine.Tables.FirstOrDefault(t => t.Sheet == want.Sheet && t.Name == want.Name);
            if (have == null)
            {
                tally.Failed++;
                Console.WriteLine($"  {name} {want.Name}: not found");
                continue;
            }
            var differences = new List<string>();
            if (have.Location == want.Location)
                tally.Location++;
            else
                differences.Add($"location {have.Location} / {want.Location}");
            if (have.RowItems.SequenceEqual(want.RowItems))
                tally.RowItems++;
            else
                differences.Add("rowItems " + FirstDifference((string.Join("\n", have.RowItems), string.Join("\n", want.RowItems))));
            if (have.ColItems.SequenceEqual(want.ColItems))
                tally.ColItems++;
            else
                differences.Add("colItems " + FirstDifference((string.Join("\n", have.ColItems), string.Join("\n", want.ColItems))));
            if (have.Styles.SequenceEqual(want.Styles))
                tally.Styles++;
            else
                differences.Add("styles " + FirstDifference((string.Join("\n", have.Styles), string.Join("\n", want.Styles))));
            var (same, close, different, missing, more, first) = CompareCells(have.Cells, want.Cells);
            tally.Cells += want.Cells.Count;
            (tally.Same, tally.Close, tally.Different, tally.Missing, tally.More) =
                (tally.Same + same, tally.Close + close, tally.Different + different, tally.Missing + missing, tally.More + more);
            if (different + missing + more > 0)
            {
                tally.CellsDifferent++;
                differences.Add($"cells: {different} other, {missing} missing, {more} more; {first}");
            }
            else if (close > 0)
                tally.CellsClose++;
            else
                tally.CellsSame++;
            if (differences.Count == 0)
                tally.Whole++;
            else if (verbose)
            {
                Console.WriteLine($"  {name} {want.Sheet}!{want.Name}: {string.Join(" | ", differences)}");
                // Both sides with their texts, to see what differs.
                var plainExcel = PivotFacts.Read(file, hashTexts: false).Tables.FirstOrDefault(t => t.Sheet == want.Sheet && t.Name == want.Name);
                var plainEngine = PivotFacts.Read(laid, hashTexts: false).Tables.FirstOrDefault(t => t.Sheet == want.Sheet && t.Name == want.Name);
                Console.WriteLine("    engine: " + JsonSerializer.Serialize(plainEngine));
                Console.WriteLine("    excel:  " + JsonSerializer.Serialize(plainExcel));
            }
            else
                Console.WriteLine($"  {name} {want.Sheet}!{want.Name}: {differences[0]}{(differences.Count > 1 ? $" (+{differences.Count - 1})" : "")}");
        }
    }

    /// <summary>The cells of a table held against Excel's: the same, close (numbers a rounding apart), of other values, missing, more.</summary>
    static (int Same, int Close, int Different, int Missing, int More, string First) CompareCells(List<string> have, List<string> want)
    {
        static (string Cell, string Text) Split(string fact)
        {
            var space = fact.IndexOf(' ');
            return space < 0 ? (fact, "") : (fact[..space], fact[(space + 1)..]);
        }
        var engine = have.Select(Split).ToDictionary(c => c.Cell, c => c.Text);
        var excel = want.Select(Split).ToDictionary(c => c.Cell, c => c.Text);
        int same = 0, close = 0, different = 0, missing = 0, more = 0;
        string? first = null;
        foreach (var (cell, rest) in excel)
        {
            if (!engine.TryGetValue(cell, out var mine))
            {
                missing++;
                first ??= $"{cell} missing ({rest})";
            }
            else if (mine == rest)
                same++;
            else if (Close(mine, rest))
                close++;
            else
            {
                different++;
                first ??= $"{cell} {mine} / {rest}";
            }
        }
        foreach (var (cell, rest) in engine)
        {
            if (!excel.ContainsKey(cell))
            {
                more++;
                first ??= $"{cell} more ({rest})";
            }
        }
        return (same, close, different, missing, more, first ?? "");
    }

    /// <summary>Whether two numbers of cells (with the same number format) are a rounding apart.</summary>
    static bool Close(string a, string b)
    {
        static (double? Number, string Format) Read(string fact)
        {
            var bar = fact.IndexOf(" | ", StringComparison.Ordinal);
            var (value, format) = bar < 0 ? (fact, "") : (fact[..bar], fact[(bar + 3)..]);
            return value.StartsWith("n:", StringComparison.Ordinal) && double.TryParse(value[2..], NumberStyles.Float, CultureInfo.InvariantCulture, out var number)
                ? (number, format) : (null, format);
        }
        var (x, fx) = Read(a);
        var (y, fy) = Read(b);
        if (x is not { } p || y is not { } q || fx != fy)
            return false;
        return Math.Abs(p - q) <= 1e-9 * Math.Max(1, Math.Max(Math.Abs(p), Math.Abs(q)));
    }
}
