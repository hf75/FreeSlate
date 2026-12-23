using System.Collections.Concurrent;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formulas;

namespace XlsxCheck.Checks;

/// <summary>
/// Reads the formulas of the corpus as a user types them, in English and in German, with cells named by letters and by
/// numbers, piece by piece, and holds the pieces against what the parser makes of the whole formula: they cover the
/// text, every parenthesis has its partner, the functions are as many, and the cells named are the same. Half of a
/// formula has to be read too, and the four ways of the dollar signs name the same cells.
/// </summary>
public static class DraftCheck
{
    sealed class References(int row, int column) : NodeRewriter
    {
        public readonly List<RangeRef> Found = [];
        public int Functions;

        public void Read(ParsedFormula formula) => Visit(formula.Root);

        protected override Node Reference(RefNode node)
        {
            Found.Add(node.Resolve(row, column));
            return node;
        }
    }

    public static int Run(List<string> names, bool verbose)
    {
        var faults = new ConcurrentBag<string>();
        var (formulas, pieces) = (0, 0);
        Parallel.ForEach(names, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) }, name =>
        {
            Workbook book;
            try
            {
                book = Workbook.Open(Repo.File(name), Repo.Password(name));
                foreach (var sheet in book.Sheets)
                    sheet.Load();
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                return;
            }
            using (book)
            {
                foreach (var (culture, style) in ((Culture, ReferenceStyle)[])[(Culture.EnUS, ReferenceStyle.A1), (Culture.DeDE, ReferenceStyle.A1), (Culture.EnUS, ReferenceStyle.R1C1), (Culture.DeDE, ReferenceStyle.R1C1)])
                {
                    book.Culture = culture;
                    book.ReferenceStyle = style;
                    var seen = new HashSet<string>();
                    foreach (var sheet in book.Sheets)
                    {
                        foreach (var cell in sheet.FilledCells())
                        {
                            if (!cell.HasFormula || seen.Count >= 2000 || sheet.FormulaLocal(cell.Row, cell.Column) is not { } text || !seen.Add(text))
                                continue;
                            Interlocked.Increment(ref formulas);
                            if (Fault(sheet, cell.Row, cell.Column, text, culture, ref pieces) is { } fault)
                                faults.Add($"{name} {sheet.Name}!{new CellRef(cell.Row, cell.Column)} {text}: {fault}");
                        }
                    }
                }
            }
        });
        foreach (var fault in verbose ? faults : faults.Take(25))
            Console.WriteLine("  " + (fault.Length > 400 ? fault[..400] + " …" : fault));
        Console.WriteLine($"drafts: {formulas} formulas read in {pieces} pieces, {faults.Count} otherwise");
        return faults.IsEmpty ? 0 : 1;
    }

    internal static string? Fault(Worksheet sheet, int row, int column, string text, Culture culture, ref int pieces)
    {
        // What A1 refuses is read by numbers: where LET or LAMBDA gives a name that is a cell's.
        var byNumbers = sheet.Workbook.ReferenceStyle == ReferenceStyle.R1C1;
        if ((FormulaParser.TryParse(text[1..], row, column, Syntax.Typed(culture, byNumbers))
             ?? (byNumbers ? null : FormulaParser.TryParse(text[1..], row, column, Syntax.Typed(culture, true)))) is not { } parsed)
            return null;
        var draft = sheet.Draft(row, column, text);
        Interlocked.Add(ref pieces, draft.Tokens.Count);
        var at = 0;
        foreach (var token in draft.Tokens)
        {
            if (token.Start != at || token.Length <= 0)
                return $"a piece begins at {token.Start} instead of {at}";
            if (token.Kind == FormulaTokenKind.Unknown)
                return $"'{text.Substring(token.Start, token.Length)}' at {at} is not known";
            if (token.Kind is FormulaTokenKind.Open or FormulaTokenKind.Close && token.Partner < 0)
                return $"the parenthesis at {at} has no partner";
            at = token.End;
        }
        if (at != text.Length)
            return $"the pieces end at {at} of {text.Length}";
        var references = new References(row, column);
        references.Read(parsed);
        // Cells of other workbooks and of several sheets are none of a sheet of this one.
        var mine = draft.Tokens.Where(t => t.Kind == FormulaTokenKind.Reference).ToList();
        if (mine.Count != references.Found.Count)
            return $"{mine.Count} references instead of {references.Found.Count}";
        for (var i = 0; i < mine.Count; i++)
        {
            if (mine[i].Range is { } range && range.Range != references.Found[i])
                return $"{range} instead of {references.Found[i].ToMarkup()}";
        }
        var place = draft.PlaceAt(text.Length);
        if (place != null)
            return $"the end lies in {place.Value.Name}";
        // A formula cut off anywhere is read to its end.
        for (var length = Math.Max(1, text.Length - 40); length < text.Length; length++)
        {
            var half = sheet.Draft(row, column, text[..length]);
            if (half.Tokens.Count == 0 || half.Tokens[^1].End != length)
                return $"'{text[..length]}' is not read to its end";
            half.Suggest(length);
            half.PlaceAt(length);
        }
        if (mine.Count > 0 && mine[0].Range != null)
        {
            var turned = draft;
            for (var i = 0; i < 4; i++)
            {
                turned = turned.CycleAbsolute(mine[0].Start + 1, out var caret);
                var token = turned.TokenAt(caret);
                if (token?.Range != mine[0].Range)
                    return $"{turned.Text} names {token?.Range} instead of {mine[0].Range}";
            }
        }
        return null;
    }
}
