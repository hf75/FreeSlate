using System.Collections.Concurrent;
using FreeSlate;
using FreeSlate.Xlsx.Formulas;

namespace XlsxCheck.Checks;

/// <summary>
/// Counts what the formulas of all workbooks are made of: each function by the formulas and the workbooks that use it,
/// and the other kinds of parts (names, table references, references to other workbooks, array constants).
/// The list tells which functions matter most; it is written to artifacts/xlsx/runs/usage.tsv.
/// </summary>
public static class UsageCheck
{
    sealed class Count
    {
        public long Formulas;
        public int Workbooks;
    }

    public static int Run(List<string> names)
    {
        var total = new ConcurrentDictionary<string, Count>(StringComparer.OrdinalIgnoreCase);
        Parallel.ForEach(names, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) }, name =>
        {
            var mine = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
            try
            {
                using var book = Workbook.Open(Repo.File(name), Repo.Password(name));
                foreach (var sheet in book.Sheets.Where(s => s.HasCells))
                {
                    sheet.Load();
                    var seen = new HashSet<Formula>(ReferenceEqualityComparer.Instance);
                    for (var r = 0; r < sheet.Cells.RowCount; r++)
                    {
                        if (sheet.Cells.Row(r) is not { } row)
                            continue;
                        for (var i = 0; i < row.Count; i++)
                        {
                            if (row.Cells[i].Formula is not { } formula || !seen.Add(formula) || FormulaText.Parts(formula) is not { } parts)
                                continue;
                            var inFormula = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                            Walk(parts.Root, inFormula);
                            foreach (var key in inFormula)
                                mine[key] = mine.GetValueOrDefault(key) + 1;
                        }
                    }
                }
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                return;
            }
            foreach (var (key, count) in mine)
            {
                var entry = total.GetOrAdd(key, _ => new Count());
                lock (entry)
                {
                    entry.Formulas += count;
                    entry.Workbooks++;
                }
            }
        });
        var lines = total.OrderByDescending(t => t.Value.Workbooks).ThenByDescending(t => t.Value.Formulas).ThenBy(t => t.Key, StringComparer.Ordinal)
            .Select(t => $"{t.Key}\t{t.Value.Workbooks}\t{t.Value.Formulas}").ToList();
        Directory.CreateDirectory(Repo.Runs);
        File.WriteAllLines(Path.Combine(Repo.Runs, "usage.tsv"), lines);
        Console.WriteLine($"usage: {lines.Count} kinds of parts in the formulas of {names.Count} workbooks (name, workbooks, formulas):");
        foreach (var line in lines.Take(400))
            Console.WriteLine("  " + line);
        return 0;
    }

    static void Walk(Node node, HashSet<string> found)
    {
        switch (node)
        {
            case FunctionNode function:
                found.Add(function.Name.ToUpperInvariant());
                foreach (var argument in function.Arguments)
                    Walk(argument, found);
                break;
            case CallNode call:
                found.Add("(call)");
                Walk(call.Target, found);
                foreach (var argument in call.Arguments)
                    Walk(argument, found);
                break;
            case UnaryNode unary:
                if (unary.Op == '@')
                    found.Add("(@)");
                Walk(unary.Operand, found);
                break;
            case PostfixNode postfix:
                if (postfix.Op == '#')
                    found.Add("(#)");
                Walk(postfix.Operand, found);
                break;
            case BinaryNode binary:
                if (binary.Op is BinaryOp.Union or BinaryOp.Intersect or BinaryOp.Range)
                    found.Add($"({binary.Op.ToString().ToLowerInvariant()})");
                Walk(binary.Left, found);
                Walk(binary.Right, found);
                break;
            case ParenNode paren:
                Walk(paren.Inner, found);
                break;
            case ArrayNode:
                found.Add("(array constant)");
                break;
            case NameNode name:
                found.Add(name.Sheet?.Book != null ? "(name of another workbook)" : "(name)");
                break;
            case TableRefNode:
                found.Add("(table reference)");
                break;
            case RefNode reference:
                if (reference.Sheet is { } sheet)
                    found.Add(sheet.Book != null ? "(reference to another workbook)" : sheet.Last != null ? "(3-D reference)" : "(reference to another sheet)");
                if (reference.Kind is RefKind.Columns or RefKind.Rows)
                    found.Add("(whole rows or columns)");
                break;
            case ErrorNode { Value: FreeSlate.Xlsx.CellError.Reference, Text.Length: > 5 }:
                found.Add("(lost reference)");
                break;
        }
    }
}
