using System.Globalization;
using System.Text;
using FreeSlate.Xlsx;
using XlsxCheck.Excel;

namespace XlsxCheck.Edits;

/// <summary>What Excel did for one edit of a workbook: what changed, measured against the workbook before.</summary>
public sealed class EditAnswer(EditOp op)
{
    public readonly EditOp Op = op;

    /// <summary>Excel did not make the edit, and why; then nothing else is said.</summary>
    public string? Refused;

    /// <summary>The cells whose formula is not the one they had before the edit (null: none any more), with Formula2 where that reads otherwise.</summary>
    public readonly List<(string Sheet, CellRef Cell, string? Formula, string? Formula2)> Formulas = [];

    /// <summary>More formulas changed than are kept one by one: their number and a hash over all of them (see <see cref="FormulaLine"/>).</summary>
    public (int Count, string Hash)? FormulaHash;

    /// <summary>The values of the cells a range edit wrote, emptied or moved.</summary>
    public readonly List<(string Sheet, CellRef Cell, string Value)> Values = [];

    /// <summary>The lists of facts (see <see cref="Facts"/>) that read otherwise after the edit, by kind and sheet: the items, or their number and hash.</summary>
    public readonly SortedDictionary<string, (List<string>? Items, int Count, string Hash)> Facts = new(StringComparer.Ordinal);

    /// <summary>A changed formula as the hash over all of them takes it: the place and the formula as both sides write it.</summary>
    public static string FormulaLine(string sheet, CellRef cell, string? formula) => $"{sheet}!{cell}={(formula == null ? "-" : Edits.Facts.Formula(formula))}";

    /// <summary>The hash over changed formulas, the same for the answers and the engine's results.</summary>
    public static string Hash(IEnumerable<(string Sheet, CellRef Cell, string? Formula)> changes) =>
        Edits.Facts.Hash(changes.Select(c => FormulaLine(c.Sheet, c.Cell, c.Formula)).Order(StringComparer.Ordinal));

    /// <summary>A value as the answers keep it; a number or a text only as its hash, which names no content of the workbooks.</summary>
    public static string Value(object? value) => value switch
    {
        null => "-",
        double number => "n" + Edits.Facts.Hash([number.ToString("R", CultureInfo.InvariantCulture)]),
        bool logical => logical ? "TRUE" : "FALSE",
        string text => "s" + Edits.Facts.Hash([text]),
        _ => "?" + Convert.ToString(value, CultureInfo.InvariantCulture),
    };
}

/// <summary>A workbook with the edits made to it.</summary>
public sealed class EditBook(string name)
{
    public readonly string Name = name;
    public readonly List<EditAnswer> Answers = [];

    /// <summary>The lists of facts of the workbook before the edits, as Excel saves it: their number and hash, by kind and sheet.</summary>
    public readonly SortedDictionary<string, (int Count, string Hash)> Before = new(StringComparer.Ordinal);
}

/// <summary>
/// The file of Excel's answers (tests/corpus/xlsx/questions/edits.tsv): for each workbook its edits, each with what
/// Excel changed. A block begins with "book name"; then "op" and the edit (see <see cref="EditOp"/>), and lines of what
/// changed: "f sheet cell formula [formula2]", "-f sheet cell" (no formula any more), "fh count hash" (more formulas than
/// kept one by one), "v sheet cell value", "x kind sheet item" (a list of facts after the edit), "x0 kind sheet" (none
/// any more), "xh kind sheet count hash", "refused message"; after the line of the workbook, "xb kind sheet count hash" for each list of
/// facts of the workbook as Excel saved it before the edits. Fields are separated by tabs.
/// </summary>
public static class AnswerFile
{
    public static string PathOf() => Path.Combine(Repo.Root, "tests", "corpus", "xlsx", "questions", "edits.tsv");

    public static List<EditBook> Load(string? path = null)
    {
        path ??= PathOf();
        var books = new List<EditBook>();
        if (!File.Exists(path))
            return books;
        EditBook? book = null;
        EditAnswer? answer = null;
        foreach (var line in File.ReadLines(path))
        {
            if (line.Length == 0 || line[0] == '#')
                continue;
            var parts = line.Split('\t');
            switch (parts[0])
            {
                case "book":
                    books.Add(book = new EditBook(Entries.Unescape(parts[1])));
                    break;
                case "xb":
                    book!.Before[parts[1] + "\t" + Entries.Unescape(parts[2])] = (int.Parse(parts[3], CultureInfo.InvariantCulture), parts[4]);
                    break;
                case "op":
                    book!.Answers.Add(answer = new EditAnswer(EditOp.Parse(line[3..])));
                    break;
                case "refused":
                    answer!.Refused = Entries.Unescape(parts[1]);
                    break;
                case "f":
                    answer!.Formulas.Add((Entries.Unescape(parts[1]), CellRef.Parse(parts[2]), Entries.Unescape(parts[3]), parts.Length > 4 ? Entries.Unescape(parts[4]) : null));
                    break;
                case "-f":
                    answer!.Formulas.Add((Entries.Unescape(parts[1]), CellRef.Parse(parts[2]), null, null));
                    break;
                case "fh":
                    answer!.FormulaHash = (int.Parse(parts[1], CultureInfo.InvariantCulture), parts[2]);
                    break;
                case "v":
                    answer!.Values.Add((Entries.Unescape(parts[1]), CellRef.Parse(parts[2]), parts[3]));
                    break;
                case "x":
                    {
                        var key = parts[1] + "\t" + Entries.Unescape(parts[2]);
                        if (!answer!.Facts.TryGetValue(key, out var list))
                            answer.Facts[key] = list = ([], 0, "");
                        list.Items!.Add(Entries.Unescape(parts[3]));
                        answer.Facts[key] = (list.Items, list.Items.Count, "");
                        break;
                    }
                case "x0":
                    answer!.Facts[parts[1] + "\t" + Entries.Unescape(parts[2])] = ([], 0, "");
                    break;
                case "xh":
                    answer!.Facts[parts[1] + "\t" + Entries.Unescape(parts[2])] = (null, int.Parse(parts[3], CultureInfo.InvariantCulture), parts[4]);
                    break;
            }
        }
        return books;
    }

    public static void Save(IEnumerable<EditBook> books, string header, string? path = null)
    {
        var text = new StringBuilder();
        text.Append("# What Excel changes when it edits workbooks (XlsxCheck edits; XlsxCheck edited holds the engine against it).\n");
        text.Append("# ").Append(header).Append('\n');
        foreach (var book in books.OrderBy(b => b.Name, StringComparer.Ordinal))
        {
            text.Append("book\t").Append(Entries.Escape(book.Name)).Append('\n');
            foreach (var (key, (count, hash)) in book.Before)
            {
                var tab = key.IndexOf('\t');
                text.Append("xb\t").Append(key[..tab]).Append('\t').Append(Entries.Escape(key[(tab + 1)..])).Append('\t')
                    .Append(count.ToString(CultureInfo.InvariantCulture)).Append('\t').Append(hash).Append('\n');
            }
            foreach (var answer in book.Answers)
            {
                text.Append("op\t").Append(answer.Op).Append('\n');
                if (answer.Refused != null)
                {
                    text.Append("refused\t").Append(Entries.Escape(answer.Refused)).Append('\n');
                    continue;
                }
                foreach (var (sheet, cell, formula, formula2) in answer.Formulas)
                {
                    if (formula == null)
                        text.Append("-f\t").Append(Entries.Escape(sheet)).Append('\t').Append(cell).Append('\n');
                    else
                    {
                        text.Append("f\t").Append(Entries.Escape(sheet)).Append('\t').Append(cell).Append('\t').Append(Entries.Escape(formula));
                        if (formula2 != null)
                            text.Append('\t').Append(Entries.Escape(formula2));
                        text.Append('\n');
                    }
                }
                if (answer.FormulaHash is var (count, hash))
                    text.Append("fh\t").Append(count.ToString(CultureInfo.InvariantCulture)).Append('\t').Append(hash).Append('\n');
                foreach (var (sheet, cell, value) in answer.Values)
                    text.Append("v\t").Append(Entries.Escape(sheet)).Append('\t').Append(cell).Append('\t').Append(value).Append('\n');
                foreach (var (key, (items, count2, hash2)) in answer.Facts)
                {
                    var tab = key.IndexOf('\t');
                    var (kind, sheet) = (key[..tab], Entries.Escape(key[(tab + 1)..]));
                    if (items == null)
                        text.Append("xh\t").Append(kind).Append('\t').Append(sheet).Append('\t').Append(count2.ToString(CultureInfo.InvariantCulture)).Append('\t').Append(hash2).Append('\n');
                    else if (items.Count == 0)
                        text.Append("x0\t").Append(kind).Append('\t').Append(sheet).Append('\n');
                    else
                        foreach (var item in items)
                            text.Append("x\t").Append(kind).Append('\t').Append(sheet).Append('\t').Append(Entries.Escape(item)).Append('\n');
                }
            }
        }
        File.WriteAllText(path ?? PathOf(), text.ToString(), new UTF8Encoding(false));
    }
}
