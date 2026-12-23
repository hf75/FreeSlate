using System.Diagnostics;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Model.Dax;
using XlsxCheck.Checks;
using XlsxCheck.Dax;

namespace XlsxCheck.Cube;

/// <summary>Holds the engine's answers to questions about cubes against Excel's.</summary>
static class CubeCheck
{
    public static int Run(List<CubeQuestions> files, bool list)
    {
        var books = new Dictionary<string, (CubeBook Book, DataModel Model)>();
        var lines = new Dictionary<string, string>(StringComparer.Ordinal);
        var watch = Stopwatch.StartNew();
        var (same, close, meant, other) = (0, 0, 0, 0);
        foreach (var file in files)
        {
            if (!books.TryGetValue(file.Model, out var made))
                books[file.Model] = made = (CubeBook.Read(file.Model), CubeBook.Read(file.Model).Build());
            var answers = file.Load(made.Book.Hash);
            var (own, ownClose, ownMeant, ownOther, open) = (0, 0, 0, 0, 0);
            var cells = file.Questions.Exists(q => q.Asked == CubeAsked.Cell) ? CubeCells.Shown(made.Book, file) : [];
            foreach (var question in file.Questions)
            {
                if (!answers.TryGetValue(question.Text, out var wanted))
                {
                    open++;
                    continue;
                }
                var reason = "";
                var got = question.Asked == CubeAsked.Cell ? cells.GetValueOrDefault(question.Cell, "") : Ask(made.Model, question, out reason);
                var kind = wanted == got ? "ok" : Near(wanted, got) ? "close" : file.Meant.ContainsKey(question.Text) ? "meant" : "otherwise";
                lines[$"{file.Name}: {question.Text}"] = kind is "ok" or "close" or "meant" ? "ok" : $"otherwise {Shortened(got)}";
                switch (kind)
                {
                    case "ok":
                        own++;
                        break;
                    case "close":
                        ownClose++;
                        break;
                    case "meant":
                        ownMeant++;
                        break;
                    default:
                        ownOther++;
                        if (list)
                        {
                            var (excel, engine) = Difference(wanted, got);
                            Console.WriteLine($"{file.Name} {question.Line}: {Shortened(question.Text)}\n    Excel  {Shortened(excel)}\n    engine {Shortened(engine)}{(reason.Length > 0 ? "   " + reason : "")}");
                        }
                        break;
                }
            }
            Console.WriteLine($"{file.Name}: {own + ownClose} of {own + ownClose + ownMeant + ownOther} as Excel, {ownClose} of them close, {ownOther} otherwise"
                + (ownMeant > 0 ? $", {ownMeant} otherwise on purpose" : "") + (open > 0 ? $"; {open} not asked yet" : ""));
            (same, close, meant, other) = (same + own, close + ownClose, meant + ownMeant, other + ownOther);
        }
        Console.WriteLine($"cube: {same + close} of {same + close + meant + other} as Excel, {close} of them close, {other} otherwise, {meant} otherwise on purpose ({watch.ElapsedMilliseconds} ms)");
        Baseline.Update("cube", lines);
        return other == 0 ? 0 : 2;
    }

    static string Shortened(string text) => text.Length <= 600 ? text : text[..600] + "…";

    /// <summary>Of two tables with the same columns the rows that are not alike.</summary>
    static (string Excel, string Engine) Difference(string wanted, string got)
    {
        var (a, b) = (wanted.Split(" | "), got.Split(" | "));
        if (a.Length != b.Length || a.Length < 2)
            return (wanted, got);
        var apart = Enumerable.Range(0, a.Length).Where(i => a[i] != b[i]).ToArray();
        return (string.Join(" | ", apart.Select(i => $"[{i}] {a[i]}")), string.Join(" | ", apart.Select(i => $"[{i}] {b[i]}")));
    }

    static string Ask(DataModel model, CubeQuestion question, out string reason)
    {
        reason = "";
        try
        {
            var result = model.EvaluateMdx(question.Query, new DaxOptions { UserName = "somebody" });
            if (question.Asked != CubeAsked.Query && result.Cells is [var only])
            {
                reason = only.Error?.Message ?? "";
                return only.Error != null ? "error" : CubeAnswer.Value(only.Value);
            }
            if (result.Cells.Count > 0 && result.Cells.All(c => c.Error != null))
            {
                reason = result.Cells[0].Error!.Message;
                return "error";
            }
            return Flat(result);
        }
        catch (MdxException e)
        {
            reason = $"{e.Message} ({e.Position})";
            return "error";
        }
        catch (Exception e) when (e is not (OutOfMemoryException or OperationCanceledException))
        {
            reason = e.ToString().ReplaceLineEndings(" ");
            return "error " + e.GetType().Name;
        }
    }

    // ---- A result as programs get it by ADO: the first axis is the columns, the members of the others stand before them, a column for each level

    static string Flat(MdxResult result)
    {
        if (result.Axes.Count == 0)
            return CubeAnswer.Table(["[Measures]"], [[CubeAnswer.Value(result.Cells[0].Value)]], 1);
        var columns = result.Axes[0];
        MdxAxis[] rows = [.. result.Axes.Skip(1).Reverse()];
        var heads = new List<string>();
        var parts = new List<(int Axis, int Place, int Depth, int Property)>();
        for (var a = 0; a < rows.Length; a++)
        {
            for (var h = 0; h < rows[a].Hierarchies.Count; h++)
            {
                // The levels down to the deepest there is a member of; (All) has no column.
                var levels = new SortedDictionary<int, string>();
                foreach (var tuple in rows[a].Tuples)
                {
                    for (var member = tuple[h]; member != null; member = member.Parent)
                    {
                        if (!IsAll(member))
                            levels[Column(member)] = member.Level;
                    }
                }
                // One beside (All) is in the column of the first level.
                foreach (var depth in levels.Keys.Where(d => levels[d].EndsWith(".[(All)]", StringComparison.Ordinal)).ToList())
                    levels[depth] = result.Axes.SelectMany(x => x.Tuples).SelectMany(t => t).FirstOrDefault(m => m.Hierarchy == rows[a].Hierarchies[h] && m.Depth == 1)?.Level ?? FirstLevel(rows[a].Hierarchies[h]);
                foreach (var (depth, level) in levels)
                {
                    string[] names = rows[a].Properties.Count == 0 ? ["MEMBER_CAPTION"] : [.. rows[a].Properties];
                    for (var p = 0; p < names.Length; p++)
                    {
                        heads.Add($"{level}.[{names[p]}]");
                        parts.Add((a, h, depth, p));
                    }
                }
            }
        }
        foreach (var tuple in columns.Tuples)
            heads.Add(string.Join('.', tuple.Select(m => m.UniqueName)));
        var lines = new List<string[]>();
        var count = rows.Aggregate(1, (c, axis) => c * axis.Tuples.Count);
        for (var row = 0; row < count && columns.Tuples.Count > 0; row++)
        {
            // The last axis goes slowest, as in the cells.
            var at = new int[rows.Length];
            var rest = row;
            for (var a = rows.Length - 1; a >= 0; a--)
                (at[a], rest) = (rest % rows[a].Tuples.Count, rest / rows[a].Tuples.Count);
            var line = new List<string>();
            foreach (var (axis, place, depth, property) in parts)
            {
                var member = rows[axis].Tuples[at[axis]][place];
                while (member != null && Column(member) > depth)
                    member = member.Parent;
                line.Add(member == null || IsAll(member) || Column(member) < depth ? "~" : rows[axis].Properties.Count == 0 ? member.Caption.Length == 0 ? "~" : DaxAnswer.Text(member.Caption) : Property(member, rows[axis].Properties[property], member.Properties[property]));
            }
            for (var c = 0; c < columns.Tuples.Count; c++)
                line.Add(result.Cells[c + row * columns.Tuples.Count] is { Error: null } cell ? CubeAnswer.Value(cell.Value) : "~");
            lines.Add([.. line]);
        }
        return CubeAnswer.Table(heads, lines.Count > 400 ? lines[..400] : lines, lines.Count);
    }

    static bool IsAll(MdxMember member) => member.UniqueName.EndsWith(".[All]", StringComparison.Ordinal);

    static int Column(MdxMember member) => member.Hierarchy == "[Measures]" ? 0 : Math.Max(member.Depth, 1);

    /// <summary>[Products].[Color] has its level [Products].[Color].[Color]; what the first of a hierarchy of several is called does not come out here.</summary>
    static string FirstLevel(string hierarchy) => hierarchy + hierarchy[hierarchy.IndexOf(".[", StringComparison.Ordinal)..];

    /// <summary>A property as records have it: the value and the key of a member are written as in its unique name, whatever the language.</summary>
    static string Property(MdxMember member, string name, string text)
    {
        if (name == "PARENT_UNIQUE_NAME" && member.Parent == null)
            return "~";
        if (name is "MEMBER_VALUE" or "MEMBER_KEY" or "MEMBER_CAPTION" or "MEMBER_NAME")
        {
            if (member.Value.IsBlank || name is "MEMBER_CAPTION" or "MEMBER_NAME" && text.Length == 0)
                return "~";
            if (name == "MEMBER_VALUE" && member.Value.Type != ModelType.Text)
                return DaxAnswer.Text(member.Value.Type == ModelType.TrueFalse ? member.Value.Logical ? "true" : "false" : FreeSlate.Xlsx.Model.Mdx.Member.KeyText(member.Value));
            if (name == "MEMBER_KEY")
                return text.Length == 0 ? "~" : DaxAnswer.Text(DaxFormat.Show(member.Value, "", FreeSlate.Xlsx.Culture.EnUS));
        }
        return DaxAnswer.Text(text);
    }

    // ---- Comparing

    /// <summary>Whether two answers differ in the last digits of numbers only.</summary>
    static bool Near(string wanted, string got)
    {
        if (wanted.Length > 100_000 || !wanted.Contains('d', StringComparison.Ordinal) && !char.IsAsciiDigit(wanted.FirstOrDefault()))
            return false;
        var (a, b) = (wanted.Split([' ', ';', '|']), got.Split([' ', ';', '|']));
        if (a.Length != b.Length)
            return false;
        for (var i = 0; i < a.Length; i++)
        {
            if (a[i] == b[i])
                continue;
            var (x, y) = (a[i].TrimStart('d'), b[i].TrimStart('d'));
            if (!double.TryParse(x, System.Globalization.CultureInfo.InvariantCulture, out var one) || !double.TryParse(y, System.Globalization.CultureInfo.InvariantCulture, out var two)
                || Math.Abs(one - two) > 1e-11 * Math.Max(Math.Abs(one), Math.Abs(two)))
                return false;
        }
        return true;
    }
}

/// <summary>What the cells of a file of questions show when the engine calculates them.</summary>
static class CubeCells
{
    public static Dictionary<string, string> Shown(CubeBook book, CubeQuestions file) => [];
}
