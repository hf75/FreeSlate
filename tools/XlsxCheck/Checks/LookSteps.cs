using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;
using XlsxCheck.Make;

namespace XlsxCheck.Checks;

/// <summary>
/// The engine's side of the lines that give cells a look and ask for the one they show: rules of conditional formats, the
/// styles of tables and what else the scripts of questions/make do, held against Excel's Range.DisplayFormat.
/// </summary>
public static class LookSteps
{
    /// <summary>The lines the engine refused, by workbook, with its words.</summary>
    static readonly ConditionalWeakTable<Workbook, Dictionary<int, string>> refused = new();

    /// <summary>Does a line of a script on the sheet; what the engine refuses is noted by the line.</summary>
    public static void Apply(Workbook book, Worksheet sheet, Step step)
    {
        try
        {
            MakeEngine.Apply(book, sheet, MakeLine.Parse(step.Text, step.Line));
        }
        catch (Exception e) when (e is InvalidOperationException or NotSupportedException or ArgumentException)
        {
            refused.GetOrCreateValue(book)[step.Line] = e.Message;
        }
    }

    /// <summary>How a cell of the engine is shown, in the words of the answers; empty for a cell that shows no look of its own.</summary>
    static string Look(Worksheet sheet, int row, int column)
    {
        var (format, styles) = (sheet.DisplayFormat(row, column), sheet.Workbook.Styles);
        var words = new List<string>();
        if (format.Fill.Pattern != FillPattern.None)
            words.Add("fill=" + ((format.Fill.Foreground is { } fill ? styles.Resolve(fill) : null) ?? 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture));
        if (format.Font.Color is { } color && styles.Resolve(color) is { } rgb && rgb != 0)
            words.Add("color=" + rgb.ToString("X6", CultureInfo.InvariantCulture));
        if (format.Font.Bold)
            words.Add("bold");
        if (format.Font.Italic)
            words.Add("italic");
        if (format.Font.Strike)
            words.Add("strike");
        return string.Join(' ', words);
    }

    /// <summary>A question about the looks of a range: true where every cell looks as in Excel.</summary>
    public static (bool? Same, string Detail) Ask(Workbook book, Worksheet sheet, Step step, JsonElement answer)
    {
        if (!answer.TryGetProperty("looks", out var said))
            return (null, "Excel gave no answer: " + answer);
        book.Calculate();
        var theirs = said.EnumerateObject().ToDictionary(p => p.Name, p => p.Value.GetString() ?? "", StringComparer.Ordinal);
        var range = RangeRef.Parse(step.Target);
        var different = new List<string>();
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
            {
                var (name, mine) = (new CellRef(r, c).ToString(), Look(sheet, r, c));
                if (theirs.GetValueOrDefault(name, "") is var look && look != mine)
                    different.Add($"{name}: Excel {(look.Length > 0 ? look : "plain")}, engine {(mine.Length > 0 ? mine : "plain")}");
            }
        }
        var lines = answer.TryGetProperty("refused", out var list) ? list.EnumerateObject().Select(p => int.Parse(p.Name, CultureInfo.InvariantCulture)).Order().ToList() : [];
        var own = refused.GetOrCreateValue(book).Where(r => r.Key < step.Line).OrderBy(r => r.Key).ToList();
        if (!lines.SequenceEqual(own.Select(r => r.Key)))
            different.Insert(0, $"refused by Excel: lines {string.Join(",", lines)}; by the engine: {string.Join(",", own.Select(r => $"{r.Key} ({r.Value})"))}");
        return different.Count == 0 ? (true, "") : (false, $"{different.Count} cells: " + string.Join("; ", different.Take(40)));
    }
}
