using System.Collections.Concurrent;
using System.Diagnostics;
using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>
/// Holds the text every cell shows against the text Excel showed for it (see Excel.Truth): the value through the cell's
/// number format, in the language of the Excel that answered (German), fitted to the column. A text that differs is
/// counted by its cause: the column's width, where the engine shows Excel's text at another width of the column, or
/// the format. Where a calculation of Excel gave a cell another value than the file has, Excel's value is shown in the
/// cell's format instead of the file's.
/// </summary>
public static class ShownCheck
{
    /// <summary>A kind of difference: a format code, and whether the width or the format made it.</summary>
    sealed class Kind
    {
        public long Count;
        public string Example = "";
    }

    sealed class Result
    {
        public string Line = "";
        public long Texts, Same, ByFormat, ByWidth, ByRule, OtherValues;
        public bool Compared;
        public List<string> Notes = [];
        public Dictionary<(string Code, int Cause), Kind> Kinds = [];
    }

    public static int Run(List<string> names, bool verbose, TextMeasurer? measurer)
    {
        var results = new ConcurrentDictionary<string, Result>();
        var clock = Stopwatch.StartNew();
        Parallel.ForEach(names, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) }, name => results[name] = Check(name, measurer));
        var lines = new Dictionary<string, string>();
        var (compared, clean) = (0, 0);
        long texts = 0, same = 0, byFormat = 0, byWidth = 0, byRule = 0, others = 0;
        var kinds = new Dictionary<(string Code, int Cause), Kind>();
        foreach (var name in names)
        {
            var result = results[name];
            lines[name] = result.Line;
            if (result.Compared)
            {
                compared++;
                if (result.ByFormat + result.ByWidth + result.ByRule == 0)
                    clean++;
            }
            texts += result.Texts;
            same += result.Same;
            byFormat += result.ByFormat;
            byWidth += result.ByWidth;
            byRule += result.ByRule;
            others += result.OtherValues;
            foreach (var (key, kind) in result.Kinds)
            {
                if (!kinds.TryGetValue(key, out var all))
                    kinds[key] = all = new Kind { Example = $"{name}: {kind.Example}" };
                all.Count += kind.Count;
            }
            if (verbose || !result.Line.StartsWith("ok", StringComparison.Ordinal) && names.Count <= 60)
            {
                Console.WriteLine($"{name}: {result.Line}");
                foreach (var note in result.Notes.Take(verbose ? 40 : 6))
                    Console.WriteLine($"    {note}");
            }
        }
        Console.WriteLine($"shown: {names.Count} workbooks, {compared} held against Excel, {clean} of them alike in every text{(measurer != null ? "; widths measured by Windows" : "")}");
        Console.WriteLine($"       {texts:N0} texts compared: {same:N0} same, {byFormat + byWidth + byRule:N0} different, {byFormat:N0} of them by the format, {byWidth:N0} by the column's width"
                          + $" and {byRule:N0} under a conditional format whose formula the engine does not work out; {others:N0} with Excel's value in place of the file's; {clock.Elapsed.TotalSeconds:F1} s");
        foreach (var cause in new[] { Format, Width, Rule })
        {
            var most = kinds.Where(k => k.Key.Cause == cause).OrderByDescending(k => k.Value.Count).Take(verbose ? 60 : 25).ToList();
            if (most.Count == 0)
                continue;
            Console.WriteLine(cause == Width ? "most frequent by the column's width:" : cause == Rule ? "most frequent under a conditional format with a formula:" : "most frequent by the format:");
            foreach (var (key, kind) in most)
                Console.WriteLine($"  {kind.Count,7}  {key.Code}    {kind.Example}");
        }
        Baseline.Update(measurer != null ? "shown-gdi" : "shown", lines);
        return 0;
    }

    /// <summary>Why a text differs: the format's text is another, the engine has Excel's text at another width, or a conditional format the engine cannot decide may have a say.</summary>
    const int Format = 0, Width = 1, Rule = 2;

    static Result Check(string name, TextMeasurer? measurer)
    {
        var result = new Result();
        var truth = TruthFile.Load(name);
        if (truth == null || truth.Skipped != null || truth.Failure != null)
        {
            result.Line = "ok no answers of Excel";
            return result;
        }
        Workbook book;
        try
        {
            book = Workbook.Open(Repo.File(name), Repo.Password(name));
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            result.Line = $"fail not opened: {e.GetType().Name}: {ReadCheck.Short(e.Message)}";
            return result;
        }
        using (book)
        {
            try
            {
                book.Culture = Culture.DeDE;
                if (measurer != null)
                    book.TextMeasurer = measurer;
                result.Compared = true;
                for (var i = 0; i < Math.Min(book.Sheets.Count, truth.Sheets.Count); i++)
                {
                    var (sheet, expected) = (book.Sheets[i], truth.Sheets[i]);
                    if (expected.Kind != "worksheet" || expected.TooLarge || sheet.Kind != SheetKind.Worksheet)
                        continue;
                    Compare(sheet, expected, result);
                }
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                result.Line = $"fail {e.GetType().Name}: {ReadCheck.Short(e.Message)} {ReadCheck.Short(e.StackTrace?.Split('\n').FirstOrDefault()?.Trim() ?? "")}";
                return result;
            }
            var different = result.ByFormat + result.ByWidth + result.ByRule;
            var counts = $"{result.Texts} texts";
            if (different > 0)
                counts += $", {different} different, {result.ByWidth} of them by the width{(result.ByRule > 0 ? $" and {result.ByRule} under a conditional format with a formula" : "")}";
            result.Line = $"{(different == 0 ? "ok" : "diff")} {counts}";
            return result;
        }
    }

    static void Compare(Worksheet sheet, TruthFile.Sheet expected, Result result)
    {
        foreach (var cell in expected.Cells)
        {
            if (cell.Text == null)
                continue;
            result.Texts++;
            var value = sheet[cell.Row, cell.Column];
            string shown;
            var zoom = sheet.Zoom;
            var pixels = sheet.ShownPixels(cell.Row, cell.Column, zoom);
            if (Same(value, cell.Value))
                shown = sheet.Text(cell.Row, cell.Column);
            else
            {
                // Excel calculated another value than the file has: that value in this cell.
                result.OtherValues++;
                value = Value(cell.Value);
                shown = sheet.Shown(value, cell.Row, cell.Column, pixels, zoom);
            }
            if (shown == cell.Text)
            {
                result.Same++;
                continue;
            }
            var cause = sheet.IsShownUnsure(cell.Row, cell.Column, value) ? Rule : AtSomeWidth(sheet, value, cell.Row, cell.Column, cell.Text, zoom) ? Width : Format;
            if (cause == Rule)
                result.ByRule++;
            else if (cause == Width)
                result.ByWidth++;
            else
                result.ByFormat++;
            var style = sheet.Style(cell.Row, cell.Column);
            var code = style.NumberFormatCode;
            var key = (code, cause);
            var lies = style.Alignment;
            var aligned = (lies.Indent > 0 ? $", indent {lies.Indent}" : "") + (lies.ShrinkToFit ? ", shrunk" : "") + (lies.TextRotation != 0 ? $", turned {lies.TextRotation}" : "");
            var note = $"{sheet.Name}!{new CellRef(cell.Row, cell.Column)} {Show(value)} as {code} in {pixels} px of {style.Font.Name} {style.Font.Size.ToString(CultureInfo.InvariantCulture)}{(style.Font.Bold ? " bold" : "")}{(style.Font.Italic ? " italic" : "")}{(zoom != 100 ? $" at {zoom} %" : "")}{aligned}{(sheet.HasFormula(cell.Row, cell.Column) ? " (formula)" : "")}: Excel '{ReadCheck.Short(cell.Text)}', the engine '{ReadCheck.Short(shown)}'{Lengths(cell.Text, shown)}";
            if (!result.Kinds.TryGetValue(key, out var kind))
                result.Kinds[key] = kind = new Kind { Example = note };
            kind.Count++;
            if (result.Notes.Count < 40)
                result.Notes.Add((cause == Width ? "width: " : cause == Rule ? "rule: " : "format: ") + note);
        }
    }

    /// <summary>Whether the engine shows Excel's text in a column of another width: then the format is right and the width is not.</summary>
    static bool AtSomeWidth(Worksheet sheet, CellValue value, int row, int column, string expected, double zoom)
    {
        string? before = null;
        for (var pixels = 0; pixels <= 800; pixels++)
        {
            var shown = sheet.Shown(value, row, column, pixels, zoom);
            if (shown == expected)
                return true;
            // A text of more characters than Excel's does not get shorter in a wider column.
            if (!ReferenceEquals(shown, before) && shown.Length > expected.Length + 40)
                return false;
            before = shown;
        }
        return false;
    }

    static bool Same(CellValue value, object? expected) => expected switch
    {
        null => value.IsEmpty,
        double number => value.IsNumber && value.Number.Equals(number),
        string text => value.IsText && value.Text == text,
        bool logical => value.IsLogical && value.Logical == logical,
        TruthFile.Error error => value.IsError && 2000 + (int)value.Error == error.Code,
        _ => false,
    };

    static CellValue Value(object? value) => value switch
    {
        double number => CellValue.From(number),
        string text => CellValue.From(text),
        bool logical => CellValue.From(logical),
        TruthFile.Error error => CellValue.From((CellError)(error.Code - 2000)),
        _ => CellValue.Empty,
    };

    /// <summary>For texts too long to show whole: how long each is and where they part.</summary>
    static string Lengths(string expected, string shown)
    {
        if (expected.Length <= 60 && shown.Length <= 60)
            return "";
        var common = 0;
        while (common < expected.Length && common < shown.Length && expected[common] == shown[common])
            common++;
        return $" ({expected.Length} and {shown.Length} characters, the same up to {common})";
    }

    static string Show(CellValue value) => value.Kind switch
    {
        ValueKind.Empty => "empty",
        ValueKind.Text => "\"" + ReadCheck.Short(value.Text) + "\"",
        ValueKind.Number => value.Number.ToString("R", CultureInfo.InvariantCulture),
        _ => value.ToString(),
    };
}
