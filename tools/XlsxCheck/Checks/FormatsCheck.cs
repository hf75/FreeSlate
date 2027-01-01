using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formats;

namespace XlsxCheck.Checks;

/// <summary>
/// Puts the questions about number formats (tests/corpus/xlsx/questions/formats) to the engine and holds what it says
/// against Excel's answers next to them: the text a cell shows for a value and a format in a column of a width, whether
/// a format code is taken at all, what a code reads in Excel's own language, and what TEXT makes of a value. Needs no
/// Excel: the answers were asked once, by `oracle`.
/// </summary>
public static partial class FormatsCheck
{
    sealed class CellState
    {
        public CellValue Value;
        /// <summary>The cell's format as the engine took it.</summary>
        public NumberFormat Format = NumberFormat.General;
        /// <summary>The code of the format as the line wrote it, and whether it wrote it in Excel's own language.</summary>
        public string Code = "General";
        public bool Local;
        /// <summary>Whether the engine refused the format tried last.</summary>
        public bool Refused;
        /// <summary>The code tried last, as the line wrote it.</summary>
        public string Tried = "";
        /// <summary>The cell holds a formula, not a value put into it.</summary>
        public bool Formula;
    }

    sealed class Tally
    {
        public int Asked, Same, Different, Width, WidthDifferent, AcceptDifferent, Notation, NotationDifferent;
        public readonly Dictionary<string, int> Kinds = new(StringComparer.Ordinal);

        /// <summary>Every difference: the line of its question, its sort (what the list of known differences names it by), its kind and what it is.</summary>
        public readonly List<(int Line, string Sort, string Kind, string Text)> Noted = [];

        public void Differs(Step step, string kind, string text)
        {
            Kinds[kind] = Kinds.GetValueOrDefault(kind) + 1;
            var sort = kind.StartsWith("after saving: ", StringComparison.Ordinal) ? "saved"
                : kind.StartsWith("notation: ", StringComparison.Ordinal) ? "notation"
                : kind.StartsWith("TEXT: ", StringComparison.Ordinal) ? "text"
                : kind.StartsWith("Excel ", StringComparison.Ordinal) ? "taken"
                : kind == "font" ? "font"
                : "shown";
            Noted.Add((step.Line, sort, kind, text));
        }
    }

    /// <summary>
    /// The differences that are known: a list next to the question files (known.tsv) names them by file, line and
    /// sort. A run counts them apart from new ones and so tells at once whether something got worse.
    /// </summary>
    sealed class KnownDifferences
    {
        public const string FileName = "known.tsv";
        readonly Dictionary<string, Dictionary<(string File, int Line, string Sort), string>> folders = new(StringComparer.OrdinalIgnoreCase);

        public Dictionary<(string File, int Line, string Sort), string> Of(string folder)
        {
            if (folders.TryGetValue(folder, out var known))
                return known;
            known = [];
            var path = Path.Combine(folder, FileName);
            if (File.Exists(path))
            {
                foreach (var line in File.ReadLines(path))
                {
                    var parts = line.Split('\t');
                    if (parts.Length >= 3 && !line.StartsWith('#') && int.TryParse(parts[1], NumberStyles.None, CultureInfo.InvariantCulture, out var number))
                        known[(parts[0], number, parts[2])] = parts.Length > 3 ? parts[3] : "";
                }
            }
            return folders[folder] = known;
        }

        /// <summary>Writes a folder's list anew: the differences of the files that were run, and what it had for the others.</summary>
        public static void Write(string folder, Dictionary<(string File, int Line, string Sort), string> entries)
        {
            var path = Path.Combine(folder, FileName);
            if (entries.Count == 0)
            {
                File.Delete(path);
                return;
            }
            var lines = new List<string>
            {
                "# The questions of this folder the engine answers otherwise than Excel today: question file, line, sort of",
                "# difference, kind. `XlsxCheck formats` counts them apart from new differences; `--known` writes the list anew.",
            };
            foreach (var (key, kind) in entries.OrderBy(e => e.Key.File, StringComparer.Ordinal).ThenBy(e => e.Key.Line).ThenBy(e => e.Key.Sort, StringComparer.Ordinal))
                lines.Add($"{key.File}\t{key.Line.ToString(CultureInfo.InvariantCulture)}\t{key.Sort}\t{kind.Replace('\t', ' ')}");
            File.WriteAllText(path, string.Join("\n", lines) + "\n");
        }
    }

    [GeneratedRegex("""^=TEXT\(([A-Z]+[0-9]+),"((?:[^"]|"")*)"\)$""")]
    private static partial Regex TextCall();

    public static int Run(List<string> paths, bool verbose, TextMeasurer? measurer, bool writeKnown = false)
    {
        var culture = Culture.DeDE;
        measurer ??= TextMeasurer.Default;
        if (paths.Count == 0)
            paths.Add(Path.Combine(Repo.Corpus, "questions", "formats"));
        var files = new List<string>();
        foreach (var path in paths)
        {
            if (Directory.Exists(path))
                files.AddRange(Directory.GetFiles(path, "*.txt").Where(f => !f.EndsWith(".view.txt", StringComparison.Ordinal)).Order(StringComparer.Ordinal));
            else if (File.Exists(path))
                files.Add(path);
            else
                Console.Error.WriteLine($"{path}: not there");
        }
        var total = new Tally();
        var unanswered = 0;
        var known = new KnownDifferences();
        var found = new Dictionary<string, Dictionary<(string File, int Line, string Sort), string>>(StringComparer.OrdinalIgnoreCase);
        int knownCount = 0, newCount = 0, goneCount = 0;
        foreach (var file in files)
        {
            var answers = Questions.AnswersOf(file)!;
            Questions questions;
            try
            {
                questions = Questions.Parse(File.ReadLines(file));
            }
            catch (FormatException e)
            {
                Console.Error.WriteLine($"{Path.GetFileName(file)}: {e.Message}");
                unanswered++;
                continue;
            }
            if (!File.Exists(answers) || Questions.HashOf(answers) != questions.Hash)
            {
                Console.Error.WriteLine($"{Path.GetFileName(file)}: no answers of Excel for these questions (run `oracle`)");
                unanswered++;
                continue;
            }
            var tally = new Tally();
            if (questions.Steps is [{ Kind: StepKind.Book } named, ..])
                Asked(Path.Combine(Path.GetDirectoryName(Path.GetFullPath(file))!, named.Text), questions, File.ReadLines(answers).Skip(1).ToList(), culture, measurer, tally);
            else
                Check(questions, File.ReadLines(answers).Skip(1).ToList(), culture, measurer, tally);
            // What differs is held against the list of what is known to differ.
            var folder = Path.GetDirectoryName(Path.GetFullPath(file))!;
            var stem = Path.GetFileNameWithoutExtension(file);
            var listed = known.Of(folder);
            if (!found.TryGetValue(folder, out var now))
                found[folder] = now = new Dictionary<(string File, int Line, string Sort), string>(listed);
            foreach (var key in now.Keys.Where(k => k.File == stem).ToList())
                now.Remove(key);
            foreach (var noted in tally.Noted)
                now[(stem, noted.Line, noted.Sort)] = noted.Kind;
            var fresh = tally.Noted.Where(n => !listed.ContainsKey((stem, n.Line, n.Sort))).ToList();
            var gone = listed.Keys.Where(k => k.File == stem && !now.ContainsKey(k)).OrderBy(k => k.Line).ToList();
            knownCount += tally.Noted.Count - fresh.Count;
            newCount += fresh.Count;
            goneCount += gone.Count;
            Console.WriteLine($"{stem,-12} {tally.Asked,6} asked, {tally.Same,6} same, {tally.Different,5} different"
                              + $" (of {tally.Width} that depend on the width: {tally.WidthDifferent}); taken or refused: {tally.AcceptDifferent} different;"
                              + $" notation: {tally.NotationDifferent} of {tally.Notation} different"
                              + (tally.Noted.Count > 0 ? $"; {tally.Noted.Count - fresh.Count} known, {fresh.Count} new" : "")
                              + (gone.Count > 0 ? $"; {gone.Count} known ones gone" : ""));
            foreach (var noted in fresh.Take(verbose ? 60 : 5))
                Console.WriteLine($"    line {noted.Line}: {noted.Text}");
            if (verbose)
            {
                foreach (var noted in tally.Noted.Where(n => listed.ContainsKey((stem, n.Line, n.Sort))).Take(60))
                    Console.WriteLine($"    known, line {noted.Line}: {noted.Text}");
                foreach (var key in gone.Take(20))
                    Console.WriteLine($"    no longer different, line {key.Line}: {listed[key]}");
            }
            total.Asked += tally.Asked;
            total.Same += tally.Same;
            total.Different += tally.Different;
            total.Width += tally.Width;
            total.WidthDifferent += tally.WidthDifferent;
            total.AcceptDifferent += tally.AcceptDifferent;
            total.Notation += tally.Notation;
            total.NotationDifferent += tally.NotationDifferent;
            foreach (var (kind, count) in tally.Kinds)
                total.Kinds[kind] = total.Kinds.GetValueOrDefault(kind) + count;
        }
        Console.WriteLine($"formats: {files.Count} files, {total.Asked} questions, {total.Same} same, {total.Different} different"
                          + $" (of {total.Width} that depend on the width: {total.WidthDifferent}); taken or refused: {total.AcceptDifferent} different;"
                          + $" notation: {total.NotationDifferent} of {total.Notation} different" + (unanswered > 0 ? $"; {unanswered} files without answers" : ""));
        Console.WriteLine($"         of the differences {knownCount} are known ({KnownDifferences.FileName}) and {newCount} new"
                          + (goneCount > 0 ? $"; {goneCount} known ones are gone (--known writes the list anew)" : ""));
        foreach (var (kind, count) in total.Kinds.OrderByDescending(k => k.Value).ThenBy(k => k.Key, StringComparer.Ordinal).Take(verbose ? 80 : 25))
            Console.WriteLine($"  {count,6}  {kind}");
        if (writeKnown)
        {
            foreach (var (folder, entries) in found)
                KnownDifferences.Write(folder, entries);
            return unanswered == 0 ? 0 : 1;
        }
        return newCount + unanswered == 0 ? 0 : 1;
    }

    /// <summary>
    /// Questions about a workbook that lies next to them: the engine opens the file and says what its cells show, in
    /// the width and the zoom Excel answered with, and which font it finds for them. The lines that give a cell a value
    /// or a number format are done to the engine's workbook as Excel did them to its own (other lines are Excel's
    /// alone). Where they changed it, the workbook is saved and opened again at the end, and what it then shows is
    /// held against the answers that came after the last change.
    /// </summary>
    static void Asked(string path, Questions questions, List<string> answers, Culture culture, TextMeasurer measurer, Tally tally)
    {
        var book = FreeSlate.Workbook.Open(path);
        try
        {
            (book.Culture, book.TextMeasurer) = (culture, measurer);
            // A font a line gave a cell is in Excel's workbook only.
            var fonts = !questions.Steps.Any(s => s.Kind == StepKind.Font);
            var changed = false;
            var last = new List<(Step Step, int Answer)>();
            var next = 0;
            foreach (var step in questions.Steps)
            {
                if (step.Kind is StepKind.Value or StepKind.Format)
                {
                    if (step.Try || book.Sheet(step.Sheet) is not { } target || !RangeRef.TryParse(step.Target.Replace("$", ""), out var range) || range.Count > 10000)
                        continue;
                    for (var row = range.Row; row <= range.LastRow; row++)
                    {
                        for (var column = range.Column; column <= range.LastColumn; column++)
                        {
                            if (step.Kind == StepKind.Value)
                                target.SetValue(row, column, Value(step.Value));
                            else if (NumberFormat.TryParse(step.Text, out _))
                                target.SetNumberFormat(row, column, step.Text);
                        }
                    }
                    changed = true;
                    last.Clear();
                    continue;
                }
                if (step.Kind != StepKind.Question)
                    continue;
                if (next >= answers.Count)
                    break;
                tally.Asked++;
                if (Answered(book, step, answers[next], fonts, "", tally))
                {
                    tally.Same++;
                    last.Add((step, next));
                }
                else
                    tally.Different++;
                next++;
            }
            if (!changed || last.Count == 0)
                return;
            using var saved = new MemoryStream();
            book.Save(saved);
            book.Dispose();
            book = FreeSlate.Workbook.Open(saved.ToArray());
            (book.Culture, book.TextMeasurer) = (culture, measurer);
            foreach (var (step, answer) in last)
            {
                if (Answered(book, step, answers[answer], fonts, "after saving: ", tally))
                    continue;
                tally.Same--;
                tally.Different++;
            }
        }
        finally
        {
            book.Dispose();
        }
    }

    /// <summary>Whether the engine's workbook shows for a question what Excel answered; a difference is noted.</summary>
    static bool Answered(FreeSlate.Workbook book, Step step, string line, bool fonts, string when, Tally tally)
    {
        using var json = JsonDocument.Parse(line);
        var answer = json.RootElement;
        if (step.Mode != QuestionMode.Show || book.Sheet(step.Sheet) is not { } sheet || !CellRef.TryParse(step.Target.Replace("$", ""), out var cell))
        {
            tally.Differs(step, "no question about a cell of the workbook", step.Source);
            return false;
        }
        var value = Value(answer.GetProperty("v"));
        var expected = answer.GetProperty("t").GetString() ?? "";
        var zoom = answer.TryGetProperty("zoom", out var zoomed) ? zoomed.GetDouble() : 100;
        var points = answer.TryGetProperty("across", out var across) ? across.GetDouble() : answer.GetProperty("points").GetDouble();
        var pixels = (int)Math.Round(Math.Round(points / 0.75) * zoom / 100, MidpointRounding.AwayFromZero);
        var shown = sheet.Shown(value, cell.Row, cell.Column, pixels, zoom);
        var code = answer.TryGetProperty("format", out var format) ? format.GetString() ?? "" : "";
        // Whether the width has a say: the same cell in a column wide enough for anything.
        var narrow = sheet.Shown(value, cell.Row, cell.Column, 4000, zoom) != expected;
        if (narrow && when.Length == 0)
            tally.Width++;
        if (shown != expected)
        {
            if (narrow)
                tally.WidthDifferent++;
            tally.Differs(step, when + (narrow ? "width: " : "") + code, $"{when}{step.Sheet}!{step.Target} {Described(value)} as {code} in {pixels} px{(zoom != 100 ? $" at {zoom} %" : "")}: Excel '{ReadCheck.Short(expected)}', the engine '{ReadCheck.Short(shown)}'");
            return false;
        }
        if (!fonts || !answer.TryGetProperty("font", out var named))
            return true;
        var font = sheet.Style(cell.Row, cell.Column).Font;
        var (theirs, ours) = (Face(named.GetString() ?? "", answer.TryGetProperty("bold", out _), answer.TryGetProperty("italic", out _)),
            Face($"{font.Name} {font.Size.ToString(CultureInfo.InvariantCulture)}", font.Bold, font.Italic));
        if (theirs == ours)
            return true;
        tally.Differs(step, when + "font", $"{when}{step.Sheet}!{step.Target} in Excel is in {theirs}, in the engine in {ours}");
        return false;

        static string Face(string font, bool bold, bool italic) => font + (bold ? " bold" : "") + (italic ? " italic" : "");
    }

    static void Check(Questions questions, List<string> answers, Culture culture, TextMeasurer measurer, Tally tally)
    {
        var cells = new Dictionary<string, CellState>(StringComparer.OrdinalIgnoreCase);
        CellState Named(string key)
        {
            if (!cells.TryGetValue(key, out var state))
                cells[key] = state = new CellState();
            return state;
        }
        CellState At(Step step) => Named(step.Sheet + "!" + step.Target.Replace("$", ""));
        // A step that names a range is one for each of its cells.
        IEnumerable<CellState> All(Step step)
        {
            if (!step.Target.Contains(':') || !RangeRef.TryParse(step.Target.Replace("$", ""), out var range) || range.Count > 100_000)
                return [At(step)];
            var states = new List<CellState>();
            for (var row = range.Row; row <= range.LastRow; row++)
            {
                for (var column = range.Column; column <= range.LastColumn; column++)
                    states.Add(Named(step.Sheet + "!" + new CellRef(row, column)));
            }
            return states;
        }
        // The cells a block of values fills, from its first cell on.
        IEnumerable<CellState> Block(Step step)
        {
            if (step.Block == null || !CellRef.TryParse(step.Target.Replace("$", ""), out var first))
                yield break;
            for (var row = 0; row < step.Block.Length; row++)
            {
                for (var column = 0; column < step.Block[row].Length; column++)
                    yield return Named(step.Sheet + "!" + new CellRef(first.Row + row, first.Column + column));
            }
        }
        var next = 0;
        foreach (var step in questions.Steps)
        {
            switch (step.Kind)
            {
                case StepKind.Value:
                    (At(step).Value, At(step).Formula) = (Value(step.Value), false);
                    break;
                case StepKind.Formula or StepKind.LegacyFormula or StepKind.ArrayFormula:
                    // What a narrow column shows of a formula's value is not what it shows of the same value put in.
                    foreach (var state in All(step))
                        state.Formula = true;
                    break;
                case StepKind.Block:
                    foreach (var state in Block(step))
                        state.Formula = false;
                    break;
                case StepKind.Format:
                    {
                        var format = NumberFormat.Entered(step.Text, culture);
                        foreach (var state in All(step))
                        {
                            (state.Tried, state.Refused) = (step.Text, format == null);
                            if (format != null)
                                (state.Code, state.Local, state.Format) = (step.Text, false, format);
                        }
                        break;
                    }
                case StepKind.LocalFormat:
                    {
                        var format = NumberFormat.Local(step.Text, culture);
                        foreach (var state in All(step))
                        {
                            (state.Tried, state.Refused) = (step.Text, format == null);
                            if (format != null)
                                (state.Code, state.Local, state.Format) = (step.Text, true, format);
                        }
                        break;
                    }
                case StepKind.Question:
                    {
                        if (next >= answers.Count)
                            return;
                        using var json = JsonDocument.Parse(answers[next++]);
                        var answer = json.RootElement;
                        tally.Asked++;
                        if (step.Mode == QuestionMode.Show)
                            Shown(step, At(step), answer, culture, measurer, tally);
                        else
                            Called(step, answer, culture, Named, tally);
                        break;
                    }
            }
        }
    }

    static CellValue Value(object? value) => value switch
    {
        double number => CellValue.From(number),
        string text => CellValue.From(text),
        bool logical => CellValue.From(logical),
        CellError error => CellValue.From(error),
        _ => default,
    };

    static CellValue Value(JsonElement value) => value.ValueKind switch
    {
        JsonValueKind.Number => CellValue.From(value.GetDouble()),
        JsonValueKind.String => CellValue.From(value.GetString()!),
        JsonValueKind.True => CellValue.From(true),
        JsonValueKind.False => CellValue.From(false),
        JsonValueKind.Object when value.TryGetProperty("e", out var error) && CellErrors.TryParse(error.GetString(), out var code) => CellValue.From(code),
        _ => default,
    };

    /// <summary>A question about what a cell shows.</summary>
    static void Shown(Step step, CellState state, JsonElement answer, Culture culture, TextMeasurer measurer, Tally tally)
    {
        var refused = answer.TryGetProperty("refused", out _);
        if (refused != state.Refused)
        {
            tally.AcceptDifferent++;
            tally.Differs(step, $"{(refused ? "Excel refuses, the engine takes" : "Excel takes, the engine refuses")}: {state.Tried}", $"{state.Tried}: Excel {(refused ? "refuses" : "takes")} it");
            return;
        }
        var value = Value(answer.GetProperty("v"));
        var expected = answer.GetProperty("t").GetString() ?? "";
        var (name, size) = ("Aptos Narrow", 11.0);
        if (answer.TryGetProperty("font", out var font) && font.GetString() is { } described && described.LastIndexOf(' ') is var blank and > 0)
            (name, size) = (described[..blank], double.Parse(described[(blank + 1)..].Replace(',', '.'), CultureInfo.InvariantCulture));
        // A zoomed window has its columns and its fonts in the size the zoom makes of them.
        var zoom = answer.TryGetProperty("zoom", out var zoomed) ? zoomed.GetDouble() : 100;
        var pixels = (int)Math.Round(Math.Round(answer.GetProperty("points").GetDouble() / 0.75) * zoom / 100, MidpointRounding.AwayFromZero);
        var format = state.Format;
        var bold = answer.TryGetProperty("bold", out var heavy) && heavy.ValueKind == JsonValueKind.True;
        var italic = answer.TryGetProperty("italic", out var slanted) && slanted.ValueKind == JsonValueKind.True;
        var widths = measurer.Shown(name, size, bold, italic, zoom);
        // The alignment: an indent of three blanks of the workbook's font a step (a new workbook's is Aptos Narrow 11),
        // content shrunk to fit or turned, a merged cell's width, the row's height for a text turned upright.
        var layout = default(ShownText.Layout);
        var aligned = "";
        if (answer.TryGetProperty("align", out var align) && Alignment.Read(aligned = align.GetString() ?? "") is { } alignment)
        {
            var space = measurer.Font("Aptos Narrow", 11, false, false).Width(' ');
            var indent = (int)Math.Round(alignment.Indent * 3 * space * zoom / 100, MidpointRounding.AwayFromZero);
            layout = new ShownText.Layout(indent, alignment.Shrink, alignment.Horizontal == "fill", alignment.Horizontal == "distributed");
            if (alignment.Rotate is 90 or -90 && answer.TryGetProperty("height", out var height))
                pixels = (int)Math.Round(Math.Round(height.GetDouble() / 0.75) * zoom / 100, MidpointRounding.AwayFromZero);
            else if (alignment.Rotate != 0 || alignment.Stacked)
                layout = layout with { Whole = true };
        }
        if (answer.TryGetProperty("across", out var across))
            pixels = (int)Math.Round(Math.Round(across.GetDouble() / 0.75) * zoom / 100, MidpointRounding.AwayFromZero);
        var shown = ShownText.Of(format, value, culture, false, pixels, widths, constant: !state.Formula, layout);
        // What the cell would show in a column wide enough for anything tells whether the width has a say.
        var wide = ShownText.Of(format, value, culture, false, 4000, widths);
        var narrow = wide != expected || shown != wide;
        if (narrow)
            tally.Width++;
        if (shown == expected)
            tally.Same++;
        else
        {
            tally.Different++;
            if (narrow)
                tally.WidthDifferent++;
            tally.Differs(step, (narrow ? "width: " : "") + state.Code, $"{Described(value)} as {state.Code} in {pixels} px of {name} {size.ToString(CultureInfo.InvariantCulture)}{(bold ? " bold" : "")}{(italic ? " italic" : "")}{(zoom != 100 ? $" at {zoom} %" : "")}{(aligned.Length > 0 ? $", {aligned}" : "")}: Excel '{ReadCheck.Short(expected)}', the engine '{ReadCheck.Short(shown)}'");
        }
        // The notation of Excel's language, from and to the American one: Excel says how it reads the cell's format in
        // both. A code that is a built-in format in one of them can stand for that format or for itself, and the
        // American notation does not tell minutes from months where the German one does (m and M): both are let pass.
        if (refused || !answer.TryGetProperty("local", out var local) || !answer.TryGetProperty("format", out var english))
            return;
        tally.Notation++;
        var (file, own) = (english.GetString() ?? "", local.GetString() ?? "");
        var notation = culture.Words.Notation;
        var problem = "";
        // Both sides are compared as the engine spells them: Excel writes some characters with a backslash that need
        // none and some without that the engine gives one.
        string? Local(string? code) => code == null ? null : NumberFormat.Translate(code, notation, notation) ?? code;
        string? English(string? code) => code == null ? null : NumberFormat.Translate(code, Notation.English, Notation.English) ?? code;
        var written = NumberFormat.FromAmerican(file, culture);
        if (Local(written) != Local(own) && NumberFormat.Translate(file, Notation.English, notation) != Local(own) && !SameButMinutes(Local(written)!, Local(own)!))
            problem = $"the engine writes '{file}' as '{written}'";
        // A code of Excel's language can stand for several of files (a point in a German date is a point or the date
        // separator): the engine's reading has to be the one Excel names, or one that reads the same in that language.
        var read = NumberFormat.ToAmerican(own, culture);
        if (English(read) != English(file) && (read == null || Local(NumberFormat.FromAmerican(read, culture)) != Local(own)))
            problem += $"{(problem.Length > 0 ? " and " : "the engine ")}reads '{own}' as '{read}'";
        if (state.Local && state.Code != "General" && problem.Length == 0)
        {
            // What was typed in Excel's language is what Excel reads back, in its own spelling.
            var typed = NumberFormat.ToAmerican(state.Code, culture);
            if (English(typed) != English(file))
                problem = $"the engine reads the typed '{state.Code}' as '{typed}'";
            else if (Local(state.Code) != Local(own) && Local(NumberFormat.FromAmerican(typed!, culture)) != Local(own))
                problem = $"the engine spells the typed '{state.Code}' as '{Local(state.Code)}'";
        }
        if (problem.Length == 0 && culture.Words.BuiltInCode(Local(own)!) == null)
        {
            // The notation of files, which the engine's own entry points speak: the code it makes of Excel's local
            // one has to read the same in that language again, and to show the value as the cell does.
            var stored = NumberFormat.FromLocal(own, culture);
            if (stored == null || !NumberFormat.TryParse(stored, out var again))
                problem = $"the engine has no code of files for '{own}' ('{stored}')";
            else if (Local(NumberFormat.ToLocal(stored, culture)) != Local(own) && !SameButMinutes(Local(NumberFormat.ToLocal(stored, culture))!, Local(own)!))
                problem = $"the engine writes '{own}' into files as '{stored}' and reads that as '{NumberFormat.ToLocal(stored, culture)}'";
            // Minutes that stand alone the notation of files cannot say: there the letter is a month.
            else if (again.Format(value, culture).Text != format.Format(value, culture).Text && !Local(own)!.Contains('m'))
                problem = $"the engine's code of files '{stored}' for '{own}' shows '{again.Format(value, culture).Text}'";
        }
        if (problem.Length > 0)
        {
            tally.NotationDifferent++;
            tally.Differs(step, $"notation: {file}", $"'{file}' is '{own}' in Excel's language; {problem}");
        }
    }

    static bool SameButMinutes(string a, string b)
    {
        if (a.Length != b.Length)
            return false;
        for (var i = 0; i < a.Length; i++)
        {
            if (a[i] != b[i] && !(a[i] is 'm' or 'M' && b[i] is 'm' or 'M'))
                return false;
        }
        return true;
    }

    /// <summary>
    /// A question that is a formula: one that calls TEXT with a cell and a format code in Excel's language, or one that
    /// is an error value alone, which the cell shows by its name in Excel's language. Other formulas are not the number
    /// formats' matter and are not counted.
    /// </summary>
    static void Called(Step step, JsonElement answer, Culture culture, Func<string, CellState> at, Tally tally)
    {
        var call = TextCall().Match(step.Text);
        if (!call.Success && !answer.TryGetProperty("refused", out _) && CellErrors.TryParse(step.Text.AsSpan(1), out var error)
            && answer.TryGetProperty("t", out var shown) && shown.GetString() is { } name && name.Trim('#').Length > 0)
        {
            // A cell too narrow for the name shows # signs: that is the width's matter, asked elsewhere.
            var own = NumberFormat.General.Format(CellValue.From(error), culture).Text;
            if (own == name)
                tally.Same++;
            else
            {
                tally.Different++;
                tally.Differs(step, "error: " + step.Text[1..], $"{step.Text[1..]}: Excel shows '{name}', the engine '{own}'");
            }
            return;
        }
        if (!call.Success || answer.TryGetProperty("refused", out _))
        {
            tally.Asked--;
            return;
        }
        var value = at(step.Sheet + "!" + call.Groups[1].Value).Value;
        var code = call.Groups[2].Value.Replace("\"\"", "\"");
        var expected = Value(answer.GetProperty("v"));
        var got = value.Kind == ValueKind.Error ? value
            : NumberFormat.TryFormatLocal(value, code, culture, false, out var text) ? CellValue.From(text) : CellValue.From(CellError.Value);
        if (got.Equals(expected))
            tally.Same++;
        else
        {
            tally.Different++;
            tally.Differs(step, "TEXT: " + code, $"TEXT({Described(value)}; \"{code}\"): Excel {Described(expected)}, the engine {Described(got)}");
        }
    }

    static string Described(CellValue value) => value.Kind switch
    {
        ValueKind.Number => value.Number.ToString("R", CultureInfo.InvariantCulture),
        ValueKind.Text => "'" + value.Text + "'",
        ValueKind.Logical => value.Logical ? "TRUE" : "FALSE",
        ValueKind.Error => CellErrors.Text(value.Error),
        _ => "nothing",
    };
}
