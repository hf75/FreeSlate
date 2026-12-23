using System.Collections.Concurrent;
using System.Globalization;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>
/// Whether the engine understands what it says in every language it has words for: the formulas of the recorded
/// questions, shown in the language and typed again, have to be the formulas they were, and are read piece by piece on
/// the way, as a user types them, but for the few Excel shows and does not take back, which have to be refused. So have
/// every function by its name, the error values, the logical values, the words for a table's parts, what CELL and INFO
/// are asked for, and the codes of number formats. Two functions of one name are told. `XlsxCheck languages` takes all
/// formulas (`XlsxCheck languages fr it` in some languages only), the steps "languages" of `small` one for every function.
/// </summary>
static class Languages
{
    /// <summary>A question file's names and tables, and formulas as files write them.</summary>
    sealed record Group(string File, List<Step> Setting, List<string> Formulas);

    /// <summary>The formulas of the recorded questions, each once; with <paramref name="few"/> only those that name a function none before them named.</summary>
    static List<Group> Read(bool few)
    {
        var folder = Path.Combine(Repo.Corpus, "questions");
        var files = Directory.GetFiles(folder, "*.txt", SearchOption.AllDirectories).Order(StringComparer.Ordinal).ToArray();
        var questions = new Questions?[files.Length];
        Parallel.For(0, files.Length, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) }, i =>
        {
            try
            {
                questions[i] = Questions.Parse(File.ReadLines(files[i]));
            }
            catch (FormatException)
            {
            }
        });
        var (seen, named) = (new HashSet<string>(StringComparer.Ordinal), new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        var groups = new List<Group>();
        for (var i = 0; i < files.Length; i++)
        {
            // A question about a workbook of its own has names this check does not know.
            if (questions[i] is not { } asked || asked.Steps is [{ Kind: StepKind.Book }, ..])
                continue;
            var formulas = new List<string>();
            foreach (var step in asked.Steps)
            {
                if (!(step.Kind is StepKind.Formula or StepKind.LegacyFormula or StepKind.ArrayFormula || step.Kind == StepKind.Question && step.Text.StartsWith('=')))
                    continue;
                if (seen.Add(step.Text) && (!few || Called(step.Text).Count(named.Add) > 0))
                    formulas.Add(step.Text);
            }
            if (formulas.Count > 0)
                groups.Add(new Group(Path.GetRelativePath(folder, files[i]).Replace('\\', '/'), asked.Steps.Where(s => s.Kind is StepKind.Sheet or StepKind.Name or StepKind.Table or StepKind.Block or StepKind.Value).ToList(), formulas));
        }
        return groups;
    }

    /// <summary>The words before an opening parenthesis.</summary>
    static IEnumerable<string> Called(string formula)
    {
        for (var i = 1; i < formula.Length; i++)
        {
            if (formula[i] != '(')
                continue;
            var start = i;
            while (start > 0 && (char.IsAsciiLetterOrDigit(formula[start - 1]) || formula[start - 1] == '.'))
                start--;
            if (start < i)
                yield return formula[start..i];
        }
    }

    /// <summary>The names in a formula: those LET and LAMBDA give, all others, and whether a cell stands for one (_xlnm.A1).</summary>
    internal sealed class NamesIn : NodeRewriter
    {
        public readonly List<string> Given = [], Used = [];
        public bool Cell;

        public static NamesIn Of(string formula)
        {
            var names = new NamesIn();
            names.Visit(FormulaParser.Parse(formula, 0, 0).Root);
            return names;
        }

        /// <summary>
        /// Whether Excel does not take the formula back as it shows it in a language, as measured (questions/r1c1/typed.tsv):
        /// with a cell that is a name ('A1'), with a name of LET's that is a cell by its numbers there (=LET(z1,1,z1+1) in
        /// English is =LET(z1;1;z1+1) in German, and refused), or with a name that is rows or columns there ('z') and that
        /// the workbook does not have.
        /// </summary>
        public bool Refused(Culture culture, Func<string, bool> defined) =>
            Cell || Given.Exists(n => CellRef.TryParse(n, out _) && culture.ReadsByNumbers(n)) || Used.Exists(n => culture.ReadsByNumbers(n) && !defined(n));

        protected override Node Reference(RefNode node) => node;

        protected override Node Named(NameNode node)
        {
            if (node.Name.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase) || node.Name.StartsWith("_xlop.", StringComparison.OrdinalIgnoreCase))
                Given.Add(node.Name[6..]);
            else if (FormulaWriter.CellName(node.Name) != null)
                Cell = true;
            else
                Used.Add(node.Name);
            return node;
        }

        protected override Node? Instead(Node node)
        {
            if (node is FunctionNode function && FreeSlate.Xlsx.Calc.Functions.Find(function.Name) == null)
                Used.Add(function.Name[(function.Name.LastIndexOf('!') + 1)..]);
            return null;
        }
    }

    public sealed class Tally
    {
        /// <summary>How many formulas were shown, how many came back the same, and in how many pieces they were read.</summary>
        public int Formulas, Same, Pieces;
        public readonly List<string> Otherwise = [];
    }

    /// <summary>Shows the questions' formulas in every culture, reads them as typed drafts and types them again.</summary>
    public static Dictionary<string, Tally> Formulas(IReadOnlyList<Culture> cultures, bool few)
    {
        var tallies = cultures.ToDictionary(c => c.Name + " " + c.RegionName, _ => new Tally());
        Parallel.ForEach(Read(few), new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) }, group =>
        {
            var names = group.Setting.Select(s => s.Sheet).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            using var book = Workbook.Create(names.Length > 0 ? names : ["Sheet1"]);
            foreach (var step in group.Setting)
            {
                try
                {
                    FunctionsCheck.Put(book, book.Sheet(step.Sheet) ?? book.Sheets[0], step);
                }
                catch (Exception e) when (e is FormatException or ArgumentException or InvalidOperationException)
                {
                }
            }
            var sheet = book.Sheets[0];
            // Far from the data, as the questions stand.
            const int Row = 1000, Column = 701;
            var filed = new List<string>();
            foreach (var formula in group.Formulas)
            {
                try
                {
                    // What does not come back the same in English says nothing about languages.
                    sheet.SetDynamicFormula(Row, Column, sheet.ForFile(formula, Row, Column));
                    var text = sheet.Formula(Row, Column)!;
                    sheet.SetFormulaLocal(Row, Column, sheet.FormulaLocal(Row, Column)!);
                    if (sheet.Formula(Row, Column) == text)
                        filed.Add(text);
                }
                catch (FormatException)
                {
                }
            }
            // A name that stands between apostrophes in some language, for being rows and columns by their numbers there, is
            // taken back where the workbook has it.
            var named = filed.ConvertAll(NamesIn.Of);
            foreach (var name in named.SelectMany(n => n.Used).Where(n => cultures.Any(c => c.ReadsByNumbers(n))))
                book.Names.Put(name, "1", null);
            foreach (var culture in cultures)
            {
                book.Culture = culture;
                var (same, pieces, otherwise) = (0, 0, new List<string>());
                for (var i = 0; i < filed.Count; i++)
                {
                    var formula = filed[i];
                    var refused = named[i].Refused(culture, _ => true);
                    sheet.SetDynamicFormula(Row, Column, formula);
                    var shown = sheet.FormulaLocal(Row, Column)!;
                    var found = "";
                    try
                    {
                        found = DraftCheck.Fault(sheet, Row, Column, shown, culture, ref pieces) is { } fault ? "typed piece by piece: " + fault : "";
                        sheet.SetFormulaLocal(Row, Column, shown);
                        if (sheet.Formula(Row, Column) is var again && (refused || again != formula && Unnamed(again!, culture) != formula))
                            found = "typed: " + again;
                    }
                    catch (FormatException e)
                    {
                        if (!refused)
                            found = "not taken: " + e.Message;
                    }
                    if (found.Length == 0)
                        same++;
                    else
                        otherwise.Add($"{group.File}  {formula}  {shown}  {found}");
                }
                var tally = tallies[culture.Name + " " + culture.RegionName];
                lock (tally)
                {
                    tally.Formulas += filed.Count;
                    tally.Same += same;
                    tally.Pieces += pieces;
                    tally.Otherwise.AddRange(otherwise);
                }
            }
        });
        return tallies;
    }

    /// <summary>
    /// A formula typed again with its functions without parentheses as the names they may have been: a name nobody defined is
    /// the function a language calls so, S in Turkish as N in English, and no text tells the two apart.
    /// </summary>
    static string Unnamed(string formula, Culture culture) =>
        System.Text.RegularExpressions.Regex.Replace(formula, @"_xleta\.([A-Z0-9.]+)", m => culture.Language.FunctionName(m.Groups[1].Value));

    /// <summary>What a culture's words say, one by one: what is not understood as it was said.</summary>
    public static IEnumerable<string> Words(Culture culture)
    {
        var language = culture.Language;
        using var book = Workbook.Create("Sheet1");
        book.Culture = culture;
        var sheet = book.Sheets[0];
        sheet["A1"] = CellValue.From("a");
        sheet["B1"] = CellValue.From("b");
        sheet["A2"] = CellValue.From(1);
        sheet["B2"] = CellValue.From(2);
        sheet.AddTable("A1:B3", "T_1");

        // The functions, and what else is called by the name of one.
        var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var function in Culture.EnUS.Functions)
        {
            var (english, own) = (function.EnglishName, language.FunctionName(function.EnglishName));
            if (own.Any(c => !char.IsLetterOrDigit(c) && c is not ('.' or '_')) || !char.IsLetter(own[0]) || own != own.ToUpperInvariant() && language.Name != "tr")
                yield return $"'{own}' for {english} is no name of a function";
            if (!names.TryAdd(own, english))
                yield return $"'{own}' names {names[own]} and {english}";
            else if (language.EnglishFunction(own) is var back && back != english)
                yield return $"'{own}' for {english} is read as {back}";
            // A cell is what every function takes, but for the two that want names.
            var arguments = english is "LET" ? ["x", "1", "x"] : english is "LAMBDA" ? ["x", "x"] : Enumerable.Repeat("A1", function.LeastArguments).ToArray();
            var call = $"={own}({string.Join(culture.ListSeparator, arguments)})";
            if (Typed(call) is var typed && typed?.Replace("_xlfn.", "").Replace("_xlws.", "").Replace("_xlpm.", "") != $"={english}({string.Join(',', arguments)})")
                yield return $"{call} for {english} is typed as {typed ?? "no formula"}";
        }
        foreach (var function in Culture.EnUS.Functions)
        {
            // A function called by the English name of another one, which has none of its own here, takes it away from that.
            if (names.TryGetValue(function.EnglishName, out var other) && other != function.EnglishName && language.FunctionName(function.EnglishName) == function.EnglishName)
                yield return $"'{function.EnglishName}' is what {other} is called";
        }

        // Error values and logical values, in formulas and as entries. The newer errors are shown but not taken, in no language.
        foreach (var error in CellErrors.All.Where(e => Enum.IsDefined(e) && e.Text() != "#VALUE!" || e == CellError.Value))
        {
            var own = culture.ErrorText(error);
            var taken = error is CellError.Null or CellError.DivisionByZero or CellError.Value or CellError.Reference or CellError.Name or CellError.Number or CellError.NotAvailable or CellError.GettingData
                ? "=" + error.Text()
                : null;
            foreach (var written in new[] { own, own.ToLowerInvariant() })
            {
                if (Typed("=" + written) is var typed && typed != taken)
                    yield return $"{written} for {error.Text()} is typed as {typed ?? "no formula"}";
            }
            sheet.SetFormula("D1", "=" + error.Text());
            if (sheet.FormulaLocal("D1") != "=" + own)
                yield return $"{error.Text()} is shown as {sheet.FormulaLocal("D1")}";
        }
        foreach (var error in new[] { CellError.Null, CellError.DivisionByZero, CellError.Value, CellError.Reference, CellError.Name, CellError.Number, CellError.NotAvailable })
        {
            sheet.Enter("D1", culture.ErrorText(error));
            if (sheet["D1"] is var entered && !(entered.IsError && entered.Error == error))
                yield return $"{culture.ErrorText(error)} entered is {entered}";
        }
        foreach (var (word, value) in new[] { (culture.TrueText, true), (culture.FalseText, false) })
        {
            if (Typed("=" + word) is var typed && typed != (value ? "=TRUE" : "=FALSE"))
                yield return $"{word} is typed as {typed ?? "no formula"}";
            foreach (var written in new[] { word, word.ToLowerInvariant() })
            {
                sheet.Enter("D1", written);
                if (sheet["D1"] is var entered && !(entered.IsLogical && entered.Logical == value))
                    yield return $"{written} entered is {entered}";
            }
        }
        sheet.ClearCells("D1");

        // The parts of a table, alone and together.
        foreach (var (own, english) in new[]
                 {
                     ($"[{language.TableAll}]", "[#All]"), ($"[{language.TableData}]", "[#Data]"), ($"[{language.TableHeaders}]", "[#Headers]"), ($"[{language.TableTotals}]", "[#Totals]"),
                     ($"[[{language.TableAll}],[a]]", "[[#All],[a]]"), ($"[[{language.TableHeaders}],[{language.TableData}],[a]:[b]]", "[[#Headers],[#Data],[a]:[b]]"),
                     ($"[[{language.TableData}],[{language.TableTotals}],[b]]", "[[#Data],[#Totals],[b]]"), ($"[[{language.TableThisRow}],[b]]", "[[#This Row],[b]]"),
                 })
        {
            // Lists of parts are separated as arguments are.
            var typed = own.Replace("],[", "]" + culture.ListSeparator + "[");
            if (Typed("=T_1" + typed) is var read && read != "=T_1" + english)
                yield return $"T_1{typed} is typed as {read ?? "no formula"}";
        }

        // What CELL and INFO are asked for, in the language's words and in English.
        foreach (var (kinds, function, argument) in new[] { (language.CellKinds, "CELL", culture.ListSeparator + "A1"), (language.InfoKinds, "INFO", "") })
        {
            foreach (var (own, english) in kinds)
            {
                var (mine, plain) = (Value($"={language.FunctionName(function)}(\"{own}\"{argument})"), Value($"={language.FunctionName(function)}(\"{english}\"{argument})"));
                if (mine.IsError && !plain.IsError || mine.ToString() != plain.ToString())
                    yield return $"{function}(\"{own}\") is {mine}, {function}(\"{english}\") {plain}";
            }
        }

        // Names that read as rows and columns by their numbers in the language's letters: shown between apostrophes, and
        // taken with them where the workbook has the name; without them rows and columns, or refused, but where LET gives
        // them. In the letters of English a program's formula cannot have them.
        var (r, c, pieces) = (language.RowLetter, language.ColumnLetter, 0);
        foreach (var name in new[] { $"{r}", $"{c}", $"{r}{c}", $"{r}1{c}", $"{r}{c}2x", $"{r}2x", $"{c}2_" })
        {
            if (!Culture.EnUS.IsByNumbers(name))
            {
                var formula = $"=SUM({name},Sheet1!{name},1)";
                sheet.SetFormula("D1", formula);
                var shown = sheet.FormulaLocal("D1")!;
                var unknown = Typed(shown);
                book.Names.Put(name, "1", null);
                if (shown != $"={language.FunctionName("SUM")}('{name}'{culture.ListSeparator}Sheet1!'{name}'{culture.ListSeparator}1)")
                    yield return $"{formula} is shown as {shown}";
                else if (unknown != null)
                    yield return $"{shown} is typed as {unknown}, where nobody gave the name";
                else if (Typed(shown) is var typed && typed != formula)
                    yield return $"{shown} is typed as {typed ?? "no formula"}";
                else if (DraftCheck.Fault(sheet, 1, 3, shown, culture, ref pieces) is { } fault)
                    yield return $"{shown} typed piece by piece: {fault}";
                else if (Typed(shown.Replace("'", "")) == formula)
                    yield return $"{shown} is typed without its apostrophes";
                book.Names.Remove(name);
            }
            var given = $"={language.FunctionName("LET")}({name}{culture.ListSeparator}1{culture.ListSeparator}{name})";
            if (name.Length < 3 && (Typed(given) is not { } let || !let.EndsWith($"(_xlpm.{name},1,_xlpm.{name})", StringComparison.Ordinal)))
                yield return $"{given} is not taken";
        }
        sheet.ClearCells("D1");

        // Cells named by numbers.
        var place = $"{language.RowLetter}{language.OffsetOpen}1{language.OffsetClose}{language.ColumnLetter}2";
        if (Value($"={language.FunctionName("ROW")}({language.FunctionName("INDIRECT")}(\"{place}\"{culture.ListSeparator}{culture.FalseText}))") is var row && row.ToString() != "10")
            yield return $"{place} seen from row 9 is in row {row}";

        CellValue Value(string formula)
        {
            sheet.SetFormulaLocal("E9", formula);
            book.Calculate();
            var value = sheet["E9"];
            sheet.ClearCells("E9");
            return value;
        }

        string? Typed(string formula)
        {
            try
            {
                sheet.SetFormulaLocal("D2", formula);
                var taken = sheet.Formula("D2");
                sheet.ClearCells("D2");
                return taken;
            }
            catch (FormatException)
            {
                return null;
            }
        }
    }

    /// <summary>Codes of number formats with everything a notation has words, letters and signs for.</summary>
    static readonly string[] codes =
    [
        "General", "0.00", "#,##0", "#,##0.00;[Red]-#,##0.00", "0.00%", "0.00E+00", "# ?/?", "@", "yyyy-mm-dd", "dd/mm/yyyy hh:mm:ss", "[h]:mm:ss", "[mm]:ss.000", "[ss]", "mmmm d, yyyy", "ddd dd mmm yy", "dddd", "mmmmm",
        "h:mm AM/PM", "hh:mm:ss A/P", "[Black]0", "[White]0", "[Green]0", "[Blue]0", "[Yellow]0", "[Magenta]0", "[Cyan]0", "[Color12]0;[Color5]-0", "[>=1000]#,##0,\" k\";0", "General\" units\"", "\"Total: \"General",
        "_-* #,##0.00_-;-* #,##0.00_-;_-* \"-\"??_-;_-@_-", "[$-409]d-mmm-yy", "[$€-407] #,##0.00", "0 \"h\"", "yyyy\"y\"m\"m\"d\"d\"", "\"General\"0", "h \"hour\" m \"minutes\" s", "m/d/yy h:mm", "mm:ss.0", "d/m/yyyy", "[$-F800]dddd, mmmm dd, yyyy", "[$-F400]h:mm:ss AM/PM",
        "0\" d\"", "\\d0\\m0\\s", "#,##0 \"kr\"", "0.0,,\"M\"",
    ];

    /// <summary>The formats' codes in a culture's notation and back.</summary>
    public static IEnumerable<string> Formats(Culture culture)
    {
        foreach (var code in codes)
        {
            var own = NumberFormat.ToLocal(code, culture);
            if (NumberFormat.FromLocal(own, culture) is not { } back)
                yield return $"{code} is {own}, which is not taken";
            // The culture's form of a built-in format is read as that format, by its American code.
            else if (back != code && !(NumberFormat.BuiltInId(back) is > 0 and var id && NumberFormat.BuiltInLocal(id, culture) == own))
                yield return $"{code} is {own}, read as {back}";
        }
    }

    /// <summary>
    /// What every region of Windows writes, understood by it again: the codes of the built-in formats in its notation, and
    /// numbers, money, percentages, dates and times as those formats show them, entered into a cell.
    /// </summary>
    public static IEnumerable<string> Regions()
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        // Serial 46167 is the twenty-fifth of May 2026, a day that stands for no month: one taken for the other shows.
        (double Value, int Format)[] shown = [(1234.5, 4), (-1234.5, 4), (0.25, 10), (1234.5, 8), (-1234.5, 8), (1234.5, 44), (46167, 14), (0.75, 20), (0.7501157407407407, 21), (46167.75, 22), (0.75, 18)];
        foreach (var name in Culture.Regions)
        {
            var culture = Culture.Get(name);
            for (var id = 0; id < 50; id++)
            {
                var own = NumberFormat.BuiltInLocal(id, culture);
                if (NumberFormat.FromLocal(own, culture) is not { } back)
                    yield return $"{name}: format {id} is {own}, which is not taken";
                else if (NumberFormat.ToLocal(back, culture) is var again && again != own && !(NumberFormat.BuiltInId(back) is > 0 and var read && NumberFormat.BuiltInLocal(read, culture) == own))
                    yield return $"{name}: format {id} is {own}, read as {back}, which is {again}";
            }
            book.Culture = culture;
            // The twenty-fifth of every month by its short name, but for regions that name the months by numbers alone (the
            // Japanese "25-5-26" is a day of 2025 there); a time by itself but where a number looks the same (India's "18.00").
            var months = Enumerable.Range(1, 12).Select(m => (Value: (double)DateSerial.FromDate(2026, m, 25, false)!, Format: 15));
            foreach (var (value, id) in shown.Concat(culture.ShortMonths[0] == "1" ? [] : months))
            {
                if (id == 20 && culture.DecimalSeparator == culture.Words.TimeSeparator)
                    continue;
                var format = NumberFormat.BuiltIn(id, culture);
                if (Again(value, format.Format(CellValue.From(value), culture).Text.Trim()) is { } fault)
                    yield return $"{name}: {value.ToString(CultureInfo.InvariantCulture)} in format {id} is {fault}";
            }
            // What the formula bar shows of a date with a time, and what stands there when it is entered again.
            foreach (var value in (double[])[46167.750116, 0.750116, 46167])
            {
                sheet.ClearCells("A1");
                sheet["A1"] = CellValue.From(value);
                sheet.Format("A1", new FormatChange { NumberFormat = value == 46167 ? "m/d/yyyy" : value > 1 ? "m/d/yyyy h:mm" : "h:mm:ss" });
                if (Again(Math.Round(value * 86400) / 86400, sheet.EntryText("A1")) is { } fault)
                    yield return $"{name}: {value.ToString(CultureInfo.InvariantCulture)} is in the formula bar {fault}";
            }
        }

        string? Again(double value, string text)
        {
            sheet.ClearCells("A1");
            sheet.Enter("A1", text);
            return sheet["A1"] is var entered && entered.Kind == ValueKind.Number && Math.Abs(entered.Number - value) < 1e-9 ? null : $"{text}, entered {entered}";
        }
    }

    /// <summary>A culture for each language there are words for, of its main region; Portuguese without a country is Brazil's.</summary>
    public static List<Culture> All() => [.. Language.All.Select(name => Culture.Get(name == "pt" ? "pt-PT" : name))];
}

/// <summary>`XlsxCheck languages [fr it …] [--verbose]`: all recorded formulas in all languages.</summary>
sealed class LanguagesCommand : ICheckCommand
{
    public string Name => "languages";

    public string Help => "languages [fr it …]   shows the formulas of all recorded questions in the languages and types them again; the words of each, one by one";

    public int Run(List<string> words, List<string> options)
    {
        var verbose = options.Contains("--verbose");
        var cultures = words.Count > 0 ? words.Select(Culture.Get).ToList() : Languages.All();
        var clock = System.Diagnostics.Stopwatch.StartNew();
        var wrong = 0;
        foreach (var culture in cultures)
        {
            foreach (var fault in Languages.Words(culture).Concat(Languages.Formats(culture)))
            {
                wrong++;
                Console.WriteLine($"  {culture.Name}: {fault}");
            }
        }
        foreach (var (name, tally) in Languages.Formulas(cultures, few: false))
        {
            wrong += tally.Otherwise.Count;
            Console.WriteLine($"{name}: {tally.Formulas} formulas, {tally.Same} the same again, {tally.Otherwise.Count} otherwise; read in {tally.Pieces} pieces");
            foreach (var line in tally.Otherwise.Take(verbose ? int.MaxValue : 5))
                Console.WriteLine("  " + (line.Length > 500 ? line[..500] + " …" : line));
        }
        Console.WriteLine($"languages: {cultures.Count}, {wrong} otherwise; {clock.Elapsed.TotalSeconds:F0} s");
        return wrong > 0 ? 1 : 0;
    }
}

/// <summary>The languages with one formula for every function of the recorded questions.</summary>
sealed class LanguageSteps : SmallSteps
{
    public override string Name => "languages";

    public override void Run(string folder)
    {
        var cultures = Languages.All();
        foreach (var culture in cultures)
        {
            Is(culture.Name + " words", "", string.Join("; ", Languages.Words(culture)));
            Is(culture.Name + " formats", "", string.Join("; ", Languages.Formats(culture)));
        }
        Is("regions", "", string.Join("; ", Languages.Regions()));
        // Headers: the letters of their codes, and what Excel knows of a font's style by name (measured in German).
        var german = Culture.DeDE;
        var header = new PageText("&\"Arial,Bold\"&12&P&N am &D um &T", "&F&A&Z&G&&P", "&B&I&U&E&S&X&Y&KFF0000&p");
        var local = new PageText("&\"Arial,Bold\"&12&S&A am &D um &U", "&N&B&P&I&&P", "&F&K&T&E&H&X&Y&MFF0000&S");
        Is("header codes in German", local.ToString(), header.ToLocal(german).ToString());
        Is("header codes from German", header.ToString().Replace("&p", "&P", StringComparison.Ordinal), local.FromLocal(german).ToString());
        Is("header codes in English", header, header.ToLocal(Culture.EnUS));
        foreach (var (style, bold, italic) in new[]
                 {
                     ("Bold", true, false), ("Fett", true, false), ("BOLD", true, false), ("fett", true, false), ("Italic", false, true), ("kursiv", false, true),
                     ("Bold Italic", true, true), ("Fett Kursiv", true, true), ("Kursiv Fett", false, false), ("Italic Bold", false, false), ("Fettig", false, false),
                     ("Bolder", false, false), ("Gras", false, false), ("Gras Italique", false, false), ("Standard", false, false), ("", false, false),
                 })
            Is("style " + style, (bold, italic), german.Language.FontStyle(style));
        Is("style in French", (true, true), Culture.Get("fr-FR").Language.FontStyle("Gras Italique"));
        foreach (var (name, tally) in Languages.Formulas(cultures, few: true))
            Is($"{name}, {tally.Formulas} formulas", "", string.Join("; ", tally.Otherwise.Take(3)));
    }
}
