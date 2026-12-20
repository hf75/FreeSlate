using System.Text;
using System.Text.RegularExpressions;
using SpecTools.Pdf;
using UglyToad.PdfPig;

namespace SpecTools.Catalog;

/// <summary>Where a specification defines or lists a function.</summary>
public sealed record FunctionRef(string Doc, string Section, int Page);

/// <summary>Argument counts as far as a specification states them; without a maximum it states none.</summary>
public sealed record ArgumentCount(int Min, int? Max);

/// <summary>A call rule of the formula grammar ([MS-XLSX] §2.2.2) and what its parameter rule allows.</summary>
public sealed record GrammarCall(string CalledBy, string Rule, int? Min, int? Max, int? Page);

/// <summary>A worksheet function: what the specifications say about its name in the file and its arguments.</summary>
public sealed class FunctionEntry
{
    public required string Name { get; init; }

    /// <summary>The name as formulas in the file spell it, prefix included.</summary>
    public required string StoredAs { get; init; }

    /// <summary>"", "_xlfn." or "_xlfn._xlws.".</summary>
    public required string Prefix { get; init; }

    /// <summary>Category of the table in ECMA-376 Part 1 §18.17.7; [MS-XLSX] states none.</summary>
    public string? Category { get; init; }

    public required FunctionRef DefinedIn { get; init; }

    /// <summary>True for the functions the table of [MS-XLSX] §2.2.3 lists.</summary>
    public bool? FutureFunction { get; init; }

    /// <summary>The Syntax paragraph of the ECMA-376 section, one entry per form.</summary>
    public List<string>? Syntax { get; init; }

    public int? MinArgs { get; init; }
    public int? MaxArgs { get; init; }

    /// <summary>Which specification the two counts above are from.</summary>
    public string? ArgumentsFrom { get; init; }

    /// <summary>Counts read off the ECMA-376 syntax, when the grammar of [MS-XLSX] gives others.</summary>
    public ArgumentCount? SyntaxArguments { get; init; }

    public List<GrammarCall>? Grammar { get; init; }
}

/// <summary>A function or command of Excel 4 macro sheets, known to the grammar of [MS-XLSX] only by name and arguments.</summary>
public sealed record MacroEntry(string Name, int? MinArgs, int? MaxArgs, bool? DialogForm, List<GrammarCall> Grammar);

public sealed record FunctionSource(string Document, string Section, string UsedFor);

public sealed class FunctionInventory
{
    public required List<FunctionSource> Sources { get; init; }
    public required Dictionary<string, int> Counts { get; init; }
    public required List<string> Categories { get; init; }
    public required List<string> NotStated { get; init; }
    public required List<string> Findings { get; init; }
    public required List<FunctionEntry> Functions { get; init; }
    public required List<MacroEntry> MacroSheetFunctions { get; init; }
    public required List<MacroEntry> MacroSheetCommands { get; init; }
}

/// <summary>
/// Function names are plain text inside formulas, so no schema lists them. This reads them from the specification
/// text: the sections and the category table of ECMA-376 Part 1 §18.17.7, the table of future functions in
/// [MS-XLSX] §2.2.3 and the formula grammar in [MS-XLSX] §2.2.2, whose parameter rules give the argument counts.
/// </summary>
public static partial class FunctionInventoryReader
{
    /// <summary>ECMA-376 Part 1 prints a running head above and the page number below these baselines.</summary>
    const double EcmaHeadBottom = 730, EcmaFootTop = 55;

    /// <summary>In the category table of §18.17.7 the Formulas column starts at x = 176; category names end before it.</summary>
    const double FormulaColumnLeft = 170;

    const string TableHead = "Category Formulas", FutureHead = "Future function";
    const string Ecma = "ECMA-376-1", Ms = "MS-XLSX";

    /// <summary>Call rules of the grammar by what they call.</summary>
    static readonly string[] WorksheetCalls = ["function-call", "ref-function-call", "future-function-call", "worksheet-only-function-call", "solo-function"];
    static readonly string[] MacroCalls = ["macro-function-call", "ref-macro-function-call"];
    static readonly string[] CommandCalls = ["command-function-call"];

    sealed record EcmaFunction(string Name, string Section, int Page, List<string>? Syntax, ArgumentCount? Arguments);
    sealed record FutureFunction(string Name, string Prefix, int Page);
    sealed record Rule(string Name, string Body, int Page);
    sealed record Call(string CalledBy, string Prefix, string Name, string Rule, bool Dialog);

    public static FunctionInventory Read(SpecIndex spec)
    {
        var findings = new List<string>();
        var (ecma, categories, categoryOrder) = ReadEcma(spec.Outlines[Ecma], findings);
        var (future, grammarSection, tableSection, rules) = ReadMs(spec.Outlines[Ms], findings);

        // Names of the grammar's lists and the calls that give each name its parameter rule.
        var functionList = Names(rules, "function-list", findings);
        var commandList = Names(rules, "command-list", findings);
        var futureList = Names(rules, "future-function-list", findings).Concat(Names(rules, "worksheet-only-function-list", findings)).ToList();
        var calls = WorksheetCalls.Concat(MacroCalls).Concat(CommandCalls).SelectMany(rule => Calls(rules, rule, findings)).ToList();
        var counts = new Dictionary<string, (ArgumentCount Listed, ArgumentCount Separated)?>(StringComparer.Ordinal);
        GrammarCall Describe(Call call)
        {
            if (!counts.TryGetValue(call.Rule, out var count))
                counts[call.Rule] = count = rules.TryGetValue(call.Rule, out var rule) ? Count(rule.Body, rules) : null;
            return new GrammarCall(call.CalledBy, call.Rule, count?.Listed.Min, count?.Listed.Max, rules.GetValueOrDefault(call.Rule)?.Page);
        }

        var worksheet = calls.Where(c => WorksheetCalls.Contains(c.CalledBy)).ToLookup(c => c.Name, StringComparer.Ordinal);
        var ecmaByName = ecma.ToDictionary(f => f.Name, StringComparer.Ordinal);
        var futureByName = future.GroupBy(f => f.Name, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal);
        var listedByName = futureList.GroupBy(f => f.Name, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.First().Prefix, StringComparer.Ordinal);

        var names = ecmaByName.Keys.Concat(futureByName.Keys).Concat(worksheet.Select(g => g.Key)).Concat(listedByName.Keys)
            .Distinct(StringComparer.Ordinal).Order(StringComparer.Ordinal).ToList();
        var functions = new List<FunctionEntry>();
        foreach (var name in names)
        {
            var section = ecmaByName.GetValueOrDefault(name);
            var row = futureByName.GetValueOrDefault(name);
            var grammar = worksheet[name].Select(Describe).ToList();
            var known = grammar.Where(g => g.Min != null).ToList();
            var fromGrammar = known.Count > 0 ? new ArgumentCount(known.Min(g => g.Min!.Value), Most(known)) : null;
            var prefix = row?.Prefix ?? worksheet[name].Select(c => c.Prefix).FirstOrDefault() ?? listedByName.GetValueOrDefault(name) ?? "";
            var count = fromGrammar ?? section?.Arguments;
            functions.Add(new FunctionEntry
            {
                Name = name,
                StoredAs = prefix + name,
                Prefix = prefix,
                Category = categories.GetValueOrDefault(name)?.FirstOrDefault(),
                DefinedIn = section != null ? new FunctionRef(Ecma, section.Section, section.Page)
                    : row != null ? new FunctionRef(Ms, tableSection.Number, row.Page)
                    : new FunctionRef(Ms, grammarSection.Number, grammar.FirstOrDefault()?.Page ?? grammarSection.Page),
                FutureFunction = row != null ? true : null,
                Syntax = section?.Syntax,
                MinArgs = count?.Min,
                MaxArgs = count?.Max,
                ArgumentsFrom = fromGrammar != null ? $"{Ms} {grammarSection.Number}" : section?.Arguments != null ? $"{Ecma} syntax" : null,
                SyntaxArguments = fromGrammar != null && section?.Arguments is { } stated && Differ(stated, fromGrammar) ? stated : null,
                Grammar = grammar.Count > 0 ? grammar : null,
            });
        }

        List<MacroEntry> Macro(string[] rulesOfKind) => calls.Where(c => rulesOfKind.Contains(c.CalledBy))
            .GroupBy(c => c.Name, StringComparer.Ordinal)
            .OrderBy(g => g.Key, StringComparer.Ordinal)
            .Select(g =>
            {
                var grammar = g.Select(Describe).ToList();
                var known = grammar.Where(c => c.Min != null).ToList();
                return new MacroEntry(g.Key, known.Count > 0 ? known.Min(c => c.Min) : null, Most(known),
                    g.Any(c => c.Dialog) ? true : null, grammar);
            })
            .ToList();
        var macroFunctions = Macro(MacroCalls);
        var commands = Macro(CommandCalls);

        static string Show(ArgumentCount c) => c.Max == null ? $"{c.Min} or more" : c.Min == c.Max ? $"{c.Min}" : $"{c.Min} to {c.Max}";
        if (counts.Where(c => c.Value is { } v && v.Listed != v.Separated).OrderBy(c => c.Key, StringComparer.Ordinal).ToList() is { Count: > 0 } uneven)
            findings.Add($"[{Ms}] §{grammarSection.Number}: {uneven.Count} parameter rules list more or fewer arguments than their commas separate; the arguments listed are counted: "
                         + string.Join(", ", uneven.Select(c => $"{c.Key} ({Show(c.Value!.Value.Listed)} listed, commas for {Show(c.Value!.Value.Separated)})")) + ".");

        Check(findings, ecma, categories, future, rules, functionList, commandList, futureList, calls, functions, macroFunctions, commands, grammarSection.Number, tableSection.Number);

        return new FunctionInventory
        {
            Sources =
            [
                new("ECMA-376 Part 1", "§18.17.7", "one section per function: name, section, page, syntax; the table of categories"),
                new($"[{Ms}]", $"§{tableSection.Number}", "table of future functions: the name as it is stored, with its prefix"),
                new($"[{Ms}]", $"§{grammarSection.Number}", "formula grammar: lists of function and command names, one parameter rule per call with the argument counts"),
            ],
            Counts = new Dictionary<string, int>
            {
                ["functions"] = functions.Count,
                ["definedInEcma376"] = functions.Count(f => f.DefinedIn.Doc == Ecma),
                ["definedInMsXlsx"] = functions.Count(f => f.DefinedIn.Doc == Ms),
                ["futureFunctionTable"] = future.Count,
                ["storedWithoutPrefix"] = functions.Count(f => f.Prefix == ""),
                ["storedWithXlfn"] = functions.Count(f => f.Prefix == "_xlfn."),
                ["storedWithXlfnXlws"] = functions.Count(f => f.Prefix == "_xlfn._xlws."),
                ["withCategory"] = functions.Count(f => f.Category != null),
                ["withArgumentCounts"] = functions.Count(f => f.MinArgs != null),
                ["macroSheetFunctions"] = macroFunctions.Count,
                ["macroSheetCommands"] = commands.Count,
            },
            Categories = categoryOrder,
            NotStated =
            [
                $"A category for the functions [{Ms}] adds: only the table in ECMA-376 Part 1 §18.17.7 has categories.",
                $"The Office version a function came with: [{Ms}] lists the future functions without one.",
                $"A description of the functions [{Ms}] adds: it gives their names and, in the grammar, their argument counts, nothing about what they compute.",
                "Argument names and types of the macro sheet functions and commands: the grammar only counts their arguments.",
                "A maximum for functions whose ECMA-376 syntax ends in an argument list: the limit is in the grammar's parameter rules.",
                $"Whether the lists are complete: a function that Excel stores but none of the three sources names is not in this inventory, and neither is a function newer than this edition of [{Ms}].",
                "Whether Excel accepts exactly the argument counts of the grammar: they are recorded as written.",
            ],
            Findings = findings,
            Functions = functions,
            MacroSheetFunctions = macroFunctions,
            MacroSheetCommands = commands,
        };
    }

    /// <summary>The largest maximum of several rules; none when a rule has no upper limit.</summary>
    static int? Most(List<GrammarCall> calls) => calls.Count == 0 || calls.Any(c => c.Max == null) ? null : calls.Max(c => c.Max);

    static bool Differ(ArgumentCount syntax, ArgumentCount grammar) =>
        syntax.Min != grammar.Min || syntax.Max != null && syntax.Max != grammar.Max;

    // ---- ECMA-376 Part 1, §18.17.7 ----

    static (List<EcmaFunction> Functions, Dictionary<string, List<string>> Categories, List<string> Order) ReadEcma(List<OutlineEntry> outline, List<string> findings)
    {
        using var pdf = PdfDocument.Open(Sources.EcmaPart1Pdf);
        var pages = new Dictionary<int, IReadOnlyList<TextLine>>();
        IReadOnlyList<TextLine> Page(int number) => pages.TryGetValue(number, out var lines) ? lines
            : pages[number] = PdfLines.Read(pdf.GetPage(number)).Where(l => l.Baseline < EcmaHeadBottom && l.Baseline > EcmaFootTop).ToList();

        var parent = outline.Single(e => e.Title.StartsWith("18.17.7 ", StringComparison.Ordinal));
        var sections = outline.Where(e => e.Parent == parent.Index && e.Page != null && FunctionSection().IsMatch(e.Title)).ToList();

        // The table of categories: a category name in the first column, the functions with their sections in the second.
        // A name of two lines stands on consecutive lines; the table head is repeated on every page.
        var rows = new List<(List<string> Label, StringBuilder Text)>();
        var intro = SpecText.Lines(pdf, outline, parent, Page).Select(x => x.Line).ToList();
        var labelAbove = false;
        foreach (var line in intro.SkipWhile(l => l.Text.Trim() != TableHead))
        {
            if (line.Text.Trim() == TableHead)
            {
                labelAbove = false;
                continue;
            }
            var label = line.Words.Where(w => w.Left < FormulaColumnLeft).Select(w => w.Text).ToList();
            if (label.Count > 0)
            {
                if (!labelAbove)
                    rows.Add(([], new StringBuilder()));
                rows[^1].Label.AddRange(label);
            }
            labelAbove = label.Count > 0;
            if (rows.Count > 0)
                rows[^1].Text.Append(' ').AppendJoin(' ', line.Words.Where(w => w.Left >= FormulaColumnLeft).Select(w => w.Text));
        }

        var bySection = sections.Select(e => FunctionSection().Match(e.Title)).ToDictionary(m => m.Groups["name"].Value, m => m.Groups["num"].Value, StringComparer.Ordinal);
        var categories = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        var order = new List<string>();
        foreach (var (label, text) in rows)
        {
            var category = string.Join(' ', label);
            order.Add(category);
            foreach (Match reference in TableReference().Matches(text.ToString()))
            {
                var name = reference.Groups["name"].Value;
                if (!categories.TryGetValue(name, out var list))
                    categories[name] = list = [];
                list.Add(category);
                if (!bySection.TryGetValue(name, out var section))
                    findings.Add($"ECMA-376 Part 1 §18.17.7: the category table names {name} (§{reference.Groups["sec"].Value}), no section defines a function of that name.");
                else if (section != reference.Groups["sec"].Value)
                    findings.Add($"ECMA-376 Part 1 §18.17.7: the category table refers to §{reference.Groups["sec"].Value} for {name}, the function is defined in §{section}.");
            }
        }
        foreach (var (name, list) in categories.Where(c => c.Value.Count > 1).OrderBy(c => c.Key, StringComparer.Ordinal))
            findings.Add($"ECMA-376 Part 1 §18.17.7: the category table lists {name} more than once ({string.Join(", ", list)}); the first is used.");
        if (bySection.Keys.Where(n => !categories.ContainsKey(n)).Order(StringComparer.Ordinal).ToList() is { Count: > 0 } uncategorized)
            findings.Add($"ECMA-376 Part 1 §18.17.7: {uncategorized.Count} functions have a section but no entry in the category table: {string.Join(", ", uncategorized)}.");

        // Each section: the heading, "Syntax:" (missing in a few), the syntax, then "Description:".
        var functions = new List<EcmaFunction>();
        var withoutSyntax = new List<string>();
        foreach (var entry in sections)
        {
            var match = FunctionSection().Match(entry.Title);
            var name = match.Groups["name"].Value;
            var body = SpecText.Lines(pdf, outline, entry, Page).Skip(1).Select(x => x.Line.Text.Trim()).ToList();
            var end = body.FindIndex(t => t.StartsWith("Description:", StringComparison.Ordinal));
            var text = end < 0 ? "" : Whitespace().Replace(string.Join(' ', body.Take(end)), " ").Trim();
            if (text.StartsWith("Syntax:", StringComparison.Ordinal))
                text = text["Syntax:".Length..].Trim();
            var forms = FormLabel().Split(text).Select(f => f.Trim()).Where(f => f.Contains('(')).ToList();
            if (forms.Count == 0)
                withoutSyntax.Add(name);
            else if (forms.Where(f => !f.Contains(name + " (", StringComparison.Ordinal)).ToList() is { Count: > 0 } other)
                findings.Add($"ECMA-376 Part 1 §{match.Groups["num"].Value}: the syntax of {name} names another function: {string.Join("; ", other)}");
            functions.Add(new EcmaFunction(name, match.Groups["num"].Value, entry.Page!.Value, forms.Count > 0 ? forms : null, SyntaxArguments(forms)));
        }
        if (withoutSyntax.Count > 0)
            findings.Add($"ECMA-376 Part 1 §18.17.7: no syntax found in the sections of {string.Join(", ", withoutSyntax)}.");
        return (functions, categories, order);
    }

    /// <summary>
    /// Argument counts of an ECMA-376 syntax such as "FV ( rate , nper , pmt [ , [ pv ] [ , [ type ] ] ] )": every comma
    /// separates two arguments, those inside square brackets are optional, and an argument list or an ellipsis has no end.
    /// </summary>
    static ArgumentCount? SyntaxArguments(List<string> forms)
    {
        var counts = new List<ArgumentCount>();
        foreach (var form in forms)
        {
            var open = form.IndexOf('(') + 1;
            var close = form.LastIndexOf(')');
            if (close < open)
                return null;
            int depth = 0, required = 0, optional = 0, requiredNames = 0, optionalNames = 0;
            var endless = false;
            foreach (Match token in SyntaxToken().Matches(form[open..close]))
            {
                switch (token.Value)
                {
                    case "[": depth++; break;
                    case "]": depth = Math.Max(0, depth - 1); break;
                    case ",": if (depth == 0) required++; else optional++; break;
                    case "…" or "...": endless = true; break;
                    default:
                        endless |= token.Value == "argument-list";
                        if (depth == 0) requiredNames++; else optionalNames++;
                        break;
                }
            }
            var any = requiredNames + optionalNames > 0;
            counts.Add(new ArgumentCount(requiredNames > 0 || required > 0 ? required + 1 : 0, endless ? null : any ? required + optional + 1 : 0));
        }
        return counts.Count == 0 ? null : new ArgumentCount(counts.Min(c => c.Min), counts.Any(c => c.Max == null) ? null : counts.Max(c => c.Max));
    }

    // ---- [MS-XLSX], §2.2.2 and §2.2.3 ----

    sealed record Section(string Number, int Page);

    sealed class OpenRule(string name, int page)
    {
        public string Name => name;
        public int Page => page;
        public StringBuilder Body { get; } = new();
        public bool Comment { get; set; }
    }

    static (List<FutureFunction> Future, Section Grammar, Section Table, Dictionary<string, Rule> Rules) ReadMs(List<OutlineEntry> outline, List<string> findings)
    {
        using var pdf = PdfDocument.Open(Sources.MsPdf(Ms));
        var pages = new Dictionary<int, IReadOnlyList<TextLine>>();
        IReadOnlyList<TextLine> Page(int number) => pages.TryGetValue(number, out var lines) ? lines
            : pages[number] = PdfLines.Read(pdf.GetPage(number)).Where(l => l.Baseline > MsXsdExtractor.FooterTop).ToList();

        var grammarEntry = outline.Single(e => SectionTitle().Match(e.Title) is { Success: true } m && m.Groups["title"].Value == "Formulas");
        var tableEntry = outline.Single(e => SectionTitle().Match(e.Title) is { Success: true } m && m.Groups["title"].Value == "Functions");
        Section Of(OutlineEntry entry) => new(SectionTitle().Match(entry.Title).Groups["num"].Value, entry.Page!.Value);

        // The table has one column; its head is repeated on every page and the text below the table ends it.
        var future = new List<FutureFunction>();
        foreach (var (page, line) in SpecText.Lines(pdf, outline, tableEntry, Page).SkipWhile(x => x.Line.Text.Trim() != FutureHead))
        {
            var text = line.Text.Trim();
            if (text == FutureHead)
                continue;
            if (StoredName().Match(text) is not { Success: true } stored)
                break;
            future.Add(new FutureFunction(stored.Groups["name"].Value, stored.Groups["prefix"].Value, page));
        }

        // The grammar: a rule starts with "name =" at the start of a line and runs to the next such line. Long rules
        // wrap, also inside a name (after a hyphen) or a quoted string; a comment (";") runs to the end of the rule.
        var rules = new Dictionary<string, Rule>(StringComparer.Ordinal);
        OpenRule? open = null;
        void Close()
        {
            if (open is not { } rule)
                return;
            var body = rule.Body.ToString().Trim();
            if (!rules.TryAdd(rule.Name, new Rule(rule.Name, body, rule.Page)) && rules[rule.Name].Body != body)
                findings.Add($"[{Ms}] §{Of(grammarEntry).Number}: the grammar defines {rule.Name} twice with different content; the first definition is used.");
        }
        foreach (var (page, line) in SpecText.Lines(pdf, outline, grammarEntry, Page).Skip(1))
        {
            var text = line.Text.Trim();
            if (RuleStart().Match(text) is { Success: true } start)
            {
                Close();
                open = new OpenRule(start.Groups["name"].Value, page);
                text = start.Groups["body"].Value;
            }
            if (open is not { Comment: false } current)
                continue;
            var body = current.Body;
            var inString = body.ToString().Count(ch => ch == '"') % 2 == 1;
            if (body.Length > 0 && !inString && body[^1] != '-')
                body.Append(' ');
            var comment = CommentStart(text, inString);
            body.Append(comment < 0 ? text : text[..comment]);
            current.Comment = comment >= 0;
        }
        Close();
        return (future, Of(grammarEntry), Of(tableEntry), rules);
    }

    /// <summary>Index of the ";" that starts a comment, which a ";" inside a quoted string does not.</summary>
    static int CommentStart(string line, bool inString)
    {
        for (var i = 0; i < line.Length; i++)
        {
            if (line[i] == '"')
                inString = !inString;
            else if (line[i] == ';' && !inString)
                return i;
        }
        return -1;
    }

    enum Kind { Literal, Name, Repeat, Open, Close, OptionOpen, OptionClose, Or }

    sealed record Token(Kind Kind, string Text, int Min = 1, int? Max = 1);

    static List<Token>? Tokenize(string body)
    {
        var tokens = new List<Token>();
        var position = 0;
        while (position < body.Length)
        {
            if (char.IsWhiteSpace(body[position]))
            {
                position++;
                continue;
            }
            var match = AbnfToken().Match(body, position);
            if (!match.Success)
                return null;
            position += match.Length;
            if (match.Groups["literal"].Success)
                tokens.Add(new Token(Kind.Literal, match.Groups["literal"].Value));
            else if (match.Groups["name"].Success)
                tokens.Add(new Token(Kind.Name, match.Groups["name"].Value));
            else if (match.Groups["exact"].Success)
                tokens.Add(new Token(Kind.Repeat, match.Value, int.Parse(match.Groups["exact"].Value), int.Parse(match.Groups["exact"].Value)));
            else if (match.Groups["star"].Success)
                tokens.Add(new Token(Kind.Repeat, match.Value,
                    match.Groups["min"].Length > 0 ? int.Parse(match.Groups["min"].Value) : 0,
                    match.Groups["max"].Length > 0 ? int.Parse(match.Groups["max"].Value) : null));
            else
                tokens.Add(new Token(match.Value switch { "(" => Kind.Open, ")" => Kind.Close, "[" => Kind.OptionOpen, "]" => Kind.OptionClose, _ => Kind.Or }, match.Value));
        }
        return tokens;
    }

    /// <summary>
    /// The quoted names of a list rule, each with the prefix that precedes its group: "_xlfn." ("ACOT" / "ACOTH" …).
    /// A quoted string that ends in a full stop is such a prefix; no function name does.
    /// </summary>
    static List<(string Prefix, string Name)> Names(Dictionary<string, Rule> rules, string rule, List<string> findings) =>
        Walk(rules, rule, findings).Select(x => (x.Prefix, x.Name)).ToList();

    /// <summary>The calls of a call rule: a quoted name, for commands an optional "?", then the name of its parameter rule.</summary>
    static List<Call> Calls(Dictionary<string, Rule> rules, string rule, List<string> findings)
    {
        var calls = new List<Call>();
        foreach (var (prefix, name, parameters, dialog) in Walk(rules, rule, findings))
        {
            if (parameters == null)
            {
                findings.Add($"[{Ms}]: the grammar rule {rule} names {prefix}{name} without a parameter rule.");
                continue;
            }
            var defined = parameters;
            if (!rules.ContainsKey(defined) && rules.ContainsKey(Dashes().Replace(defined, "-")))
            {
                defined = Dashes().Replace(defined, "-");
                findings.Add($"[{Ms}]: the grammar rule {rule} refers to {parameters}; read as {defined}, which is defined.");
            }
            else if (!rules.ContainsKey(defined))
            {
                findings.Add($"[{Ms}]: the grammar rule {rule} refers to {parameters} for {prefix}{name}, which the grammar does not define.");
            }
            calls.Add(new Call(rule, prefix, name, defined, dialog));
        }
        return calls;
    }

    static List<(string Prefix, string Name, string? Parameters, bool Dialog)> Walk(Dictionary<string, Rule> rules, string rule, List<string> findings)
    {
        var result = new List<(string, string, string?, bool)>();
        if (!rules.TryGetValue(rule, out var definition) || Tokenize(definition.Body) is not { } tokens)
        {
            findings.Add($"[{Ms}]: the grammar rule {rule} is missing or cannot be read.");
            return result;
        }
        // Prefix of each open group; one that precedes a single name applies to that name only.
        var groups = new Stack<string>();
        groups.Push("");
        string? pending = null;
        for (var i = 0; i < tokens.Count; i++)
        {
            var token = tokens[i];
            switch (token.Kind)
            {
                case Kind.Open:
                    groups.Push(groups.Peek() + (pending ?? ""));
                    pending = null;
                    break;
                case Kind.Close when groups.Count > 1:
                    groups.Pop();
                    break;
                case Kind.Literal when token.Text.EndsWith('.'):
                    pending = token.Text;
                    break;
                case Kind.Literal when token.Text != "?":
                    var next = i + 1;
                    var dialog = next + 2 < tokens.Count && tokens[next].Kind == Kind.OptionOpen && tokens[next + 1] is { Kind: Kind.Literal, Text: "?" } && tokens[next + 2].Kind == Kind.OptionClose;
                    if (dialog)
                        next += 3;
                    var parameters = next < tokens.Count && tokens[next].Kind == Kind.Name && Dashes().Replace(tokens[next].Text, "-").EndsWith("-params", StringComparison.Ordinal) ? tokens[next].Text : null;
                    result.Add((groups.Peek() + (pending ?? ""), token.Text, parameters, dialog));
                    pending = null;
                    break;
            }
        }
        return result;
    }

    /// <summary>
    /// Argument counts a parameter rule allows: the arguments it lists and, as a check, what its quoted commas
    /// separate (the number of commas plus one, or none when the rule allows nothing between the parentheses).
    /// </summary>
    static (ArgumentCount Listed, ArgumentCount Separated)? Count(string body, Dictionary<string, Rule> rules)
    {
        if (Tokenize(body) is not { } tokens)
            return null;
        var position = 0;
        var range = Alternatives(tokens, ref position, rules, 0);
        if (range == null || position != tokens.Count)
            return null;
        var (commas, items) = range.Value;
        return (new ArgumentCount(items.Min, items.Max), new ArgumentCount(items.Min == 0 ? 0 : commas.Min + 1, items.Max == 0 ? 0 : commas.Max + 1));
    }

    readonly record struct Bounds(int Min, int? Max)
    {
        public static Bounds operator +(Bounds a, Bounds b) => new(a.Min + b.Min, a.Max + b.Max);
        public Bounds Or(Bounds other) => new(Math.Min(Min, other.Min), Max == null || other.Max == null ? null : Math.Max(Max.Value, other.Max.Value));
        public Bounds Times(int min, int? max) => new(Min * min, Max == 0 ? 0 : Max * max);
    }

    static (Bounds Commas, Bounds Items)? Alternatives(List<Token> tokens, ref int position, Dictionary<string, Rule> rules, int depth)
    {
        var result = Sequence(tokens, ref position, rules, depth);
        while (result != null && position < tokens.Count && tokens[position].Kind == Kind.Or)
        {
            position++;
            if (Sequence(tokens, ref position, rules, depth) is not { } other)
                return null;
            result = (result.Value.Commas.Or(other.Commas), result.Value.Items.Or(other.Items));
        }
        return result;
    }

    static (Bounds Commas, Bounds Items)? Sequence(List<Token> tokens, ref int position, Dictionary<string, Rule> rules, int depth)
    {
        var none = new Bounds(0, 0);
        var one = new Bounds(1, 1);
        (Bounds Commas, Bounds Items) sum = (none, none);
        while (position < tokens.Count && tokens[position].Kind is not (Kind.Or or Kind.Close or Kind.OptionClose))
        {
            var (min, max) = (1, (int?)1);
            if (tokens[position].Kind == Kind.Repeat)
            {
                (min, max) = (tokens[position].Min, tokens[position].Max);
                position++;
                if (position == tokens.Count)
                    return null;
            }
            var token = tokens[position++];
            (Bounds Commas, Bounds Items) element;
            switch (token.Kind)
            {
                case Kind.Literal:
                    // Parentheses enclose the arguments, a comma separates two, any other string is an argument written out.
                    element = token.Text.Trim() switch { "," => (one, none), "(" or ")" => (none, none), _ => (none, one) };
                    break;
                case Kind.Name when token.Text is "emptyparams" or "whitespace" or "space":
                    element = (none, none);
                    break;
                // Rules that stand for a list of arguments or a comma are followed; every other name is one argument.
                case Kind.Name when (token.Text is "argument-list" or "comma" || token.Text.EndsWith("-params", StringComparison.Ordinal)) && rules.TryGetValue(token.Text, out var rule):
                    if (Tokenize(rule.Body) is not { } inner || depth > 8)
                        return null;
                    var start = 0;
                    if (Alternatives(inner, ref start, rules, depth + 1) is not { } nested || start != inner.Count)
                        return null;
                    element = nested;
                    break;
                case Kind.Name:
                    element = (none, one);
                    break;
                case Kind.Open or Kind.OptionOpen:
                    if (Alternatives(tokens, ref position, rules, depth) is not { } group || position == tokens.Count)
                        return null;
                    if (tokens[position++].Kind != (token.Kind == Kind.Open ? Kind.Close : Kind.OptionClose))
                        return null;
                    element = token.Kind == Kind.Open ? group : (new Bounds(0, group.Commas.Max), new Bounds(0, group.Items.Max));
                    break;
                default:
                    return null;
            }
            sum = (sum.Commas + element.Commas.Times(min, max), sum.Items + element.Items.Times(min, max));
        }
        return sum;
    }

    // ---- Checks of the three sources against each other ----

    static void Check(List<string> findings, List<EcmaFunction> ecma, Dictionary<string, List<string>> categories, List<FutureFunction> future,
        Dictionary<string, Rule> rules, List<(string Prefix, string Name)> functionList, List<(string Prefix, string Name)> commandList,
        List<(string Prefix, string Name)> futureList, List<Call> calls, List<FunctionEntry> functions, List<MacroEntry> macroFunctions,
        List<MacroEntry> commands, string grammar, string table)
    {
        static string List(IEnumerable<string> names) => string.Join(", ", names.Distinct(StringComparer.Ordinal).Order(StringComparer.Ordinal));
        void Report(IEnumerable<string> names, Func<int, string, string> text)
        {
            var list = names.Distinct(StringComparer.Ordinal).ToList();
            if (list.Count > 0)
                findings.Add(text(list.Count, List(list)));
        }

        var worksheet = calls.Where(c => WorksheetCalls.Contains(c.CalledBy)).ToList();
        var worksheetNames = worksheet.Select(c => c.Name).ToHashSet(StringComparer.Ordinal);
        var ecmaNames = ecma.Select(f => f.Name).ToHashSet(StringComparer.Ordinal);
        var tableNames = future.ToDictionary(f => f.Name, f => f.Prefix, StringComparer.Ordinal);
        var listed = futureList.GroupBy(f => f.Name, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.First().Prefix, StringComparer.Ordinal);

        Report(ecmaNames.Where(n => !worksheetNames.Contains(n)),
            (n, names) => $"[{Ms}] §{grammar}: the grammar has no call rule for {n} functions of ECMA-376 Part 1 §18.17.7: {names}.");
        Report(tableNames.Keys.Where(n => !worksheetNames.Contains(n)),
            (n, names) => $"[{Ms}]: {n} functions of the table in §{table} have no call rule in the grammar of §{grammar}: {names}.");
        Report(worksheet.Where(c => !tableNames.ContainsKey(c.Name) && !ecmaNames.Contains(c.Name)).Select(c => c.Prefix + c.Name)
                .Concat(listed.Where(l => !tableNames.ContainsKey(l.Key) && !ecmaNames.Contains(l.Key)).Select(l => l.Value + l.Key)),
            (n, names) => $"[{Ms}]: the grammar of §{grammar} knows {n} worksheet functions that neither the table in §{table} nor ECMA-376 Part 1 §18.17.7 has: {names}.");
        Report(tableNames.Where(t => worksheet.Any(c => c.Name == t.Key && c.Prefix != t.Value) || listed.TryGetValue(t.Key, out var prefix) && prefix != t.Value)
                .Select(t => t.Value + t.Key),
            (n, names) => $"[{Ms}]: {n} names of the table in §{table} are spelled with another prefix, or none, in the grammar of §{grammar}; the table is used: {names}.");
        Report(tableNames.Where(t => t.Value == "" && ecmaNames.Contains(t.Key)).Select(t => t.Key),
            (n, names) => $"[{Ms}] §{table}: {n} future functions have a section in ECMA-376 Part 1 §18.17.7 as well: {names}.");
        Report(tableNames.Where(t => t.Value == "" && !ecmaNames.Contains(t.Key)).Select(t => t.Key),
            (n, names) => $"[{Ms}] §{table}: {n} future functions are listed without prefix and have no section in ECMA-376 Part 1: {names}.");
        Report(worksheet.Where(c => !rules.ContainsKey(c.Rule)).Select(c => c.Prefix + c.Name),
            (n, names) => $"[{Ms}] §{grammar}: no argument counts for {n} worksheet functions, their parameter rule is not defined: {names}.");
        Report(functions.Where(f => f.Grammar is { Count: > 1 }).Select(f => f.Name),
            (n, names) => $"[{Ms}] §{grammar}: {n} worksheet functions have more than one parameter rule; the counts span all of them: {names}.");
        Report(functions.Where(f => f.Grammar != null && f.Grammar.Any(g => g.Min == null)).Select(f => f.Name),
            (n, names) => $"[{Ms}] §{grammar}: the parameter rules of {n} worksheet functions could not be evaluated: {names}.");
        Report(functions.Where(f => f.SyntaxArguments != null).Select(f => f.Name),
            (n, names) => $"Argument counts: for {n} functions the ECMA-376 syntax and the grammar of [{Ms}] §{grammar} state different counts (both are recorded): {names}.");

        var called = calls.Select(c => c.Name).ToHashSet(StringComparer.Ordinal);
        Report(functionList.Select(f => f.Name).Where(n => !called.Contains(n)),
            (n, names) => $"[{Ms}] §{grammar}: {n} names of function-list have no call rule: {names}.");
        Report(calls.Where(c => WorksheetCalls.Concat(MacroCalls).Contains(c.CalledBy) && c.Prefix == "" && !functionList.Any(f => f.Name == c.Name) && !listed.ContainsKey(c.Name)).Select(c => c.Name),
            (n, names) => $"[{Ms}] §{grammar}: {n} called functions are in no list of names: {names}.");
        var commandNames = commandList.Select(c => c.Name).ToHashSet(StringComparer.Ordinal);
        Report(commandNames.Where(n => commands.All(c => c.Name != n)),
            (n, names) => $"[{Ms}] §{grammar}: {n} names of command-list have no call rule: {names}.");
        Report(commands.Select(c => c.Name).Where(n => !commandNames.Contains(n)),
            (n, names) => $"[{Ms}] §{grammar}: {n} called commands are not in command-list: {names}.");
        Report(macroFunctions.Concat(commands).Where(m => m.Grammar.Any(g => g.Min == null)).Select(m => m.Name),
            (n, names) => $"[{Ms}] §{grammar}: the parameter rules of {n} macro sheet functions or commands are missing or could not be evaluated: {names}.");
    }

    /// <summary>"18.17.7.1 ABS"</summary>
    [GeneratedRegex(@"^(?<num>18\.17\.7\.\d+)\s+(?<name>[A-Z][A-Z0-9.]*)$")]
    private static partial Regex FunctionSection();

    /// <summary>"CUBESET (§18.17.7.69)" in the category table; the closing parenthesis is missing once.</summary>
    [GeneratedRegex(@"(?<![A-Za-z0-9.])(?<name>[A-Z][A-Z0-9.]*)\s*\(§\s*(?<sec>\d+(?:\.\d+)+)")]
    private static partial Regex TableReference();

    /// <summary>"array form: INDEX ( … ) reference form: INDEX ( … )"</summary>
    [GeneratedRegex(@"(?=(?<![A-Za-z])[A-Za-z]+ form:)")]
    private static partial Regex FormLabel();

    [GeneratedRegex(@"[\[\],]|…|\.\.\.|[A-Za-z0-9][A-Za-z0-9.\-]*")]
    private static partial Regex SyntaxToken();

    [GeneratedRegex(@"\s+")]
    private static partial Regex Whitespace();

    /// <summary>"2.2.3 Functions"</summary>
    [GeneratedRegex(@"^(?<num>\d+(?:\.\d+)+)\s+(?<title>.+)$")]
    private static partial Regex SectionTitle();

    /// <summary>"_xlfn._xlws.FILTER", "_xlfn.XLOOKUP", "ISO.CEILING"</summary>
    [GeneratedRegex(@"^(?<prefix>(?:_xlfn\.(?:_xlws\.)?)?)(?<name>[A-Z][A-Z0-9._]*)$")]
    private static partial Regex StoredName();

    /// <summary>"accrint-params = …"</summary>
    [GeneratedRegex(@"^(?<name>[A-Za-z0-9][A-Za-z0-9\-]*)\s*=\s*(?<body>.*)$")]
    private static partial Regex RuleStart();

    /// <summary>A quoted string, a repetition (3, 1*254, *253), a rule name, or one of ( ) [ ] /. One rule name has an em dash for a hyphen.</summary>
    [GeneratedRegex("""\G(?:"(?<literal>[^"]*)"|(?<star>(?<min>\d*)\*(?<max>\d*))|(?<exact>\d+)(?=[("\[A-Za-z])|(?<name>[A-Za-z][A-Za-z0-9\-—–]*)|[()\[\]/])""")]
    private static partial Regex AbnfToken();

    [GeneratedRegex("[—–]")]
    private static partial Regex Dashes();
}
