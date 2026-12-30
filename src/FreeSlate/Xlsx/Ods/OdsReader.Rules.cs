using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Odf;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Ods;

// What is put on the sheets once their cells are there: what cells are held to (validations), what makes them look
// otherwise (conditional formats), the tables and filters; the pages and the drawings stand in files of their own.
sealed partial class OdsReader
{
    /// <summary>The most stretches of cells one rule is read for: a hostile file scatters them to no end.</summary>
    const int MaxStretches = 100_000;

    /// <summary>Opens an OpenDocument spreadsheet as a workbook, with all of it the engine has words for.</summary>
    /// <param name="marks">Takes in what of the file the drawings and formats were made of, where that is asked for.</param>
    public static Workbook Open(byte[] bytes, string? password, BookFonts fonts, Func<OpcPackage, Workbook> make, OdsMarks? marks = null)
    {
        using var package = OdfPackage.Open(OdfPackage.IsFlat(bytes) ? OdfFlat.Package(bytes) : bytes, password);
        // A text or a presentation has tables too, but is no workbook.
        var kind = OdfPackage.KindOf(package.MediaType);
        if (kind is OdfKind.Text or OdfKind.Master or OdfKind.Web or OdfKind.Presentation or OdfKind.Drawing or OdfKind.Image or OdfKind.Formula)
            throw new InvalidDataException($"The file is no workbook but an OpenDocument {kind.ToString().ToLowerInvariant()}.");
        var reader = new OdsReader(package, fonts) { marks = marks };
        try
        {
            var book = make(OpcPackage.Open(reader.Read()));
            reader.Complete(book);
            marks?.Know(reader.formats.Known);
            if (marks == null && kind == OdfKind.Spreadsheet)
                book.Foreign = OdfPackage.IsFlat(bytes) ? bytes : package.Plain();
            if (marks == null)
                book.Package.Signed = OdfSigned.Of(package);
            return book;
        }
        catch (System.Xml.XmlException e)
        {
            throw new InvalidDataException("The OpenDocument spreadsheet's markup cannot be read: " + e.Message, e);
        }
    }

    void Complete(Workbook book)
    {
        if (!ByExcel && !Ours)
        {
            onPaper.StandIns = styles.StandIns;
            onPaper.Dates = styles.Dates;
            if (int.TryParse(styles.Default("table-cell")?.Get("cell", "style:decimal-places"), NumberStyles.None, CultureInfo.InvariantCulture, out var decimals))
                onPaper.Decimals = decimals;
            onPaper.Width(OtherStandard, 64);
            book.Said = onPaper;
        }
        for (var i = 0; i < sheets.Count && i < book.Sheets.Count; i++)
        {
            var (from, sheet) = (sheets[i], book.Sheets[i]);
            sheet.Origin = OdsOrigin.Of(table = from.Table);
            sheet.Crossed = from.Crossed;
            if (from.Follows)
                Fitting.Follow(sheet);
            if (book.Said != null)
                (onPaper.Rows[sheet], onPaper.Heights[sheet], onPaper.Columns[sheet]) = ((Counted(from), Heights(from, true)), Heights(from, false), from.Widths);
            if (from.Nothing.Count > 0)
                onPaper.Nothing[sheet] = from.Nothing;
            Validations(from, sheet);
            if (from.ConditionalFormats is { } formats)
                Conditions(from, sheet, formats);
            else
                Maps(from, sheet);
            if (from.Sparklines is { } sparklines)
                Sparklines(sheet, sparklines);
            Try(() => Page(from, sheet));
            Printed(from, sheet);
            Drawings(from, sheet);
            Try(() => Boxes(from, sheet));
            Scenarios(from, sheet);
        }
        Try(() => Consolidation(book));
        if (labelled.Count > 0)
            book.Labelled = [.. labelled.Select(c => (book.Sheets[sheets.IndexOf(c.Sheet)], c.Row, c.Column))];
        // The sheets' own filters first: a table does not lie over one.
        foreach (var range in databaseRanges.OrderBy(r => Nameless(r) ? 0 : 1))
        {
            if (sheets.FindIndex(s => s.Source == range.Sheet) is >= 0 and var at)
                Try(() => Database(range, book.Sheets[at]));
        }
        if (pivots.Count > 0)
            Pivots(book);
        Charted(book);
        // Only now: a protected sheet takes nothing more.
        var hashes = new Lazy<Dictionary<string, int>>(OdsKey.All);
        for (var i = 0; i < sheets.Count && i < book.Sheets.Count; i++)
        {
            if (!sheets[i].Protected)
                continue;
            Try(() => book.Sheets[i].Protect(allow: sheets[i].Allowed));
            if (sheets[i].Key is { } key)
                Try(() => book.Sheets[i].Ask(key, hashes));
        }
        if (structured)
        {
            Try(() => book.Protect());
            book.Key = structureKey;
        }
        Try(() => History(book));
        for (var i = 0; i < sheets.Count && i < book.Sheets.Count; i++)
            Trace(sheets[i], book.Sheets[i]);
        // LibreOffice keeps a number as it was typed also where it calculates with what cells show (measured); here a cell holds what is calculated with.
        if (asShown)
            book.RoundAll();
        // A program that does not calculate leaves the values out, or says 0 of all: where the file is changed in place, these are what it says, so that all of them are replaced
        // (a few of them alone would make the others look like values).
        var uncounted = book.Said != null && counted > 1 && zeros == counted && marks == null;
        if (uncounted || valueless && book.Said != null && marks is not { Checks: true })
            book.Calculator.Fill(uncounted);
        if (uncounted)
            onPaper.Nothing.Clear();
        book.Calculator.Trust();
        onPaper.Revision = book.Revision;
    }

    /// <summary>Whether the file has a formula it gives no value of.</summary>
    bool valueless;

    /// <summary>How many formulas the file has, and of how many it says that they give 0.</summary>
    int counted, zeros;

    /// <summary>Takes a step the file asks for where the workbook takes it: what it refuses is left out, as Excel leaves it out.</summary>
    static void Try(Action step)
    {
        try
        {
            step();
        }
        catch (Exception e) when (e is InvalidOperationException or ArgumentException or FormatException or NotSupportedException or OverflowException or System.Xml.XmlException or InvalidDataException)
        {
        }
    }

    // ---------------------------------------------------------------- stretches of cells

    /// <summary>Ranges put together, row by row, from the stretches of cells that have the same thing.</summary>
    sealed class Areas
    {
        readonly Dictionary<(string Name, int First, int Last), (int At, int LastRow)> open = [];

        public Dictionary<string, List<RangeRef>> All { get; } = new(StringComparer.Ordinal);

        public void Add(string name, int row, int count, int first, int last)
        {
            if (!All.TryGetValue(name, out var ranges))
                All[name] = ranges = [];
            var end = row + count - 1;
            if (open.TryGetValue((name, first, last), out var before) && before.LastRow == row - 1)
            {
                ranges[before.At] = ranges[before.At] with { LastRow = end };
                open[(name, first, last)] = (before.At, end);
            }
            else if (ranges.Count < MaxStretches)
            {
                open[(name, first, last)] = (ranges.Count, end);
                ranges.Add(new RangeRef(row, first, end, last));
            }
        }
    }

    /// <summary>The cells of a table by what they have: a name for each stretch of a row, null for those that count for nothing.</summary>
    static Dictionary<string, List<RangeRef>> Gather(OdsSheet from, Func<OdsRow, OdsCell, string?> own, IReadOnlyList<(int First, int Last, string Name)>? columns)
    {
        var areas = new Areas();
        foreach (var row in from.Rows)
        {
            if (row.Count == 0)
                continue;
            (string Name, int First, int Last)? run = null;
            void Take(string name, int first, int last)
            {
                if (run is { } open && open.Name == name && open.Last == first - 1)
                {
                    run = (name, open.First, last);
                    return;
                }
                Flush();
                run = (name, first, last);
            }
            void Flush()
            {
                if (run is { } done)
                    areas.Add(done.Name, row.First, row.Count, done.First, done.Last);
                run = null;
            }
            foreach (var cell in row.Cells)
            {
                var last = Math.Min(cell.First + cell.Count, Grid.Columns) - 1;
                if (own(row, cell) is { } name)
                    Take(name, cell.First, last);
                else if (columns != null && cell.Style == null && row.DefaultCellStyle == null)
                {
                    // Cells without a style of their own have their column's.
                    foreach (var column in columns)
                    {
                        if (column.Last >= cell.First && column.First <= last)
                            Take(column.Name, Math.Max(column.First, cell.First), Math.Min(column.Last, last));
                    }
                }
            }
            Flush();
        }
        return areas.All;
    }

    static CellRef Corner(List<RangeRef> ranges) => new(ranges.Min(r => r.Row), ranges.Min(r => r.Column));

    /// <summary>The cell the formulas of a rule are written for; the first of its cells where it names none.</summary>
    static CellRef Base(string? address, CellRef other) =>
        OdsReferences.Address(address) is var (_, range) && RangeRef.TryParse(range.Replace("$", "", StringComparison.Ordinal), out var cell) ? cell.First : other;

    /// <summary>A formula of a rule, from OpenFormula, for the cell the rule begins at; those that name the rule's own sheet do without its name.</summary>
    string? Formula(string text, OdsSheet sheet, CellRef from, CellRef to)
    {
        var quoted = "'" + sheet.Source.Replace("'", "''", StringComparison.Ordinal) + "'";
        foreach (var name in new[] { sheet.Source, quoted })
        {
            foreach (var mark in new[] { "[", ":" })
                text = text.Replace(mark + "$" + name + ".", mark + ".", StringComparison.Ordinal).Replace(mark + name + ".", mark + ".", StringComparison.Ordinal);
        }
        if (OdsFormulas.Read("of:=" + text.Trim(), renamed) is not { } formula)
            return null;
        // The same distances, seen from the first of the cells.
        return FormulaParser.TryParse(formula, from.Row, from.Column) is { } parsed ? FormulaWriter.Write(parsed, to.Row, to.Column) : null;
    }

    // ---------------------------------------------------------------- conditions taken apart

    /// <summary>A condition without its namespace ("of:", "oooc:").</summary>
    static string Bare(string condition)
    {
        var text = condition.Trim();
        var colon = text.IndexOf(':');
        return colon > 0 && text.AsSpan(0, colon).IndexOfAnyExcept("abcdefghijklmnopqrstuvwxyz") < 0 ? text[(colon + 1)..].TrimStart('=', ' ') : text;
    }

    /// <summary>What stands in the parentheses of "name(…)"; null for another text.</summary>
    static string? Inside(string text, string name) =>
        text.StartsWith(name + "(", StringComparison.OrdinalIgnoreCase) && text.EndsWith(')') ? text[(name.Length + 1)..^1] : null;

    /// <summary>The parts of a text between a separator that stands in no parentheses, brackets or quotation marks.</summary>
    static List<string> Parts(string text, char separator)
    {
        var parts = new List<string>();
        var (depth, begin, quoted) = (0, 0, false);
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (c == '"')
                quoted = !quoted;
            else if (quoted)
                continue;
            else if (c is '(' or '[' or '{')
                depth++;
            else if (c is ')' or ']' or '}')
                depth--;
            else if (c == separator && depth == 0)
            {
                parts.Add(text[begin..i]);
                begin = i + 1;
            }
        }
        parts.Add(text[begin..]);
        return parts;
    }

    /// <summary>A comparison at the beginning of a text ("&gt;=5") and what follows it.</summary>
    static (ComparisonOperator Operator, string Value)? Comparison(string text)
    {
        foreach (var (sign, comparison) in Comparisons)
        {
            if (text.StartsWith(sign, StringComparison.Ordinal))
                return (comparison, text[sign.Length..].Trim());
        }
        return null;
    }

    static readonly (string Sign, ComparisonOperator Operator)[] Comparisons =
    [
        ("!=", ComparisonOperator.NotEqual), ("<>", ComparisonOperator.NotEqual), (">=", ComparisonOperator.GreaterThanOrEqual), ("<=", ComparisonOperator.LessThanOrEqual),
        ("=", ComparisonOperator.Equal), (">", ComparisonOperator.GreaterThan), ("<", ComparisonOperator.LessThan),
    ];

    /// <summary>What a condition compares a cell's content (or its length) with: "cell-content()&gt;5", "cell-content-is-between(1,5)".</summary>
    static (ComparisonOperator Operator, string First, string? Second)? Compared(string text, string subject)
    {
        if (text.StartsWith(subject + "()", StringComparison.OrdinalIgnoreCase))
            return Comparison(text[(subject.Length + 2)..].TrimStart()) is var (comparison, value) ? (comparison, value, null) : null;
        foreach (var (name, comparison) in new[] { (subject + "-is-between", ComparisonOperator.Between), (subject + "-is-not-between", ComparisonOperator.NotBetween) })
        {
            if (Inside(text, name) is { } both && Parts(both, both.Contains(';') && Parts(both, ',').Count != 2 ? ';' : ',') is { Count: 2 } two)
                return (comparison, two[0], two[1]);
        }
        return null;
    }

    // ---------------------------------------------------------------- validations

    void Validations(OdsSheet from, Worksheet sheet)
    {
        if (validations.Count == 0)
            return;
        foreach (var (name, ranges) in Gather(from, (_, cell) => cell.Validation, null))
        {
            if (validations.TryGetValue(name, out var validation))
                Try(() => sheet.SetValidation(ranges, Rule(validation, from, Corner(ranges)), cut: false));
        }
    }

    DataValidation Rule(OdsValidation from, OdsSheet sheet, CellRef to)
    {
        // What a workbook has no room for is cut; Excel leaves such a title or message out.
        static string? Cut(string? words, int most) => words?.Length > most ? words[..most] : words;
        var rule = new DataValidation
        {
            IgnoreBlank = from.AllowEmpty, DropDown = from.DisplayList is not ("none" or "no"), ShowPrompt = from.HelpShown, ShowError = from.ErrorShown,
            PromptTitle = Cut(from.HelpTitle, 32), PromptMessage = Cut(from.HelpText, 255), ErrorTitle = Cut(from.ErrorTitle, 32), ErrorMessage = Cut(from.ErrorText, 255),
            Style = from.ErrorKind switch { "warning" => ValidationStyle.Warning, "information" => ValidationStyle.Information, _ => ValidationStyle.Stop },
        };
        if (from.Condition is not { } condition)
            return rule;
        var text = Bare(condition);
        var at = Base(from.BaseCell, to);
        string Read(string formula) => Formula(formula, sheet, at, to) ?? throw new FormatException("The validation's formula cannot be read.");
        if (Inside(text, "is-true-formula") is { } custom)
            return rule with { Kind = ValidationKind.Custom, First = Read(custom) };
        if (Inside(text, "cell-content-is-in-list") is { } list)
        {
            var entries = Parts(list, ';').Select(e => e.Trim()).ToList();
            if (!entries.All(e => e is ['"', .., '"'] && e.Length > 1))
                return rule with { Kind = ValidationKind.List, First = Read(list) };
            var given = entries.Select(e => e[1..^1].Replace("\"\"", "\"", StringComparison.Ordinal)).ToArray();
            var made = given.All(string.IsNullOrEmpty) ? new DataValidation { First = DataValidation.Literal(string.Join(",", given)) } : DataValidation.List(given);
            return rule with { Kind = ValidationKind.List, First = made.First, Listed = made.Listed };
        }
        if (Compared(text, "cell-content-text-length") is var (length, least, most))
            return rule with { Kind = ValidationKind.TextLength, Operator = length, First = Read(least), Second = most == null ? null : Read(most) };
        var kind = ValidationKind.Any;
        if (text.IndexOf("() and ", StringComparison.OrdinalIgnoreCase) is > 0 and var and)
        {
            kind = text[..and].ToLowerInvariant() switch
            {
                "cell-content-is-whole-number" => ValidationKind.Whole,
                "cell-content-is-decimal-number" => ValidationKind.Decimal,
                "cell-content-is-date" => ValidationKind.Date,
                "cell-content-is-time" => ValidationKind.Time,
                _ => ValidationKind.Any,
            };
            text = text[(and + 7)..].Trim();
        }
        if (kind == ValidationKind.Any || Compared(text, "cell-content") is not var (comparison, first, second))
            return rule;
        return rule with { Kind = kind, Operator = comparison, First = Read(first), Second = second == null ? null : Read(second) };
    }

    // ---------------------------------------------------------------- conditional formats

    /// <summary>How many rules the sheet read last has.</summary>
    (Worksheet? Sheet, int Count) ruled;

    /// <summary>Gives cells a rule behind those of the sheet that were read before.</summary>
    void Give(Worksheet sheet, List<RangeRef> ranges, ConditionalRule rule)
    {
        var priority = (ruled.Sheet == sheet ? ruled.Count : 0) + 1;
        sheet.AddConditionalFormat(ranges, rule, false, priority);
        ruled = (sheet, priority);
        if (rule.Look?.Said is { } said && onPaper != null)
            onPaper.Looks[(sheet, priority)] = said;
    }

    /// <summary>The conditions of the cells' styles, those of OpenDocument itself (style:map).</summary>
    void Maps(OdsSheet from, Worksheet sheet)
    {
        // Styles with the same conditions for the same cell are one, whatever they look like themselves.
        var keys = new Dictionary<string, string?>(StringComparer.Ordinal);
        var maps = new Dictionary<string, List<OdsMap>>(StringComparer.Ordinal);
        string? Key(string? name)
        {
            if (name == null)
                return null;
            if (keys.TryGetValue(name, out var key))
                return key;
            var own = styles.Find(name, "table-cell")?.Maps ?? [];
            key = own.Count == 0 ? null : string.Join("\n", own);
            if (key != null)
                maps[key] = own;
            return keys[name] = key;
        }
        var columns = from.Columns.Select(c => (c.First, Last: Math.Min(c.First + c.Count, Grid.Columns) - 1, Name: Key(c.DefaultCellStyle))).Where(c => c.Name != null).Select(c => (c.First, c.Last, c.Name!)).ToList();
        foreach (var (key, ranges) in Gather(from, (row, cell) => Key(cell.Style ?? row.DefaultCellStyle), columns))
        {
            foreach (var map in maps[key])
            {
                Try(() =>
                {
                    var to = Corner(ranges);
                    var at = Base(map.BaseCell, to);
                    string Read(string formula) => Formula(formula, from, at, to) ?? Unread;
                    var text = Bare(map.Condition);
                    ConditionalRule rule;
                    if (Inside(text, "is-true-formula") is { } formula)
                        rule = new ConditionalRule { Kind = ConditionKind.Formula, First = Read(formula) };
                    else if (Compared(text, "cell-content") is var (comparison, first, second))
                        rule = new ConditionalRule { Kind = ConditionKind.Cell, Operator = comparison, First = Read(first), Second = second == null ? null : Read(second) };
                    else
                        return;
                    // The first condition that holds is the one that counts.
                    Give(sheet, ranges, rule with { Look = Look(map.ApplyStyle), StopIfTrue = true });
                });
            }
        }
    }

    /// <summary>The conditional formats as LibreOffice writes them (calcext), its scales, bars and icons among them.</summary>
    void Conditions(OdsSheet from, Worksheet sheet, XElement formats)
    {
        foreach (var format in formats.Elements(OdsNs.XCalcext + "conditional-format"))
        {
            var ranges = Addresses((string?)format.Attribute(OdsNs.XCalcext + "target-range-address")).Select(a => a.Range).Take(MaxStretches).ToList();
            if (ranges.Count == 0)
                continue;
            var to = Corner(ranges);
            var entries = format.Elements().ToList();
            for (var i = 0; i < entries.Count; i++)
            {
                // Of several conditions the first that holds counts.
                var more = entries.Skip(i + 1).Any(e => e.Name.LocalName is "condition" or "date-is");
                Try(() =>
                {
                    if (Entry(entries[i], from, to) is { } rule)
                        Give(sheet, ranges, rule with { StopIfTrue = (string?)entries[i].Attribute(Docx.Wml.Own + "stop") is { } said ? said == "true" : more && rule.IsCondition });
                });
            }
        }
    }

    ConditionalRule? Entry(XElement entry, OdsSheet sheet, CellRef to)
    {
        string? Said(string name) => (string?)entry.Attribute(OdsNs.XCalcext + name);
        switch (entry.Name.LocalName)
        {
            case "condition":
                {
                    if (Said("value") is not { } value)
                        return null;
                    var at = Base(Said("base-cell-address"), to);
                    return Condition(value.Trim(), sheet, at, to) is { } rule ? rule with { Look = Look(Said("apply-style-name")) } : null;
                }
            case "date-is":
                {
                    if (Array.IndexOf(Periods, Said("date")) is not (>= 0 and var period))
                        return null;
                    return new ConditionalRule { Kind = ConditionKind.Period, Period = (DatePeriod)period, Look = Look(Said("style")) };
                }
            case "color-scale":
                {
                    var stops = entry.Elements().Select(e => new ColorStop(Limit(e, sheet, to), Paint((string?)e.Attribute(OdsNs.XCalcext + "color")) ?? StyleColor.FromRgb(0xFFFFFF))).ToArray();
                    return stops.Length is 2 or 3 ? ConditionalRule.ColorScale(stops) : null;
                }
            case "data-bar":
                {
                    var limits = entry.Elements().Select(e => Limit(e, sheet, to)).ToList();
                    var color = Paint(Said("positive-color")) ?? StyleColor.FromRgb(0x638EC6);
                    static int Share(string? text, int other) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var share) ? (int)Math.Clamp(share, 0, 100) : other;
                    var negative = Paint(Said("negative-color"));
                    return ConditionalRule.DataBar(new DataBarLook
                    {
                        Color = color, Lowest = limits.Count > 0 ? limits[0] : Threshold.AutoLowest, Highest = limits.Count > 1 ? limits[1] : Threshold.AutoHighest,
                        Gradient = Said("gradient") != "false", ShowValue = Said("show-value") != "false", MinLength = Share(Said("min-length"), 0), MaxLength = Share(Said("max-length"), 100),
                        NegativeColor = negative == color ? null : negative ?? StyleColor.FromRgb(0xFF0000), AxisColor = Paint(Said("axis-color")) ?? StyleColor.FromRgb(0),
                        Axis = Said("axis-position") switch { "middle" => DataBarAxis.Middle, "none" => DataBarAxis.None, _ => DataBarAxis.Automatic },
                    });
                }
            case "icon-set":
                {
                    if (Said("icon-set-type") is not { } set)
                        return null;
                    static string? Of(XElement e, string name) => (string?)e.Attribute(OdsNs.XCalcext + name);
                    var limits = entry.Elements(OdsNs.XCalcext + "formatting-entry").ToList();
                    // Icons of other sets, or none, in place of the set's own; its own the other way round are a set turned round.
                    var picks = entry.Elements(OdsNs.XCalcext + "custom-iconset").Select(e => Whole(Of(e, "custom-iconset-index")) is { } index && Of(e, "custom-iconset-name") is { } name ? new IconPick(name, index + 1) : IconPick.None).ToList();
                    var turned = picks.Count > 0 && picks.Select((p, i) => p == new IconPick(set, picks.Count - i)).All(t => t);
                    return ConditionalRule.IconSet(new IconSetLook
                    {
                        Set = set, ShowValue = Said("show-value") != "false" && (limits.Count == 0 || Of(limits[0], "show-value") != "false"), Reverse = turned, Picks = turned ? [] : picks,
                        Thresholds = [.. limits.Skip(1).Select(e => Limit(e, sheet, to) with { Above = Of(e, "greater_equal") == "false" })],
                    });
                }
            default:
                return null;
        }
    }

    static readonly string[] Periods = ["today", "yesterday", "tomorrow", "last-7-days", "this-week", "last-week", "next-week", "this-month", "last-month", "next-month"];

    /// <summary>What a condition's formula is that nobody can read: LibreOffice compares with an error, which counts as 0 there (measured with 26.8); in other files the rule is left out.</summary>
    string Unread => !ByExcel && !Ours ? "#REF!" : throw new FormatException("The condition's formula cannot be read.");

    ConditionalRule? Condition(string value, OdsSheet sheet, CellRef at, CellRef to)
    {
        string Read(string formula) => Formula(formula, sheet, at, to) ?? Unread;
        ConditionalRule? Named(string name, Func<string, ConditionalRule> make) => Inside(value, name) is { } inside ? make(inside.Trim()) : null;
        // A text as it stands, or the formula that gives one.
        string Words(string text) => text is ['"', .., '"'] && text.Length > 1 ? text[1..^1].Replace("\"\"", "\"", StringComparison.Ordinal) : "=" + Read(text);
        static int Number(string text) => (int)Math.Clamp(double.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture), 1, 1000);
        if (Comparison(value) is var (comparison, than))
            return new ConditionalRule { Kind = ConditionKind.Cell, Operator = comparison, First = Read(than) };
        foreach (var (name, between) in new[] { ("between", ComparisonOperator.Between), ("not-between", ComparisonOperator.NotBetween) })
        {
            if (Inside(value, name) is { } both && Parts(both, ',') is { Count: 2 } two)
                return new ConditionalRule { Kind = ConditionKind.Cell, Operator = between, First = Read(two[0]), Second = Read(two[1]) };
        }
        // LibreOffice 4 wrote two of these with a bracket behind.
        return value.TrimEnd('(') switch
        {
            "duplicate" => ConditionalRule.Duplicates(),
            "unique" => ConditionalRule.Uniques(),
            "is-error" => ConditionalRule.Errors(),
            "is-no-error" => ConditionalRule.NoErrors(),
            "above-average" => ConditionalRule.AboveAverage(),
            "below-average" => ConditionalRule.BelowAverage(),
            "above-equal-average" => ConditionalRule.AboveAverage(orEqual: true),
            "below-equal-average" => ConditionalRule.BelowAverage(orEqual: true),
            _ => Named("formula-is", f => new ConditionalRule { Kind = ConditionKind.Formula, First = Read(f) })
                 ?? Named("top-elements", n => ConditionalRule.Top(Number(n))) ?? Named("bottom-elements", n => ConditionalRule.Lowest(Number(n)))
                 ?? Named("top-percent", n => ConditionalRule.Top(Number(n), true)) ?? Named("bottom-percent", n => ConditionalRule.Lowest(Number(n), true))
                 ?? Named("begins-with", t => ConditionalRule.BeginsWith(Words(t))) ?? Named("ends-with", t => ConditionalRule.EndsWith(Words(t)))
                 ?? Named("contains-text", t => ConditionalRule.Contains(Words(t))) ?? Named("not-contains-text", t => ConditionalRule.NotContains(Words(t))),
        };
    }

    Threshold Limit(XElement entry, OdsSheet sheet, CellRef at)
    {
        var value = (string?)entry.Attribute(OdsNs.XCalcext + "value") ?? "0";
        return (string?)entry.Attribute(OdsNs.XCalcext + "type") switch
        {
            "minimum" => Threshold.Lowest,
            "maximum" => Threshold.Highest,
            "auto-minimum" => Threshold.AutoLowest,
            "auto-maximum" => Threshold.AutoHighest,
            "formula" => Threshold.Formula(Standing(value.TrimStart('='), sheet, at)),
            var kind => new Threshold(kind switch { "percent" => ThresholdKind.Percent, "percentile" => ThresholdKind.Percentile, _ => ThresholdKind.Number }, value),
        };
    }

    /// <summary>The formula of a limit. All cells of a rule go by one value, that for the first of them: cells it names by their distance from there stand.</summary>
    string Standing(string text, OdsSheet sheet, CellRef at) => Formula(text, sheet, at, at) is { } formula && FormulaParser.TryParse(formula, at.Row, at.Column) is { } parsed
        ? FormulaWriter.Write(Notation.Fixed(parsed, true, true, at.Row, at.Column), at.Row, at.Column) : "0";

    static StyleColor? Paint(string? color) => OdsCellFormats.Color(color) is { } argb && uint.TryParse(argb.AsSpan(argb.Length - 6), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var rgb) ? StyleColor.FromRgb(rgb) : null;

    /// <summary>What a cell style changes where a condition applies it: what it says itself and by the styles it is built on, Default aside (measured).</summary>
    FormatChange? Look(string? name)
    {
        if (name == null || (styles.Find(name, "table-cell") ?? styles.CommonStyles.FirstOrDefault(s => s.Family == "table-cell" && s.DisplayName == name)) is not { } style)
            return null;
        var (text, cell) = (styles.Said(style, "text"), styles.Said(style, "cell"));
        string? weight = text.GetValueOrDefault("fo:font-weight"), slant = text.GetValueOrDefault("fo:font-style"), line = text.GetValueOrDefault("style:text-underline-style");
        var strike = text.GetValueOrDefault("style:text-line-through-style") ?? text.GetValueOrDefault("style:text-line-through-type");
        BorderEdge Edge(string side) => Drawn(cell.GetValueOrDefault("fo:border-" + side) ?? cell.GetValueOrDefault("fo:border"));
        BorderEdge Drawn(string? value) => OdsCellFormats.Line(value, styles.ByOthers) is var (kind, color) && Enum.TryParse<BorderStyle>(kind, true, out var drawn)
            ? new BorderEdge(drawn, Paint(color?.Length == 8 ? "#" + color[2..] : null) ?? StyleColor.Automatic) : default;
        var lined = cell.Keys.Any(k => k is "fo:border" or "fo:border-left" or "fo:border-right" or "fo:border-top" or "fo:border-bottom");
        var number = styles.Said(style) is { } data && styles.DataStyle(data) is { } format ? OdsNumberFormats.Code(styles, format) : null;
        var look = new FormatChange
        {
            Bold = weight == null ? null : OdsCellFormats.Bold(weight), Italic = slant == null ? null : slant is "italic" or "oblique", Strike = strike == null ? null : strike != "none",
            Underline = line == null ? null : line == "none" ? UnderlineStyle.None : text.GetValueOrDefault("style:text-underline-type") == "double" ? UnderlineStyle.Double : UnderlineStyle.Single,
            FontColor = Paint(OdsStyles.Letters(text)) ?? (text.GetValueOrDefault("style:use-window-font-color") == "true" ? StyleColor.Automatic : null), Fill = Paint(cell.GetValueOrDefault("fo:background-color")) is { } fill ? CellFill.Solid(fill) : null,
            Border = lined ? new Styles.CellBorder { Left = Edge("left"), Right = Edge("right"), Top = Edge("top"), Bottom = Edge("bottom") } : null,
            NumberFormat = number is null or "General" ? null : number,
        };
        if (!styles.ByOthers)
            return look;
        // There a condition changes all its style names: the font, the alignment, the room, and what it says there is none of (measured with LibreOffice 26.8).
        var paragraph = styles.Said(style, "paragraph");
        var (up, down) = (OdsCellFormats.Line(cell.GetValueOrDefault("style:diagonal-bl-tr"), true) != null, OdsCellFormats.Line(cell.GetValueOrDefault("style:diagonal-tl-br"), true) != null);
        var said = OdsCellFormats.Look(cell, paragraph);
        return look with
        {
            FontName = OdsCellFormats.FontName(text), FontSize = OdsUnits.Points(text.GetValueOrDefault("fo:font-size")) is { } size ? Math.Clamp(Math.Round(size * 20, MidpointRounding.AwayFromZero) / 20, 1, 409) : null,
            Fill = look.Fill ?? (cell.GetValueOrDefault("fo:background-color") == "transparent" ? CellFill.None : null), NumberFormat = number,
            Horizontal = said.Horizontal, Vertical = OdsCellFormats.Standing(cell), TextRotation = OdsCellFormats.Turned(cell),
            Indent = said.Indent is { } indent ? Math.Min(250, (int)Math.Round(indent / 10, MidpointRounding.AwayFromZero)) : null,
            WrapText = cell.GetValueOrDefault("fo:wrap-option") is { } wrap ? wrap == "wrap" : null, ShrinkToFit = cell.GetValueOrDefault("style:shrink-to-fit") is { } shrink ? shrink == "true" : null,
            ReadingOrder = paragraph.GetValueOrDefault("style:writing-mode") switch { null => null, "rl-tb" or "rl" => 2, "lr-tb" or "lr" => 1, _ => 0 },
            Border = said.Lines == BorderSides.None ? null : (look.Border ?? new Styles.CellBorder()) with { DiagonalUp = up, DiagonalDown = down, Diagonal = Drawn(cell.GetValueOrDefault(up ? "style:diagonal-bl-tr" : "style:diagonal-tl-br")) },
            Said = said,
        };
    }

    // ---------------------------------------------------------------- tables and filters

    /// <summary>
    /// A database range: one with a name becomes a table, as Excel makes one of it; the range without a name that a sheet
    /// has for its own filter becomes the sheet's filter. A table has no merged cells: a range with such ones stays what it
    /// is, as in Excel (measured).
    /// </summary>
    void Database(OdsRange from, Worksheet sheet)
    {
        var range = RangeRef.Parse(from.Range.Replace("$", "", StringComparison.Ordinal));
        if (Nameless(from))
        {
            if (from.Buttons && sheet.AutoFilterRange == null)
                Filtering.Put(sheet, range, [.. Filter(from.Filter, sheet, range), .. Sorted(from.Sort, range, true, false, sheet.MainNamespace)]);
            return;
        }
        var none = range.LastRow == range.Row && from.Headed || sheet.MergedRanges.Any(range.Intersects) || sheet.AutoFilterRange is { } filtered && filtered.Intersects(range);
        // A table is called for by the texts its columns begin with, and Excel writes some where there are none. LibreOffice leaves the cells as they are: there it is the name of some cells, which may have a filter.
        if (styles.ByOthers && (none || from.Headed && !Topped(sheet, range)))
        {
            if (from.Buttons && sheet.AutoFilterRange == null)
                Filtering.Put(sheet, range, [.. Filter(from.Filter, sheet, range), .. Sorted(from.Sort, range, true, false, sheet.MainNamespace)]);
            if (sheet.Workbook.Names.Find(from.Name, null) == null)
                sheet.Workbook.Names.Set(from.Name, Queries.Places.Of(sheet, range)).OfData = true;
            return;
        }
        if (none)
            return;
        var table = Editing.TableMaker.Make(sheet, range, from.Name, true, bare: !from.Headed);
        table.StyleName = null;
        // Excel's row of totals holds texts and formulas alone (measured: it opens no workbook with a number in one).
        var footed = from.Footed && range.Rows > (from.Headed ? 2 : 1)
            && Enumerable.Range(range.Column, range.Columns).All(c => sheet.HasFormula(range.LastRow, c) || sheet[range.LastRow, c] is { IsText: true } or { IsEmpty: true });
        if (footed)
            Editing.TableEditor.TakeTotals(table);
        if (from.Headed)
            Filtering.Put(table, from.Buttons, Filter(from.Filter, sheet, range));
        foreach (var sort in Sorted(from.Sort, range, from.Headed, footed, sheet.MainNamespace))
        {
            Editing.TableEditor.Change(table, root =>
            {
                if (root.Elements().FirstOrDefault(e => e.Name.LocalName == "autoFilter") is { } filter)
                    filter.AddAfterSelf(sort);
                else
                    root.AddFirst(sort);
            });
        }
    }

    /// <summary>Whether a range is the one a sheet has for its own filter.</summary>
    static bool Nameless(OdsRange range) => range.Name.Length == 0 || range.Name.StartsWith("__Anonymous", StringComparison.Ordinal);

    /// <summary>Whether the first row of a range holds a text of its own in each cell, by which the columns of a table can be called.</summary>
    static bool Topped(Worksheet sheet, RangeRef range)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var c = range.Column; c <= range.LastColumn; c++)
        {
            if (sheet[range.Row, c] is not { IsText: true, Rich: null, Text: { Length: > 0 } text } || sheet.HasFormula(range.Row, c) || !names.Add(text))
                return false;
        }
        return true;
    }

    /// <summary>How a range was sorted last (table:sort), as Excel keeps it: the rows of data, and a condition for each column that counted; none where it says nothing Excel knows.</summary>
    static IEnumerable<XElement> Sorted(XElement? sort, RangeRef range, bool headed, bool footed, XNamespace main)
    {
        var data = range with { Row = range.Row + (headed ? 1 : 0), LastRow = range.LastRow - (footed ? 1 : 0) };
        if (sort == null || data.LastRow < data.Row)
            yield break;
        var keys = sort.Elements(OdsNs.XTable + "sort-by").Select(k => (Field: Whole((string?)k.Attribute(OdsNs.XTable + "field-number")), Of: k))
            .Where(k => k.Field < range.Columns).DistinctBy(k => k.Field).ToList();
        if (keys.Count == 0)
            yield break;
        yield return new XElement(main + "sortState", (string?)sort.Attribute(OdsNs.XTable + "case-sensitive") == "true" ? new XAttribute("caseSensitive", "1") : null, new XAttribute("ref", data.ToMarkup()),
            keys.Select(k => new XElement(main + "sortCondition", (string?)k.Of.Attribute(OdsNs.XTable + "order") == "descending" ? new XAttribute("descending", "1") : null,
                new XAttribute("ref", (data with { Column = range.Column + k.Field!.Value, LastColumn = range.Column + k.Field.Value }).ToMarkup()),
                (string?)k.Of.Attribute(OdsNs.XTable + "data-type") is { } list && list.Contains(',', StringComparison.Ordinal) ? new XAttribute("customList", list) : null)));
    }

    /// <summary>The columns of a filter with what they let through (table:filter); none where the filter says what Excel's cannot.</summary>
    List<XElement> Filter(XElement? filter, Worksheet sheet, RangeRef range)
    {
        XNamespace main = sheet.MainNamespace;
        var columns = new SortedDictionary<int, (List<XElement> Conditions, bool And)>();
        if (filter == null || !Take(filter.Elements().FirstOrDefault(), false))
            return [];
        return [.. columns.Select(c => Column(c.Key, c.Value.Conditions, c.Value.And)).OfType<XElement>()];

        bool Take(XElement? part, bool either)
        {
            switch (part?.Name.LocalName)
            {
                case "filter-and":
                    return !either && part.Elements().All(e => Take(e, false));
                case "filter-or":
                    // Of several columns one of which suffices Excel's filters know nothing.
                    return part.Elements().Select(e => (string?)e.Attribute(OdsNs.XTable + "field-number")).Distinct().Count() <= 1 && part.Elements().All(e => Take(e, true));
                case "filter-condition":
                    if ((int?)Whole((string?)part.Attribute(OdsNs.XTable + "field-number")) is not { } field)
                        return false;
                    if (columns.TryGetValue(field, out var known))
                    {
                        known.Conditions.Add(part);
                        columns[field] = known with { And = known.And || !either };
                    }
                    else
                        columns[field] = ([part], false);
                    return true;
                default:
                    return false;
            }
        }

        XElement? Column(int field, List<XElement> conditions, bool and)
        {
            var parts = conditions.Select(c => (Operator: (string?)c.Attribute(OdsNs.XTable + "operator") ?? "=", Value: (string?)c.Attribute(OdsNs.XTable + "value") ?? "",
                Items: c.Elements(OdsNs.XTable + "filter-set-item").Select(i => (string?)i.Attribute(OdsNs.XTable + "value") ?? "").ToList())).ToList();
            XElement of;
            if (parts is [{ Operator: "top values" or "bottom values" or "top percent" or "bottom percent" } ranked])
            {
                of = new XElement(main + "top10", ranked.Operator.StartsWith("bottom", StringComparison.Ordinal) ? new XAttribute("top", "0") : null,
                    ranked.Operator.EndsWith("percent", StringComparison.Ordinal) ? new XAttribute("percent", "1") : null, new XAttribute("val", ranked.Value));
            }
            else if (!and && parts.All(p => p.Operator is "=" or "empty"))
            {
                var values = parts.Where(p => p.Operator == "=").SelectMany(p => p.Items.Count > 0 ? p.Items : [p.Value]).Distinct().ToList();
                var blanks = values.Remove("") | parts.Exists(p => p.Operator == "empty");
                if (field < range.Columns && FilterColumns.OfDays(sheet, range, field, values, blanks) is { } days)
                    return FilterColumns.Make(sheet, range, field, days);
                of = new XElement(main + "filters", blanks ? new XAttribute("blank", "1") : null, values.Select(v => new XElement(main + "filter", new XAttribute("val", v))));
            }
            else
            {
                var custom = parts.Select(p => p.Operator switch
                {
                    "=" => ((string?)null, OdsPatterns.Literal(p.Value)),
                    "!=" or "<>" => ("notEqual", OdsPatterns.Literal(p.Value)),
                    "match" => OdsPatterns.Pattern(p.Value, wholeCells) is { } pattern ? (null, pattern) : ("", ""),
                    "!match" => OdsPatterns.Pattern(p.Value, wholeCells) is { } pattern ? ("notEqual", pattern) : ("", ""),
                    ">" => ("greaterThan", p.Value),
                    ">=" => ("greaterThanOrEqual", p.Value),
                    "<" => ("lessThan", p.Value),
                    "<=" => ("lessThanOrEqual", p.Value),
                    // The standard's words and LibreOffice's own (measured), which reads the standard's as a comparison with the text as it is.
                    "begins" or "begins-with" => (null, OdsPatterns.Literal(p.Value) + "*"),
                    "ends" or "ends-with" => (null, "*" + OdsPatterns.Literal(p.Value)),
                    "contains" => (null, "*" + OdsPatterns.Literal(p.Value) + "*"),
                    "!begins" or "does-not-begin-with" => ("notEqual", OdsPatterns.Literal(p.Value) + "*"),
                    "!ends" or "does-not-end-with" => ("notEqual", "*" + OdsPatterns.Literal(p.Value)),
                    "!contains" or "does-not-contain" => ("notEqual", "*" + OdsPatterns.Literal(p.Value) + "*"),
                    "!empty" => ("notEqual", " "),
                    "empty" => (null, " "),
                    _ => ("", ""),
                }).ToList();
                if (custom.Count > 2 || custom.Exists(c => c.Item1 is ""))
                    return null;
                of = new XElement(main + "customFilters", and ? new XAttribute("and", "1") : null,
                    custom.Select(c => new XElement(main + "customFilter", c.Item1 == null ? null : new XAttribute("operator", c.Item1), new XAttribute("val", c.Item2))));
            }
            return new XElement(main + "filterColumn", new XAttribute("colId", field), of);
        }
    }

    static int? Whole(string? text) => int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) && value >= 0 ? value : null;

    /// <summary>The addresses of an attribute that lists some ("Sheet1.A1:Sheet1.B9 $'My sheet'.C1"), each with its sheet.</summary>
    internal static List<(string Sheet, RangeRef Range)> Addresses(string? text)
    {
        var list = new List<(string, RangeRef)>();
        if (text == null)
            return list;
        var (begin, quoted) = (0, false);
        for (var i = 0; i <= text.Length; i++)
        {
            if (i < text.Length && text[i] == '\'')
                quoted = !quoted;
            if (i < text.Length && (quoted || text[i] != ' '))
                continue;
            if (i > begin && OdsReferences.Address(text[begin..i]) is var (sheet, area) && RangeRef.TryParse(area.Replace("$", "", StringComparison.Ordinal), out var range))
                list.Add((sheet, range));
            begin = i + 1;
        }
        return list;
    }
}

/// <summary>A range of the document that is a database: by its name, with its filter, whether it has headers and totals, and how it was sorted.</summary>
sealed record OdsRange(string Name, string Sheet, string Range, bool Buttons, bool Headed, bool Footed, XElement? Filter, XElement? Sort);
