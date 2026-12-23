using System.Globalization;
using System.Xml;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Styles;

/// <summary>What a sheet's conditional formats make of the text of one cell.</summary>
/// <param name="Format">The number format of the first rule that holds and has one; null where the cell keeps its own.</param>
/// <param name="Hidden">A data bar or an icon set stands in place of the number.</param>
/// <param name="Unsure">A rule that could change the answer has a formula the engine does not work out.</param>
readonly record struct ConditionEffect(NumberFormat? Format, bool Hidden, bool Unsure);

/// <summary>
/// A sheet's conditional formats as far as they change the text a cell shows: a rule's own number format, and the
/// data bars and icon sets that show without the value. The rules are tried in the order of their priority; the first
/// that holds and has a number format gives it, a rule that holds and stops ends the search, and a bar or an icon set
/// without its value empties a number's text whatever the rules before it gave.
/// Rules that compare the cell with constants or with single cells, the highest and lowest values, those above and
/// below the average, duplicates and the usual rules for texts, blanks and errors are decided here; a rule with any
/// other formula is not, and what it would change is reported as unsure.
/// Measured from Excel 16.
/// </summary>
sealed class ConditionalFormats
{
    enum Kind
    {
        CellIs, Top, Average, Duplicate, Unique, Contains, NotContains, Begins, Ends, Blank, NotBlank, Error, NotError,
        /// <summary>A data bar, an icon set or a color scale: it holds for every number.</summary>
        Shape,
        /// <summary>A formula the engine does not work out.</summary>
        Formula,
    }

    enum Truth { No, Yes, Unknown }

    enum OperandKind { Number, Text, Logical, Cell, Unknown }

    /// <summary>What a rule compares the cell with: a constant, or a cell that moves with the cell the rule is asked for unless its row or column is fixed.</summary>
    readonly record struct Operand(OperandKind Kind, double Number = 0, string Text = "", int Row = 0, int Column = 0, bool RowFixed = false, bool ColumnFixed = false);

    sealed class Rule
    {
        public RangeRef[] Ranges = [];
        /// <summary>The cell the rule's formulas are written for: the first row and the first column of all its ranges.</summary>
        public int Row, Column;
        public int Priority, Order;
        public bool Stop;
        public Kind Kind;
        public string Operator = "";
        public Operand[] Operands = [];
        public string Text = "";
        public int Count;
        public int Rank = 10;
        public bool Percent, Bottom, Above = true, Equal;
        public int Deviations;
        public bool Hides;
        public NumberFormat? Format;
        public int FormatId = -1;
        public List<string> Formulas = [];
        public Figures? Figures;
        /// <summary>For a rule of a pivot table that takes the items of its rows or columns by themselves: which cells those are, and the rule for each lot of them.</summary>
        public Pivot.ConditionGroups? Groups;
        public readonly Dictionary<CellRef, Rule> Parts = [];

        public bool HasFormat => Format != null || FormatId >= 0;

        public bool Covers(int row, int column)
        {
            foreach (var range in Ranges)
            {
                if (range.Contains(row, column))
                    return true;
            }
            return false;
        }
    }

    /// <summary>What a rule knows about all the cells of its ranges together.</summary>
    sealed class Figures
    {
        /// <summary>The numbers, the smallest first.</summary>
        public double[] Sorted = [];
        public double Mean, Deviation;
        public bool HasError;
        /// <summary>How often a number stands in the ranges, as a number or as a text that reads as one.</summary>
        public Dictionary<double, int> Numbers = [];
        public Dictionary<string, int> Texts = new(StringComparer.OrdinalIgnoreCase);
        public int True, False;
        public bool HasEmpty;
    }

    readonly Worksheet sheet;
    readonly List<Rule> rules = [];

    ConditionalFormats(Worksheet sheet) => this.sheet = sheet;

    /// <summary>No rule of the sheet changes a text.</summary>
    public bool IsEmpty => rules.Count == 0;

    /// <summary>Reads the rules from the sheet's markup: its conditional formats and those of its extensions.</summary>
    public static ConditionalFormats Read(Worksheet sheet)
    {
        var formats = new ConditionalFormats(sheet);
        var order = 0;
        foreach (var section in sheet.Sections)
        {
            if (section.Markup == null || section.Name is not ("conditionalFormatting" or "extLst") || !section.Markup.Contains("cfRule", StringComparison.Ordinal))
                continue;
            try
            {
                using var reader = XmlReader.Create(new StringReader(section.Markup), XmlOut.Fragment);
                while (reader.Read())
                {
                    if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "conditionalFormatting")
                        formats.ReadFormat(reader, ref order);
                }
            }
            catch (XmlException)
            {
            }
        }
        // Rules that only stop are of interest where another one changes a text.
        if (!formats.rules.Exists(rule => rule.HasFormat || rule.Hides))
            formats.rules.Clear();
        formats.rules.Sort((a, b) => a.Priority != b.Priority ? a.Priority.CompareTo(b.Priority) : a.Order.CompareTo(b.Order));
        return formats;
    }

    /// <summary>Forgets what was worked out from the sheet's values: they have changed.</summary>
    public void Forget()
    {
        foreach (var rule in rules)
        {
            rule.Figures = null;
            rule.Parts.Clear();
        }
    }

    void ReadFormat(XmlReader reader, ref int order)
    {
        var first = rules.Count;
        var cells = reader.GetAttribute("sqref");
        var pivot = Flag(reader.GetAttribute("pivot"));
        if (!reader.IsEmptyElement)
        {
            var depth = reader.Depth;
            while (reader.Read() && reader.Depth > depth)
            {
                if (reader.NodeType != XmlNodeType.Element || reader.Depth != depth + 1)
                    continue;
                if (reader.LocalName == "cfRule")
                    rules.Add(ReadRule(reader, order++));
                else if (reader.LocalName == "sqref")
                    cells = Content(reader);
            }
        }
        RangeRef[] ranges = cells != null && RangeRef.TryParseList(cells, out var list) ? [.. list] : [];
        if (ranges.Length == 0)
        {
            rules.RemoveRange(first, rules.Count - first);
            return;
        }
        var (row, column) = (int.MaxValue, int.MaxValue);
        foreach (var range in ranges)
            (row, column) = (Math.Min(row, range.Row), Math.Min(column, range.Column));
        for (var i = rules.Count - 1; i >= first; i--)
        {
            var rule = rules[i];
            if (!rule.HasFormat && !rule.Hides && !rule.Stop)
            {
                rules.RemoveAt(i);
                continue;
            }
            (rule.Ranges, rule.Row, rule.Column) = (ranges, row, column);
            if (pivot && rule.Kind is Kind.Top or Kind.Average)
                rule.Groups = Pivot.PivotConditions.GroupsOf(sheet, rule.Priority);
            Settle(rule);
        }
    }

    Rule ReadRule(XmlReader reader, int order)
    {
        var rule = new Rule { Order = order, Priority = Whole(reader.GetAttribute("priority")) ?? int.MaxValue, Stop = Flag(reader.GetAttribute("stopIfTrue")) };
        rule.Operator = reader.GetAttribute("operator") ?? "";
        rule.Rank = Whole(reader.GetAttribute("rank")) ?? 10;
        rule.Percent = Flag(reader.GetAttribute("percent"));
        rule.Bottom = Flag(reader.GetAttribute("bottom"));
        rule.Above = reader.GetAttribute("aboveAverage") is not ("0" or "false");
        rule.Equal = Flag(reader.GetAttribute("equalAverage"));
        rule.Deviations = Whole(reader.GetAttribute("stdDev")) ?? 0;
        rule.Kind = reader.GetAttribute("type") switch
        {
            "cellIs" => Kind.CellIs,
            "top10" => Kind.Top,
            "aboveAverage" => Kind.Average,
            "duplicateValues" => Kind.Duplicate,
            "uniqueValues" => Kind.Unique,
            "dataBar" or "iconSet" or "colorScale" => Kind.Shape,
            _ => Kind.Formula,
        };
        var styles = sheet.Workbook.Styles;
        string? code = null;
        if (Whole(reader.GetAttribute("dxfId")) is { } index && index >= 0 && index < styles.DifferentialFormats.Count)
            (code, rule.FormatId) = (styles.DifferentialFormats[index].NumberFormatCode, styles.DifferentialFormats[index].NumberFormatId);
        if (!reader.IsEmptyElement)
        {
            var depth = reader.Depth;
            var child = "";
            while (reader.Read() && reader.Depth > depth)
            {
                if (reader.NodeType != XmlNodeType.Element)
                    continue;
                if (reader.Depth == depth + 1)
                {
                    child = reader.LocalName;
                    if (child is "formula" or "f")
                        rule.Formulas.Add(Content(reader));
                    else if (child is "dataBar" or "iconSet")
                        rule.Hides = reader.GetAttribute("showValue") is "0" or "false";
                }
                else if (reader.Depth == depth + 2 && child == "dxf" && reader.LocalName == "numFmt")
                {
                    // A rule of the extensions has its format with it.
                    (code, rule.FormatId) = (reader.GetAttribute("formatCode"), Whole(reader.GetAttribute("numFmtId")) ?? -1);
                }
            }
        }
        // A differential format's number format is its code, whatever its number says.
        if (code != null)
            (rule.Format, rule.FormatId) = (NumberFormat.TryParse(code, out var format) ? format : null, -1);
        return rule;
    }

    /// <summary>Once a rule's ranges are known: what its formulas compare with, or which of the usual rules its formula is.</summary>
    void Settle(Rule rule)
    {
        if (rule.Kind == Kind.CellIs)
        {
            var needed = rule.Operator is "between" or "notBetween" ? 2 : 1;
            rule.Operands = rule.Formulas.Count >= needed ? [.. rule.Formulas.Take(needed).Select(ReadOperand)] : [];
            if (rule.Operands.Length < needed || Array.Exists(rule.Operands, o => o.Kind == OperandKind.Unknown)
                || rule.Operator is not ("lessThan" or "lessThanOrEqual" or "equal" or "notEqual" or "greaterThanOrEqual" or "greaterThan" or "between" or "notBetween"))
                rule.Kind = Kind.Formula;
        }
        else if (rule.Kind == Kind.Formula && rule.Formulas.Count > 0)
            Recognize(rule, rule.Formulas[0].Trim());
    }

    /// <summary>
    /// Excel decides the rules for texts, blanks and errors by their formula, not by their name: the formulas it
    /// writes for them itself are recognized, for the cell the rule is written for.
    /// </summary>
    static void Recognize(Rule rule, string formula)
    {
        var cell = new CellRef(rule.Row, rule.Column).ToString();
        if (formula == $"ISERROR({cell})")
            rule.Kind = Kind.Error;
        else if (formula == $"NOT(ISERROR({cell}))")
            rule.Kind = Kind.NotError;
        else if (formula == $"LEN(TRIM({cell}))=0")
            rule.Kind = Kind.Blank;
        else if (formula == $"LEN(TRIM({cell}))>0")
            rule.Kind = Kind.NotBlank;
        else if (Between(formula, "NOT(ISERROR(SEARCH(", $",{cell})))") is { } found && Literal(found) is { } contained)
            (rule.Kind, rule.Text) = (Kind.Contains, contained);
        else if (Between(formula, "ISERROR(SEARCH(", $",{cell}))") is { } missed && Literal(missed) is { } absent)
            (rule.Kind, rule.Text) = (Kind.NotContains, absent);
        else if (Side(formula, $"LEFT({cell},") is var (count, start))
            (rule.Kind, rule.Text, rule.Count) = (Kind.Begins, start, count);
        else if (Side(formula, $"RIGHT({cell},") is var (last, end))
            (rule.Kind, rule.Text, rule.Count) = (Kind.Ends, end, last);

        static string? Between(string text, string before, string after) =>
            text.Length >= before.Length + after.Length && text.StartsWith(before, StringComparison.Ordinal) && text.EndsWith(after, StringComparison.Ordinal)
                ? text[before.Length..^after.Length] : null;

        // LEFT(A1,3)="abc": the count and the text.
        static (int Count, string Text)? Side(string text, string before)
        {
            if (!text.StartsWith(before, StringComparison.Ordinal))
                return null;
            var close = text.IndexOf(")=", before.Length, StringComparison.Ordinal);
            if (close < 0 || !int.TryParse(text.AsSpan(before.Length, close - before.Length), NumberStyles.None, CultureInfo.InvariantCulture, out var count))
                return null;
            return Literal(text[(close + 2)..]) is { } literal ? (count, literal) : null;
        }
    }

    /// <summary>A text as a formula writes it, "a ""b""", without its quotes; null for anything else.</summary>
    static string? Literal(string text)
    {
        if (text.Length < 2 || text[0] != '"' || text[^1] != '"')
            return null;
        var inner = text[1..^1];
        for (var i = 0; i < inner.Length; i++)
        {
            if (inner[i] != '"')
                continue;
            if (i + 1 >= inner.Length || inner[i + 1] != '"')
                return null;
            i++;
        }
        return inner.Replace("\"\"", "\"", StringComparison.Ordinal);
    }

    static Operand ReadOperand(string formula)
    {
        var text = formula.Trim();
        if (text.Length == 0)
            return new Operand(OperandKind.Unknown);
        if (Literal(text) is { } literal)
            return new Operand(OperandKind.Text, Text: literal);
        if (text.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || text.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
            return new Operand(OperandKind.Logical, text.Length == 4 ? 1 : 0);
        if (char.IsAsciiDigit(text[0]) || text[0] is '.' or '-' or '+')
        {
            var percent = text[^1] == '%';
            return double.TryParse(percent ? text.AsSpan(0, text.Length - 1) : text, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint | NumberStyles.AllowExponent,
                       CultureInfo.InvariantCulture, out var number) && double.IsFinite(number)
                ? new Operand(OperandKind.Number, percent ? number / 100 : number)
                : new Operand(OperandKind.Unknown);
        }
        // A single cell of the sheet: $B$3, B3, $B3, B$3.
        var at = 0;
        var columnFixed = text[at] == '$';
        if (columnFixed)
            at++;
        var letters = at;
        while (at < text.Length && char.IsAsciiLetter(text[at]))
            at++;
        var name = text[letters..at];
        var rowFixed = at < text.Length && text[at] == '$';
        if (rowFixed)
            at++;
        if (name.Length is 0 or > 3 || at >= text.Length || !CellRef.TryParse(name + text[at..], out var cell))
            return new Operand(OperandKind.Unknown);
        return new Operand(OperandKind.Cell, Row: cell.Row, Column: cell.Column, RowFixed: rowFixed, ColumnFixed: columnFixed);
    }

    static string Content(XmlReader reader)
    {
        if (reader.IsEmptyElement)
            return "";
        var depth = reader.Depth;
        var text = "";
        while (reader.Read() && reader.Depth > depth)
        {
            if (reader.NodeType is XmlNodeType.Text or XmlNodeType.CDATA or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace)
                text += reader.Value;
        }
        return text;
    }

    static int? Whole(string? text) => int.TryParse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var value) ? value : null;

    static bool Flag(string? text) => text is "1" or "true" or "on";

    /// <summary>What the rules make of a cell's text; the value is the cell's, a number, a text or a logical value.</summary>
    public ConditionEffect At(int row, int column, in CellValue value)
    {
        if (value.Kind is not (ValueKind.Number or ValueKind.Text or ValueKind.Logical))
            return default;
        NumberFormat? format = null;
        var (hidden, unsure, stopped) = (false, false, false);
        foreach (var rule in rules)
        {
            if (!rule.Covers(row, column))
                continue;
            var truth = Holds(rule, row, column, value);
            if (truth == Truth.No)
                continue;
            if (truth == Truth.Unknown)
            {
                // A rule that cannot be decided may have given its format, or have stopped the rules after it.
                unsure |= rule.HasFormat && format == null;
                stopped |= rule.Stop;
                continue;
            }
            if (rule.Hides && !hidden)
                (hidden, unsure) = (true, unsure || stopped);
            if (rule.HasFormat && format == null)
            {
                format = rule.Format ?? sheet.Workbook.Styles.Format(rule.FormatId, sheet.Workbook.Culture);
                unsure |= stopped;
            }
            if (rule.Stop)
                break;
        }
        return new ConditionEffect(format, hidden, unsure);
    }

    Truth Holds(Rule rule, int row, int column, in CellValue value)
    {
        var culture = sheet.Workbook.Culture;
        switch (rule.Kind)
        {
            case Kind.Shape:
                return value.Kind == ValueKind.Number ? Truth.Yes : Truth.No;
            case Kind.Formula:
                return Truth.Unknown;
            case Kind.CellIs:
                return Compares(rule, row, column, value);
            case Kind.Top:
                {
                    if (value.Kind != ValueKind.Number)
                        return Truth.No;
                    var sorted = FiguresOf(rule, row, column).Sorted;
                    if (sorted.Length == 0)
                        return Truth.No;
                    // So many of the values, or so many percent of them, rounded down, one at least; values equal to the last one count too.
                    var count = (int)Math.Clamp(rule.Percent ? (long)sorted.Length * rule.Rank / 100 : rule.Rank, 1, sorted.Length);
                    return rule.Bottom ? Yes(value.Number <= sorted[count - 1]) : Yes(value.Number >= sorted[^count]);
                }
            case Kind.Average:
                {
                    if (value.Kind != ValueKind.Number)
                        return Truth.No;
                    var figures = FiguresOf(rule, row, column);
                    if (figures.Sorted.Length == 0)
                        return Truth.No;
                    if (rule.Deviations > 0)
                    {
                        // The deviation is that of the whole population; an error among the cells leaves the rule without one.
                        if (figures.HasError)
                            return Truth.No;
                        var edge = rule.Above ? figures.Mean + rule.Deviations * figures.Deviation : figures.Mean - rule.Deviations * figures.Deviation;
                        var beyond = Order(value.Number, edge);
                        return Yes(rule.Above ? beyond > 0 : beyond < 0);
                    }
                    var order = Order(value.Number, figures.Mean);
                    return Yes(order == 0 ? rule.Equal : rule.Above ? order > 0 : order < 0);
                }
            case Kind.Duplicate:
                return Yes(Occurrences(FiguresOf(rule), value) > 1);
            case Kind.Unique:
                return Yes(Occurrences(FiguresOf(rule), value) == 1);
            case Kind.Contains:
                return Yes(Like("*" + rule.Text + "*", Shown(value, culture)));
            case Kind.NotContains:
                return Yes(!Like("*" + rule.Text + "*", Shown(value, culture)));
            case Kind.Begins:
                {
                    var text = Shown(value, culture);
                    return Yes(culture.Same(text[..Math.Min(rule.Count, text.Length)], rule.Text));
                }
            case Kind.Ends:
                {
                    var text = Shown(value, culture);
                    return Yes(culture.Same(text[Math.Max(0, text.Length - rule.Count)..], rule.Text));
                }
            case Kind.Blank:
                return Yes(value.Kind == ValueKind.Text && value.Text.AsSpan().Trim(' ').Length == 0);
            case Kind.NotBlank:
                return Yes(value.Kind != ValueKind.Text || value.Text.AsSpan().Trim(' ').Length > 0);
            case Kind.Error:
                return Truth.No;
            case Kind.NotError:
                return Truth.Yes;
            default:
                return Truth.Unknown;
        }

        static Truth Yes(bool holds) => holds ? Truth.Yes : Truth.No;
    }

    /// <summary>A value as a formula for texts reads it: a number written out, a logical value by its word.</summary>
    static string Shown(in CellValue value, Culture culture) => value.Kind switch
    {
        ValueKind.Number => culture.General(value.Number),
        ValueKind.Logical => culture.Logical(value.Logical),
        _ => value.Text,
    };

    Truth Compares(Rule rule, int row, int column, in CellValue value)
    {
        Span<CellValue> operands = [default, default];
        for (var i = 0; i < rule.Operands.Length; i++)
        {
            var operand = rule.Operands[i];
            switch (operand.Kind)
            {
                case OperandKind.Number:
                    operands[i] = operand.Number;
                    break;
                case OperandKind.Text:
                    operands[i] = operand.Text;
                    break;
                case OperandKind.Logical:
                    operands[i] = operand.Number != 0;
                    break;
                default:
                    {
                        var (r, c) = (operand.RowFixed ? operand.Row : operand.Row + row - rule.Row, operand.ColumnFixed ? operand.Column : operand.Column + column - rule.Column);
                        if (r < 0 || r >= Grid.Rows || c < 0 || c >= Grid.Columns)
                            return Truth.Unknown;
                        var other = sheet[r, c];
                        // A comparison with an error is none; an empty cell compares as zero, the value of a formula that is that cell.
                        if (other.IsError)
                            return Truth.No;
                        operands[i] = other.IsEmpty ? 0 : other;
                        break;
                    }
            }
        }
        var culture = sheet.Workbook.Culture;
        var first = Order(value, operands[0], culture);
        switch (rule.Operator)
        {
            case "lessThan":
                return first < 0 ? Truth.Yes : Truth.No;
            case "lessThanOrEqual":
                return first <= 0 ? Truth.Yes : Truth.No;
            case "equal":
                return first == 0 ? Truth.Yes : Truth.No;
            case "notEqual":
                return first != 0 ? Truth.Yes : Truth.No;
            case "greaterThanOrEqual":
                return first >= 0 ? Truth.Yes : Truth.No;
            case "greaterThan":
                return first > 0 ? Truth.Yes : Truth.No;
            default:
                {
                    // Between the two, whichever is the lower one.
                    var second = Order(value, operands[1], culture);
                    var between = first == 0 || second == 0 || first > 0 != second > 0;
                    return between == (rule.Operator == "between") ? Truth.Yes : Truth.No;
                }
        }
    }

    /// <summary>The order of two values as a comparison finds it: numbers before texts before logical values.</summary>
    static int Order(in CellValue a, in CellValue b, Culture culture)
    {
        var (first, second) = (Rank(a.Kind), Rank(b.Kind));
        if (first != second)
            return first.CompareTo(second);
        return a.Kind switch
        {
            ValueKind.Number => Order(a.Number, b.Number),
            ValueKind.Text => culture.Same(a.Text, b.Text) ? 0 : culture.Compare(a.Text, b.Text) is var order and not 0 ? order : string.CompareOrdinal(a.Text, b.Text),
            _ => a.Logical.CompareTo(b.Logical),
        };

        static int Rank(ValueKind kind) => kind switch { ValueKind.Number => 0, ValueKind.Text => 1, _ => 2 };
    }

    /// <summary>The order of two numbers as Excel compares them: by their first fifteen digits.</summary>
    static int Order(double x, double y)
    {
        if (x == y)
            return 0;
        var larger = Math.Max(Math.Abs(x), Math.Abs(y));
        if (Math.Abs(x - y) > larger * 1e-14 || !double.IsFinite(larger))
            return x < y ? -1 : 1;
        return Fifteen(x).CompareTo(Fifteen(y));
    }

    static double Fifteen(double value)
    {
        if (value == 0 || !double.IsFinite(value))
            return value;
        Span<char> digits = stackalloc char[32];
        value.TryFormat(digits, out var written, "E14", CultureInfo.InvariantCulture);
        return double.Parse(digits[..written], NumberStyles.Float, CultureInfo.InvariantCulture);
    }

    /// <summary>
    /// How many cells of the rule's ranges count as the same as a value, the way COUNTIF counts: a number and a text
    /// that reads as that number are the same, texts are compared without regard to case and may be patterns (? and
    /// * stand for any characters), an empty text is the same as an empty cell, logical values only match their like.
    /// </summary>
    int Occurrences(Figures figures, in CellValue value)
    {
        switch (value.Kind)
        {
            case ValueKind.Number:
                return figures.Numbers.GetValueOrDefault(Fifteen(value.Number));
            case ValueKind.Logical:
                return value.Logical ? figures.True : figures.False;
            default:
                {
                    var text = value.Text;
                    if (text.Length == 0)
                        return figures.Texts.GetValueOrDefault("") + (figures.HasEmpty ? 1 : 0);
                    if (Reads(text, out var number))
                        return figures.Numbers.GetValueOrDefault(Fifteen(number));
                    if (text.AsSpan().IndexOfAny('*', '?', '~') < 0)
                        return figures.Texts.GetValueOrDefault(text);
                    var count = 0;
                    foreach (var (other, times) in figures.Texts)
                    {
                        if (Like(text, other))
                            count += times;
                    }
                    return count;
                }
        }
    }

    bool Reads(string text, out double number) => sheet.Workbook.Culture.TryParseNumber(text, sheet.Workbook.Date1904, DateTime.Now.Year, out number);

    /// <summary>What a rule knows about the cells it compares a cell with.</summary>
    Figures FiguresOf(Rule rule, int row, int column)
    {
        if (rule.Groups?.Of(row, column) is not { } cells)
            return FiguresOf(rule);
        if (!rule.Parts.TryGetValue(cells.First, out var part))
            rule.Parts[cells.First] = part = new Rule { Kind = rule.Kind, Ranges = [.. rule.Ranges.Select(r => r.Intersect(cells)).OfType<RangeRef>()] };
        var figures = FiguresOf(part);
        // An average is taken only of items that all have a number: of six reps one without a value in a region leaves the
        // whole region unmarked (measured: p4, "the average of the fields for columns, shown"), while the highest ones
        // are found among those that have one.
        return part.Kind == Kind.Average && figures.Sorted.Length < part.Ranges.Sum(r => r.Rows * r.Columns) ? NoFigures : figures;
    }

    static readonly Figures NoFigures = new();

    Figures FiguresOf(Rule rule)
    {
        if (rule.Figures is { } known)
            return known;
        var figures = new Figures();
        var numbers = new List<double>();
        long cells = 0, filled = 0;
        var counts = rule.Kind is Kind.Duplicate or Kind.Unique;
        foreach (var range in rule.Ranges)
        {
            cells += range.Count;
            for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
            {
                if (sheet.Cells.Row(r) is not { } row)
                    continue;
                var at = row.Find(range.Column);
                for (var i = at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
                {
                    ref readonly var cell = ref row.Cells[i];
                    if (cell.Kind == ValueKind.Empty)
                        continue;
                    filled++;
                    switch (cell.Kind)
                    {
                        case ValueKind.Number:
                            numbers.Add(cell.Number);
                            if (counts)
                                Count(figures.Numbers, Fifteen(cell.Number));
                            break;
                        case ValueKind.Error:
                            figures.HasError = true;
                            break;
                        case ValueKind.Logical when counts:
                            if (cell.Number != 0)
                                figures.True++;
                            else
                                figures.False++;
                            break;
                        case ValueKind.Text when counts:
                            {
                                var text = cell.Value.Text;
                                if (text.Length > 0 && Reads(text, out var number))
                                    Count(figures.Numbers, Fifteen(number));
                                else
                                    Count(figures.Texts, text);
                                break;
                            }
                    }
                }
            }
        }
        figures.HasEmpty = cells > filled;
        numbers.Sort();
        figures.Sorted = [.. numbers];
        if (numbers.Count > 0)
        {
            double sum = 0, squares = 0;
            foreach (var number in numbers)
                sum += number;
            figures.Mean = sum / numbers.Count;
            foreach (var number in numbers)
                squares += (number - figures.Mean) * (number - figures.Mean);
            figures.Deviation = Math.Sqrt(squares / numbers.Count);
        }
        return rule.Figures = figures;

        static void Count<T>(Dictionary<T, int> counts, T key) where T : notnull => counts[key] = counts.GetValueOrDefault(key) + 1;
    }

    /// <summary>
    /// Whether a text is what a pattern describes, without regard to case: ? stands for one character, * for any
    /// number of them, and a tilde before one of the two (or itself) for that character.
    /// </summary>
    static bool Like(ReadOnlySpan<char> pattern, ReadOnlySpan<char> text)
    {
        var (p, t, star, mark) = (0, 0, -1, 0);
        while (t < text.Length)
        {
            if (p < pattern.Length && pattern[p] == '*')
            {
                (star, mark) = (p++, t);
                continue;
            }
            if (p < pattern.Length)
            {
                var literal = pattern[p] == '~' && p + 1 < pattern.Length && pattern[p + 1] is '*' or '?' or '~';
                var expected = literal ? pattern[p + 1] : pattern[p];
                if (!literal && expected == '?' || char.ToUpperInvariant(expected) == char.ToUpperInvariant(text[t]))
                {
                    p += literal ? 2 : 1;
                    t++;
                    continue;
                }
            }
            if (star < 0)
                return false;
            (p, t) = (star + 1, ++mark);
        }
        while (p < pattern.Length && pattern[p] == '*')
            p++;
        return p == pattern.Length;
    }
}
