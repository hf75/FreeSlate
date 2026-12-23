using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

// Rules for what cells may be given (Data Validation).
public sealed partial class Worksheet
{
    const string ValidationExtension = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}";

    static readonly string[] ValidationNames = ["none", "whole", "decimal", "list", "date", "time", "textLength", "custom"];
    internal static readonly string[] OperatorNames = ["between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];
    static readonly string[] ErrorStyles = ["stop", "warning", "information"];

    /// <summary>The rules for what cells may be given.</summary>
    public IReadOnlyList<SheetValidation> Validations
    {
        get
        {
            var list = new List<SheetValidation>();
            foreach (var (element, ranges) in ValidationElements())
                list.Add(new SheetValidation(ranges, ReadValidation(element)));
            return list;
        }
    }

    /// <summary>The rule for what a cell may be given; null where it may be given anything.</summary>
    public DataValidation? Validation(int row, int column)
    {
        Check(row, column);
        foreach (var (element, ranges) in ValidationElements())
        {
            if (ranges.Exists(r => r.Contains(row, column)))
                return ReadValidation(element);
        }
        return null;
    }

    IEnumerable<(XElement Element, List<RangeRef> Ranges)> ValidationElements()
    {
        Load();
        foreach (var section in Sections)
        {
            if (section.Markup == null || section.Name is not ("dataValidations" or "extLst") || !section.Markup.Contains("dataValidation", StringComparison.Ordinal) || SheetMarkup.Parse(section.Markup) is not { } element)
                continue;
            foreach (var one in element.Descendants().Where(e => e.Name.LocalName == "dataValidation"))
            {
                var cells = (string?)one.Attribute("sqref") ?? one.Elements().FirstOrDefault(e => e.Name.LocalName == "sqref")?.Value;
                if (cells != null && RangeRef.TryParseList(cells, out var ranges) && ranges.Count > 0)
                    yield return (one, ranges);
            }
        }
    }

    static DataValidation ReadValidation(XElement element)
    {
        string? Child(string name) => element.Elements().FirstOrDefault(e => e.Name.LocalName == name)?.Value.Trim() is { Length: > 0 } text ? text : null;
        string? Text(string name) => (string?)element.Attribute(name) is { Length: > 0 } text ? text : null;
        var first = Child("formula1");
        // A list too long for a formula's text is written in pieces.
        if (first != null && first.StartsWith("_xlfn._LONGTEXT(", StringComparison.Ordinal) && FormulaParser.TryParse(first, 0, 0) != null)
            first = "\"" + string.Concat(first["_xlfn._LONGTEXT(".Length..^1].Split("\",\"").Select(p => p.Trim('"'))) + "\"";
        return new DataValidation
        {
            Kind = (ValidationKind)Math.Max(0, Array.IndexOf(ValidationNames, (string?)element.Attribute("type") ?? "none")),
            Operator = (ComparisonOperator)Math.Max(0, Array.IndexOf(OperatorNames, (string?)element.Attribute("operator") ?? "between")),
            Style = (ValidationStyle)Math.Max(0, Array.IndexOf(ErrorStyles, (string?)element.Attribute("errorStyle") ?? "stop")),
            First = first, Second = Child("formula2"),
            IgnoreBlank = SheetSections.Flag(element, "allowBlank", false), DropDown = !SheetSections.Flag(element, "showDropDown", false),
            ShowError = SheetSections.Flag(element, "showErrorMessage", false), ShowPrompt = SheetSections.Flag(element, "showInputMessage", false),
            ErrorTitle = Text("errorTitle"), ErrorMessage = Text("error"), PromptTitle = Text("promptTitle"), PromptMessage = Text("prompt"),
        };
    }

    /// <summary>
    /// Gives cells a rule for what they may be given, in place of any they had. As in Excel (measured) a rule alike one
    /// of the sheet is that rule for more cells, and Excel refuses a list without an entry and a lowest value above the
    /// highest. What the cells hold already is not looked at (<see cref="Accepts"/> tells whether it would be allowed).
    /// </summary>
    public void SetValidation(RangeRef range, DataValidation rule) => SetValidation([range], rule);

    /// <summary>
    /// Gives cells a rule for what they may be given, those of one range ("A1:B9") or of several ("A1:A9,C1:C9"): the
    /// rule's formulas are written for the first cell of the block that holds them.
    /// </summary>
    public void SetValidation(string ranges, DataValidation rule) => SetValidation(Ranges(ranges), rule);

    internal void SetValidation(IReadOnlyList<RangeRef> ranges, DataValidation rule, bool cut = true)
    {
        ArgumentNullException.ThrowIfNull(rule);
        foreach (var range in ranges)
            Checked(range);
        Unprotected();
        var at = new CellRef(ranges.Min(r => r.Row), ranges.Min(r => r.Column));
        if (rule.Fault() is { } fault)
            throw new ArgumentException(fault, nameof(rule));
        if (cut)
        {
            foreach (var range in ranges)
                CutValidations(range);
        }
        string[] formulas = [TypedFormula.Prefixed(Long(rule.First), at.Row, at.Column), TypedFormula.Prefixed(rule.Second ?? "", at.Row, at.Column)];
        var trees = formulas.Select(f => f.Length > 0 ? FormulaParser.TryParse(f, at.Row, at.Column) ?? throw new FormatException($"'{f}' is no formula.") : null).ToArray();
        // Cells of other sheets are named in the newer part of the sheet's markup.
        var beyond = trees.Any(t => t != null && Mentions.Of(t).Sheets.Any(s => s.Book != null || s.Last != null || !string.Equals(s.First, Name, StringComparison.OrdinalIgnoreCase)));
        if (beyond)
        {
            SheetSections.ChangeExtension(this, ValidationExtension, "dataValidations", list =>
            {
                var made = Element(list.Name.Namespace, rule, formulas, true);
                made.Add(new XElement(XName.Get("sqref", SheetSections.Xm), string.Join(' ', ranges.Select(r => r.ToMarkup()))));
                list.Add(made);
                list.SetAttributeValue("count", list.Elements().Count());
            });
            return;
        }
        RangeEditor.AddValidation(this, Element(MainNamespace, rule, formulas, false), ranges, formulas.Select(f => f.Length > 0 ? f : null).ToArray());
        MarkupChanged();
        Touch();

        // A text of more than 255 characters stands in pieces (measured).
        static string Long(string? formula)
        {
            if (formula == null || formula.Length <= 257 || formula[0] != '"')
                return formula ?? "";
            var text = formula[1..^1];
            var parts = new List<string>();
            for (var i = 0; i < text.Length; i += 255)
                parts.Add("\"" + text.Substring(i, Math.Min(255, text.Length - i)) + "\"");
            return "_xlfn._LONGTEXT(" + string.Join(",", parts) + ")";
        }

        static XElement Element(XNamespace space, DataValidation rule, string[] formulas, bool extended)
        {
            var element = new XElement(space + "dataValidation");
            void Set(string name, string? value) => element.SetAttributeValue(name, string.IsNullOrEmpty(value) ? null : value);
            Set("type", rule.Kind == ValidationKind.Any ? null : ValidationNames[(int)rule.Kind]);
            Set("errorStyle", rule.Style == ValidationStyle.Stop ? null : ErrorStyles[(int)rule.Style]);
            Set("operator", rule.Operator == ComparisonOperator.Between || rule.Kind is ValidationKind.Any or ValidationKind.List or ValidationKind.Custom ? null : OperatorNames[(int)rule.Operator]);
            Set("allowBlank", rule.IgnoreBlank ? "1" : null);
            Set("showDropDown", rule.DropDown || rule.Kind != ValidationKind.List ? null : "1");
            Set("showInputMessage", rule.ShowPrompt ? "1" : null);
            Set("showErrorMessage", rule.ShowError ? "1" : null);
            Set("errorTitle", rule.ErrorTitle);
            Set("error", rule.ErrorMessage);
            Set("promptTitle", rule.PromptTitle);
            Set("prompt", rule.PromptMessage);
            for (var i = 0; i < 2 && rule.Kind != ValidationKind.Any; i++)
            {
                if (formulas[i].Length > 0)
                    element.Add(new XElement(space + ("formula" + (i + 1).ToString(CultureInfo.InvariantCulture)), extended ? new XElement(XName.Get("f", SheetSections.Xm), formulas[i]) : formulas[i]));
            }
            return element;
        }
    }

    /// <summary>Takes the rules of cells away: they may be given anything.</summary>
    public void RemoveValidation(RangeRef range)
    {
        Checked(range);
        Unprotected();
        CutValidations(range);
        MarkupChanged();
        Touch();
    }

    public void RemoveValidation(string ranges)
    {
        foreach (var range in Ranges(ranges))
            RemoveValidation(range);
    }

    internal void CutValidations(RangeRef range)
    {
        var edit = new Overwrite(this, range);
        SheetMarkup.Rewrite(this, edit, new ReferenceRewriter(Workbook, edit), SheetMarkup.Kinds.Validations);
    }

    /// <summary>
    /// Whether a cell's rule allows it a value: what a program asks before it writes what a user entered. A rule whose
    /// formula cannot be worked out allows everything, as Excel lets such an entry pass.
    /// </summary>
    public bool Accepts(int row, int column, CellValue value)
    {
        Check(row, column);
        foreach (var (element, ranges) in ValidationElements())
        {
            if (ranges.Exists(r => r.Contains(row, column)))
                return Allows(ReadValidation(element), new CellRef(ranges.Min(r => r.Row), ranges.Min(r => r.Column)), row, column, value);
        }
        return true;
    }

    /// <summary>
    /// What the list offers that drops down at a cell with a validation of kind List: the entries of its text, or what
    /// the cells it names show, with the value each enters; null for a cell without such a list.
    /// </summary>
    public IReadOnlyList<(string Text, CellValue Value)>? Choices(int row, int column)
    {
        Check(row, column);
        foreach (var (element, ranges) in ValidationElements())
        {
            if (!ranges.Exists(r => r.Contains(row, column)))
                continue;
            var rule = ReadValidation(element);
            if (rule.Kind != ValidationKind.List || !rule.DropDown)
                return null;
            var culture = Workbook.Culture;
            if (rule.First is ['"', .., '"'])
                return [.. rule.First[1..^1].Replace("\"\"", "\"", StringComparison.Ordinal).Split(',').Select(item => item.Trim())
                    .Select(item => (item, culture.ReadEntry(item, Workbook.Date1904, (Workbook.Clock?.Invoke() ?? DateTime.Now).Year, true, out _)))];
            var origin = new CellRef(ranges.Min(r => r.Row), ranges.Min(r => r.Column));
            if (Named(rule.First, origin, row, column) is { } cells)
                return [.. cells.Cells().Select(c => (cells.Sheet.Text(c.Row, c.Column, 100), cells.Sheet[c.Row, c.Column]))];
            return Worked(rule.First, origin, row, column, this[row, column]) is { } values
                ? [.. values.Select(v => (v.Kind == ValueKind.Number ? culture.General(v.Number) : v.Kind == ValueKind.Logical ? culture.Logical(v.Logical) : v.Text, v))] : [];
        }
        return null;
    }

    /// <inheritdoc cref="Choices(int, int)"/>
    public IReadOnlyList<(string Text, CellValue Value)>? Choices(string cell)
    {
        var place = CellRef.Parse(cell);
        return Choices(place.Row, place.Column);
    }

    /// <summary>The cells a rule's formula names for a cell; null where it names none.</summary>
    NamedCells? Named(string? formula, CellRef origin, int row, int column)
    {
        if (string.IsNullOrWhiteSpace(formula) || FormulaParser.TryParse(formula, origin.Row, origin.Column) is not { } parts)
            return null;
        try
        {
            return Workbook.Calculator.Refer(parts, this, row, column) is { } cells ? new NamedCells(cells.Sheet, cells.Range) : null;
        }
        catch (Exception exception) when (exception is FormulaException or InvalidOperationException or NotSupportedException or ArgumentException)
        {
            return null;
        }
    }

    readonly record struct NamedCells(Worksheet Sheet, RangeRef Range)
    {
        /// <summary>The cells one after the other, those beyond the sheet's last left out.</summary>
        public IEnumerable<CellRef> Cells()
        {
            if (Sheet.UsedRange is not { } used || used.Intersect(Range) is not { } filled)
                yield break;
            for (var r = Range.Row; r <= filled.LastRow; r++)
            {
                for (var c = Range.Column; c <= filled.LastColumn; c++)
                    yield return new CellRef(r, c);
            }
        }
    }

    /// <summary>The sheet's rules with their cells, read once for many cells.</summary>
    internal sealed record RuleSet(List<(DataValidation Rule, List<RangeRef> Ranges, CellRef Origin)> Rules);

    internal RuleSet ReadRules() =>
        new([.. ValidationElements().Select(e => (ReadValidation(e.Element), e.Ranges, new CellRef(e.Ranges.Min(r => r.Row), e.Ranges.Min(r => r.Column))))]);

    /// <summary><see cref="Accepts"/> with rules read before.</summary>
    internal bool Passes(int row, int column, CellValue value, RuleSet rules)
    {
        foreach (var (rule, ranges, origin) in rules.Rules)
        {
            if (ranges.Exists(r => r.Contains(row, column)))
                return Allows(rule, origin, row, column, value);
        }
        return true;
    }

    bool Allows(DataValidation rule, CellRef origin, int row, int column, CellValue value)
    {
        if (rule.Kind == ValidationKind.Any)
            return true;
        if (value.IsEmpty || value.Kind == ValueKind.Text && value.Text.Length == 0)
            return rule.IgnoreBlank;
        switch (rule.Kind)
        {
            case ValidationKind.List:
                // The entries of a text are compared letter by letter, those of cells whatever their case.
                if (rule.First is ['"', .., '"'])
                    return rule.First[1..^1].Replace("\"\"", "\"", StringComparison.Ordinal).Split(',').Any(item => item.Trim() == Entered(value).Trim());
                return Worked(rule.First, origin, row, column, value) is not { } list || list.Any(item => Alike(item, value));
            case ValidationKind.Custom:
                return Worked(rule.First, origin, row, column, value) is not [var said, ..] || said switch { { Kind: ValueKind.Logical } => said.Logical, { Kind: ValueKind.Number } => said.Number != 0, _ => false };
            default:
                double number;
                if (rule.Kind == ValidationKind.TextLength)
                    number = Entered(value).Length;
                else if (value.Kind != ValueKind.Number || rule.Kind == ValidationKind.Whole && value.Number != Math.Floor(value.Number) || rule.Kind is ValidationKind.Date or ValidationKind.Time && value.Number < 0)
                    return false;
                else
                    number = value.Number;
                if (Bound(rule.First) is not { } low)
                    return true;
                double? high = rule.Operator is ComparisonOperator.Between or ComparisonOperator.NotBetween ? Bound(rule.Second) : null;
                return rule.Operator switch
                {
                    ComparisonOperator.Between => high == null || number >= low && number <= high,
                    ComparisonOperator.NotBetween => high == null || number < low || number > high,
                    ComparisonOperator.Equal => number == low,
                    ComparisonOperator.NotEqual => number != low,
                    ComparisonOperator.GreaterThan => number > low,
                    ComparisonOperator.LessThan => number < low,
                    ComparisonOperator.GreaterThanOrEqual => number >= low,
                    _ => number <= low,
                };
        }

        double? Bound(string? formula) => double.TryParse(formula, NumberStyles.Float, CultureInfo.InvariantCulture, out var constant) ? constant
            : Worked(formula, origin, row, column, value) is [{ Kind: ValueKind.Number } found, ..] ? found.Number : null;

        string Entered(CellValue value) => value.Kind switch
        {
            ValueKind.Text => value.Text,
            ValueKind.Number => Workbook.Culture.General(value.Number),
            ValueKind.Logical => Workbook.Culture.Logical(value.Logical),
            _ => "",
        };

        static bool Alike(CellValue item, CellValue value) => item.Kind == value.Kind && item.Kind switch
        {
            ValueKind.Text => string.Equals(item.Text, value.Text, StringComparison.OrdinalIgnoreCase),
            ValueKind.Number => item.Number == value.Number,
            ValueKind.Logical => item.Logical == value.Logical,
            _ => false,
        };
    }

    /// <summary>
    /// The values a rule's formula has for a cell that holds a value, whatever the cell holds now; null where it cannot
    /// be worked out. The formula is written for the first of the rule's cells.
    /// </summary>
    List<CellValue>? Worked(string? formula, CellRef origin, int row, int column, CellValue value)
    {
        if (string.IsNullOrWhiteSpace(formula) || FormulaParser.TryParse(formula, origin.Row, origin.Column) is not { } parts)
            return null;
        var had = Cells.TryGet(row, column, out var before);
        // The value stands there to be asked about: nothing that is to be undone or calculated.
        var journal = Cells.Journal;
        Cells.Journal = null;
        try
        {
            ref var cell = ref Cells.Ensure(row, column);
            cell = new Cell { Column = (ushort)column, Style = cell.Style };
            cell.SetValue(value);
            if (Workbook.Calculator.Evaluate(parts, this, row, column, FormulaKind.Dynamic, null, out _) is not { } worked)
                return null;
            if (!worked.IsArray)
                return [worked.ToCell()];
            var values = new List<CellValue>();
            for (var r = 0; r < worked.Array.Rows; r++)
            {
                for (var c = 0; c < worked.Array.Columns; c++)
                    values.Add(Evaluator.Finish(worked.Array[r, c]).ToCell());
            }
            return values;
        }
        catch (Exception exception) when (exception is FormulaException or InvalidOperationException or NotSupportedException or ArgumentException)
        {
            return null;
        }
        finally
        {
            if (had)
                Cells.Ensure(row, column) = before;
            else
            {
                Cells.Remove(row, column);
                if (Cells.Row(row) is { IsBlank: true })
                    Cells.Drop(row);
            }
            Cells.Journal = journal;
        }
    }
}
