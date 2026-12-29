using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Checking;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx;

// Rules for what cells may be given (Data Validation).
public sealed partial class Worksheet
{
    internal const string ValidationExtension = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}";

    static readonly string[] ValidationNames = ["none", "whole", "decimal", "list", "date", "time", "textLength", "custom"];
    internal static readonly string[] OperatorNames = ["between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];
    static readonly string[] ErrorStyles = ["stop", "warning", "information"];
    static readonly string[] InputMethods = ["noControl", "on", "off", "disabled", "hiragana", "fullKatakana", "halfKatakana", "fullAlpha", "halfAlpha", "fullHangul", "halfHangul"];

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
        // Entries with commas of their own stand beside the text for older versions, where they are taken apart.
        string? listed = null;
        if (first == null && element.Elements().FirstOrDefault(e => e.Name.LocalName == "AlternateContent") is { } both)
        {
            string? Within(string name) => both.Descendants().FirstOrDefault(e => e.Name.LocalName == name)?.Value is { Length: > 0 } text ? text : null;
            (first, listed) = (Within("formula1")?.Trim(), Within("list"));
            if (first == null && listed != null)
                first = DataValidation.Literal(listed.Replace("\"", "", StringComparison.Ordinal));
        }
        // A list too long for a formula's text is written in pieces.
        if (first != null && first.StartsWith("_xlfn._LONGTEXT(", StringComparison.Ordinal) && FormulaParser.TryParse(first, 0, 0) != null)
            first = "\"" + string.Concat(first["_xlfn._LONGTEXT(".Length..^1].Split("\",\"").Select(p => p.Trim('"'))) + "\"";
        return new DataValidation
        {
            Kind = (ValidationKind)Math.Max(0, Array.IndexOf(ValidationNames, (string?)element.Attribute("type") ?? "none")),
            Operator = (ComparisonOperator)Math.Max(0, Array.IndexOf(OperatorNames, (string?)element.Attribute("operator") ?? "between")),
            Style = (ValidationStyle)Math.Max(0, Array.IndexOf(ErrorStyles, (string?)element.Attribute("errorStyle") ?? "stop")),
            First = first, Second = Child("formula2"), Listed = listed,
            IgnoreBlank = SheetSections.Flag(element, "allowBlank", false), DropDown = !SheetSections.Flag(element, "showDropDown", false),
            ShowError = SheetSections.Flag(element, "showErrorMessage", false), ShowPrompt = SheetSections.Flag(element, "showInputMessage", false),
            ErrorTitle = Text("errorTitle"), ErrorMessage = Text("error"), PromptTitle = Text("promptTitle"), PromptMessage = Text("prompt"),
            InputMethod = (InputMethod)Math.Max(0, Array.IndexOf(InputMethods, (string?)element.Attribute("imeMode") ?? "noControl")),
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
        Refusals.Unshared(Workbook);
        var at = new CellRef(ranges.Min(r => r.Row), ranges.Min(r => r.Column));
        if (rule.Fault() is { } fault)
            throw new ArgumentException(fault, nameof(rule));
        if (cut)
        {
            foreach (var range in ranges)
                CutValidations(range);
        }
        string[] formulas = [Workbook.Prefixed(Long(rule.First), this, at.Row, at.Column), Workbook.Prefixed(rule.Second ?? "", this, at.Row, at.Column)];
        var trees = formulas.Select(f => f.Length > 0 ? FormulaParser.TryParse(f, at.Row, at.Column) ?? throw new FormatException($"'{f}' is no formula.") : null).ToArray();
        foreach (var formula in formulas)
            Workbook.CheckNoLink(formula, at.Row, at.Column);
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
            Set("imeMode", rule.InputMethod == InputMethod.Unchanged ? null : InputMethods[(int)rule.InputMethod]);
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
            if (rule is { Kind: ValidationKind.List, Listed: { } listed } && !extended && element.Element(space + "formula1") is { } older)
            {
                var (mc, ac) = (MarkupCompatibility.Mc, XNamespace.Get("http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac"));
                older.ReplaceWith(new XElement(mc + "AlternateContent", new XAttribute(XNamespace.Xmlns + "x12ac", ac.NamespaceName), new XAttribute(XNamespace.Xmlns + "mc", mc.NamespaceName),
                    new XElement(mc + "Choice", new XAttribute("Requires", "x12ac"), new XElement(ac + "list", listed)), new XElement(mc + "Fallback", older)));
            }
            return element;
        }
    }

    /// <summary>Takes the rules of cells away: they may be given anything.</summary>
    public void RemoveValidation(RangeRef range)
    {
        Checked(range);
        Unprotected();
        Refusals.Unshared(Workbook);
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
                return [.. rule.Entries.Select(item => (item, culture.ReadEntry(item, Workbook.Date1904, (Workbook.Clock?.Invoke() ?? DateTime.Now).Year, true, out _)))];
            var origin = new CellRef(ranges.Min(r => r.Row), ranges.Min(r => r.Column));
            if (Named(rule.First, origin, row, column) is { } cells)
                return [.. cells.Cells().Select(c => (cells.Sheet.ShowsNoText(c.Row, c.Column) ? cells.Sheet.Called(c.Row, c.Column) : cells.Sheet.Text(c.Row, c.Column, 100), cells.Sheet[c.Row, c.Column]))];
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
    NamedCells? Named(string? formula, CellRef origin, int row, int column) =>
        !string.IsNullOrWhiteSpace(formula) && FormulaParser.TryParse(formula, origin.Row, origin.Column) is { } parts ? Named(parts, row, column) : null;

    NamedCells? Named(ParsedFormula parts, int row, int column)
    {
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

    /// <summary>
    /// Whether a rule allows a cell a value, as Excel finds it (measured by Range.Validation.Value and the check for
    /// values a table's rule does not allow): an empty text is no blank, a logical value is more than any number as in
    /// a formula, a text no number even where it reads as one, and a formula that gives the word for TRUE is right.
    /// </summary>
    bool Allows(DataValidation rule, CellRef origin, int row, int column, CellValue value)
    {
        if (rule.Kind == ValidationKind.Any)
            return true;
        if (value.IsEmpty)
            return rule.IgnoreBlank;
        switch (rule.Kind)
        {
            case ValidationKind.List:
                // The entries of a text are compared letter by letter, those of cells whatever their case.
                if (rule.First is ['"', .., '"'])
                    return rule.Entries.Any(item => item == Entered(value).Trim());
                return MeetsBlank(rule.First) || Worked(rule.First, origin, row, column, value) is not { } list || list.Any(item => Alike(item, value));
            case ValidationKind.Custom:
                return MeetsBlank(rule.First) || Worked(rule.First, origin, row, column, value) is not [var said, ..] || said switch
                {
                    { Kind: ValueKind.Logical } => said.Logical,
                    { Kind: ValueKind.Number } => said.Number != 0,
                    { Kind: ValueKind.Text } => Workbook.Culture.IsTrue(said.Text),
                    _ => false,
                };
            default:
                if (rule.Kind == ValidationKind.TextLength && value.Kind != ValueKind.Error)
                    value = CellValue.From(Entered(value).Length);
                else if (value.Kind != ValueKind.Logical && (value.Kind != ValueKind.Number || rule.Kind == ValidationKind.Whole && value.Number != Math.Floor(value.Number)))
                    return false;
                if (MeetsBlank(rule.First) || MeetsBlank(rule.Second) || Bound(rule.First) is not { } low)
                    return true;
                var own = Place(value);
                var last = rule.Operator is ComparisonOperator.Between or ComparisonOperator.NotBetween ? Bound(rule.Second) : null;
                return rule.Operator switch
                {
                    ComparisonOperator.Between => last is not { } high || own.CompareTo(low) >= 0 && own.CompareTo(high) <= 0,
                    ComparisonOperator.NotBetween => last is not { } high || own.CompareTo(low) < 0 || own.CompareTo(high) > 0,
                    ComparisonOperator.Equal => own == low,
                    ComparisonOperator.NotEqual => own != low,
                    ComparisonOperator.GreaterThan => own.CompareTo(low) > 0,
                    ComparisonOperator.LessThan => own.CompareTo(low) < 0,
                    ComparisonOperator.GreaterThanOrEqual => own.CompareTo(low) >= 0,
                    _ => own.CompareTo(low) <= 0,
                };
        }

        bool MeetsBlank(string? formula) =>
            rule.IgnoreBlank && !string.IsNullOrWhiteSpace(formula) && FormulaParser.TryParse(formula, origin.Row, origin.Column) is { } parts && NamesBlank(parts, rule.Kind != ValidationKind.List, row, column);

        // Values of several kinds are compared as in formulas: numbers lie below texts, those below FALSE and TRUE (measured
        // with limits that are such cells: 7 is less than "", and TRUE is not equal to FALSE).
        static (int Kind, double Number) Place(CellValue value) =>
            value.Kind switch { ValueKind.Number => (0, value.Number), ValueKind.Text => (1, 0), _ => (2, value.Logical ? 1 : 0) };

        (int Kind, double Number)? Bound(string? formula) => double.TryParse(formula, NumberStyles.Float, CultureInfo.InvariantCulture, out var constant) ? (0, constant)
            : Worked(formula, origin, row, column, value) is [{ Kind: ValueKind.Number or ValueKind.Text or ValueKind.Logical } found, ..] ? Place(found) : null;

        string Entered(CellValue value) => value.Kind switch
        {
            ValueKind.Text => value.Text,
            ValueKind.Number => Workbook.Culture.General(value.Number),
            ValueKind.Logical => Workbook.Culture.Logical(value.Logical),
            // Entities, links and pictures by their texts, as #N/A by its own (measured).
            ValueKind.Error => value.Rich is { } rich ? RichShown.Text(rich, Workbook.Culture, Workbook.Date1904) : Workbook.Culture.ErrorText(value.Error),
            _ => "",
        };

        // An entity, a link and a picture are in a list of cells that has the same one, not one of the same text; an error is in none (measured).
        static bool Alike(CellValue item, CellValue value) => item.Kind == value.Kind && item.Kind switch
        {
            ValueKind.Text => string.Equals(item.Text, value.Text, StringComparison.OrdinalIgnoreCase),
            ValueKind.Number => item.Number == value.Number,
            ValueKind.Logical => item.Logical == value.Logical,
            _ => item.Rich is { Kind: not RichKind.Error } thing && thing == value.Rich,
        };
    }

    /// <summary>
    /// Whether a rule that ignores blanks allows everything for what its formula names (measured): a single blank cell
    /// the formula takes as a value (=B2&lt;$E$2 with nothing in E2, whatever would come of it), or a name, wherever it
    /// stands, for cells of which one is blank or for a formula that takes such a cell (=Choices over E1:E3 as a list,
    /// which Excel's help tells of). Not blank cells that a function or a list is given as they are (=SUM($E$1:$E$3)>5,
    /// =$E$1:$E$3).
    /// </summary>
    bool NamesBlank(ParsedFormula formula, bool value, int row, int column, int depth = 0)
    {
        foreach (var node in TakenValues.Of(formula, value))
        {
            if (Named(new ParsedFormula(node, ""), row, column) is { } cells)
            {
                if (HasBlank(cells, node is NameNode))
                    return true;
            }
            else if (node is NameNode { Sheet: null } name && depth < 8 && (Workbook.Names.Find(name.Name, this) ?? Workbook.Names.Find(name.Name, null)) is { Parts: { } parts }
                     && NamesBlank(parts, true, row, column, depth + 1))
                return true;
        }
        return false;

        // Of the cells behind a name an empty text is a blank too.
        static bool HasBlank(NamedCells cells, bool named)
        {
            if (cells.Range.LastRow >= cells.Sheet.Cells.RowCount)
                return true;
            for (var r = cells.Range.Row; r <= cells.Range.LastRow; r++)
            {
                for (var c = cells.Range.Column; c <= cells.Range.LastColumn; c++)
                {
                    if (!cells.Sheet.Cells.TryGet(r, c, out var cell) || cell.Kind == ValueKind.Empty && !cell.HasFormula || named && cell.Kind == ValueKind.Text && cell.Value.Text.Length == 0)
                        return true;
                }
            }
            return false;
        }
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
