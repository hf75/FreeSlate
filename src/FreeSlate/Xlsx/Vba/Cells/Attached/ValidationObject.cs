using FreeSlate.Vba;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// The rule for what cells may be given. All cells of the range have to have the same one, else every property but Value raises error 1004 (measured), and what is changed is changed for them
/// alone.
/// </summary>
sealed class ValidationObject(RangeObject cells) : SheetPart(cells.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ValidationObject>("Validation", t =>
    {
        t.Method("Add(Type As XlDVType, [AlertStyle], [Operator], [Formula1], [Formula2])", (o, a) => o.Add(a));
        t.Method("Modify([Type], [AlertStyle], [Operator], [Formula1], [Formula2])", (o, a) => o.Modify(a));
        t.Method("Delete", o =>
        {
            foreach (var area in o.cells.Areas)
                o.Sheet.RemoveValidation(area);
        });
        t.Get("Type As Long", o => (int)o.Rule.Kind);
        t.Get("AlertStyle As Long", o => (int)o.Rule.Style + 1);
        t.Get("Operator As Long", o => (int)o.Rule.Operator + 1);
        t.Get("Formula1 As String", o => o.Shown(o.Rule.First));
        t.Get("Formula2 As String", o => o.Shown(o.Rule.Second));
        t.Get("Value As Boolean", o => o.IsMet);
        t.Property("IgnoreBlank As Boolean", o => o.Rule.IgnoreBlank, (o, value) => o.Rule = o.Rule with { IgnoreBlank = value.ToBoolean() });
        t.Property("InCellDropdown As Boolean", o => o.Rule.DropDown, (o, value) => o.Rule = o.Rule with { DropDown = value.ToBoolean() });
        t.Property("ShowError As Boolean", o => o.Rule.ShowError, (o, value) => o.Rule = o.Rule with { ShowError = value.ToBoolean() });
        t.Property("ShowInput As Boolean", o => o.Rule.ShowPrompt, (o, value) => o.Rule = o.Rule with { ShowPrompt = value.ToBoolean() });
        t.Property("ErrorTitle As String", o => o.Rule.ErrorTitle ?? "", (o, value) => o.Rule = o.Rule with { ErrorTitle = value.ToText() });
        t.Property("ErrorMessage As String", o => o.Rule.ErrorMessage ?? "", (o, value) => o.Rule = o.Rule with { ErrorMessage = value.ToText() });
        t.Property("InputTitle As String", o => o.Rule.PromptTitle ?? "", (o, value) => o.Rule = o.Rule with { PromptTitle = value.ToText() });
        t.Property("InputMessage As String", o => o.Rule.PromptMessage ?? "", (o, value) => o.Rule = o.Rule with { PromptMessage = value.ToText() });
        t.Property("IMEMode As Long", o => (int)o.Rule.InputMethod,
            (o, value) => o.Rule = o.Rule with { InputMethod = value.ToInt32() is >= 0 and <= 10 and var mode ? (InputMethod)mode : throw ExcelErrors.CannotSet("IMEMode", "Validation") });
        t.Inherits(Shared);
    });

    readonly RangeObject cells = cells;

    /// <summary>The rule all the cells have, and the first cell of those that have it.</summary>
    (DataValidation Rule, CellRef First)? Found
    {
        get
        {
            var areas = cells.Areas;
            var left = areas.Sum(a => a.Count);
            foreach (var one in Excel.ValidationsOf(Sheet))
            {
                var held = areas.Sum(a => one.Ranges.Sum(r => a.Intersect(r)?.Count ?? 0));
                if (held > 0)
                    return held == left ? (one.Rule, RuleTexts.First(one.Ranges)) : null;
            }
            return null;
        }
    }

    /// <exception cref="VbaException">Error 1004: the cells have none, or several.</exception>
    DataValidation Rule
    {
        get => Found?.Rule ?? throw ExcelErrors.Failed();
        set => Put(value, Found?.First ?? throw ExcelErrors.Failed());
    }

    /// <summary>Gives the cells a rule whose formulas are written for another cell.</summary>
    void Put(DataValidation rule, CellRef from)
    {
        var first = RuleTexts.First(cells.Areas);
        rule = rule with { First = RuleTexts.Moved(rule.First, from, first), Second = RuleTexts.Moved(rule.Second, from, first) };
        if (rule.Fault() is { } fault)
            throw ExcelErrors.Failed(fault);
        Sheet.SetValidation(cells.Areas, rule);
    }

    void Add(VbaArguments a)
    {
        ExcelApplication.CheckFreed(Sheet);
        if (Excel.ValidationsOf(Sheet).Any(v => v.Ranges.Any(r => cells.Areas.Any(r.Intersects))))
            throw ExcelErrors.Failed();
        Put(Made(new DataValidation { Kind = Kind(a[0]) }, a), RuleTexts.First(cells.Areas));
    }

    void Modify(VbaArguments a)
    {
        var (rule, first) = Found ?? throw ExcelErrors.Failed();
        var here = RuleTexts.First(cells.Areas);
        rule = rule with { First = RuleTexts.Moved(rule.First, first, here), Second = RuleTexts.Moved(rule.Second, first, here) };
        Put(Made(a.Has(0) ? rule with { Kind = Kind(a[0]) } : rule, a), here);
    }

    static ValidationKind Kind(VbaValue type) => type.ToInt32() is >= 0 and <= 7 and var kind ? (ValidationKind)kind : throw ExcelErrors.Failed();

    /// <summary>A rule with what the arguments say of it, all but its kind, written for the first of the cells.</summary>
    DataValidation Made(DataValidation rule, VbaArguments a)
    {
        if (a.Has(1))
            rule = rule with { Style = a[1].ToInt32() is >= 1 and <= 3 and var style ? (ValidationStyle)(style - 1) : throw ExcelErrors.Failed() };
        if (a.Has(2))
            rule = rule with { Operator = a[2].ToInt32() is >= 1 and <= 8 and var comparison ? (ComparisonOperator)(comparison - 1) : throw ExcelErrors.Failed() };
        if (a.Has(3))
            rule = rule with { First = Bound(rule.Kind, a[3]) };
        if (a.Has(4))
            rule = rule with { Second = Bound(rule.Kind, a[4]) };
        if (rule.Kind == ValidationKind.Any)
            return rule with { First = null, Second = null };
        // What a comparison with one value does not need is not kept.
        return rule.Operator is ComparisonOperator.Between or ComparisonOperator.NotBetween ? rule : rule with { Second = null };
    }

    /// <summary>What a macro compares with: texts are written in English, whatever the user's language is, and relative references meant from the active cell.</summary>
    string? Bound(ValidationKind kind, VbaValue value)
    {
        // The entries of a list stand in one text, with commas between them.
        if (kind == ValidationKind.List && (value.AsObject?.GetDefault() ?? value) is var list && !list.IsArray && list.ToText() is { Length: > 0 } entries && entries[0] != '=')
            return DataValidation.Literal(entries);
        var filed = RuleTexts.Filed(Sheet, value, Culture.EnUS, Excel.ActiveCell?.Area.First ?? default, RuleTexts.First(cells.Areas));
        // A text that says no number is nothing to compare with.
        return filed is ['"', ..] or "TRUE" or "FALSE" && kind is not ValidationKind.Custom ? throw ExcelErrors.Failed() : filed;
    }

    /// <summary>What the rule compares with as its user reads it: dates and times by their kind, the entries of a list with the list separator between them.</summary>
    string Shown(string? filed)
    {
        if (filed == null)
            return "";
        var (rule, first) = Found!.Value;
        var culture = Book.Culture;
        if (filed is ['"', .., '"'] && rule.Kind == ValidationKind.List)
            return rule.Listed != null ? string.Join(culture.ListSeparator, rule.Entries) : filed[1..^1].Replace("\"\"", "\"", StringComparison.Ordinal).Replace(",", culture.ListSeparator.ToString(), StringComparison.Ordinal);
        if (RuleTexts.Number(filed) is not { } number)
            return RuleTexts.Shown(Sheet, filed, first, RuleTexts.First(cells.Areas));
        // As the formula bar shows what a cell of such a format holds.
        return Worksheet.EntryNumber(number, NumberFormat.BuiltIn(rule.Kind switch { ValidationKind.Date => 14, ValidationKind.Time => 21, _ => 0 }, culture), culture, Book.Date1904);
    }

    /// <summary>Whether what the cells hold is allowed: always without a rule.</summary>
    bool IsMet
    {
        get
        {
            var sheet = Sheet;
            Excel.Settle(Book);
            var rules = sheet.ReadRules();
            if (rules.Rules.Count == 0)
                return true;
            foreach (var area in cells.Areas)
            {
                foreach (var (rule, ranges, _) in rules.Rules)
                {
                    foreach (var range in ranges)
                    {
                        if (area.Intersect(range) is not { } held)
                            continue;
                        var filled = sheet.UsedRange?.Intersect(held);
                        // Cells without anything are all alike.
                        if (!rule.IgnoreBlank && filled?.Count != held.Count && rule.Kind != ValidationKind.Any)
                            return false;
                        for (var r = filled?.Row ?? 0; filled is { } some && r <= some.LastRow; r++)
                        {
                            for (var c = some.Column; c <= some.LastColumn; c++)
                            {
                                if (!sheet.Passes(r, c, sheet[r, c], rules))
                                    return false;
                            }
                        }
                    }
                }
            }
            return true;
        }
    }

    public override VbaType Type => Described;

    public override VbaObject? Parent => cells;
}
