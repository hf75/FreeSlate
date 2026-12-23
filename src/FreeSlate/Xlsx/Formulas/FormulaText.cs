namespace FreeSlate.Xlsx.Formulas;

/// <summary>A formula's text at another cell than the one it was written for: its relative references moved along.</summary>
static class FormulaText
{
    /// <summary>What Formula.Parsed holds for a formula that cannot be read.</summary>
    static readonly object Unreadable = new();

    /// <summary>The formula read into its parts, null where it cannot be read; read once and kept.</summary>
    public static ParsedFormula? Parts(Formula formula)
    {
        var parsed = formula.Parsed;
        if (parsed == null)
            formula.Parsed = parsed = (object?)FormulaParser.TryParse(formula.Text, formula.Row, formula.Column) ?? Unreadable;
        return parsed as ParsedFormula;
    }

    /// <summary>The formula's text for a cell; a formula that cannot be read stays as it is written.</summary>
    public static string At(Formula formula, int row, int column, ReferenceStyle style = ReferenceStyle.A1) =>
        style == ReferenceStyle.A1 && formula.Row == row && formula.Column == column || Parts(formula) is not { } parts ? formula.Text
            : FormulaWriter.Write(parts, row, column, style == ReferenceStyle.R1C1);
}
