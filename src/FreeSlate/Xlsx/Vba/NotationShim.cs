using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

// To go with the merge of the package "formulas", whose members of these names take their place.
enum ReferenceStyle { A1, R1C1 }

static class NotationShim
{
    public static string RefersTo(this DefinedName name, CellRef active, ReferenceStyle style) =>
        style == ReferenceStyle.A1 ? "=" + (name.Parts is { } parts ? FormulaWriter.Write(name.Book?.WithPaths(parts) ?? parts, active.Row, active.Column) : name.Text) : throw new NotSupportedException("Formulas are not written by numbers yet.");

    public static string Named(this Worksheet sheet, string formula, int row, int column) =>
        formula.Contains('[') && FormulaParser.TryParse(formula.TrimStart('='), row, column) is { } parts ? "=" + FormulaWriter.Write(sheet.Workbook.WithPaths(parts), row, column) : formula;

    public static string RefersToLocal(this DefinedName name, CellRef active, ReferenceStyle style) => name.RefersTo(active, style);

    public static DefinedName SetLocal(this DefinedNames names, string name, string formula, Worksheet active, CellRef at, Worksheet? sheet, ReferenceStyle style, Culture? culture) => names.Set(name, formula, sheet);

    public static string Address(this Worksheet sheet, RangeRef range, bool external) => new Vba.RangeObject(sheet, range).Address();

    public static string ConvertFormula(this Worksheet sheet, string formula, ReferenceStyle from, ReferenceStyle to) => throw new InvalidOperationException($"{sheet.Name}: {formula} cannot be read as {from} or written as {to} yet.");
}
