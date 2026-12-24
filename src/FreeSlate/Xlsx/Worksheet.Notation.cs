using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

// Formulas and addresses in the notation of the file, of a language and of a way to name cells.
public sealed partial class Worksheet
{
    /// <summary>
    /// A formula of the file's notation as Excel shows it to a user of the workbook's language where a cell is the
    /// active one: for the formulas of names, conditional formats and validations, which are written for one cell and
    /// read from any other with their relative references moved along. "=SUM(A1,1.5)" is "=SUMME(A1;1,5)" in German.
    /// A formula that cannot be read stays as it is.
    /// </summary>
    /// <param name="formula">The formula, with or without the equals sign in front (as it comes back).</param>
    /// <param name="at">The active cell.</param>
    /// <param name="written">The cell the formula is written for: the first of the block of a conditional format or a validation, the sheet's first for a name; <paramref name="at"/> where it is left out.</param>
    /// <param name="style">How cells are named: as the workbook shows them (<see cref="Workbook.ReferenceStyle"/>) where it is left out.</param>
    /// <param name="culture">Another language than the workbook's.</param>
    public string FormulaToLocal(string formula, CellRef at, CellRef? written = null, ReferenceStyle? style = null, Culture? culture = null)
    {
        ArgumentNullException.ThrowIfNull(formula);
        Check(at.Row, at.Column);
        var from = written ?? at;
        var (sign, text) = formula.StartsWith('=') ? ("=", formula[1..]) : ("", formula);
        if (text.Length == 0 || FormulaParser.TryParse(text, from.Row, from.Column) is not { } parts)
            return formula;
        if (Workbook.Tables.At(this, at.Row, at.Column) is { } own)
            parts = new OwnTableNames(own.Name).Of(parts);
        if (text.Contains('['))
            parts = Workbook.WithPaths(parts);
        if (Kind == SheetKind.Macro)
            parts = Languages.MacroNames.Shown(parts, culture ?? Workbook.Culture);
        return sign + FormulaWriter.Show(parts, at.Row, at.Column, culture ?? Workbook.Culture, null, (style ?? Workbook.ReferenceStyle) == ReferenceStyle.R1C1);
    }

    /// <summary>
    /// A formula as a user types it where a cell is the active one, in the file's notation, as names, conditional
    /// formats and validations take theirs: "=SUMME(A1;1,5)" is "=SUM(A1,1.5)". The other way of <see cref="FormulaToLocal"/>.
    /// </summary>
    /// <param name="formula">The formula, with or without the equals sign in front (as it comes back).</param>
    /// <param name="at">The active cell.</param>
    /// <param name="written">The cell the result is written for; <paramref name="at"/> where it is left out.</param>
    /// <param name="style">How the formula names cells: as the workbook shows them (<see cref="Workbook.ReferenceStyle"/>) where it is left out.</param>
    /// <param name="culture">Another language than the workbook's.</param>
    /// <exception cref="FormatException">The text is no formula.</exception>
    public string FormulaFromLocal(string formula, CellRef at, CellRef? written = null, ReferenceStyle? style = null, Culture? culture = null) => FormulaFromLocal(formula, at, written, style, culture, false);

    internal string FormulaFromLocal(string formula, CellRef at, CellRef? written, ReferenceStyle? style, Culture? culture, bool macros)
    {
        ArgumentNullException.ThrowIfNull(formula);
        Check(at.Row, at.Column);
        var text = TypedForFile(formula, at.Row, at.Column, style ?? Workbook.ReferenceStyle, culture ?? Workbook.Culture, macros);
        if (written is { } to && to != at)
            text = FormulaWriter.Write(FormulaParser.Parse(text, at.Row, at.Column), to.Row, to.Column);
        return formula.StartsWith('=') ? "=" + text : text;
    }

    /// <summary>
    /// A formula in English with its cells named the other way, or with rows and columns that stay or move as asked for:
    /// Excel's Application.ConvertFormula. "=SUM(A1:$B$2)" is "=SUM(R[-29]C[-3]:R2C2)" by numbers for the cell D30; a text
    /// without the equals sign is converted all the same.
    /// </summary>
    /// <param name="relativeTo">The cell the formula is written for.</param>
    /// <param name="absolute">Whether the rows and the columns of all references are to be absolute (ToAbsolute: xlAbsolute both, xlAbsRowRelColumn the rows, xlRelRowAbsColumn the columns, xlRelative none); as they are where it is left out.</param>
    /// <param name="book">The name of the workbook where sheets are to be named with it, as Excel does ("=Data!A1" is "=[Sales.xlsx]Data!RC").</param>
    /// <exception cref="FormatException">The text is no formula in the notation it is said to be in (Excel's answer is #VALUE!, also for texts of 255 characters and more, which are converted here).</exception>
    public string ConvertFormula(string formula, ReferenceStyle from, ReferenceStyle to, CellRef relativeTo = default, (bool Rows, bool Columns)? absolute = null, string? book = null)
    {
        ArgumentNullException.ThrowIfNull(formula);
        Check(relativeTo.Row, relativeTo.Column);
        var parts = FormulaParser.Parse(Typed(formula, relativeTo.Row, relativeTo.Column, _ => true, out _, Culture.EnUS, false, from), relativeTo.Row, relativeTo.Column);
        if (absolute is var (rows, columns))
            parts = Notation.Fixed(parts, rows, columns, relativeTo.Row, relativeTo.Column);
        if (book != null)
            parts = new SheetsAbroad(Workbook, _ => true, prefix => LinkRewriter.Shown(book, new SheetPrefix(prefix.Text, book, prefix.First, prefix.Last))).Name(parts) ?? parts;
        return (formula.StartsWith('=') ? "=" : "") + FormulaWriter.Show(parts, relativeTo.Row, relativeTo.Column, Culture.EnUS, null, to == ReferenceStyle.R1C1);
    }

    /// <summary>
    /// The address of cells as Excel's Range.Address gives it: "$B$3:$D$7", "B$3", "R3C2:R7C4", "R[2]C[1]", whole
    /// columns "$B:$D" or "C2:C4", whole rows "$3:$7" or "R3:R7"; with the workbook and the sheet before it
    /// ("[Sales.xlsx]Data!$B$3") where <paramref name="external"/> asks for them.
    /// </summary>
    /// <param name="rowAbsolute">Whether rows are absolute; else, by numbers, they are counted from <paramref name="relativeTo"/>.</param>
    /// <param name="columnAbsolute">Whether columns are absolute.</param>
    /// <param name="relativeTo">The cell relative rows and columns are counted from in R1C1, the sheet's first where it is left out; as the distance is, not around the sheet's edge ("R[-27]C[-2]").</param>
    /// <param name="culture">The language whose letters name rows and columns by numbers; English where it is left out (AddressLocal: the workbook's).</param>
    public string Address(RangeRef range, bool rowAbsolute = true, bool columnAbsolute = true, ReferenceStyle style = ReferenceStyle.A1, bool external = false, CellRef relativeTo = default, Culture? culture = null)
    {
        Check(range.Row, range.Column);
        Check(range.LastRow, range.LastColumn);
        var address = range.Address(rowAbsolute, columnAbsolute, style, relativeTo, culture);
        if (!external)
            return address;
        var sheet = Culture.EnUS.SheetName((Workbook.BookName(Workbook.Culture) is { } book ? "[" + book + "]" : "") + Name);
        return sheet + "!" + address;
    }
}
