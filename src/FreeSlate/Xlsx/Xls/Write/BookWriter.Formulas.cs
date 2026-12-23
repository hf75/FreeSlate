using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xls;

/// <summary>A formula as the tokens of the format: what is counted as its length, and what follows it (constants of arrays, cells of references).</summary>
readonly record struct FormulaTokens(byte[] Parsed, byte[] Extra);

// Formulas.
sealed partial class BookWriter
{
    /// <summary>Writes formulas as tokens, one after the other.</summary>
    readonly TokenWriter tokens;

    /// <summary>
    /// Writes a formula, whose tokens the writer then holds; false where the format has none for it. What Excel has no
    /// tokens for in this format (LAMBDA, more than 30 arguments, functions nested too deep) is #VALUE! as Excel writes it.
    /// </summary>
    /// <param name="formula">The formula.</param>
    /// <param name="place">What it stands in, which decides how references are kept.</param>
    /// <param name="sheet">The place of its sheet; -1 for a name of the workbook.</param>
    /// <param name="row">The row of the cell it is written for.</param>
    /// <param name="column">The column of that cell.</param>
    bool Write(ParsedFormula formula, TokenPlace place, int sheet, int row, int column)
    {
        links.Tables.Stand(sheet < 0 ? null : book.Sheets[sheet]);
        return tokens.Write(formula, row, column, place);
    }

    /// <summary>A formula as tokens to be kept; null where the format has none for it.</summary>
    FormulaTokens? Encode(ParsedFormula formula, TokenPlace place, int sheet, int row, int column)
    {
        if (!Write(formula, place, sheet, row, column))
            return null;
        Lost(Losses(formula), sheet < 0 ? null : book.Sheets[sheet], place == TokenPlace.Name ? null : new RangeRef(new CellRef(row, column)));
        return new(tokens.Tokens.ToArray(), tokens.Extra.ToArray());
    }

    /// <summary>A formula, without the equals sign, as tokens; null where it cannot be read as well.</summary>
    FormulaTokens? Encode(string text, TokenPlace place, int sheet, int row, int column) =>
        FormulaParser.TryParse(text, row, column) is { } formula ? Encode(formula, place, sheet, row, column) : null;

    /// <summary>What a name stands for; #NAME? where that cannot be read.</summary>
    FormulaTokens Encode(DefinedName name) =>
        Encode(name.Text, TokenPlace.Name, name.Sheet == null ? -1 : book.IndexOf(name.Sheet), 0, 0) ?? new([0x1C, 0x1D], []);
}
