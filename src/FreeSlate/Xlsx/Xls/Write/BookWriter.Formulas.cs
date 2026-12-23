using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xls;

/// <summary>A formula as the tokens of the format: what is counted as its length, and what follows it (constants of arrays, cells of references).</summary>
readonly record struct FormulaTokens(byte[] Parsed, byte[] Extra);

// Formulas.
sealed partial class BookWriter
{
    /// <summary>What Excel writes instead of a formula the format cannot hold: the error #VALUE!; the cell keeps the value it shows.</summary>
    static readonly FormulaTokens Unwritable = new([0x1C, 0x0F], []);

    /// <summary>
    /// A formula as tokens; null where the format cannot hold it (functions nested too deep, too many arguments, LAMBDA)
    /// or it cannot be read.
    /// </summary>
    /// <param name="text">The formula, without the equals sign.</param>
    /// <param name="place">What it stands in, which decides how references are stored.</param>
    /// <param name="sheet">The place of its sheet; -1 for a name of the workbook.</param>
    /// <param name="row">The row of the cell it is written for.</param>
    /// <param name="column">The column of that cell.</param>
    FormulaTokens? Encode(string text, FormulaPlace place, int sheet, int row, int column)
    {
        // Until formulas are written as tokens: constants only.
        if (FormulaParser.TryParse(text, row, column) is not { } formula)
            return null;
        var output = new BiffWriter();
        switch (formula.Root)
        {
            case NumberNode number when number.Value is >= 0 and <= 65535 && number.Value == Math.Truncate(number.Value):
                output.U8(0x1E).U16((int)number.Value);
                break;
            case NumberNode number:
                output.U8(0x1F).F64(number.Value);
                break;
            case TextNode { Value.Length: <= 255 } words:
                output.U8(0x17).ShortText(words.Value);
                break;
            case LogicalNode logical:
                output.U8(0x1D).U8(logical.Value ? 1 : 0);
                break;
            case ErrorNode error:
                output.U8(0x1C).U8(LinkTable.BoolErr(error.Value));
                break;
            default:
                return null;
        }
        return new FormulaTokens(output.ToArray(), []);
    }

    FormulaTokens Encode(DefinedName name) =>
        Encode(name.Text, FormulaPlace.Name, name.Sheet == null ? -1 : book.IndexOf(name.Sheet), 0, 0) ?? new([0x1C, 0x1D], []);
}
