using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xls;

// The formulas of objects and charts: the cell a text shows, the cells a control or a series takes, the macro of a click.
// The sheets and names they need go into the tables of all formulas of the file.
sealed partial class BookWriter
{
    /// <summary>What an object refers to, as tokens; null for a text that cannot be read or that the format has no tokens for.</summary>
    /// <param name="text">The formula, without an equals sign.</param>
    /// <param name="sheet">The place of the object's sheet.</param>
    FormulaTokens? ObjectFormula(string? text, int sheet)
    {
        if (text is not { Length: > 0 } || FormulaParser.TryParse(text[0] == '=' ? text[1..] : text, 0, 0) is not { } formula || !Write(formula, TokenPlace.Object, sheet, 0, 0))
            return null;
        Lost(Losses(formula), book.Sheets[sheet], null);
        return tokens.Replaced ? null : new FormulaTokens(tokens.Tokens.ToArray(), tokens.Extra.ToArray());
    }

    /// <summary>
    /// The macro of an object: a name, or one of a workbook ([0]!Macro is one of this). A macro of a program is no name of
    /// the workbook; it is added to them without a formula, as Excel does.
    /// </summary>
    FormulaTokens? MacroFormula(string? macro, int sheet)
    {
        if (macro is not { Length: > 0 })
            return null;
        links.Tables.Stand(book.Sheets[sheet]);
        var output = new BiffWriter();
        var mark = macro.LastIndexOf('!');
        if (mark < 0)
            return new FormulaTokens(output.U8(0x23).U16(links.Tables.Name(macro, true)).U16(0).ToArray(), []);
        var prefix = macro[..mark].Trim('\'');
        string? workbook = null;
        if (prefix.StartsWith('[') && prefix.IndexOf(']') is > 0 and var end)
            (workbook, prefix) = (prefix[1..end], prefix[(end + 1)..]);
        var (place, name) = links.Tables.Name(new SheetPrefix(macro[..mark], workbook, prefix.Length > 0 ? prefix : null, null), macro[(mark + 1)..], true);
        return place < 0 ? null : new FormulaTokens(output.U8(0x39).U16(place).U16(name).U16(0).ToArray(), []);
    }
}
