namespace FreeSlate.Xlsx;

// The language of formulas. Files write every formula the English way; Excel shows and takes them in the user's
// language: SUMME for SUM, a semicolon between arguments, #NV for #N/A. The engine needs that where a formula's
// text is a value (FORMULATEXT, ADDRESS, INDIRECT, an error's name as a criterion of COUNTIF) and for showing and
// taking formulas as Excel's formula bar does.
public sealed partial class Culture
{
    /// <summary>What separates the columns of an array constant as the user types it: {1,2} in English, {1.2} in German.</summary>
    internal char ArrayColumnSeparator { get; }

    /// <summary>What separates the rows of an array constant; a backslash where the language's sign is the region's decimal separator (not measured).</summary>
    internal char ArrayRowSeparator => Language.ArrayRows == DecimalSeparator ? '\\' : Language.ArrayRows;

    /// <summary>The letters that name a row and a column where cells are named by numbers: R1C1 in English, Z1S1 in German.</summary>
    internal char RowLetter => Language.RowLetter;

    internal char ColumnLetter => Language.ColumnLetter;

    /// <summary>What stands around a row or column counted from the formula's own cell: R[1]C[1] in English, Z(1)S(1) in German.</summary>
    internal char OffsetOpen => Language.OffsetOpen;

    internal char OffsetClose => Language.OffsetClose;

    /// <summary>The words that name a table's parts in a formula, with their hash signs: all, the data, the headers, the totals.</summary>
    internal string TableAll => Language.TableAll;

    internal string TableData => Language.TableData;

    internal string TableHeaders => Language.TableHeaders;

    internal string TableTotals => Language.TableTotals;

    /// <summary>The words for the row a formula stands in, which Excel shows as an at sign and still reads.</summary>
    internal string TableThisRow => Language.TableThisRow;

    /// <summary>What the parameters of functions are called, each English name followed by the culture's.</summary>
    string[] ParameterNames { get; init; } = [];

    List<FunctionDescription>? functions;

    /// <summary>The worksheet functions in the culture's words.</summary>
    internal List<FunctionDescription> Functions => functions ??= Calc.FunctionList.Of(this);

    /// <summary>What a parameter is called in the culture's language; a number at its end stays (array 2).</summary>
    internal string ParameterName(string name)
    {
        var plain = name.Length > 2 && name[^2] == ' ' && char.IsAsciiDigit(name[^1]) ? name[..^2] : name;
        for (var i = 0; i + 1 < ParameterNames.Length; i += 2)
        {
            if (ParameterNames[i] == plain)
                return ParameterNames[i + 1] + name[plain.Length..];
        }
        return name;
    }

    /// <summary>A function's name in the culture's language (SUMME for SUM); the name itself where the culture has no other.</summary>
    internal string FunctionName(string name) => Language.FunctionName(name);

    /// <summary>The English name of a function written in the culture's language (SUM for SUMME); the name itself where it is no name of the culture's.</summary>
    internal string EnglishFunction(string name) => Language.EnglishFunction(name);

    /// <summary>An error value's name as the culture shows it: #N/A is #NV in German.</summary>
    internal string ErrorText(CellError error) => Language.ErrorText(error);

    /// <summary>The error value a text names in the culture's language (letters in either case): "#NV" in German, where "#N/A" names none.</summary>
    internal bool TryParseError(ReadOnlySpan<char> text, out CellError error)
    {
        foreach (var candidate in CellErrors.All)
        {
            if (Language.IsError(text, candidate))
            {
                error = candidate;
                return true;
            }
        }
        error = CellError.Value;
        return false;
    }

    /// <summary>
    /// A sheet's name as a formula writes it before the exclamation mark: between apostrophes (its own doubled)
    /// unless it is a plain word that cannot be taken for anything else: a cell, a row or column named by numbers
    /// (in English or in the culture's letters), a logical value. Measured from what ADDRESS gives.
    /// </summary>
    internal string SheetName(string name)
    {
        if (name.Length == 0)
            return name;
        // A workbook's name in brackets may stand before the sheet's.
        var sheet = name.AsSpan();
        if (sheet[0] == '[' && sheet.IndexOf(']') is > 1 and var close)
        {
            if (!Word(sheet[1..close], first: false))
                return Quoted(name);
            sheet = sheet[(close + 1)..];
            if (sheet.Length == 0)
                return name;
        }
        return Word(sheet, first: true) && !Reserved(sheet) ? name : Quoted(name);

        static string Quoted(string name) => "'" + name.Replace("'", "''") + "'";

        static bool Word(ReadOnlySpan<char> text, bool first)
        {
            for (var i = 0; i < text.Length; i++)
            {
                var c = text[i];
                var begins = char.IsLetter(c) || c is '_' or '\\' || c > 0x7F && char.IsLetterOrDigit(c)
                             || char.GetUnicodeCategory(c) == System.Globalization.UnicodeCategory.LetterNumber;
                if (begins)
                    continue;
                var follows = char.IsAsciiDigit(c) || c is '.' or '?' || c > 0x7F && char.GetUnicodeCategory(c) == System.Globalization.UnicodeCategory.CurrencySymbol;
                if (!follows || first && i == 0)
                    return false;
            }
            return true;
        }
    }

    /// <summary>
    /// Whether a word reads as rows and columns by their numbers in the culture's letters (in German Z, S, ZS, Z1S1): such
    /// a word is no name in a formula, where it is typed Excel refuses it (=Z in German), where a formula has it as a name
    /// it is shown between apostrophes (='z'). Only LET and LAMBDA may give one (=LET(z;1;z+1)). Measured: the letters alone
    /// (Z, S, ZS, not ZA) or a number there is behind one of them, whatever follows it (Z2X, ZS1X, Z1S99999, not Z2.A,
    /// which is a field of a cell's), where it is one of a row or a column (not Z0, Z0S1, Z1048577 or S99999X).
    /// </summary>
    internal bool IsByNumbers(ReadOnlySpan<char> word)
    {
        var at = 0;
        if (at < word.Length && char.ToUpperInvariant(word[at]) == RowLetter)
        {
            at++;
            if (Numbered(word, ref at, Grid.Rows) is { } row)
                return row;
        }
        if (at < word.Length && char.ToUpperInvariant(word[at]) == ColumnLetter)
        {
            at++;
            if (Numbered(word, ref at, Grid.Columns) is { } column)
                return column;
        }
        return at > 0 && at == word.Length;

        // Whether the digits at a place, if there are any, are the number of a row or a column.
        static bool? Numbered(ReadOnlySpan<char> word, ref int at, int most)
        {
            var (start, number) = (at, 0);
            while (at < word.Length && char.IsAsciiDigit(word[at]))
                number = Math.Min(number * 10 + (word[at++] - '0'), Grid.Rows + 1);
            return at == start ? null : number > 0 && number <= most && (at == word.Length || word[at] != '.');
        }
    }

    /// <summary>R, R1, C, C1, RC, R1C, RC1, R1C1.</summary>
    static bool ByNumbers(ReadOnlySpan<char> word, char row, char column)
    {
        var at = 0;
        var any = false;
        if (at < word.Length && char.ToUpperInvariant(word[at]) == row)
        {
            any = true;
            at++;
            while (at < word.Length && char.IsAsciiDigit(word[at]))
                at++;
        }
        if (at < word.Length && char.ToUpperInvariant(word[at]) == column)
        {
            any = true;
            at++;
            while (at < word.Length && char.IsAsciiDigit(word[at]))
                at++;
        }
        return any && at == word.Length;
    }

    /// <summary>Whether a formula shows a name between apostrophes: one that is a cell without them, or rows and columns by their numbers.</summary>
    internal bool NeedsQuotes(ReadOnlySpan<char> name) => IsByNumbers(name) || CellRef.TryParse(name, out _) && !name.Contains('$');

    /// <summary>Whether a word reads as something else than a name: a logical value, a cell (A1), or rows and columns by numbers (R1C1, in the culture's letters too).</summary>
    bool Reserved(ReadOnlySpan<char> word)
    {
        if (IsTrue(word) || IsFalse(word))
            return true;
        if (CellRef.TryParse(word, out _))
            return true;
        return ByNumbers(word, 'R', 'C') || ByNumbers(word, RowLetter, ColumnLetter) || BeginsByNumbers(word);

        // A row and a column with their numbers at the start, in either language's letters, whatever follows: R1S1, Z1S1a.
        bool BeginsByNumbers(ReadOnlySpan<char> word)
        {
            var at = 0;
            if (at >= word.Length || char.ToUpperInvariant(word[at]) is var r && r != 'R' && r != RowLetter)
                return false;
            var digits = ++at;
            while (at < word.Length && char.IsAsciiDigit(word[at]))
                at++;
            if (at == digits || at >= word.Length || char.ToUpperInvariant(word[at]) is var c && c != 'C' && c != ColumnLetter)
                return false;
            digits = ++at;
            while (at < word.Length && char.IsAsciiDigit(word[at]))
                at++;
            return at > digits;
        }
    }
}
