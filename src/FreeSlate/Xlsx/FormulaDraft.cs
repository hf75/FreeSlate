using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

/// <summary>What a piece of a formula is.</summary>
public enum FormulaTokenKind
{
    /// <summary>A sign that calculates, compares or joins, and the equals sign the formula begins with.</summary>
    Operator,
    /// <summary>What separates arguments, or the items of an array constant.</summary>
    Separator,
    /// <summary>A parenthesis, or the brace of an array constant, that opens.</summary>
    Open,
    Close,
    Number,
    /// <summary>A text between quotes; one still being typed goes to the end.</summary>
    Text,
    Logical,
    Error,
    /// <summary>Cells named by their place: B3, $A$1:C4, B:D, Data!A1.</summary>
    Reference,
    /// <summary>A defined name, a parameter of LET or LAMBDA, or a word that means nothing yet.</summary>
    Name,
    /// <summary>A table or a part of one: Sales, Sales[Amount], [@Amount].</summary>
    Table,
    /// <summary>A function's name; the parenthesis after it is a piece of its own.</summary>
    Function,
    /// <summary>A field of the value before it, with its dot: .Population, .[First name]; the dot alone while the name is still to come.</summary>
    Field,
    Space,
    /// <summary>What no formula holds at that place.</summary>
    Unknown,
}

/// <summary>A piece of a formula being typed.</summary>
/// <param name="Start">The place of its first character in the text.</param>
/// <param name="Range">The cells it names, where it names some: what an application frames in the color of the piece.</param>
/// <param name="Partner">Of a parenthesis the number of the piece that closes or opens it; -1 where that is missing.</param>
public readonly record struct FormulaToken(FormulaTokenKind Kind, int Start, int Length, SheetRange? Range = null, int Partner = -1)
{
    /// <summary>The place behind its last character.</summary>
    public int End => Start + Length;
}

/// <summary>The function whose arguments a place in a formula lies among.</summary>
/// <param name="Name">The name as it was typed.</param>
/// <param name="Function">What the workbook knows of the function; null for one it does not know.</param>
/// <param name="Argument">The number of the argument at that place, from 0.</param>
/// <param name="Start">Where the function's name begins in the text.</param>
public readonly record struct FormulaPlace(string Name, FunctionDescription? Function, int Argument, int Start);

public enum SuggestionKind
{
    Function,
    Name,
    Table,
    /// <summary>A column of the table named before the bracket.</summary>
    Column,
    /// <summary>A word for a part of a table: #All, #Headers.</summary>
    Part,
    /// <summary>A field of the rich value before the dot.</summary>
    Field,
}

/// <summary>What a word being typed could become.</summary>
public readonly record struct FormulaSuggestion(SuggestionKind Kind, string Text, FunctionDescription? Function = null);

/// <summary>
/// A formula while it is typed into a cell, in the language of the workbook and with cells named the way it shows them
/// (<see cref="Workbook.ReferenceStyle"/>), finished or not: its pieces and the cells they name, the function and
/// argument at the caret, what a word begun could become, and the changes a formula bar makes for the user. A draft does
/// not change; what changes the text gives another.
/// <code>
/// var draft = sheet.Draft("C1", "=SUM(A1:A3,ro");
/// draft.PlaceAt(13);          // SUM, its second argument
/// draft.Suggest(13);          // ROMAN, ROUND, ROUNDDOWN …
/// </code>
/// </summary>
public sealed partial class FormulaDraft
{
    readonly Worksheet sheet;
    readonly int row, column;
    readonly Culture culture;

    /// <summary>Whether cells are named by numbers (R1C1), as the workbook shows them or this formula has to be read.</summary>
    readonly bool byNumbers;
    readonly List<FormulaToken> tokens = [];

    internal FormulaDraft(Worksheet sheet, int row, int column, string text)
    {
        (this.sheet, this.row, this.column, Text, culture) = (sheet, row, column, text, sheet.Workbook.Culture);
        byNumbers = sheet.Workbook.ReferenceStyle == ReferenceStyle.R1C1;
        if (text.Length > 0 && text[0] is '=' or '+' or '-')
            Scan();
        if (!byNumbers && GivesCell())
        {
            // Where LET or LAMBDA gives a name that is a cell's, Excel reads the whole of the formula by numbers, and every
            // cell of it is a name (see FormulaParser).
            byNumbers = true;
            tokens.Clear();
            Scan();
        }
    }

    public string Text { get; }

    /// <summary>Whether the text is a formula: it begins with an equals sign, or with a sign and is no number.</summary>
    public bool IsFormula => tokens.Count > 0 && (Text[0] == '=' || tokens.Exists(t => t.Kind is FormulaTokenKind.Reference or FormulaTokenKind.Function or FormulaTokenKind.Name or FormulaTokenKind.Table or FormulaTokenKind.Open));

    /// <summary>The pieces of the formula from its first character to its last; none where the text is none.</summary>
    public IReadOnlyList<FormulaToken> Tokens => tokens;

    /// <summary>The piece a caret stands in or behind; null at the beginning of the text.</summary>
    public FormulaToken? TokenAt(int position)
    {
        foreach (var token in tokens)
        {
            if (token.Start < position && position <= token.End)
                return token;
        }
        return null;
    }

    /// <summary>The innermost function whose parentheses hold a place, and which of its arguments the place is in; null outside of any.</summary>
    public FormulaPlace? PlaceAt(int position)
    {
        var open = new Stack<(int Function, int Argument)>();
        for (var i = 0; i < tokens.Count && tokens[i].End <= position; i++)
        {
            if (tokens[i].Kind == FormulaTokenKind.Open)
                open.Push((i > 0 && tokens[i - 1].Kind == FormulaTokenKind.Function ? i - 1 : -1, 0));
            else if (tokens[i].Kind == FormulaTokenKind.Close && open.Count > 0)
                open.Pop();
            else if (tokens[i].Kind == FormulaTokenKind.Separator && open.TryPop(out var inner))
                open.Push(inner with { Argument = inner.Argument + 1 });
        }
        foreach (var (function, argument) in open)
        {
            if (function < 0)
                continue;
            var name = Text.Substring(tokens[function].Start, tokens[function].Length);
            return new FormulaPlace(name, sheet.Workbook.WorksheetFunction(name), argument, tokens[function].Start);
        }
        return null;
    }

    /// <summary>
    /// What the word before a caret could become: functions, names and tables that begin with it, by the alphabet; behind
    /// a table's bracket its columns and the words for its parts; behind the dot after a rich value its fields.
    /// </summary>
    public IReadOnlyList<FormulaSuggestion> Suggest(int position)
    {
        var list = new List<FormulaSuggestion>();
        if (TokenAt(position) is not { } token || Word(token, position) is not { } start)
            return list;
        var word = Text[start..position];
        var book = sheet.Workbook;
        if (token.Kind == FormulaTokenKind.Field)
        {
            foreach (var name in FieldsBefore(token))
                Offer(SuggestionKind.Field, name);
            return list;
        }
        if (token.Kind == FormulaTokenKind.Table && Text.AsSpan(token.Start, position - token.Start).Contains('['))
        {
            if (TableOf(token) is not { } table)
                return list;
            foreach (var column in table.Columns)
                Offer(SuggestionKind.Column, RangeTables.Escape(column.Name));
            foreach (var part in (string[])[culture.TableAll, culture.TableData, culture.TableHeaders, culture.TableTotals])
                Offer(SuggestionKind.Part, part);
            return list;
        }
        if (word.Length == 0 || token.Kind is not (FormulaTokenKind.Name or FormulaTokenKind.Function or FormulaTokenKind.Table or FormulaTokenKind.Logical or FormulaTokenKind.Reference))
            return list;
        foreach (var function in book.WorksheetFunctions)
        {
            if (function.IsListed)
                Offer(SuggestionKind.Function, function.Name, function);
        }
        foreach (var name in book.Names)
        {
            if (!name.Hidden && !name.IsBuiltIn && (name.Sheet == null || name.Sheet == sheet) && !list.Exists(s => s.Kind == SuggestionKind.Name && s.Text.Equals(name.Name, StringComparison.OrdinalIgnoreCase)))
                Offer(SuggestionKind.Name, name.Name);
        }
        foreach (var table in book.Tables)
            Offer(SuggestionKind.Table, table.Name);
        list.Sort((a, b) => string.Compare(a.Text, b.Text, StringComparison.OrdinalIgnoreCase));
        return list;

        void Offer(SuggestionKind kind, string text, FunctionDescription? function = null)
        {
            if (culture.Language.Begins(text, word))
                list.Add(new FormulaSuggestion(kind, text, function));
        }
    }

    /// <summary>Puts a suggestion in place of the word at a caret; a function gets its parenthesis.</summary>
    /// <param name="caret">Where the caret stands afterwards.</param>
    public FormulaDraft Complete(int position, FormulaSuggestion suggestion, out int caret)
    {
        caret = position;
        if (TokenAt(position) is not { } token || Word(token, position) is not { } start)
            return this;
        if (token.Kind == FormulaTokenKind.Field && suggestion.Kind == SuggestionKind.Field)
        {
            // The whole name, in brackets where it needs them.
            var field = "." + FormulaParser.FieldName(suggestion.Text, bracketed: false);
            caret = token.Start + field.Length;
            return With(token.Start, token.End, field);
        }
        var end = position;
        while (end < token.End && (char.IsLetterOrDigit(Text[end]) || Text[end] is '_' or '.'))
            end++;
        var opens = suggestion.Kind == SuggestionKind.Function;
        var there = opens && end < Text.Length && Text[end] == '(';
        var word = suggestion.Text + (opens && !there ? "(" : "");
        caret = start + word.Length + (there ? 1 : 0);
        return With(start, end, word);
    }

    /// <summary>
    /// Changes the dollar signs of the reference at a caret to the next of the four ways, as Excel's F4 does: A1, $A$1,
    /// A$1, $A1; both ends of a range alike. By numbers these are RC[1], R30C5, R30C[1], RC5.
    /// </summary>
    /// <param name="caret">Where the caret stands afterwards: behind the reference.</param>
    public FormulaDraft CycleAbsolute(int position, out int caret)
    {
        caret = position;
        var at = tokens.FindIndex(t => t.Kind == FormulaTokenKind.Reference && t.Start <= position && position <= t.End);
        if (at < 0)
            return this;
        var token = tokens[at];
        var written = Text.AsSpan(token.Start, token.Length);
        var first = written.LastIndexOf('!') + 1;
        if (byNumbers)
        {
            if (Cycled(token.Start + first) is not { } cycled)
                return this;
            caret = token.Start + first + cycled.Length;
            return With(token.Start + first, token.End, cycled);
        }
        var ends = written[first..].ToString().Split(':');
        // Whole columns and whole rows have one sign to give.
        var letters = ends[0].Any(char.IsLetter);
        var digits = ends[0].Any(char.IsAsciiDigit);
        var (columnFixed, rowFixed) = (letters && ends[0][0] == '$', digits && ends[0].LastIndexOf('$') is var sign && sign >= 0 && char.IsAsciiDigit(ends[0][sign + 1]));
        (columnFixed, rowFixed) = letters && digits
            ? (columnFixed, rowFixed) switch { (false, false) => (true, true), (true, true) => (false, true), (false, true) => (true, false), _ => (false, false) }
            : (letters && !columnFixed, digits && !rowFixed);
        for (var i = 0; i < ends.Length; i++)
        {
            var plain = ends[i].Replace("$", "");
            var split = plain.AsSpan().IndexOfAnyInRange('0', '9');
            var (name, number) = split < 0 ? (plain, "") : (plain[..split], plain[split..]);
            ends[i] = (name.Length > 0 && columnFixed ? "$" : "") + name + (number.Length > 0 && rowFixed ? "$" : "") + number;
        }
        var text = string.Concat(written[..first], string.Join(':', ends));
        caret = token.Start + text.Length;
        return With(token.Start, token.End, text);
    }

    /// <summary>
    /// Whether a click on a cell puts a reference to it at a caret, as in Excel while a formula is typed: behind an
    /// operator, a separator or an opened parenthesis; anywhere else the click ends the typing.
    /// </summary>
    public bool TakesReference(int position)
    {
        var last = tokens.FindLast(t => t.End <= position && t.Kind != FormulaTokenKind.Space);
        return IsFormula && (TokenAt(position) is null || TokenAt(position)!.Value.End == position)
               && (last.Kind is FormulaTokenKind.Separator or FormulaTokenKind.Open || last is { Kind: FormulaTokenKind.Operator, Length: > 0 } && Text[last.Start] is not ('%' or '#'));
    }

    /// <summary>
    /// Puts a reference to cells at a caret, in place of the one the caret stands behind: what a click on cells does
    /// while a formula is typed, and drawing on with the mouse. Parts of tables are named by their names, as Excel does.
    /// </summary>
    /// <param name="caret">Where the caret stands afterwards: behind the reference.</param>
    /// <param name="tables">Whether tables are named; else cells by their places.</param>
    public FormulaDraft Point(int position, SheetRange cells, out int caret, bool tables = true)
    {
        var (start, end) = (position, position);
        if (TokenAt(position) is { Kind: FormulaTokenKind.Reference or FormulaTokenKind.Table } token && token.End == position)
            (start, end) = (token.Start, token.End);
        var text = tables && InTable(cells) is { } part ? part
            : (cells.Sheet == sheet ? "" : culture.SheetName(cells.Sheet.Name, byNumbers) + "!")
              + (byNumbers ? cells.Range.Address(false, false, ReferenceStyle.R1C1, new CellRef(row, column), culture) : cells.Range.ToString());
        caret = start + text.Length;
        return With(start, end, text);
    }

    /// <summary>The draft with other text from one place to another.</summary>
    public FormulaDraft With(int start, int end, string text) => new(sheet, row, column, string.Concat(Text.AsSpan(0, start), text, Text.AsSpan(end)));

    public override string ToString() => Text;

    /// <summary>Where the word before a caret begins that can be completed: after a table's bracket that of a column.</summary>
    int? Word(FormulaToken token, int position)
    {
        var written = Text.AsSpan(token.Start, position - token.Start);
        if (token.Kind == FormulaTokenKind.Field)
            return written.EndsWith("]") ? null : token.Start + (written.StartsWith(".[") ? 2 : 1);
        if (token.Kind == FormulaTokenKind.Table && written.IndexOf('[') >= 0)
        {
            var at = written.LastIndexOfAny('[', '@');
            return written[at..].Contains(']') ? null : token.Start + at + 1;
        }
        return token.Start + written.LastIndexOf('!') + 1;
    }

    /// <summary>The table a piece names, or the formula's own.</summary>
    Table? TableOf(FormulaToken token)
    {
        var name = Text.AsSpan(token.Start, token.Length);
        var bracket = name.IndexOf('[');
        return bracket == 0 ? sheet.Workbook.Tables.At(sheet, row, column) : sheet.Workbook.Tables[(bracket < 0 ? name : name[..bracket]).ToString()];
    }

    /// <summary>Cells as a formula names them by their table, where they are a part of it that has a name: its data, headers, totals or the formula's row, of one column, some or all.</summary>
    string? InTable(SheetRange cells)
    {
        var range = cells.Range;
        if (sheet.Workbook.Tables.At(cells.Sheet, range.Row, range.Column) is not { } table || !table.Range.Contains(range) || table.HeaderRows == 0)
            return null;
        var (all, data) = (table.Range, table.DataRange);
        string? rows;
        if (range.Rows == 1 && range.Row == row && cells.Sheet == sheet && data.Contains(range) && !(range.Column <= column && column <= range.LastColumn))
            rows = "[#This Row]";
        else if ((range.Row, range.LastRow) == (data.Row, data.LastRow))
            rows = "";
        else if ((range.Row, range.LastRow) == (all.Row, all.LastRow))
            rows = "[#All]";
        else if ((range.Row, range.LastRow) == (all.Row, all.Row))
            rows = "[#Headers]";
        else if (table.TotalsRows > 0 && (range.Row, range.LastRow) == (all.LastRow, all.LastRow))
            rows = "[#Totals]";
        else if ((range.Row, range.LastRow) == (all.Row, data.LastRow))
            rows = "[#Headers],[#Data]";
        else if ((range.Row, range.LastRow) == (data.Row, all.LastRow))
            rows = "[#Data],[#Totals]";
        else
            return null;
        string Column(int at) => "[" + RangeTables.Escape(table.Columns[at - all.Column].Name) + "]";
        var columns = range.Columns == all.Columns ? "" : range.Columns == 1 ? Column(range.Column) : Column(range.Column) + ":" + Column(range.LastColumn);
        var specifier = (rows, columns) switch
        {
            ("", "") => "[]",
            ("", _) => range.Columns == 1 ? columns : "[" + columns + "]",
            (_, "") => rows.Contains(',') ? "[" + rows + "]" : rows,
            _ => "[" + rows + "," + columns + "]",
        };
        var parts = new ParsedFormula(new TableRefNode(table.Name, specifier), "");
        if (sheet.Workbook.Tables.At(sheet, row, column) == table)
            parts = new OwnTableNames(table.Name).Of(parts);
        return FormulaWriter.Show(parts, row, column, culture);
    }

    void Add(FormulaTokenKind kind, int start, int end, SheetRange? range = null) => tokens.Add(new FormulaToken(kind, start, end - start, range));

    void Scan()
    {
        Add(FormulaTokenKind.Operator, 0, 1);
        var open = new Stack<int>();
        var braces = 0;
        for (var at = 1; at < Text.Length;)
        {
            var (start, c) = (at, Text[at]);
            if (c is ' ' or '\n' or '\r' or '\t' or '\u00a0')
            {
                while (at < Text.Length && Text[at] is ' ' or '\n' or '\r' or '\t' or '\u00a0')
                    at++;
                Add(FormulaTokenKind.Space, start, at);
            }
            else if (c == '"')
            {
                at = Quoted(at, '"');
                Add(FormulaTokenKind.Text, start, at);
            }
            else if (c is '(' or '{')
            {
                open.Push(tokens.Count);
                braces += c == '{' ? 1 : 0;
                Add(FormulaTokenKind.Open, start, ++at);
            }
            else if (c is ')' or '}')
            {
                braces -= c == '}' && braces > 0 ? 1 : 0;
                var fits = open.TryPeek(out var partner) && Text[tokens[partner].Start] == (c == ')' ? '(' : '{');
                if (fits)
                {
                    open.Pop();
                    tokens[partner] = tokens[partner] with { Partner = tokens.Count };
                }
                tokens.Add(new FormulaToken(FormulaTokenKind.Close, start, 1, null, fits ? partner : -1));
                at++;
            }
            else if (braces > 0 ? c == culture.ArrayColumnSeparator || c == culture.ArrayRowSeparator : c == culture.ListSeparator)
                Add(FormulaTokenKind.Separator, start, ++at);
            else if (c == '.' && Field(start, out at))
                Add(FormulaTokenKind.Field, start, at);
            // Where rows of an array are separated by colons, as in Russian, {1:2} holds two numbers and not two rows of the sheet.
            else if (!(braces > 0 && culture.ArrayRowSeparator == ':') && Cells(start, out at, out var range))
                Add(FormulaTokenKind.Reference, start, at, range);
            else if (Number(start, out at))
                Add(FormulaTokenKind.Number, start, at);
            else if (c == '#')
                Hash(start, out at);
            else if ((c is '\'' or '_' || char.IsLetter(c)) && OtherProgram(start, out at))
                Add(FormulaTokenKind.Name, start, at);
            else if (c is '[' or '\'' or '_' or '\\' || char.IsLetter(c))
                Word(start, out at);
            else if (c is '+' or '-' or '*' or '/' or '^' or '&' or '=' or '<' or '>' or '%' or ':' or '@')
            {
                at += c is '<' && at + 1 < Text.Length && Text[at + 1] is '=' or '>' || c is '>' && at + 1 < Text.Length && Text[at + 1] == '=' ? 2 : 1;
                Add(FormulaTokenKind.Operator, start, at);
            }
            else
                Add(FormulaTokenKind.Unknown, start, ++at);
        }
    }

    /// <summary>Whether LET or LAMBDA gives a name that is a cell's, which it does where a separator follows it: =LET(x1,1,x1+1).</summary>
    bool GivesCell()
    {
        for (var i = 0; i + 2 < tokens.Count; i++)
        {
            if (tokens[i].Kind != FormulaTokenKind.Function)
                continue;
            var name = culture.EnglishFunction(Text.Substring(tokens[i].Start, tokens[i].Length));
            var step = name.Equals("LET", StringComparison.OrdinalIgnoreCase) ? 2 : name.Equals("LAMBDA", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
            if (step == 0)
                continue;
            // The arguments that are one piece, a cell or a cell in brackets.
            var (depth, argument, pieces, given) = (0, 0, 0, false);
            for (var j = i + 2; j < tokens.Count && depth >= 0; j++)
            {
                var piece = tokens[j];
                if (piece.Kind == FormulaTokenKind.Separator && depth == 0)
                {
                    if (given && pieces == 1 && argument % step == 0)
                        return true;
                    (argument, pieces, given) = (argument + 1, 0, false);
                }
                else if (piece.Kind != FormulaTokenKind.Space)
                {
                    pieces++;
                    depth += piece.Kind == FormulaTokenKind.Open ? 1 : piece.Kind == FormulaTokenKind.Close ? -1 : 0;
                    var written = Text.AsSpan(piece.Start, piece.Length);
                    given = !written.Contains('$') && CellRef.TryParse(written is ['[', .. var inner, ']'] ? inner : written, out _);
                }
            }
        }
        return false;
    }

    /// <summary>The place behind the closing one of two marks; the mark doubled is one of the text.</summary>
    int Quoted(int at, char mark)
    {
        for (at++; at < Text.Length; at++)
        {
            if (Text[at] != mark)
                continue;
            if (at + 1 < Text.Length && Text[at + 1] == mark)
                at++;
            else
                return at + 1;
        }
        return at;
    }

    /// <summary>An error value by its name, or the sign for the cells a formula fills (A1#).</summary>
    void Hash(int start, out int at)
    {
        if (culture.Language.ErrorAt(Text.AsSpan(start), out _) is > 0 and var length)
        {
            Add(FormulaTokenKind.Error, start, at = start + length);
            return;
        }
        at = start + 1;
        if (tokens[^1].Kind is FormulaTokenKind.Reference or FormulaTokenKind.Name or FormulaTokenKind.Close)
        {
            Add(FormulaTokenKind.Operator, start, at);
            return;
        }
        while (at < Text.Length && (char.IsLetter(Text[at]) || Text[at] is '/' or '!'))
            at++;
        Add(FormulaTokenKind.Unknown, start, at);
    }

    /// <summary>
    /// What another program gives (DDE), one name from the program to the item, also while it is still being typed:
    /// Prices|Bank!Euro, Excel|'[a b.xlsx]Sheet1'!'R1C1'.
    /// </summary>
    bool OtherProgram(int start, out int at)
    {
        at = Part(start);
        if (at >= Text.Length || Text[at] != '|')
            return false;
        at++;
        if (at < Text.Length && Text[at] == '[' && Text.IndexOf(']', at) is > 0 and var close)
            at = close + 1;
        at = Part(at);
        if (at < Text.Length && Text[at] == '!')
            at = Part(at + 1);
        return true;

        int Part(int from)
        {
            if (from < Text.Length && Text[from] == '\'')
                return Quoted(from, '\'');
            while (from < Text.Length && FormulaParser.IsNameChar(Text[from]))
                from++;
            return from;
        }
    }

    bool Number(int start, out int at)
    {
        at = start;
        while (at < Text.Length && char.IsAsciiDigit(Text[at]))
            at++;
        var digits = at - start;
        if (at < Text.Length && Text[at] == culture.DecimalSeparator)
        {
            at++;
            while (at < Text.Length && char.IsAsciiDigit(Text[at]))
                (at, digits) = (at + 1, digits + 1);
        }
        if (digits == 0)
        {
            at = start;
            return false;
        }
        if (at < Text.Length && Text[at] is 'e' or 'E')
        {
            var sign = at + 1 < Text.Length && Text[at + 1] is '+' or '-' ? at + 2 : at + 1;
            if (sign < Text.Length && char.IsAsciiDigit(Text[sign]))
            {
                at = sign;
                while (at < Text.Length && char.IsAsciiDigit(Text[at]))
                    at++;
            }
        }
        return true;
    }

    /// <summary>A sheet's name with its exclamation mark: the place behind it, or where it was looked for where there is none; several sheets or another workbook are none of this workbook's.</summary>
    int Prefix(int start, out Worksheet? named)
    {
        named = sheet;
        var at = start;
        if (at < Text.Length && Text[at] == '\'')
        {
            at = Quoted(at, '\'');
            if (at >= Text.Length || Text[at] != '!')
                return start;
            var name = Text[(start + 1)..(at - 1)].Replace("''", "'");
            named = sheet.Workbook.Sheet(name);
            return at + 1;
        }
        if (at < Text.Length && Text[at] == '[')
        {
            at = Text.IndexOf(']', at) + 1;
            if (at == 0)
                return start;
        }
        while (at < Text.Length && (char.IsLetterOrDigit(Text[at]) || Text[at] is '_' or '.' or '\\' or '?' or ':'))
            at++;
        if (at == start || at >= Text.Length || Text[at] != '!')
            return start;
        named = sheet.Workbook.Sheet(Text[start..at]);
        return at + 1;
    }

    /// <summary>Reads cells named by their place.</summary>
    bool Cells(int start, out int end, out SheetRange? range)
    {
        range = null;
        end = start;
        var first = Prefix(start, out var named);
        if (byNumbers)
        {
            if (Numbers(first, out var behind) is not { } cells)
                return false;
            end = behind;
            range = named != null ? new SheetRange(named, cells.Resolve(row, column)) : null;
            return true;
        }
        if (End(first) is not { } one)
            return false;
        var last = one;
        // The sign of the cells a formula fills belongs to the cell before it alone: F5:F7# are two references.
        if (one.At < Text.Length && Text[one.At] == ':' && End(one.At + 1) is { } two && (two.Row >= 0, two.Column >= 0) == (one.Row >= 0, one.Column >= 0)
            && !(two.At < Text.Length && Text[two.At] == '#' && two is { Row: >= 0, Column: >= 0 }))
            last = two;
        else if (one.Row < 0 || one.Column < 0)
            return false;
        end = last.At;
        if (named != null)
        {
            var (top, bottom) = one.Row < 0 ? (0, Grid.Rows - 1) : (Math.Min(one.Row, last.Row), Math.Max(one.Row, last.Row));
            var (left, right) = one.Column < 0 ? (0, Grid.Columns - 1) : (Math.Min(one.Column, last.Column), Math.Max(one.Column, last.Column));
            range = new SheetRange(named, new RangeRef(top, left, bottom, right));
        }
        return true;
    }

    /// <summary>A cell, a column or a row (-1 for what it does not name) at a place where nothing else goes on.</summary>
    (int Row, int Column, int At)? End(int at)
    {
        var (row, column) = (-1, -1);
        if (at < Text.Length && Text[at] == '$')
            at++;
        var start = at;
        while (at < Text.Length && char.IsAsciiLetter(Text[at]))
            at++;
        if (at > start)
        {
            if (at - start > 3 || (column = CellRef.ColumnIndex(Text.AsSpan(start, at - start))) is < 0 or >= Grid.Columns)
                return null;
            if (at < Text.Length && Text[at] == '$')
                at++;
        }
        start = at;
        while (at < Text.Length && char.IsAsciiDigit(Text[at]))
            at++;
        if (at > start && (at - start > 7 || (row = int.Parse(Text.AsSpan(start, at - start), System.Globalization.CultureInfo.InvariantCulture) - 1) is < 0 or >= Grid.Rows))
            return null;
        if (row < 0 && column < 0 || at > 0 && Text[at - 1] == '$')
            return null;
        // LOG10( is a function, A1! a sheet, A1B a name; A1.Name is a cell and a field of its value.
        return at < Text.Length && (char.IsLetterOrDigit(Text[at]) || Text[at] is '_' or '(' or '!' or '[' or '\\' or '$' || Text[at] == '.' && !Fielded(at)) ? null : (row, column, at);
    }

    /// <summary>Reads a function's name, a logical value, a name or a table.</summary>
    void Word(int start, out int at)
    {
        var first = Prefix(start, out var named);
        at = first;
        while (at < Text.Length && (char.IsLetterOrDigit(Text[at]) || Text[at] is '_' or '.' or '\\' or '?'))
            at++;
        var name = Text[first..at];
        if (name.Length == 0 && first < Text.Length && Text[first] == '\'' && Quoted(first, '\'') is var closed && closed > first + 2 && Text[closed - 1] == '\''
            && culture.ReadsByNumbers(Text.AsSpan(first + 1, closed - first - 2)))
        {
            // A name that would be rows or columns by their numbers without its apostrophes (='z' in German).
            (name, at) = (Text[(first + 1)..(closed - 1)], closed);
        }
        var book = sheet.Workbook;
        if (at < Text.Length && Text[at] == '[' && (name.Length > 0 || start == at))
        {
            // The specifier up to its closing bracket; behind an apostrophe a bracket is one of a column's name.
            var depth = 0;
            do
            {
                depth += Text[at] == '[' ? 1 : Text[at] == ']' ? -1 : 0;
                at += Text[at] == '\'' ? 2 : 1;
            }
            while (depth > 0 && at < Text.Length);
            at = Math.Min(at, Text.Length);
            var table = name.Length > 0 ? book.Tables[name] : book.Tables.At(sheet, row, column);
            Add(FormulaTokenKind.Table, start, at, table != null && StructuredReference.Parse(name, Text[(first + name.Length)..at], culture) is { } reference && reference.Area(table, row, out var area) == null
                ? new SheetRange(table.Sheet, area) : null);
        }
        else if (name.Length == 0)
        {
            // Cells that are gone (Data!#REF!).
            var gone = culture.ErrorText(CellError.Reference);
            if (first > start && culture.Language.Begins(Text.AsSpan(first), gone))
            {
                Add(FormulaTokenKind.Error, start, at = first + gone.Length);
                return;
            }
            if (at == start)
                at = Text[start] == '\'' ? Quoted(start, '\'') : start + 1;
            Add(FormulaTokenKind.Unknown, start, at);
        }
        else if (at < Text.Length && Text[at] == '(')
            Add(FormulaTokenKind.Function, start, at);
        else if (first == start && (culture.IsTrue(name) || culture.IsFalse(name)))
            Add(FormulaTokenKind.Logical, start, at);
        else if (first == start && book.Names.Find(name, sheet) == null && book.Tables[name] is { } table)
            Add(FormulaTokenKind.Table, start, at, new SheetRange(table.Sheet, table.DataRange));
        else
        {
            var target = book.Names.Find(name, named)?.Parts?.Root as RefNode;
            var holder = target?.Sheet switch { null => sheet, { Book: null, Last: null, First: { } other } => book.Sheet(other), _ => null };
            Add(FormulaTokenKind.Name, start, at, target != null && holder != null ? new SheetRange(holder, target.Resolve(row, column)) : null);
        }
    }
}
