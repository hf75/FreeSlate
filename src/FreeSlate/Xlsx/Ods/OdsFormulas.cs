using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// Formulas of OpenDocument spreadsheets (OpenFormula, ODF 1.3 part 4: "of:=SUM([.A1:.B2])") as the formulas a workbook
/// file holds ("SUM(A1:B2)"), as Excel turns them opening a file: references in brackets become references of Excel's
/// notation ([$Sheet1.A1] Sheet1!A1, [$Sheet1.A1:$Sheet3.B2] Sheet1:Sheet3!A1:B2), semicolons between arguments commas,
/// the union (~) a comma in parentheses, the intersection (!) a blank, array constants written with commas and
/// semicolons, functions by Excel's names with the prefixes files give newer ones, named expressions ($$Name) by
/// their names, blanks kept where they stand (measured: "DATE(2020; 3; 1)" is "DATE(2020, 3, 1)"), the implicit
/// intersection (COM.MICROSOFT.SINGLE) left out, as a formula that is no dynamic array implies it. The names of a LET get
/// their prefixes where another program wrote them without; Excel reads no such formula.
/// </summary>
static class OdsFormulas
{
    /// <summary>
    /// The formula of a table:formula attribute without its equals sign; null where it is no formula Excel reads (a
    /// namespace it does not know, a text it cannot read).
    /// </summary>
    /// <param name="sheets">The sheets the workbook names otherwise than the file, by the file's names.</param>
    /// <param name="labels">Gives the cells a label stands for ('Sales'), null for one it does not know; without it no formula with a label is read.</param>
    /// <param name="files">Gives the number the workbook knows another file by, from its address and the sheets named of it; without it no formula that refers to one is read.</param>
    public static string? Read(string formula, IReadOnlyDictionary<string, string>? sheets = null, Func<string, string?>? labels = null, Func<string, IEnumerable<string>, int>? files = null)
    {
        var text = formula;
        // The namespace prefix: of: (OpenFormula), oooc: (OpenOffice.org's own, nearly the same), msoxl: (Excel's own notation).
        var colon = text.IndexOf(':');
        var equals = text.IndexOf('=');
        var excel = false;
        if (colon > 0 && (equals < 0 || colon < equals))
        {
            var prefix = text[..colon];
            // Excel reads OpenFormula and its own notation only (measured: formulas of oooc: are left out, their values kept).
            if (prefix is "msoxl")
                excel = true;
            else if (prefix is not "of")
                return null;
            text = text[(colon + 1)..];
        }
        text = text.TrimStart();
        if (text.StartsWith('='))
            text = text[1..];
        if (excel)
            return text.Length == 0 ? null : text;
        try
        {
            var translator = new Translator(text, sheets, labels, files);
            var translated = translator.Translate();
            if (translated.Contains("_xlfn.LET(", StringComparison.Ordinal))
                translated = TypedFormula.Prefixed(translated);
            // Longer than a formula may be, Excel leaves it out (measured with one of some 8,500 characters).
            if (translated.Length is 0 or > MaxLength || FormulaParser.TryParse(translated, 0, 0) is not { } parsed)
                return null;
            // Excel opens no workbook in which a function has something else where it wants a reference, ROW({1,2,3}), or a parameter that is none, LAMBDA(A1,1).
            TypedRules.Check(parsed.Root);
            return Parameters.Fit(parsed) ? translated : null;
        }
        catch (Exception e) when (e is FormatException or FormulaException)
        {
            return null;
        }
    }

    /// <summary>
    /// The formula of a name as Excel keeps it: a reference that names no sheet is one to the sheet the name is used on (!A1), and one that moves with the cell is told from A1.
    /// Excel opens no workbook in which such a reference stands without its exclamation mark (measured).
    /// </summary>
    /// <param name="from">The cell the file tells the formula from.</param>
    public static string Anywhere(string formula, CellRef from) =>
        FormulaParser.TryParse(formula, from.Row, from.Column) is { } parsed ? FormulaWriter.Write(new Homeless().Rewrite(parsed), 0, 0) : formula;

    /// <summary>Gives references without a sheet the prefix of the sheet a name is used on.</summary>
    sealed class Homeless : NodeRewriter
    {
        static readonly SheetPrefix here = new("", null, null, null);

        public ParsedFormula Rewrite(ParsedFormula formula) => new(Visit(formula.Root), formula.Trailing);

        protected override Node Reference(RefNode node) => node.Sheet != null ? node : new RefNode
        {
            Sheet = here, Kind = node.Kind, Space = node.Space,
            Row1 = node.Row1, Column1 = node.Column1, Row2 = node.Row2, Column2 = node.Column2,
            RowAbsolute1 = node.RowAbsolute1, ColumnAbsolute1 = node.ColumnAbsolute1, RowAbsolute2 = node.RowAbsolute2, ColumnAbsolute2 = node.ColumnAbsolute2,
        };
    }

    /// <summary>Looks at the names LET and LAMBDA give: each has the prefix files write before it, and none that must be given stands behind one that may be left out.</summary>
    sealed class Parameters : NodeRewriter
    {
        bool fits = true;

        public static bool Fit(ParsedFormula formula)
        {
            var looking = new Parameters();
            looking.Visit(formula.Root);
            return looking.fits;
        }

        protected override Node Reference(RefNode node) => node;

        protected override Node Called(FunctionNode function)
        {
            var step = Calc.Functions.Plain(function.Name).ToUpperInvariant() switch { "LET" => 2, Lambda => 1, _ => 0 };
            var optional = false;
            for (var i = 0; step > 0 && i < function.Arguments.Length - 1; i += step)
            {
                var name = function.Arguments[i] is NameNode { Sheet: null } named ? named.Name : "";
                var left = step == 1 && name.StartsWith("_xlop.", StringComparison.OrdinalIgnoreCase);
                fits &= left || !optional && name.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase);
                optional |= left;
            }
            return function;
        }
    }

    /// <summary>The most characters of a formula Excel keeps.</summary>
    const int MaxLength = 8192;

    /// <summary>What stands for LAMBDA, and for a call of what it gives, among the functions' names.</summary>
    const string Lambda = "LAMBDA";

    /// <summary>The arguments that may be left out in OpenFormula but not in Excel's function, with what they are then, from which on (measured with LibreOffice 26.8).</summary>
    static readonly Dictionary<string, (int Least, string[] Others)> Defaults = new(StringComparer.Ordinal)
    {
        ["IF"] = (1, ["TRUE"]),
        ["ROUND"] = (1, ["0"]),
        ["ROUNDUP"] = (1, ["0"]),
        ["ROUNDDOWN"] = (1, ["0"]),
        ["CHISQDIST"] = (2, ["TRUE"]),
        ["FDIST"] = (3, ["TRUE"]),
        ["GAMMADIST"] = (3, ["TRUE"]),
        ["HYPGEOMDIST"] = (4, ["FALSE"]),
        ["LOGINV"] = (1, ["0", "1"]),
        ["LOGNORMDIST"] = (1, ["0", "1", "TRUE"]),
        ["NORMDIST"] = (3, ["TRUE"]),
        ["POISSON"] = (2, ["TRUE"]),
    };

    /// <summary>The most functions one inside another Excel keeps.</summary>
    const int MaxNesting = 64;

    /// <summary>Reads an OpenFormula expression token by token and writes it in Excel's notation.</summary>
    sealed class Translator(string text, IReadOnlyDictionary<string, string>? sheets, Func<string, string?>? labels, Func<string, IEnumerable<string>, int>? files)
    {
        int at;

        /// <summary>An open pair of parentheses.</summary>
        /// <param name="call">Whether an argument of a function stands in it.</param>
        /// <param name="single">Whether that function is the implicit intersection.</param>
        sealed class Group(bool call = false, bool single = false)
        {
            public readonly StringBuilder Text = new();
            public readonly bool Call = call, Single = single;

            /// <summary>Whether a union stands in it.</summary>
            public bool Union;

            /// <summary>Where AND or OR stands between two operands, which LibreOffice takes before a parenthesis: (A1=1)AND(B1=2).</summary>
            public List<(int At, string Function)>? Joints;
        }

        /// <summary>The expressions of the open groups (parentheses, a function's arguments), innermost last.</summary>
        readonly List<Group> groups = [];

        /// <summary>The functions whose arguments are open, innermost last: the function and the arguments begun, its name in OpenFormula.</summary>
        readonly List<(Calc.Function? Function, int Arguments, bool Beta, string Name)> calls = [];

        /// <summary>Where a function just ended whose result can be called: LAMBDA(…)(1;2).</summary>
        (int Depth, int At) callable;

        /// <summary>The arguments of the open calls of BETADIST, whose last stands elsewhere in Excel's BETA.DIST.</summary>
        readonly Stack<List<string>> betas = [];

        public string Translate()
        {
            groups.Add(new Group());
            while (at < text.Length)
            {
                var c = text[at];
                switch (c)
                {
                    case ' ' or '\t' or '\r' or '\n':
                        Current.Append(c);
                        at++;
                        break;
                    case '$' when at + 1 < text.Length && text[at + 1] == '$':
                        // A named expression: $$Name.
                        at += 2;
                        if (at >= text.Length || !(char.IsLetter(text[at]) || text[at] is '_' or '\\' || text[at] > 0x7F))
                            throw new FormatException("A named expression without a name.");
                        Name();
                        break;
                    case '\'' or '$' when c == '\'' || at + 1 < text.Length && text[at + 1] == '\'':
                        Local();
                        break;
                    case '"':
                        Current.Append(String());
                        break;
                    case '[':
                        Current.Append(Reference());
                        break;
                    case '{':
                        Current.Append(Array());
                        break;
                    case '(':
                        at++;
                        // More of them make a formula longer than Excel keeps one.
                        if (groups.Count > MaxLength / 2)
                            throw new FormatException("The formula's parentheses lie too deep within each other.");
                        if (callable == (groups.Count, Current.Length))
                        {
                            Current.Append('(');
                            calls.Add((null, 1, false, Lambda));
                            groups.Add(new Group(call: true));
                        }
                        else
                            groups.Add(new Group());
                        break;
                    case ')':
                        at++;
                        Close();
                        break;
                    case ';':
                        at++;
                        Separate();
                        break;
                    case '~':
                        at++;
                        groups[^1].Union = true;
                        Current.Append(',');
                        break;
                    case '!':
                        at++;
                        Current.Append(' ');
                        break;
                    case '<' or '>' or '=':
                        Current.Append(c);
                        at++;
                        if (at < text.Length && text[at] is '=' or '>' && c != '=')
                            Current.Append(text[at++]);
                        break;
                    case '+' or '-' or '*' or '/' or '^' or '&' or '%' or ':':
                        Current.Append(c);
                        at++;
                        break;
                    case '#':
                        Current.Append(Error());
                        break;
                    default:
                        if (char.IsAsciiDigit(c) || c == '.' && at + 1 < text.Length && char.IsAsciiDigit(text[at + 1]))
                            Current.Append(Number());
                        else if (char.IsLetter(c) || c is '_' or '\\' || c > 0x7F)
                            Name();
                        else
                            throw new FormatException($"Unexpected '{c}' in the formula.");
                        break;
                }
            }
            if (groups.Count != 1)
                throw new FormatException("Parentheses are not closed.");
            return Finish(groups[0]);
        }

        StringBuilder Current => groups[^1].Text;

        /// <summary>An argument or group's text: a union in parentheses of its own.</summary>
        static string Finish(Group group) => group.Union ? "(" + Joined(group) + ")" : Joined(group);

        /// <summary>A group's text; what AND and OR join are arguments of these functions. Both stand on one level, the first goes first: (a)OR(b)AND(c) is AND(OR(a,b),c) (measured).</summary>
        static string Joined(Group group)
        {
            var text = group.Text.ToString();
            if (group.Joints is not { } joints)
                return text;
            var (made, last) = (text[..joints[0].At].Trim(), "");
            for (var i = 0; i < joints.Count; i++)
            {
                var (from, function) = joints[i];
                var operand = text[from..(i + 1 < joints.Count ? joints[i + 1].At : text.Length)].Trim();
                made = (function == last ? made[..^1] : function + "(" + made) + "," + operand + ")";
                last = function;
            }
            return made;
        }

        /// <summary>Whether an operand ends right before this place: what follows it is an operator.</summary>
        bool Ended()
        {
            var group = groups[^1];
            var from = group.Joints is { } joints ? joints[^1].At : 0;
            var last = group.Text.Length - 1;
            while (last >= from && char.IsWhiteSpace(group.Text[last]))
                last--;
            return last >= from && group.Text[last] is not ('+' or '-' or '*' or '/' or '^' or '&' or '=' or '<' or '>' or ',' or ':');
        }

        void Separate()
        {
            if (groups.Count < 2 || !groups[^1].Call || groups[^1].Single)
                throw new FormatException("A semicolon outside a function's arguments.");
            calls[^1] = calls[^1] with { Arguments = calls[^1].Arguments + 1 };
            // A function's arguments are gathered in the group below the argument's own.
            var argument = groups[^1];
            groups.RemoveAt(groups.Count - 1);
            if (calls[^1].Beta)
                betas.Peek().Add(Finish(argument));
            else
                Current.Append(Finish(argument)).Append(',');
            groups.Add(new Group(call: true));
        }

        void Close()
        {
            if (groups.Count < 2)
                throw new FormatException("A parenthesis closes what was not opened.");
            var group = groups[^1];
            groups.RemoveAt(groups.Count - 1);
            var closed = "";
            if (group.Call)
            {
                // A function given fewer or more arguments than it takes is left out with its formula (measured: MIN(), ROUNDUP(-45.67)).
                var (function, arguments, beta, name) = calls[^1];
                calls.RemoveAt(calls.Count - 1);
                closed = name;
                if (beta)
                {
                    // Whether the distribution is cumulative comes after the bounds here, before them in Excel, which has to be told (measured).
                    var given = betas.Pop();
                    given.Add(Finish(group));
                    if (given.Count is < 3 or > 6)
                        throw new FormatException("A function with too few or too many arguments.");
                    given.Insert(3, given.Count == 6 ? given[5] : "TRUE");
                    if (given.Count == 7)
                        given.RemoveAt(6);
                    Current.AppendJoin(',', given).Append(')');
                    return;
                }
                if (arguments == 1 && string.IsNullOrWhiteSpace(group.Text.ToString()) && !group.Union)
                    arguments = 0;
                if (Defaults.TryGetValue(name, out var defaults) && arguments >= defaults.Least && arguments < defaults.Least + defaults.Others.Length)
                {
                    foreach (var other in defaults.Others.Skip(arguments - defaults.Least))
                        group.Text.Append(',').Append(other);
                    arguments = defaults.Least + defaults.Others.Length;
                }
                if (function != null && (arguments < function.Least || arguments > function.Most))
                    throw new FormatException("A function with too few or too many arguments.");
            }
            if (group.Single)
            {
                // The implicit intersection of a reference, a name or a function is that operand alone; another expression keeps its parentheses.
                var operand = Finish(group);
                Current.Append(Told() ? "_xlfn.SINGLE(" + operand + ")" : Operand(operand) ? operand.Trim() : "(" + operand + ")");
            }
            else if (group.Call)
            {
                // The last argument; the function's name and its parenthesis stand in the group below.
                Current.Append(Finish(group)).Append(')');
                if (closed == Lambda)
                    callable = (groups.Count, Current.Length);
            }
            else
                Current.Append('(').Append(Joined(group)).Append(')');
        }

        /// <summary>
        /// Whether the intersection just read has to be told: where a function takes a range as it is (MAX(@A1:A6)) or
        /// works on arrays, nothing is cut to one value by itself.
        /// </summary>
        bool Told()
        {
            if (calls.Exists(c => c.Function?.Class(c.Arguments - 1) is 'A' or 'a'))
                return true;
            var next = at;
            while (next < text.Length && text[next] is ' ' or '\t' or '\r' or '\n')
                next++;
            return calls.Count > 0 && groups[^1].Call && string.IsNullOrWhiteSpace(groups[^1].Text.ToString()) && next < text.Length && text[next] is ';' or ')'
                && calls[^1].Function?.Class(calls[^1].Arguments - 1) is 'R' or 'F' or 'G';
        }

        /// <summary>Whether a text is one operand: no operator outside parentheses, brackets and texts.</summary>
        static bool Operand(string expression)
        {
            var depth = 0;
            var quoted = false;
            var trimmed = expression.Trim();
            foreach (var c in trimmed)
            {
                if (c == '"')
                    quoted = !quoted;
                else if (quoted)
                    continue;
                else if (c is '(' or '{')
                    depth++;
                else if (c is ')' or '}')
                    depth--;
                else if (depth == 0 && c is '+' or '-' or '*' or '/' or '^' or '&' or '=' or '<' or '>' or '%' or ',' or ' ')
                    return false;
            }
            return trimmed.Length > 0;
        }

        string String()
        {
            var start = at++;
            while (at < text.Length)
            {
                if (text[at] == '"')
                {
                    if (at + 1 < text.Length && text[at + 1] == '"')
                    {
                        at += 2;
                        continue;
                    }
                    at++;
                    return text[start..at];
                }
                at++;
            }
            throw new FormatException("A text is not closed.");
        }

        string Number()
        {
            var start = at;
            while (at < text.Length && (char.IsAsciiDigit(text[at]) || text[at] == '.'))
                at++;
            if (at < text.Length && text[at] is 'e' or 'E' && at + 1 < text.Length
                && (char.IsAsciiDigit(text[at + 1]) || text[at + 1] is '+' or '-' && at + 2 < text.Length && char.IsAsciiDigit(text[at + 2])))
            {
                at += 2;
                while (at < text.Length && char.IsAsciiDigit(text[at]))
                    at++;
            }
            var written = text[start..at];
            return double.TryParse(written, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && double.IsFinite(value)
                ? Shown(value, written) : written;
        }

        /// <summary>A number as Excel writes it in a formula: as it was written where that is the plain way, else as Excel shows it.</summary>
        static string Shown(double value, string written)
        {
            if (!written.Contains('e', StringComparison.OrdinalIgnoreCase) && !written.StartsWith('.') && !written.EndsWith('.'))
                return written;
            return value.ToString("R", CultureInfo.InvariantCulture);
        }

        string Error()
        {
            foreach (var error in new[] { "#N/A", "#DIV/0!", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!", "#GETTING_DATA" })
            {
                if (string.CompareOrdinal(text, at, error, 0, error.Length) == 0)
                {
                    at += error.Length;
                    return error;
                }
            }
            throw new FormatException("An unknown error value.");
        }

        /// <summary>A name that belongs to a sheet: 'Sheet1'.$$Name, $'Sheet1'.Name; or a label, which stands for cells: 'Sales'.</summary>
        void Local()
        {
            var start = text[at] == '$' ? at + 1 : at;
            var end = start + 1;
            while (end < text.Length && (text[end] != '\'' || end + 1 < text.Length && text[end + 1] == '\''))
                end += text[end] == '\'' ? 2 : 1;
            if (labels != null && end < text.Length && text[at] == '\'' && (end + 1 == text.Length || text[end + 1] is not ('.' or '#'))
                && labels(text[(start + 1)..end].Replace("''", "'", StringComparison.Ordinal)) is { } cells)
            {
                Current.Append(cells);
                at = end + 1;
                return;
            }
            // One of another file ('file:///…'#$$Name) is none a workbook keeps.
            if (end + 1 < text.Length && text[end + 1] == '#' && files != null)
            {
                var file = files(text[(start + 1)..end].Replace("''", "'", StringComparison.Ordinal), []);
                at = end + 2;
                while (at < text.Length && text[at] == '$')
                    at++;
                if (at >= text.Length || !(char.IsLetter(text[at]) || text[at] is '_' or '\\' || text[at] > 0x7F))
                    throw new FormatException("A named expression without a name.");
                Current.Append('[').Append(file).Append("]!");
                Name();
                return;
            }
            if (end + 1 >= text.Length || text[end + 1] != '.')
                throw new FormatException("A name of another file.");
            var sheet = text[(start + 1)..end].Replace("''", "'", StringComparison.Ordinal);
            at = end + 2;
            if (string.CompareOrdinal(text, at, "$$", 0, 2) == 0)
                at += 2;
            if (at >= text.Length || !(char.IsLetter(text[at]) || text[at] is '_' or '\\' || text[at] > 0x7F))
                throw new FormatException("A named expression without a name.");
            Current.Append(Culture.EnUS.SheetName(sheets?.GetValueOrDefault(sheet) ?? sheet)).Append('!');
            Name();
        }

        /// <summary>A function's name and its opening parenthesis, a defined name, or a logical value.</summary>
        void Name()
        {
            var start = at;
            while (at < text.Length && (char.IsLetterOrDigit(text[at]) || text[at] is '_' or '.' or '\\' or '?' || text[at] > 0x7F && !char.IsWhiteSpace(text[at])))
                at++;
            var name = text[start..at];
            // A sheet's own name whose sheet needs no quotes: Data.$$Name.
            if (name.Length > 1 && name[^1] == '.' && string.CompareOrdinal(text, at, "$$", 0, 2) == 0)
            {
                at += 2;
                Current.Append(Culture.EnUS.SheetName(sheets?.GetValueOrDefault(name[..^1]) ?? name[..^1])).Append('!');
                Name();
                return;
            }
            var next = at;
            while (next < text.Length && text[next] is ' ' or '\t' or '\r' or '\n')
                next++;
            if (next < text.Length && text[next] == '(')
            {
                if (name.ToUpperInvariant() is "AND" or "OR" && Ended())
                {
                    (groups[^1].Joints ??= []).Add((Current.Length, name.ToUpperInvariant()));
                    return;
                }
                at = next + 1;
                var function = FunctionName(name);
                if (calls.Count >= MaxNesting)
                    throw new FormatException("Functions nested deeper than Excel keeps.");
                var beta = name.Equals("BETADIST", StringComparison.OrdinalIgnoreCase);
                if (beta)
                    betas.Push([]);
                calls.Add((Calc.Functions.Find(function), 1, beta, function.EndsWith(".LAMBDA", StringComparison.Ordinal) ? Lambda : name.ToUpperInvariant()));
                if (function == "_xlfn.SINGLE")
                {
                    groups.Add(new Group(call: true, single: true));
                    return;
                }
                Current.Append(function).Append('(');
                groups.Add(new Group(call: true));
                return;
            }
            // A name that reads as a cell, a row or a column has a prefix in the file (but for those LET and LAMBDA give, which have one of their own).
            Current.Append(FormulaParser.IsLogical(name) || calls.Exists(c => c.Name is "LET" or Lambda) ? name : FormulaParser.Filed(name));
        }

        /// <summary>
        /// A reference in brackets: [.A1], [.A1:.B2], [$Sheet1.A1], ['Sheet 1'.$A$1:.$B$2], [$Sheet1.A1:$Sheet3.B2], [.A:.A],
        /// [.1:.3], ['file'#$Sheet1.A1].
        /// </summary>
        string Reference()
        {
            var start = ++at;
            var quoted = false;
            while (at < text.Length && (quoted || text[at] != ']'))
            {
                if (text[at] == '\'')
                    quoted = !quoted;
                at++;
            }
            if (at >= text.Length)
                throw new FormatException("A reference is not closed.");
            var inner = text[start..at];
            at++;
            if (OdsReferences.ToExcel(inner, sheets) is { } reference)
                return reference;
            // Cells of another file: ['file:///C:/a.ods'#$Sheet1.A1].
            if (inner.StartsWith('\'') && inner.IndexOf("'#", StringComparison.Ordinal) is > 0 and var mark && files != null)
            {
                if (OdsReferences.ToExcel(inner[(mark + 2)..]) is not { } cells)
                    return "#REF!";
                var number = files(inner[1..mark].Replace("''", "'", StringComparison.Ordinal), OdsReferences.SheetsOf(inner[(mark + 2)..]));
                return cells.StartsWith('\'') ? $"'[{number}]{cells[1..]}" : $"[{number}]{cells}";
            }
            // Where a cell stood that is gone ([.#REF!], [Sheet1.#REF!]) stands the error. A reference that is nothing but the error Excel
            // does not read, and leaves the formula out (measured: [#REF!]); LibreOffice writes every reference that is gone so.
            if (inner == "#REF!")
                return inner;
            if (inner.IndexOf(".#REF!", StringComparison.Ordinal) is >= 0 and var dot && !inner.Contains("'#", StringComparison.Ordinal))
                return dot == 0 ? "#REF!" : OdsReferences.ToExcel(inner[..dot] + ".A1", sheets) is { } cell ? cell[..^2] + "#REF!" : "#REF!";
            throw new FormatException("A lost reference.");
        }

        /// <summary>An array of constants: {1;2|3;4} is {1,2;3,4}.</summary>
        string Array()
        {
            var result = new StringBuilder();
            while (at < text.Length)
            {
                var c = text[at];
                if (c == '"')
                {
                    result.Append(String());
                    continue;
                }
                at++;
                result.Append(c switch { ';' => ',', '|' => ';', _ => c });
                if (c == '}')
                    return result.ToString().Replace(" ", "", StringComparison.Ordinal);
            }
            throw new FormatException("An array is not closed.");
        }
    }

    /// <summary>A function's name as a workbook file writes it: Excel's name for OpenFormula's, the newer functions with their prefixes.</summary>
    public static string FunctionName(string name)
    {
        var upper = name.ToUpperInvariant();
        if (upper.StartsWith("COM.MICROSOFT.", StringComparison.Ordinal))
            upper = upper["COM.MICROSOFT.".Length..];
        else if (upper.StartsWith("_XLFN.", StringComparison.Ordinal))
            upper = Calc.Functions.Plain(upper);
        else if (Renamed.TryGetValue(upper, out var excel))
            upper = excel;
        // A function nobody knows keeps its name as it is written.
        else if (Calc.Functions.Find(upper) == null)
            return name;
        return TypedFormula.Stored(upper);
    }

    /// <summary>
    /// The functions OpenFormula names otherwise than Excel, as Excel reads them: most as the functions of Excel 2010 on
    /// (measured over the functions of some thousand files). Those a file names with COM.MICROSOFT., which Excel leaves
    /// as names it does not know, are read as the functions they stand for.
    /// </summary>
    static readonly Dictionary<string, string> Renamed = new(StringComparer.Ordinal)
    {
        ["BETADIST"] = "BETA.DIST",
        ["BETAINV"] = "BETA.INV",
        ["BINOMDIST"] = "BINOM.DIST",
        ["CEILING"] = "CEILING.MATH",
        ["CHISQDIST"] = "CHISQ.DIST",
        ["CHISQINV"] = "CHISQ.INV",
        ["CONFIDENCE"] = "CONFIDENCE.NORM",
        ["COVAR"] = "COVARIANCE.P",
        ["CRITBINOM"] = "BINOM.INV",
        ["ERFC"] = "ERFC.PRECISE",
        ["EXPONDIST"] = "EXPON.DIST",
        ["FDIST"] = "F.DIST",
        ["FINV"] = "F.INV",
        ["FLOOR"] = "FLOOR.MATH",
        ["FORMULA"] = "FORMULATEXT",
        ["GAMMADIST"] = "GAMMA.DIST",
        ["GAMMAINV"] = "GAMMA.INV",
        ["GAMMALN"] = "GAMMALN.PRECISE",
        ["HYPGEOMDIST"] = "HYPGEOM.DIST",
        ["JIS"] = "DBCS",
        ["LOGINV"] = "LOGNORM.INV",
        ["LOGNORMDIST"] = "LOGNORM.DIST",
        ["MODE"] = "MODE.SNGL",
        ["NORMDIST"] = "NORM.DIST",
        ["NORMINV"] = "NORM.INV",
        ["PERCENTILE"] = "PERCENTILE.INC",
        ["PERCENTRANK"] = "PERCENTRANK.INC",
        ["POISSON"] = "POISSON.DIST",
        ["QUARTILE"] = "QUARTILE.INC",
        ["RANK"] = "RANK.EQ",
        ["SKEWP"] = "SKEW.P",
        ["STDEV"] = "STDEV.S",
        ["STDEVP"] = "STDEV.P",
        ["TINV"] = "T.INV.2T",
        ["VAR"] = "VAR.S",
        ["VARP"] = "VAR.P",
        ["WEIBULL"] = "WEIBULL.DIST",
        ["ZTEST"] = "Z.TEST",
        ["LEGACY.CHIDIST"] = "CHISQ.DIST.RT",
        ["LEGACY.CHIINV"] = "CHISQ.INV.RT",
        ["LEGACY.CHITEST"] = "CHISQ.TEST",
        ["LEGACY.FDIST"] = "F.DIST.RT",
        ["LEGACY.FINV"] = "F.INV.RT",
        ["LEGACY.NORMSINV"] = "NORM.S.INV",
        ["LEGACY.FTEST"] = "FTEST",
        ["LEGACY.NORMSDIST"] = "NORMSDIST",
        ["LEGACY.TDIST"] = "TDIST",
        ["LEGACY.TINV"] = "TINV",
        ["LEGACY.HYPGEOMDIST"] = "HYPGEOMDIST",
        ["LEGACY.BETADIST"] = "BETADIST",
        ["LEGACY.BETAINV"] = "BETAINV",
        ["LEGACY.BINOMDIST"] = "BINOMDIST",
        ["LEGACY.EXPONDIST"] = "EXPONDIST",
        ["LEGACY.GAMMADIST"] = "GAMMADIST",
        ["LEGACY.GAMMAINV"] = "GAMMAINV",
        ["LEGACY.LOGINV"] = "LOGINV",
        ["LEGACY.LOGNORMDIST"] = "LOGNORMDIST",
        ["LEGACY.NORMDIST"] = "NORMDIST",
        ["LEGACY.NORMINV"] = "NORMINV",
        ["LEGACY.POISSON"] = "POISSON",
        ["LEGACY.WEIBULL"] = "WEIBULL",
        ["LEGACY.ZTEST"] = "ZTEST",
        ["LEGACY.CRITBINOM"] = "CRITBINOM",
        ["LEGACY.NEGBINOMDIST"] = "NEGBINOMDIST",
        ["MULTIPLE.OPERATIONS"] = "TABLE",
    };
}

/// <summary>References as OpenDocument writes them, in brackets or in attributes ("Sheet1.A1:Sheet1.B2", "$Sheet1.$A$1").</summary>
static class OdsReferences
{
    /// <summary>
    /// A reference as Excel writes it in a formula: "A1", "Sheet1!A1:B2", "'Sheet 1'!$A$1", "Sheet1:Sheet3!A1:B2", "A:A";
    /// null for one that is no reference (a lost one: #REF!).
    /// </summary>
    public static string? ToExcel(string reference, IReadOnlyDictionary<string, string>? sheets = null)
    {
        var text = reference.Trim();
        // A reference into another file: 'file:///…/name.ods'#$Sheet1.A1.
        if (text.StartsWith('\'') && text.IndexOf("'#", StringComparison.Ordinal) is > 0)
            return null;
        var parts = Split(text);
        if (parts == null)
            return null;
        if (parts.Count == 1)
        {
            // A column or a row alone is none ("Two" is a name, though there is a column TWO).
            var (sheet, cell) = parts[0];
            if (cell == null || !CellRef.TryParse(cell.Replace("$", "", StringComparison.Ordinal), out _))
                return null;
            // Of a sheet that is gone Excel's files name no cells: it opens none that does (measured).
            return Lost(sheet) ? "#REF!" : Prefix(Named(sheet)) + cell;
        }
        string? Named(string? sheet) => sheet == null ? null : sheets?.GetValueOrDefault(Plain(sheet)) ?? sheet;
        bool Lost(string? sheet) => sheet != null && Plain(sheet) == "#REF!";
        var (sheet1, first) = (Named(parts[0].Sheet), parts[0].Cell);
        var (sheet2, second) = (Named(parts[1].Sheet), parts[1].Cell);
        if (first == null || second == null)
            return null;
        if (Lost(sheet1) || Lost(sheet2))
            return "#REF!";
        // A range of whole columns or rows as Excel writes it: A$1:A$1048576 is A:A, $A1:$XFD1 is 1:1 (measured).
        if (Whole(first, second) is { } whole)
        {
            first = whole.First;
            second = whole.Second;
        }
        // Whole columns or rows: [.A:.A], [.1:.3].
        if (sheet2 != null && sheet1 != null && !string.Equals(Plain(sheet1), Plain(sheet2), StringComparison.Ordinal))
            return Prefix(Plain(sheet1) + ":" + Plain(sheet2), joined: true) + (first == second && CellRef.TryParse(first.Replace("$", "", StringComparison.Ordinal), out _) ? first : first + ":" + second);
        return Prefix(sheet1) + first + ":" + second;
    }

    /// <summary>The names of the sheets a reference says.</summary>
    public static IEnumerable<string> SheetsOf(string reference) => (Split(reference.Trim()) ?? []).Where(p => p.Sheet != null).Select(p => Plain(p.Sheet!));

    /// <summary>The columns or rows a range of cells covers from end to end of the grid; null for another range.</summary>
    static (string First, string Second)? Whole(string first, string second)
    {
        if (!CellRef.TryParse(first.Replace("$", "", StringComparison.Ordinal), out var a) || !CellRef.TryParse(second.Replace("$", "", StringComparison.Ordinal), out var b))
            return null;
        var firstColumn = first.StartsWith('$') ? "$" : "";
        var secondColumn = second.StartsWith('$') ? "$" : "";
        var firstRowAbsolute = first.IndexOf('$', 1) > 0;
        var secondRowAbsolute = second.IndexOf('$', 1) > 0;
        if (a.Row == 0 && b.Row == Grid.Rows - 1 && firstRowAbsolute && secondRowAbsolute)
            return (firstColumn + CellRef.ColumnName(a.Column), secondColumn + CellRef.ColumnName(b.Column));
        if (a.Column == 0 && b.Column == Grid.Columns - 1 && firstColumn.Length > 0 && secondColumn.Length > 0)
            return ((firstRowAbsolute ? "$" : "") + (a.Row + 1).ToString(CultureInfo.InvariantCulture), (secondRowAbsolute ? "$" : "") + (b.Row + 1).ToString(CultureInfo.InvariantCulture));
        return null;
    }

    /// <summary>The sheet without the dollar sign that makes it absolute.</summary>
    static string Plain(string sheet) => sheet.StartsWith('$') ? sheet[1..] : sheet;

    /// <summary>A sheet's name and the exclamation mark before a cell; nothing for a reference without a sheet.</summary>
    static string Prefix(string? sheet, bool joined = false)
    {
        if (sheet == null)
            return "";
        if (joined)
        {
            var parts = sheet.Split(':');
            var first = Culture.EnUS.SheetName(parts[0]);
            var second = Culture.EnUS.SheetName(parts[1]);
            // Quoted together where either needs quotes: 'Sheet 1:Sheet3'!A1.
            if (first.StartsWith('\'') || second.StartsWith('\''))
                return "'" + parts[0].Replace("'", "''") + ":" + parts[1].Replace("'", "''") + "'!";
            return first + ":" + second + "!";
        }
        return Culture.EnUS.SheetName(Plain(sheet)) + "!";
    }

    /// <summary>The parts of a reference around its colon: each a sheet (with its dollar sign, unquoted) and a cell, column or row.</summary>
    static List<(string? Sheet, string? Cell)>? Split(string text)
    {
        var parts = new List<(string? Sheet, string? Cell)>();
        var at = 0;
        while (at <= text.Length)
        {
            string? sheet = null;
            // A sheet: $'name', 'name', $name or name, ending at the last dot before the cell.
            var start = at;
            var dollar = at < text.Length && text[at] == '$';
            if (dollar)
                at++;
            if (at < text.Length && text[at] == '\'')
            {
                var name = new StringBuilder();
                at++;
                while (at < text.Length)
                {
                    if (text[at] == '\'')
                    {
                        if (at + 1 < text.Length && text[at + 1] == '\'')
                        {
                            name.Append('\'');
                            at += 2;
                            continue;
                        }
                        at++;
                        break;
                    }
                    name.Append(text[at++]);
                }
                sheet = (dollar ? "$" : "") + name;
                if (at >= text.Length || text[at] != '.')
                    return null;
                at++;
            }
            else
            {
                // Up to the dot that ends the sheet's name, if there is one before the colon.
                var colon = text.IndexOf(':', at);
                var end = colon < 0 ? text.Length : colon;
                var dot = end > at ? text.LastIndexOf('.', end - 1, end - at) : -1;
                if (dot >= at)
                {
                    sheet = dot == at ? null : (dollar ? "$" : "") + text[at..dot];
                    if (dot == at && dollar)
                        return null;
                    at = dot + 1;
                }
                else
                    at = start;
            }
            var stop = text.IndexOf(':', at);
            if (stop < 0)
                stop = text.Length;
            parts.Add((sheet, Cell(text[at..stop])));
            at = stop + 1;
            if (stop == text.Length)
                break;
            if (parts.Count > 2)
                return null;
        }
        return parts.Count is 1 or 2 ? parts : null;
    }

    /// <summary>A cell, a column ("A") or a row ("1") with their dollar signs, as it is; null for what is none of them (#REF!).</summary>
    static string? Cell(string text)
    {
        if (text.Length == 0 || text.Contains("#REF!", StringComparison.Ordinal))
            return null;
        var at = 0;
        if (text[at] == '$')
            at++;
        var letters = at;
        while (at < text.Length && char.IsAsciiLetter(text[at]))
            at++;
        var lettersEnd = at;
        if (at < text.Length && text[at] == '$')
            at++;
        var digits = at;
        while (at < text.Length && char.IsAsciiDigit(text[at]))
            at++;
        if (at != text.Length || lettersEnd == letters && digits == at)
            return null;
        return text.ToUpperInvariant();
    }

    /// <summary>
    /// A range of an attribute (table:cell-range-address, base-cell-address): "Sheet1.A1:Sheet1.B2" or "$Sheet1.$A$1",
    /// as its sheet and Excel's range ("A1:B2"); null for none. Ranges over several sheets are not read.
    /// </summary>
    public static (string Sheet, string Range)? Address(string? text)
    {
        if (string.IsNullOrWhiteSpace(text))
            return null;
        var parts = Split(text.Trim());
        if (parts is not { Count: >= 1 } || parts[0].Sheet is not { } sheet || parts[0].Cell is not { } first)
            return null;
        var plain = sheet.TrimStart('$');
        if (parts.Count == 1)
            return (plain, first);
        if (parts[1].Cell is not { } second || parts[1].Sheet is { } other && other.TrimStart('$') != plain)
            return null;
        return (plain, first + ":" + second);
    }
}
