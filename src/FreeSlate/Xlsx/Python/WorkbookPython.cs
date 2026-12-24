using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

/// <summary>
/// The Python of a workbook: cells whose values come from code (Formulas &gt; Insert Python; see <see cref="Worksheet.SetPython(int, int, string, bool)"/>).
/// The engine keeps the code, its references and the values a file has; a <see cref="Runner"/> runs it.
/// </summary>
/// <remarks>
/// The cells run one after the other, sheet by sheet, row by row, and all of them again where one of them reads other values than before, for a
/// later one may use what an earlier one left in memory. <see cref="Workbook.RecalculateAsync"/> waits for them; until its answer is
/// there, a cell is #BUSY!.
/// </remarks>
public sealed partial class WorkbookPython
{
    const string Relation = "http://schemas.microsoft.com/office/2023/09/relationships/Python", ContentType = "application/vnd.ms-excel.python+xml";
    static readonly XNamespace Space = "http://schemas.microsoft.com/office/spreadsheetml/2023/python";

    readonly Workbook book;
    readonly XDocument? markup;

    /// <summary>The code of the cells as the file keeps it, by the numbers their formulas give; one never changes, a cell that is given other code gets a new one.</summary>
    readonly List<string> scripts = [];
    string? initialization;
    IPythonRunner? runner;
    bool changed;

    internal WorkbookPython(Workbook book)
    {
        this.book = book;
        if (Part(book) is not { } relationship)
            return;
        markup = book.Package.ReadXml(relationship.Target);
        foreach (var script in Scripts(markup))
            scripts.Add(Code(script) ?? "");
        initialization = Code(markup.Descendants().FirstOrDefault(e => e.Name.LocalName == "initialization"));
    }

    static Relationship? Part(Workbook book) => book.Package.FirstRelationship(book.Part, "Python") is { External: false } relationship && book.Package.Exists(relationship.Target) ? relationship : null;

    static IEnumerable<XElement> Scripts(XDocument markup) => markup.Root!.Elements().Where(e => e.Name.LocalName == "pythonScripts").Elements().Where(e => e.Name.LocalName == "pythonScript");

    static string? Code(XElement? holder) => holder?.Elements().FirstOrDefault(e => e.Name.LocalName == "code") is { } code ? XString.Decode(code.Value) : null;

    /// <summary>
    /// What runs the code; null for nothing, as at first. Then cells keep the values the file gives them, and new ones are #BLOCKED!, as in an Excel
    /// that may not use Python.
    /// </summary>
    public IPythonRunner? Runner
    {
        get => runner;
        set
        {
            if (runner == value)
                return;
            runner = value;
            book.Calculator.Python.Changed();
            book.Edited();
        }
    }

    /// <summary>The code that runs before that of all cells (Formulas &gt; Initialization), where libraries are imported; null where the file says nothing of it.</summary>
    public string? Initialization
    {
        get => initialization;
        set
        {
            if (initialization == value)
                return;
            initialization = value;
            changed = true;
            Reset();
        }
    }

    /// <summary>The cells with Python, in the order in which they run.</summary>
    public IReadOnlyList<PythonCell> Cells => [.. Calls().Select(c => new PythonCell(c.Sheet, new CellRef(c.Row, c.Column), Shown(c), c.AsObject, book.Calculator.Python.Failure(c.Sheet, c.Row, c.Column)))];

    /// <summary>Has the code of all cells run again with the next calculation, as if none had (Formulas &gt; Reset).</summary>
    public void Reset()
    {
        book.Calculator.Python.Reset();
        book.Edited();
    }

    /// <summary>A formula that has Python run: the number of its code, whether the cell keeps an object, and what the code reads.</summary>
    internal readonly record struct Call(Worksheet Sheet, int Row, int Column, int Script, bool AsObject, Node[] Arguments);

    /// <summary>The call a cell's formula is; null for all others.</summary>
    internal static Call? CallOf(Worksheet sheet, int row, int column, Formula? formula) =>
        formula != null && formula.Text.Contains("PY(", StringComparison.OrdinalIgnoreCase) && FormulaParser.TryParse(FormulaText.At(formula, row, column), row, column) is
            { Root: FunctionNode { Arguments: [NumberNode script, NumberNode kind, ..] } call } && Functions.Plain(call.Name).Equals("PY", StringComparison.OrdinalIgnoreCase)
            ? new Call(sheet, row, column, (int)script.Value, kind.Value != 0, call.Arguments) : null;

    IEnumerable<Call> Calls()
    {
        if (scripts.Count == 0)
            yield break;
        foreach (var sheet in book.Sheets.Where(s => s.HasCells))
        {
            sheet.Load();
            for (var r = 0; r < sheet.Cells.RowCount; r++)
            {
                if (sheet.Cells.Row(r) is not { } line)
                    continue;
                for (var i = 0; i < line.Count; i++)
                {
                    if (CallOf(sheet, r, line.Cells[i].Column, line.Cells[i].Formula) is { } call)
                        yield return call;
                }
            }
        }
    }

    /// <summary>The code by its number; null for one the workbook does not have.</summary>
    internal string? Script(int number) => (uint)number < (uint)scripts.Count ? scripts[number] : null;

    /// <summary>The code of a cell as it shows it, xl("A1:B3"), with a table's parts by their words in the workbook's language or another one.</summary>
    internal string Shown(Call call, Culture? culture = null) =>
        PythonText.Shown(Script(call.Script) ?? "", n => n >= 2 && n < call.Arguments.Length ? Written(call.Arguments[n], call.Row, call.Column, culture ?? book.Culture) : null);

    internal static string Written(Node argument, int row, int column, Culture culture) => FormulaWriter.Show(new ParsedFormula(argument, ""), row, column, culture);

    /// <summary>The formula of such a cell as the formula bar and macros have it: the code in quotes, and whether the cell keeps an object, with a comma between them in every language (measured).</summary>
    internal string AsFormula(Call call, Culture culture) => $"PY(\"{Shown(call, culture).Replace("\"", "\"\"", StringComparison.Ordinal)}\",{(call.AsObject ? '1' : '0')})";

    /// <summary>The formula of a cell for one typed as <see cref="AsFormula"/> shows it; null for all other formulas.</summary>
    internal string? Typed(string typed, Culture culture, Worksheet sheet, int row, int column)
    {
        if (TypedCall.Match(typed) is not { Success: true } match)
            return null;
        return Formula(match.Groups[1].Value.Replace("\"\"", "\"", StringComparison.Ordinal).ReplaceLineEndings("\n"), match.Groups[2].Value == "1", sheet, row, column, culture);
    }

    /// <summary>Whether a typed formula is one <see cref="Typed"/> takes.</summary>
    internal static bool IsTyped(string typed) => TypedCall.IsMatch(typed);

    [GeneratedRegex("""^\s*=?\s*PY\(\s*"((?:[^"]|"")*)"\s*(?:[,;]\s*([01])\s*)?\)?\s*$""", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex TypedCall { get; }

    /// <summary>Whether a formula of the file's notation is one that has Python run.</summary>
    internal static bool Is(string formula) => formula.StartsWith("_xlfn._xlws.PY(", StringComparison.OrdinalIgnoreCase);

    /// <summary>The formula of a cell with some code, which the workbook keeps: what the code reads becomes the formula's arguments.</summary>
    internal string Formula(string code, bool asObject, Worksheet sheet, int row, int column, Culture? culture = null)
    {
        var arguments = new List<string>();
        var stored = PythonText.Stored(code, text =>
        {
            if (Reference(text, sheet, row, column, culture ?? book.Culture) is not { } argument)
                return null;
            if (arguments.IndexOf(argument) is >= 0 and var known)
                return known + 2;
            if (arguments.Count == 252)
                throw new ArgumentException("The code reads more of the workbook than a formula has arguments.", nameof(code));
            arguments.Add(argument);
            return arguments.Count + 1;
        });
        return string.Create(CultureInfo.InvariantCulture, $"_xlfn._xlws.PY({Keep(stored)},{(asObject ? 1 : 0)}{string.Concat(arguments.Select(a => "," + a))})");
    }

    /// <summary>The number under which the workbook keeps some code: cells with the same code share it.</summary>
    int Keep(string stored)
    {
        if (scripts.IndexOf(stored) is >= 0 and var known)
            return known;
        changed = true;
        scripts.Add(stored);
        return scripts.Count - 1;
    }

    /// <summary>What a text given to xl names, as an argument of a formula: cells, a table or a part of one, a defined name. Null for all else, such as the name of a query.</summary>
    string? Reference(string text, Worksheet sheet, int row, int column, Culture culture)
    {
        try
        {
            var root = TypedFormula.Read("=" + text, row, column, culture, close: false).Root;
            return IsReference(root) && !(root is NameNode { Sheet: null } name && book.Names.Find(name.Name, sheet) == null && book.Tables[name.Name] == null)
                ? sheet.ForFile("=" + text, row, column, culture)[1..] : null;
        }
        catch (Exception e) when (e is FormatException or FormulaException)
        {
            // A table's parts by their English words are understood in every language.
            return ReferenceEquals(culture, Culture.EnUS) ? null : Reference(text, sheet, row, column, Culture.EnUS);
        }
    }

    static bool IsReference(Node node) => node switch
    {
        RefNode or NameNode or TableRefNode => true,
        PostfixNode { Op: '#' } postfix => IsReference(postfix.Operand),
        ParenNode inner => IsReference(inner.Inner),
        BinaryNode { Op: BinaryOp.Range } range => IsReference(range.Left) && IsReference(range.Right),
        _ => false,
    };

    /// <summary>The part of the code as the workbook is saved: code no cell has any more is not in the file.</summary>
    internal static void Save(WorkbookPython? python, Workbook book, Dictionary<string, byte[]?> parts)
    {
        var relationship = Part(book);
        if (python is not { changed: true } && (relationship == null || !book.FormulasChanged))
            return;
        python ??= book.Python;
        var used = python.Calls().Select(c => c.Script).ToHashSet();
        var count = used.Count == 0 ? 0 : Math.Min(used.Max() + 1, python.scripts.Count);
        if (count == 0 && python.initialization == null)
        {
            if (relationship != null)
                PackageParts.Remove(book.Package, parts, book.Part, relationship);
            return;
        }
        var document = python.markup == null ? new XDocument(new XElement(Space + "python")) : new XDocument(python.markup);
        var root = document.Root!;
        var space = root.Name.Namespace;
        if (python.initialization != Code(root.Descendants().FirstOrDefault(e => e.Name.LocalName == "initialization")))
        {
            var environment = root.Element(space + "environmentDefinition");
            if (environment == null)
                root.AddFirst(environment = new XElement(space + "environmentDefinition", new XAttribute("id", new Guid(SHA256.HashData(Encoding.UTF8.GetBytes(python.initialization ?? ""))[..16]).ToString("B").ToUpperInvariant())));
            environment.Element(space + "initialization")?.Remove();
            if (python.initialization is { } begins)
                environment.AddFirst(new XElement(space + "initialization", new XAttribute("userModified", 1), new XElement(space + "code", XString.Encode(begins))));
        }
        var list = root.Element(space + "pythonScripts");
        if (list == null)
        {
            list = new XElement(space + "pythonScripts");
            if (root.Element(space + "environmentDefinition") is { } environment)
                environment.AddAfterSelf(list);
            else
                root.AddFirst(list);
        }
        var had = list.Elements(space + "pythonScript").ToList();
        foreach (var gone in had.Skip(count))
            gone.Remove();
        for (var i = 0; i < count; i++)
        {
            var code = used.Contains(i) ? python.scripts[i] : "";
            if (i < had.Count && Code(had[i]) == code)
                continue;
            var made = new XElement(space + "pythonScript", new XElement(space + "code", XString.Encode(code)));
            if (i < had.Count)
                had[i].ReplaceWith(made);
            else
                list.Add(made);
        }
        var name = relationship?.Target ?? PackageParts.Sibling(book.Part, "python.xml");
        if (relationship == null)
            PackageParts.Add(book.Package, parts, book.Part, name, "Python", ContentType, Relation);
        parts[name] = PackageParts.Bytes(document);
    }
}
