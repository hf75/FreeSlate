using FreeSlate.Vba.Compiling;
using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba;

/// <summary>
/// What a program needs to offer an editor for macros like Office's: the pieces of the text for their colors, lines written anew when they are left, the lines that cannot be read,
/// the procedures of a module, and what can be typed at a place.
/// <code>
/// var editor = new VbaEditor(machine);
/// module.Code = typed;                                  // what stands in the window
/// if (editor.Rewrite(module, line) is { } wrong)        // the cursor leaves the line
///     Mark(wrong.Line, wrong.Message);                  // in red
/// Show(module.Code);                                    // "if x=1then" is "If x = 1 Then" now
/// </code>
/// It looks at the project as the machine will run it, with the machine's libraries, and keeps what it has read of modules whose text has not changed since. A program that runs
/// meanwhile goes on with the text it began with.
/// </summary>
public sealed partial class VbaEditor
{
    readonly VbaMachine machine;
    readonly Dictionary<VbaModule, (string Code, ModuleSyntax Syntax, LineMarks Marks)> read = [];

    /// <summary>An editor for the project of a machine.</summary>
    public VbaEditor(VbaMachine machine)
    {
        ArgumentNullException.ThrowIfNull(machine);
        this.machine = machine;
    }

    /// <summary>
    /// The pieces of a text in their order: words of the language, names, numbers, texts, comments … Blanks between them are left out, and each line ends with a piece of its own.
    /// The text may be a module's or one line of it.
    /// </summary>
    public static IReadOnlyList<VbaToken> Tokens(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        return VbaLexer.Read(text).Tokens;
    }

    // ---- Lines

    /// <summary>
    /// The lines that are none the language has, each with the first thing wrong with it: those Office's editor shows in red. What else is wrong with a program,
    /// a name that means nothing or a loop without its end, <see cref="VbaMachine.Compile()"/> finds.
    /// </summary>
    public IReadOnlyList<VbaCompileError> UnreadableLines(VbaModule module)
    {
        var (syntax, _) = Read(module);
        return [.. syntax.Errors.Where(e => e.IsUnread).GroupBy(e => syntax.LineEndOf(e.Start)).Select(g => g.MinBy(e => e.Start)!).OrderBy(e => e.Start)];
    }

    /// <summary>
    /// Writes a line of a module as Office's editor does when it is left, with the lines joined to it by " _": the case of words and names, blanks, numbers.
    /// A line that cannot be read stays as it is.
    /// </summary>
    /// <param name="module">The module; its text is changed.</param>
    /// <param name="line">The line, from 0.</param>
    /// <returns>What is wrong with the line; null where it can be read.</returns>
    public VbaCompileError? Rewrite(VbaModule module, int line)
    {
        var (syntax, marks) = Read(module);
        ArgumentOutOfRangeException.ThrowIfNegative(line);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(line, syntax.LineStarts.Count);
        var end = syntax.LineEndOf(syntax.LineStarts[line]);
        if (syntax.Errors.Where(e => e.IsUnread && syntax.LineEndOf(e.Start) == end).MinBy(e => e.Start) is { } wrong)
            return wrong;
        Change(module, new LineWriter(syntax, marks, Spell(true)).Write(line));
        return null;
    }

    /// <summary>Writes all lines of a module anew.</summary>
    public void Rewrite(VbaModule module)
    {
        var (syntax, marks) = Read(module);
        Change(module, new LineWriter(syntax, marks, Spell(true)).Write());
    }

    /// <summary>Writes all lines of all modules anew.</summary>
    public void Rewrite() => Rewrite(true);

    /// <param name="withLibraries">Whether names of the libraries are spelled as those do: Excel, which has not looked at them when it only opens and saves a workbook, leaves them as they are.</param>
    internal void Rewrite(bool withLibraries)
    {
        var names = Spell(withLibraries);
        foreach (var module in machine.Project.Modules)
        {
            var (syntax, marks) = Read(module);
            Change(module, new LineWriter(syntax, marks, names).Write());
        }
    }

    static void Change(VbaModule module, string text)
    {
        if (text != module.Code)
            module.Code = text;
    }

    (ModuleSyntax Syntax, LineMarks Marks) Read(VbaModule module)
    {
        ArgumentNullException.ThrowIfNull(module);
        if (read.TryGetValue(module, out var known) && ReferenceEquals(known.Code, module.Code))
            return (known.Syntax, known.Marks);
        var (syntax, marks) = VbaParser.ReadLines(module.Name, module.Code, module.Kind == VbaModuleKind.Standard);
        read[module] = (module.Code, syntax, marks);
        return (syntax, marks);
    }

    /// <summary>The names of the libraries, which stay the same.</summary>
    List<string>? known;

    Spellings Spell(bool withLibraries)
    {
        var names = new Spellings();
        // What conditional compilation knows by itself.
        foreach (var name in (ReadOnlySpan<string>)["VBA6", "VBA7", "Win16", "Win32", "Win64", "Mac"])
            names.Know(name);
        if (withLibraries)
        {
            foreach (var name in known ??= [.. machine.Libraries.SelectMany(l => l.Spelled())])
                names.Know(name);
        }
        foreach (var library in machine.Libraries)
            names.Declare(library.Name);
        names.Declare(machine.Project.Name);
        foreach (var module in machine.Project.Modules)
            names.Declare(module.Name);
        foreach (var module in machine.Project.Modules)
        {
            var (syntax, marks) = Read(module);
            new LineWriter(syntax, marks, names).Collect(names);
        }
        return names;
    }

    // ---- Procedures

    /// <summary>The procedures of a module, in the order of its text.</summary>
    public static IReadOnlyList<VbaProcedure> Procedures(VbaModule module)
    {
        ArgumentNullException.ThrowIfNull(module);
        var (syntax, _) = VbaParser.ReadLines(module.Name, module.Code, module.Kind == VbaModuleKind.Standard);
        var procedures = new List<VbaProcedure>();
        // Behind the last declaration begins what belongs to the first procedure, comments and empty lines too, and behind each the next.
        var next = syntax.Declarations.Where(d => d is not AttributeDeclaration).Select(d => syntax.LineOf(Math.Max(d.End - 1, d.Start)) + 1).DefaultIfEmpty(0).Max();
        foreach (var procedure in syntax.Procedures)
        {
            var line = syntax.LineOf(procedure.Start);
            var last = syntax.LineOf(Math.Max(procedure.End - 1, procedure.Start));
            if (procedure == syntax.Procedures[^1])
                last = syntax.LineStarts.Count - 1;
            procedures.Add(new VbaProcedure(procedure.Name, (VbaProcedureKind)procedure.Kind, procedure.Access is not (Access.Private or Access.Friend), Math.Min(next, line), line, last)
            {
                Declaration = HeadOf(syntax, procedure),
                IsMacro = procedure.Kind == ProcedureKind.Sub && procedure.Parameters.Count == 0 && procedure.Access is not (Access.Private or Access.Friend) && module.Kind is VbaModuleKind.Standard or VbaModuleKind.Document,
            });
            next = last + 1;
        }
        return procedures;
    }

    /// <summary>The line that declares a procedure, in one even where " _" joins several.</summary>
    static string HeadOf(ModuleSyntax syntax, ProcedureDeclaration procedure) =>
        string.Join(' ', syntax.Text[procedure.Start..Math.Max(procedure.HeadEnd, procedure.Start)].Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries).Select(p => p.Trim()).Select(p => p.EndsWith(" _") ? p[..^2].TrimEnd() : p));
}

/// <summary>What a procedure is.</summary>
public enum VbaProcedureKind
{
    Sub,
    Function,

    /// <summary>What reads a property.</summary>
    PropertyGet,

    /// <summary>What a property is given a value by.</summary>
    PropertyLet,

    /// <summary>What a property is given an object by.</summary>
    PropertySet,
}

/// <summary>A procedure in the text of a module; lines are counted from 0.</summary>
/// <param name="Name">Its name.</param>
/// <param name="Kind">What it is.</param>
/// <param name="IsPublic">Whether other modules can call it.</param>
/// <param name="FirstLine">Where what belongs to it begins: the comments and empty lines before it count too, up to the procedure or the declarations before.</param>
/// <param name="Line">The line that declares it.</param>
/// <param name="LastLine">The line that ends it; for the last one of a module the module's last.</param>
public sealed record VbaProcedure(string Name, VbaProcedureKind Kind, bool IsPublic, int FirstLine, int Line, int LastLine)
{
    /// <summary>How it is declared: "Private Sub Worksheet_Change(ByVal Target As Range)".</summary>
    public string Declaration { get; init; } = "";

    /// <summary>Whether a user can run it from the list of macros: a public Sub without parameters that belongs to no class.</summary>
    public bool IsMacro { get; init; }
}
