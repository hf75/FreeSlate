using FreeSlate.Vba;
using FreeSlate.Vba.Compiling;
using FreeSlate.Vba.Syntax;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

/// <summary>A macro a user can run: a public procedure without arguments, as Excel's dialog Macros lists them.</summary>
/// <param name="Workbook">The workbook whose macro it is.</param>
/// <param name="Name">Its name in the workbook: "Report", behind its module's where it is one of a sheet or of the workbook, or where two modules have one of the name ("Sheet1.Report").</param>
/// <param name="Description">What its author or the user wrote about it.</param>
/// <param name="ShortcutKey">The letter that runs it together with Ctrl, a capital one with Ctrl and Shift; null for none.</param>
public sealed record ExcelMacro(Workbook Workbook, string Name, string Description, char? ShortcutKey);

// The macros of the workbooks as a user sees them: their list, and what is written about them.
public sealed partial class ExcelApplication
{
    /// <summary>
    /// The macros a user can run, of all workbooks that are open: public procedures without arguments, in the order of their names. The full name of one, as <see cref="RunAsync(string, VbaValue[], CancellationToken)"/>
    /// takes it for a workbook that is not in front, is <see cref="MacroName"/>. Functions and what takes arguments are not among them, as in Excel's dialog.
    /// </summary>
    public IReadOnlyList<ExcelMacro> Macros
    {
        get
        {
            var found = new List<ExcelMacro>();
            foreach (var known in opened)
            {
                if (MachineOf(known) is not { } machine)
                    continue;
                var procedures = machine.Program.Modules.Where(m => m.IsStandard && !m.IsPrivate || m.IsDocument)
                    .SelectMany(m => m.Procedures.Where(p => p is { Kind: ProcedureKind.Sub, Parameters.Length: 0 } && p.Access is Access.Public or Access.Default or Access.Global)).ToList();
                foreach (var procedure in procedures)
                {
                    var alone = procedure.Module.IsStandard && procedures.Count(p => p.Module.IsStandard && p.Name.Equals(procedure.Name, StringComparison.OrdinalIgnoreCase)) == 1;
                    var member = procedure.Module.Source.Members.FirstOrDefault(m => m.Name.Equals(procedure.Name, StringComparison.OrdinalIgnoreCase));
                    found.Add(new ExcelMacro(known.Book, alone ? procedure.Name : procedure.Module.Name + "." + procedure.Name, member?.Description ?? "", member?.ShortcutKey));
                }
            }
            found.Sort((a, b) => string.Compare(a.Name, b.Name, StringComparison.OrdinalIgnoreCase));
            return found;
        }
    }

    /// <summary>The name that means a macro from every workbook: "Tools.xlsm!Report", "'My tools.xlsm'!Report".</summary>
    public string MacroName(ExcelMacro macro)
    {
        ArgumentNullException.ThrowIfNull(macro);
        return QuotedName(macro.Workbook) + "!" + macro.Name;
    }

    /// <summary>The name of a workbook before "!", in quotation marks where it has other characters than letters, digits, points and lines.</summary>
    string QuotedName(Workbook book)
    {
        var name = NameOf(book);
        return name.All(c => char.IsLetterOrDigit(c) || c is '.' or '_') ? name : $"'{name.Replace("'", "''", StringComparison.Ordinal)}'";
    }

    /// <summary>
    /// Runs the macro a shape or a control is assigned to, as a click of the user does: its name as the file has it ("[0]!Button1_Click", "Module1.Report", "'Fill 5'"). Application.Caller names the shape meanwhile. The workbook's
    /// macros have to be allowed (<see cref="EnableMacros"/>).
    /// </summary>
    /// <param name="book">The workbook of the shape.</param>
    /// <param name="macro">The macro.</param>
    /// <param name="caller">The name of the shape.</param>
    public async ValueTask ClickAsync(Workbook book, string macro, string caller)
    {
        ArgumentNullException.ThrowIfNull(macro);
        Find(book);
        var before = Caller;
        Caller = caller;
        try
        {
            await RunNamedAsync(macro, book);
        }
        finally
        {
            Caller = before;
        }
    }

    /// <summary>What Application.Caller gives: the name of the shape that was clicked, the cells whose formula calls the function; Error 2023 (#REF!) for a macro nobody of those called.</summary>
    internal VbaValue Caller { get; set; } = VbaValue.Error(2023);

    /// <summary>Application.MacroOptions: what is written about a macro or a function, its key, its group.</summary>
    internal void SetOptions(VbaArguments a)
    {
        // Macro, Description, HasMenu, MenuText, HasShortcutKey, ShortcutKey, Category, StatusBar, HelpContextID, HelpFile, ArgumentDescriptions
        var (book, procedure) = MacroOf(a.Text(0) ?? throw ExcelErrors.MethodFailed("MacroOptions", "Application"), BookOf(a.Caller));
        var dot = procedure.IndexOf('.');
        var name = procedure[(dot + 1)..];
        var module = Machine(book)?.Program.Modules.FirstOrDefault(m => (dot < 0 ? m.IsStandard : m.Name.Equals(procedure[..dot], StringComparison.OrdinalIgnoreCase)) && m.Procedures.Exists(p => p.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
            ?? throw NoMacro(procedure);
        var member = module.Source.Member(module.Procedures.Find(p => p.Name.Equals(name, StringComparison.OrdinalIgnoreCase))!.Name);
        if (a.Has(1))
            member.Description = a[1].ToText();
        if (a.Has(4) && !a[4].ToBoolean())
            member.ShortcutKey = null;
        else if (a.Text(5) is { Length: > 0 } key)
            member.ShortcutKey = char.IsLetter(key[0]) ? key[0] : throw ExcelErrors.MethodFailed("MacroOptions", "Application");
        if (a.Has(6))
            member.Category = a[6].IsText ? CategoryOf(a[6].ToText()) : a[6].ToInt32();
        if (a.Has(8))
            member.HelpContextId = a[8].ToInt32();
        if (a.Has(10) && a[10].AsArray is { } texts)
            ArgumentTexts[(module.Source, member.Name)] = [.. Enumerable.Range(0, texts.Length).Select(i => texts.ElementAt(i).ToText())];
        book.Saved = false;
    }

    /// <summary>What was written about the arguments of functions, which no file holds.</summary>
    internal Dictionary<(VbaModule Module, string Name), string[]> ArgumentTexts { get; } = [];

    /// <summary>The number of a group of functions by its English name; the user's own one for others, for which Excel would make a group.</summary>
    static int CategoryOf(string name)
    {
        string[] known = ["Financial", "Date & Time", "Math & Trig", "Statistical", "Lookup & Reference", "Database", "Text", "Logical", "Information", "Commands", "Customizing", "Macro Control", "DDE/External", "User Defined", "Engineering"];
        var place = Array.FindIndex(known, k => k.Equals(name, StringComparison.OrdinalIgnoreCase));
        return place < 0 ? 14 : place + 1;
    }
}
