using FreeSlate.Vba;
using FreeSlate.Vba.Storage;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The text of a module as macros read and write it (VBComponent.CodeModule): lines counted from 1, as the editor shows them.</summary>
sealed class CodeModuleObject(Workbook book, VbaModule module) : ProjectPart(book)
{
    public static readonly VbaType Described = VbaType.Of<CodeModuleObject>("CodeModule", t =>
    {
        t.Property("Name As String", o => o.Module.Name, (o, value) => o.Component.Rename(value));
        t.Default("Name");
        t.Get("CountOfLines As Long", o => o.Read().Count);
        t.Get("CountOfDeclarationLines As Long", o => o.Procedures is [var first, ..] ? first.FirstLine : o.Read().Count);
        t.Get("Lines(StartLine As Long, Count As Long) As String", (o, a) => o.Lines(a[0].ToInt32(), a[1].ToInt32()));
        t.Method("AddFromString(String As String)", (o, a) => o.AddText(a[0].ToText()));
        t.Method("AddFromFile(FileName As String)", (o, a) => o.AddText(o.Macros.Encoding.GetString(o.Excel.FileNeeded(ExcelApplication.PathOf(a, a[0].ToText())))));
        t.Method("InsertLines(Line As Long, String As String)", (o, a) => o.Insert(a[0].ToInt32(), a[1].ToText()));
        t.Method("DeleteLines(StartLine As Long, [Count As Long = 1])", (o, a) => o.Delete(a[0].ToInt32(), a[1].ToInt32()));
        t.Method("ReplaceLine(Line As Long, String As String)", (o, a) => o.Replace(a[0].ToInt32(), a[1].ToText()));
        t.Get("ProcStartLine(ProcName As String, ProcKind As vbext_ProcKind) As Long", (o, a) => o.Procedure(a).FirstLine + 1);
        t.Get("ProcCountLines(ProcName As String, ProcKind As vbext_ProcKind) As Long", (o, a) => o.Procedure(a) is var found ? Math.Min(found.LastLine + 1, o.Read().Count) - found.FirstLine : 0);
        t.Get("ProcBodyLine(ProcName As String, ProcKind As vbext_ProcKind) As Long", (o, a) => o.Procedure(a).Line + 1);
        t.Get("ProcOfLine(Line As Long, ByRef ProcKind As vbext_ProcKind) As String", (o, a) => o.ProcedureAt(a));
        t.Method("CreateEventProc(EventName As String, ObjectName As String) As Long", (o, a) => o.Handle(a[0].ToText(), a[1].ToText()));
        t.Method("Find(Target As String, ByRef StartLine As Long, ByRef StartColumn As Long, ByRef EndLine As Long, ByRef EndColumn As Long, [WholeWord As Boolean = False], [MatchCase As Boolean = False], [PatternSearch As Boolean = False]) As Boolean",
            (o, a) => o.Find(a));
        t.Get("CodePane As CodePane", o => new CodePaneObject(o.Book, o.Module));
        t.Get("Parent As VBComponent", o => o.Component);
        t.Get("VBE As VBE", o => new EditorObject(o.Excel));
    });

    ComponentObject Component { get; } = new(book, module);

    public VbaModule Module => Component.Module;

    public override VbaType Type => Described;

    public override object Identity => (module, "CodeModule");

    IReadOnlyList<VbaProcedure> Procedures => VbaEditor.Procedures(Module);

    /// <summary>The lines of a text: what stands behind its last end of line is one more only where there is something.</summary>
    static List<string> LinesOf(string text)
    {
        var lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n').ToList();
        if (lines[^1].Length == 0)
            lines.RemoveAt(lines.Count - 1);
        return lines;
    }

    List<string> Read() => LinesOf(Module.Code);

    /// <summary>Gives the module its new lines, written as the editor writes what somebody types: the case of words and names, blanks.</summary>
    void Write(List<string> lines)
    {
        Module.Code = lines.Count == 0 ? "" : string.Join("\r\n", lines) + "\r\n";
        Excel.EditorOf(Book).Rewrite(Module);
        Excel.ProjectChanged(Book);
    }

    /// <summary>Lines from one on, joined by ends of line, without one at the end; those behind the last line do not count, but the first has to be there: error 9.</summary>
    string Lines(int start, int count)
    {
        var lines = Read();
        if (count < 0)
            throw ExcelErrors.Invalid();
        if (start < 1 || start > lines.Count)
            throw ExcelErrors.OutOfRange();
        return string.Join("\r\n", lines.GetRange(start - 1, Math.Min(count, lines.Count - start + 1)));
    }

    /// <summary>What is put in: each of its lines is one; an empty text is an empty line.</summary>
    static string[] Given(string text) => text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');

    /// <summary>Lines before another; behind the last one at the end.</summary>
    void Insert(int at, string text)
    {
        var lines = Read();
        if (at < 1)
            throw ExcelErrors.OutOfRange();
        lines.InsertRange(Math.Min(at - 1, lines.Count), Given(text));
        Write(lines);
    }

    void Delete(int start, int count)
    {
        var lines = Read();
        if (count < 1)
            throw ExcelErrors.Invalid();
        if (start < 1 || start > lines.Count)
            throw ExcelErrors.OutOfRange();
        lines.RemoveRange(start - 1, Math.Min(count, lines.Count - start + 1));
        Write(lines);
    }

    void Replace(int at, string text)
    {
        var lines = Read();
        if (at < 1 || at > lines.Count)
            throw ExcelErrors.OutOfRange();
        lines.RemoveAt(at - 1);
        lines.InsertRange(at - 1, Given(text));
        Write(lines);
    }

    /// <summary>A text before the first procedure, or at the end where there is none. The lines a file has that the editor does not show ("Attribute VB_Name = …") are left out.</summary>
    void AddText(string text)
    {
        var (_, shown) = VbaSource.Split(text);
        var lines = Read();
        lines.InsertRange(Procedures is [var first, ..] ? Math.Min(first.FirstLine, lines.Count) : lines.Count, LinesOf(shown));
        Write(lines);
    }

    /// <summary>The procedure of a name and a kind: error 35 where there is none.</summary>
    VbaProcedure Procedure(VbaArguments a)
    {
        var (name, kind) = (a[0].ToText(), a[1].ToInt32());
        return Procedures.FirstOrDefault(p => p.Name.Equals(name, StringComparison.OrdinalIgnoreCase) && NumberOf(p.Kind) == kind) ?? throw new VbaException(VbaErrors.NotDefined);
    }

    /// <summary>0 for a Sub or Function, 1 Let, 2 Set, 3 Get.</summary>
    static int NumberOf(VbaProcedureKind kind) => kind switch { VbaProcedureKind.PropertyLet => 1, VbaProcedureKind.PropertySet => 2, VbaProcedureKind.PropertyGet => 3, _ => 0 };

    /// <summary>The name of the procedure a line belongs to, with the comments before it; empty in the declarations. The kind goes into the variable the macro gave.</summary>
    string ProcedureAt(VbaArguments a)
    {
        var line = a[0].ToInt32();
        if (line < 1 || line > Math.Max(1, Read().Count))
            throw ExcelErrors.OutOfRange();
        var found = Procedures.LastOrDefault(p => p.FirstLine < line);
        a.Set(1, found == null ? 0 : NumberOf(found.Kind));
        return found?.Name ?? "";
    }

    /// <summary>The empty procedure of an event, at the end of the module; error 57017 where there is no such event, or the module has the procedure.</summary>
    int Handle(string name, string source)
    {
        try
        {
            var line = Excel.EditorOf(Book).AddHandler(Module, source, name);
            Excel.ProjectChanged(Book);
            return line + 1;
        }
        catch (InvalidOperationException)
        {
            throw new VbaException(57017, "Event handler is invalid.");
        }
    }

    /// <summary>
    /// Searches from one place to another, both counted in, the end -1 for the last line or column. Where something is found the variables say where: the last column is the one behind it, as in the editor's selection (decided: the
    /// documentation does not say).
    /// </summary>
    bool Find(VbaArguments a)
    {
        var lines = Read();
        var target = a[0].ToText();
        var (startLine, startColumn, endLine, endColumn) = (a[1].ToInt32(), a[2].ToInt32(), a[3].ToInt32(), a[4].ToInt32());
        var (whole, match, pattern) = (a[5].ToBoolean(), a[6].ToBoolean(), a[7].ToBoolean());
        // The two exclude each other.
        if (match && pattern || target.Length == 0)
            throw ExcelErrors.Invalid();
        endLine = endLine < 0 ? lines.Count : Math.Min(endLine, lines.Count);
        var compare = match ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        for (var line = Math.Max(1, startLine); line <= endLine; line++)
        {
            var text = lines[line - 1];
            var end = line == endLine && endColumn >= 0 ? Math.Min(text.Length, endColumn) : text.Length;
            for (var at = line == startLine ? Math.Max(0, startColumn - 1) : 0; at < end; at++)
            {
                var length = pattern ? Matches(text, at, end, target) : at + target.Length <= end && string.Compare(text, at, target, 0, target.Length, compare) == 0 ? target.Length : -1;
                if (length <= 0 || whole && (at > 0 && IsWord(text[at - 1]) || at + length < text.Length && IsWord(text[at + length])))
                    continue;
                a.Set(1, line);
                a.Set(2, at + 1);
                a.Set(3, line);
                a.Set(4, at + length + 1);
                return true;
            }
        }
        return false;

        static bool IsWord(char c) => char.IsLetterOrDigit(c) || c == '_';
    }

    /// <summary>How long the shortest text at a place is that a pattern with * and ? fits; -1 for none.</summary>
    static int Matches(string text, int at, int end, string pattern)
    {
        // Which places of the text the pattern so far can end at.
        var ends = new bool[end - at + 1];
        ends[0] = true;
        foreach (var c in pattern)
        {
            var next = new bool[ends.Length];
            for (var i = 0; i < ends.Length; i++)
            {
                if (c == '*')
                    next[i] = ends[i] || i > 0 && next[i - 1];
                else if (i > 0 && ends[i - 1])
                    next[i] = c == '?' || char.ToUpperInvariant(text[at + i - 1]) == char.ToUpperInvariant(c);
            }
            ends = next;
        }
        return Array.IndexOf(ends, true);
    }
}

/// <summary>
/// The window a module's text would stand in (CodeModule.CodePane). There is none here: it keeps what is selected and which line is at the top, and tells the program which module was shown last.
/// </summary>
sealed class CodePaneObject(Workbook book, VbaModule module) : ProjectPart(book)
{
    public static readonly VbaType Described = VbaType.Of<CodePaneObject>("CodePane", t =>
    {
        t.Get("CodeModule As CodeModule", o => new CodeModuleObject(o.Book, o.Module));
        t.Get("CodePaneView As vbext_CodePaneview", _ => 1);
        t.Get("Collection As CodePanes", o => new CodePanesObject(o.Excel));
        t.Get("CountOfVisibleLines As Long", _ => 40);
        t.Property("TopLine As Long", o => o.Place.Top, (o, value) => o.Place.Top = value.ToInt32() is > 0 and var line ? line : throw ExcelErrors.Invalid());
        t.Method("GetSelection(ByRef StartLine As Long, ByRef StartColumn As Long, ByRef EndLine As Long, ByRef EndColumn As Long)", (o, a) =>
        {
            for (var i = 0; i < 4; i++)
                a.Set(i, o.Place.Selected[i]);
        });
        t.Method("SetSelection(StartLine As Long, StartColumn As Long, EndLine As Long, EndColumn As Long)", (o, a) => o.Place.Selected = [a[0].ToInt32(), a[1].ToInt32(), a[2].ToInt32(), a[3].ToInt32()]);
        t.Method("Show", o => o.Excel.ShownModule = (o.Book, o.Module));
        t.Get("Window As Window", o => new EditorWindowObject(o.Excel, 0, o.Module));
        t.Get("VBE As VBE", o => new EditorObject(o.Excel));
        t.Harmless("CodePaneView, CountOfVisibleLines, TopLine, GetSelection, SetSelection, Show, Window");
    });

    sealed class Shown
    {
        public int Top = 1;
        public int[] Selected = [1, 1, 1, 1];
    }

    static readonly System.Runtime.CompilerServices.ConditionalWeakTable<VbaModule, Shown> places = [];

    Shown Place => places.GetValue(module, static _ => new());

    public VbaModule Module => new ComponentObject(Book, module).Module;

    public override VbaType Type => Described;

    public override object Identity => (module, "CodePane");
}
