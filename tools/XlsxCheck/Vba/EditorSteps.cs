using FreeSlate.Vba;
using FreeSlate.Vba.Syntax;

namespace XlsxCheck.Vba;

/// <summary>What a program needs to offer an editor for macros: the pieces of a line, lines written anew, the procedures, and what can be typed at a place, which "¦" marks here.</summary>
public sealed class EditorSteps : SmallSteps
{
    public override string Name => "vba-editor";

    VbaMachine machine = null!;
    VbaModule module = null!;
    VbaEditor editor = null!;

    /// <summary>A project with a module of this text, a class and another module.</summary>
    void Open(string code)
    {
        var project = new VbaProject("Checks");
        module = project.Add(VbaModuleKind.Standard, "Module1", code.ReplaceLineEndings("\r\n"));
        project.Add(VbaModuleKind.Class, "Meter", "Public Unit As String\nPrivate count As Long\nEvent Changed(ByVal By As Double)\nProperty Get Value() As Double\nEnd Property\nProperty Let Value(ByVal v As Double)\nEnd Property\nFunction Next_(Optional ByVal Steps As Long = 1) As Meter\nEnd Function\nPrivate Sub Hidden()\nEnd Sub");
        project.Add(VbaModuleKind.Standard, "Other", "Public Type Point\nX As Double\nY As Double\nEnd Type\nPublic Enum Side\nsdLeft = 1\nsdRight\nEnd Enum\nPublic Const Greeting = \"Hello\"\nPrivate Const Secret = 1\nPublic Total As Currency\nSub Show(Text As String, Optional ByVal Times As Long = 1, Optional What)\nEnd Sub\nPrivate Sub Hushed()\nEnd Sub");
        machine = new VbaMachine(project);
        machine.Add(PlantLibrary.Library, new PlantObject(new Plant()));
        editor = new VbaEditor(machine);
    }

    public override void Run(string folder)
    {
        Pieces();
        Lines();
        Procedures();
        Suggestions();
        Calls();
    }

    void Pieces()
    {
        const string Line = "If x% = 1.5 Then Debug.Print \"a\" & [B 2], #1/2/2003# ' note";
        Is("the pieces of a line", "Keyword If|Name x%|Sign =|Number 1.5|Keyword Then|Keyword Debug|Sign .|Name Print|Text \"a\"|Sign &|Bracketed [B 2]|Sign ,|Date #1/2/2003#|Comment ' note|EndOfLine ",
            string.Join('|', VbaEditor.Tokens(Line).Select(t => $"{t.Kind} {Line.Substring(t.Start, t.Length)}")));
        Is("of what is no language", "Name a|Bad ä§|Bad §".Length > 0, VbaEditor.Tokens("a = ` 5").Any(t => t.Kind == VbaTokenKind.Bad));
        Is("of nothing", "EndOfLine", string.Join(' ', VbaEditor.Tokens("").Select(t => t.Kind)));
    }

    /// <summary>What a line looks like when it is left.</summary>
    string Left(string line, string before = "", string behind = "")
    {
        Open($"{before}Sub Main()\n{line}\n{behind}End Sub");
        var number = before.Count(c => c == '\n') + 1;
        var wrong = editor.Rewrite(module, number);
        var lines = module.Code.Split("\r\n");
        return lines[number] + (wrong == null ? "" : $" ({wrong.Line - number}, {wrong.Column}: {wrong.Message})");
    }

    void Lines()
    {
        Is("a line that is left", "    If n = 1 Then k = 2 Else k = -3 'so", Left("    if n=1then k=2 else k=- 3 'so"));
        Is("names as they are declared", "Total = Total + NEXTone", Left("TOTAL=total+NEXTone", "Dim Total\n"));
        Is("names of libraries", "MsgBox Left$(s, 1) & vbCrLf, vbOKOnly", Left("msgbox left$(s,1)&VBCRLF,vbokonly"));
        Is("names of the host's objects", "Tanks.Add \"x\", tkOil", Left("tanks.add \"x\",TKOIL"));
        Is("one that cannot be read", "n = = 1 (0, 4: An expression is expected here.)", Left("n = = 1"));
        Is("a procedure's head", "Sub Main()", Head("sub Main"));
        Is("the other lines stay", "Sub Main()|n=1|k = 2|End Sub", Second("n=1", "k=2"));
        Is("joined lines at once", "Sub Main()|n = 1 + _|    2|End Sub", Second("n=1+ _", "    2"));

        Open("Sub Main()\nn=1\nk=2 ,\nif a then\nEnd Sub");
        editor.Rewrite(module);
        Is("a whole module", "Sub Main()|n = 1|k=2 ,|If a Then|End Sub", module.Code.Replace("\r\n", "|"));
        Is("its lines in red", "2", string.Join(' ', editor.UnreadableLines(module).Select(e => e.Line)));
        Is("what else is wrong is no matter of lines", "2 3", string.Join(' ', machine.Compile().Where(e => e.Module == "Module1").Select(e => e.Line).Distinct().Order()));
        Refused<ArgumentOutOfRangeException>("a line there is not", () => editor.Rewrite(module, 5));

        string Head(string line)
        {
            Open(line + "\nEnd Sub");
            editor.Rewrite(module, 0);
            return module.Code.Split("\r\n")[0];
        }

        string Second(string first, string second)
        {
            Open($"Sub Main()\n{first}\n{second}\nEnd Sub");
            editor.Rewrite(module, 2);
            return module.Code.Replace("\r\n", "|");
        }
    }

    void Procedures()
    {
        Open("Option Explicit\nDim a\n\n' What it does\nPublic Sub First()\nEnd Sub\n\nPrivate Function Second(x, _\n    y) As Long 'more\nEnd Function\nProperty Get Third()\nEnd Property\nProperty Let Third(v)\nEnd Property\nSub Fourth(Optional x)\nEnd Sub\n' The end");
        Is("the procedures of a module", "First Sub 2-5 at 4 public macro|Second Function 6-9 at 7|Third PropertyGet 10-11 at 10 public|Third PropertyLet 12-13 at 12 public|Fourth Sub 14-16 at 14 public",
            string.Join('|', VbaEditor.Procedures(module).Select(p => $"{p.Name} {p.Kind} {p.FirstLine}-{p.LastLine} at {p.Line}{(p.IsPublic ? " public" : "")}{(p.IsMacro ? " macro" : "")}")));
        Is("how one is declared", "Private Function Second(x, y) As Long", VbaEditor.Procedures(module)[1].Declaration);
        Open("");
        Is("those of an empty module", 0, VbaEditor.Procedures(module).Count);
    }

    /// <summary>The names suggested at the place marked "¦" in the lines of a procedure.</summary>
    string At(string lines, string before = "")
    {
        var code = $"{before}Sub Main()\n{lines}\nEnd Sub".ReplaceLineEndings("\r\n");
        var at = code.IndexOf('¦');
        Open(code.Remove(at, 1));
        return string.Join(' ', editor.Suggest(module, at).Select(s => s.Name));
    }

    /// <summary>Whether names are among those suggested, in the order asked.</summary>
    string Among(string lines, string names, string before = "")
    {
        var found = At(lines, before).Split(' ').ToHashSet();
        return string.Join(' ', names.Split(' ').Select(n => found.Contains(n)));
    }

    void Suggestions()
    {
        Is("members of an object of the project", "Next_ Unit Value", At("Dim m As New Meter\nm.¦"));
        Is("those that begin so", "Unit", At("Dim m As New Meter\nm.U¦"));
        Is("of what a member gives", "Next_ Unit Value", At("Dim m As New Meter\nx = m.Next_(5).Next_.¦ + 1"));
        Is("of a user-defined type", "X Y", At("Dim p As Point\np.¦"));
        Is("of an element of an array", "X Y", At("Dim p(5) As Point\np(1).¦"));
        Is("of a With block", "X Y", At("Dim p As Point\nWith p\n.¦\nEnd With"));
        Is("of the inner one", "Next_ Unit Value", At("Dim p As Point, m As New Meter\nWith p\nWith m\nx = 1 + .¦\nEnd With\nEnd With"));
        Is("of a module", "Greeting sdLeft sdRight Show Side Total", At("Other.¦"));
        Is("of the project", "Meter Module1 Other", At("Checks.¦"));
        Is("of an enumeration", "sdLeft sdRight", At("x = Side.¦"));
        Is("of the host's objects", "IsOpen Number Turn", At("Dim v As Valve\nv.¦"));
        Is("of a member of theirs", "Add Count Item", At("Dim t\nt = Application.Tanks.¦".Replace("Application.Tanks", "PlantTanks"), "Function PlantTanks() As Tanks\nEnd Function\n"));
        Is("of a library", "True True False", Among("VBA.¦", "Left MsgBox Tanks"));
        Is("of one declared as an Object", "", At("Dim o As Object\no.¦"));
        Is("of a number", "", At("x = 5.¦"));
        Is("types", "True True True True True True False", Among("Dim x As ¦", "Long Meter Point Side Tank New Other"));
        Is("types of the library", "Tank TankKind Tanks", At("Dim x As Tanks.Ta¦"));
        Is("classes", "Collection Meter", string.Join(' ', At("Set x = New ¦").Split(' ').Where(n => n is "Collection" or "Meter" or "Point" or "Long" or "Tank")));
        Is("labels", "again done", At("again:\nx = 1\nGoTo ¦\ndone:"));
        Is("anywhere", "True True True True True True True True False False", Among("Dim here\nx = ¦", "here own Main Show Greeting sdLeft Meter Tanks Secret Hushed", "Private own\n"));
        Is("begun", "Total", At("x = Tot¦"));
        Is("while the program has mistakes", "Next_ Unit Value", At("Dim m As New Meter\nIf x = Then\nm.¦\nFor"));
        Is("where a name is made", "", At("Dim ¦"));
        Is("in a comment and in a text", " ", At("' a.¦") + " " + At("x = \"a.¦\""));
        Is("on a line that joins another", "X Y", At("Dim p As Point\nx = p. _\n¦"));

        Open("Sub Main()\nShow\nEnd Sub");
        var show = editor.Suggest(module, module.Code.IndexOf("Show") + 4).Single();
        Is("what is said of one", "Procedure Sub Show(Text As String, Optional ByVal Times As Long = 1, Optional What)", $"{show.Kind} {show.Declaration}");
    }

    string Called(string lines)
    {
        var code = $"Sub Main()\n{lines}\nEnd Sub".ReplaceLineEndings("\r\n");
        var at = code.IndexOf('¦');
        Open(code.Remove(at, 1));
        return editor.CallAt(module, at) is var (called, argument) ? $"{called.Name} {argument}" : "none";
    }

    void Calls()
    {
        Is("what is called, without parentheses", "Show 0", Called("Show ¦"));
        Is("with them", "Show 1", Called("Call Show(\"a, b\", ¦)"));
        Is("its third argument", "Show 2", Called("Show \"a\", (1 + 2) * 3, ¦"));
        Is("the inner one", "Left 1", Called("Show Left(\"abc\", ¦"));
        Is("in parentheses of its own", "Show 1", Called("Show \"a\", (1 + ¦"));
        Is("a method", "Fill 1", Called("Dim t As Tank\nt.Fill 5, ¦"));
        Is("nothing", "none none", Called("x = (1 + ¦") + " " + Called("Show¦"));
    }
}
