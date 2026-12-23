using FreeSlate.Vba;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

/// <summary>
/// What a program does with its dialogs as a whole: Load, Unload, UserForms, the dialog a module stands for and others made with New. The dialog here has a caption and nothing to show; one that is
/// shown is attached the same way.
/// </summary>
public sealed class MachineForms : SmallSteps
{
    public override string Name => "vba-forms";

    /// <summary>What stands behind the modules of the kind Form.</summary>
    sealed class Panel(VbaMachine machine) : VbaObject, IVbaForm
    {
        public static readonly VbaType Described = VbaType.Of<Panel>("Panel", t =>
        {
            t.Property("Caption As String", o => o.caption, (o, v) => o.caption = v.ToText());
            t.Method("Hide()", (o, a) => { });
            t.Event("QueryClose(ByRef Cancel As Integer, ByRef CloseMode As Integer)");
            t.EventName("UserForm");
        });

        string caption = "Panel";

        public override VbaType Type => Described;

        public ValueTask Load()
        {
            if (!machine.LoadedForms.Contains(this))
                machine.LoadedForms.Add(this);
            return default;
        }

        public async ValueTask Unload()
        {
            VbaValue[] answer = [(short)0, (short)1];
            await machine.RaiseAsync(this, "QueryClose", answer);
            if (answer[0].ToInt64() == 0)
                machine.LoadedForms.Remove(this);
        }
    }

    static string Try(string lines)
    {
        var project = new VbaProject("Checks");
        project.Add(VbaModuleKind.Standard, "Module1", $$"""
            Public s As String
            Sub P(ByVal v)
                If Err.Number Then s = s & "E" & Err.Number & " ": Err.Clear Else s = s & v & " "
            End Sub
            Function F()
                Dim a As Object, b As Dialog1, v
                On Error Resume Next
                {{lines}}
                F = Trim$(s)
            End Function
            """);
        project.Add(VbaModuleKind.Form, "Dialog1", """
            Public Keeps As Boolean
            Private Sub UserForm_Initialize()
                Caption = "First": P "made"
            End Sub
            Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
                Cancel = Keeps
            End Sub
            Private Sub UserForm_Terminate()
                P "gone"
            End Sub
            """);
        var machine = new VbaMachine(project, null, Culture.DeDE) { StepLimit = 1_000_000 };
        machine.Attach("Dialog1", Panel.Described, m => new Panel(m));
        return machine.Run("F");
    }

    public override void Run(string folder)
    {
        Is("loaded and unloaded", "0 made 1 0", Try("P UserForms.Count: Load Dialog1: P UserForms.Count: Unload Dialog1: P UserForms.Count"));
        Is("the dialog a module stands for", "made First Dialog1 Wahr Second", Try("Load Dialog1: P UserForms(0).Caption: P TypeName(UserForms(0)): P UserForms(0) Is Dialog1: UserForms(0).Caption = \"Second\": P Dialog1.Caption"));
        Is("one more of its kind", "made made 2 First Other Falsch", Try("Set b = New Dialog1: Load b: b.Caption = \"Other\": Load Dialog1: P UserForms.Count: For Each v In UserForms: If v.Caption = \"First\" Then P v.Caption\nNext: P b.Caption: P b Is Dialog1"));
        Is("it goes with its last reference", "made gone 0", Try("Set b = New Dialog1: Set b = Nothing: P UserForms.Count"));
        Is("made by name", "made Dialog1 1 E424", Try("Set a = UserForms.Add(\"dialog1\"): P TypeName(a): P UserForms.Count: Set a = UserForms.Add(\"Nope\"): P 0"));
        Is("it refuses to go", "made 1 0", Try("Dialog1.Keeps = True: Load Dialog1: Unload Dialog1: P UserForms.Count: Dialog1.Keeps = False: Unload Dialog1: P UserForms.Count"));
        Is("what is no dialog", "E91 E361 E361 E9 E9", Try("Set a = Nothing: Load a: P 0: Set a = New Collection: Load a: P 0: Unload a: P 0: v = UserForms(0).Caption: P 0: v = UserForms(-1).Caption: P 0"));
    }
}
