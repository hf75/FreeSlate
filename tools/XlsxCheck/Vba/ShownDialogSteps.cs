using System.Diagnostics;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Vba;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

/// <summary>A program that shows the dialogs of macros in windows of its own: what it draws, what the keys and the mouse do, and what the macro makes of it.</summary>
public sealed class ShownDialogSteps : SmallSteps
{
    public override string Name => "shown-dialogs";

    const string Order = """
        '== form
        '= Caption="Order" Width=240 Height=170
        '+ Label Caption1 6 8 60 12 Caption="Name" Accelerator="n"
        '+ TextBox Who 70 6 120 18
        '+ ComboBox Size 70 30 120 18
        '+ CheckBox Gift 70 54 120 18 Caption="A gift" Accelerator="g"
        '+ TextBox Amount 70 78 40 18
        '+ SpinButton Count 112 75 12.75 25
        '+ CommandButton Fine 20 120 72 24 Caption="OK" Default=True
        '+ CommandButton No 100 120 72 24 Caption="Cancel" Cancel=True
        Option Explicit
        Private Sub UserForm_Initialize()
            Dim word As Variant
            For Each word In Array("Small", "Medium", "Large")
                Size.AddItem word
            Next
            Size.ListIndex = 0
            Amount.Text = Count.Value
        End Sub
        Private Sub Count_Change()
            Amount.Text = Count.Value
        End Sub
        Private Sub Gift_Click()
            ActiveSheet.Range("E1").Value = ActiveSheet.Range("E1").Value + 1
        End Sub
        Private Sub Fine_Click()
            If Who.Text = "" Then Err.Raise 5, , "Nobody"
            ActiveSheet.Range("A1:D1").Value = Array(Who.Text, Size.Text, Gift.Value, Amount.Value)
            Hide
        End Sub
        Private Sub No_Click()
            Unload Me
        End Sub
        Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
            If CloseMode = vbFormControlMenu And Who.Text <> "" Then Cancel = True
        End Sub
        """;

    const string Module = """
        Option Explicit
        Public Function Ask() As String
            Order.Show
            Ask = Order.Who.Text
            Unload Order
        End Function
        Public Sub Offer()
            Order.Show vbModeless
        End Sub
        """;

    static MacroWorkbook Make() => new([("Module1", Module.ReplaceLineEndings("\n")), ("Order", Order.ReplaceLineEndings("\n"))], new DateTime(2026, 12, 23, 12, 0, 0));

    public override void Run(string folder)
    {
        Answering();
        Mouse();
        Refusing();
        Beside();
        Pictured();
    }

    /// <summary>A macro waits for its dialog, which is filled in by the keys.</summary>
    void Answering()
    {
        var workbook = Make();
        workbook.Book.ActiveSheet.SetFormula("F1", "E1*10");
        workbook.Book.History.Begin("Ask");
        var (run, window) = Show(workbook, "Module1.Ask");
        Is("the window", ("Order", "Order", true, true, 1), (window.Name, window.Title, window.IsModal, window.IsOpen, window.StartUpPosition));
        var steps = 0;
        window.Changed += _ => steps++;
        var scene = window.Render(2);
        Is("its picture is as large as its inside", (window.Width * 2, window.Height * 2), (scene.Width, scene.Height));
        Is("and shows its captions", "Name, A gift, OK, Cancel", string.Join(", ", new[] { "Name", "A gift", "OK", "Cancel" }.Where(word => Texts(scene).Contains(word))));
        var before = window.Caret;
        Type(window, "Anna");
        Is("the caret goes with what is typed", (true, true), (window.Caret is { } caret && before is { } first && caret.Left > first.Left, steps > 0));
        Key(window, 9);
        Key(window, 40);
        Key(window, 'G', FormModifiers.Alt);
        Is("the macro still waits, the cells behind show what its dialog did", (false, "10"), (run.IsCompleted, workbook.Book.ActiveSheet["F1"].ToString()));
        Key(window, 13);
        Is("the dialog is answered", ("Anna", false), (End(run), window.IsOpen));
        Is("what it wrote", "Anna|Medium|TRUE|0", Cells(workbook));
        workbook.Book.History.Undo();
        Is("is one step for the user to undo", "|||", Cells(workbook));
    }

    /// <summary>The list of a combo box, a button that repeats, and the default button by the mouse.</summary>
    void Mouse()
    {
        var workbook = Make();
        var (run, window) = Show(workbook, "Module1.Ask");
        Type(window, "Bo");
        Click(window, 70 + 114, 30 + 9);
        Is("the list of the box", true, window.List is { } list && list.Top > 40 && Texts(list.Render()).Contains("Large"));
        if (window.List is { } open)
            Click(window, open.Left + 10, open.Top + open.Height * 5 / 6);
        Is("is closed by a choice", true, window.List == null);
        Wait(window.PressAsync(118, 80));
        Is("an arrow repeats while it is held", true, window.RepeatDelay > 0);
        for (var i = 0; i < 3; i++)
            Wait(window.RepeatAsync());
        Wait(window.ReleaseAsync(118, 80));
        Is("until it is let go", 0, window.RepeatDelay);
        Click(window, 80, 63);
        Click(window, 80, 63);
        Click(window, 50, 132);
        End(run);
        Is("what the mouse chose", "Bo|Large|FALSE|4", Cells(workbook));
    }

    /// <summary>The macro may refuse to be closed; its errors come to who caused them.</summary>
    void Refusing()
    {
        var workbook = Make();
        var (run, window) = Show(workbook, "Module1.Ask");
        Refused<VbaException>("an error in the dialog's code", () => Key(window, 13));
        // The button has the keys now, as in Office.
        Click(window, 80, 15);
        Type(window, "Eva");
        Wait(window.CloseAsync());
        Is("the cross is refused", true, window.IsOpen);
        Key(window, 27);
        Is("Escape is the Cancel button", ("", false), (End(run), window.IsOpen));
        Is("and nothing was written", "|||", Cells(workbook));
    }

    /// <summary>A dialog beside which the user goes on with the workbook.</summary>
    void Beside()
    {
        var workbook = Make();
        var (run, window) = Show(workbook, "Module1.Offer");
        End(run);
        Is("the macro has ended, the dialog stands", (true, false), (window.IsOpen, window.IsModal));
        workbook.Book.ActiveSheet["A1"] = "by hand";
        workbook.Book.ActiveSheet.SetFormula("F1", "A1&\"!\"");
        Type(window, "Ida");
        workbook.Book.History.Begin("OK");
        Key(window, 13);
        Is("it works on", "Ida|Small|FALSE|0 Ida!", Cells(workbook) + " " + workbook.Book.ActiveSheet["F1"]);
        workbook.Book.History.Undo();
        Is("and what it wrote is undone alone", "by hand|||", Cells(workbook));
    }

    /// <summary>What was drawn of a dialog shows its picture also when the dialog has another by then, or none.</summary>
    void Pictured()
    {
        const string look = """
            '== form
            '= Caption="Look" Width=120 Height=140
            '+ Image Shown 6 6 60 60
            '+ CommandButton Other 6 72 60 24 Caption="Other"
            Option Explicit
            Private Sub UserForm_Initialize()
                Set Shown.Picture = LoadPicture(ActiveSheet.Range("A1").Value)
            End Sub
            Private Sub Other_Click()
                Set Shown.Picture = Nothing
            End Sub
            """;
        const string module = """
            Public Sub Offer()
                Look.Show vbModeless
            End Sub
            """;
        const string file = MacroWorkbook.Folder + @"\red.png";
        var workbook = new MacroWorkbook([("Module1", module.ReplaceLineEndings("\n")), ("Look", look.ReplaceLineEndings("\n"))], new DateTime(2026, 12, 23, 12, 0, 0));
        workbook.Surroundings.Disk.Add(file, FreeSlate.Metafiles.Png.Encode(2, 2, [.. Enumerable.Repeat<byte[]>([255, 0, 0, 255], 4).SelectMany(p => p)]));
        workbook.Book.ActiveSheet["A1"] = file;
        var (run, window) = Show(workbook, "Module1.Offer");
        End(run);
        var scene = window.Render();
        Click(window, 30, 84);
        GC.Collect();
        Is("a dialog's picture", (true, false), (HtmlScene.Page(scene).Contains("data:image/png"), HtmlScene.Page(window.Render()).Contains("<image")));
    }

    // ---------------------------------------------------------------- hands

    static (Task<string> Run, FormWindow Window) Show(MacroWorkbook workbook, string macro)
    {
        var run = Text(workbook.Application.RunAsync(macro));
        var clock = Stopwatch.StartNew();
        while (workbook.Surroundings.Hands.Windows.Count == 0)
        {
            if (run.IsCompleted || clock.Elapsed > TimeSpan.FromSeconds(30))
                throw new InvalidOperationException("No dialog is shown: " + (run.Exception?.InnerException?.Message ?? "it takes too long"));
            Thread.Sleep(1);
        }
        return (run, workbook.Surroundings.Hands.Windows[^1]);
    }

    static async Task<string> Text(ValueTask<VbaValue> run) => (await run).ToText();

    static string End(Task<string> run) => run.WaitAsync(TimeSpan.FromSeconds(30)).GetAwaiter().GetResult();

    internal static void Wait(ValueTask task) => task.AsTask().WaitAsync(TimeSpan.FromSeconds(30)).GetAwaiter().GetResult();

    internal static void Key(FormWindow window, int key, FormModifiers modifiers = FormModifiers.None)
    {
        Wait(window.KeyAsync(key, modifiers));
        Wait(window.KeyUpAsync(key, modifiers));
    }

    internal static void Type(FormWindow window, string text)
    {
        foreach (var letter in text)
        {
            Wait(window.KeyAsync(char.ToUpperInvariant(letter)));
            Wait(window.TextAsync(letter.ToString()));
            Wait(window.KeyUpAsync(char.ToUpperInvariant(letter)));
        }
    }

    internal static void Click(FormWindow window, double x, double y)
    {
        Wait(window.MoveAsync(x, y));
        Wait(window.PressAsync(x, y));
        Wait(window.ReleaseAsync(x, y));
    }

    static string Cells(MacroWorkbook workbook) => string.Join("|", new[] { "A1", "B1", "C1", "D1" }.Select(cell => workbook.Book.ActiveSheet[cell].ToString()));

    internal static string Texts(PageScene scene) => string.Join(" ", All(scene.Items).OfType<TextItem>().Select(t => t.Text));

    static IEnumerable<SceneItem> All(IEnumerable<SceneItem> items) => items.SelectMany(item => item is ClipItem clip ? All(clip.Items) : [item]);
}
