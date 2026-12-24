using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

/// <summary>
/// The dialog sheets of Excel 5: made and changed by macros, shown as dialogs, used with the mouse and the keys, with the macros of their controls. What Excel says of their objects is in
/// questions/vba/macrorest; it was not asked to show one.
/// </summary>
public sealed class DialogSheetSteps : SmallSteps
{
    public override string Name => "dialog-sheets";

    public override void Run(string folder)
    {
        foreach (var steps in new[] { Dismissed, Controls, Guarded })
        {
            try
            {
                steps();
            }
            catch (Exception e)
            {
                Is("the steps go through", "", e.ToString());
            }
        }
    }

    /// <summary>A host whose user does what a step says as soon as a dialog is shown.</summary>
    sealed class Host(Func<FormWindow, Task>? user) : IExcelHost
    {
        public FormWindow? Window { get; private set; }

        public Task Work { get; private set; } = Task.CompletedTask;

        public string Scene { get; private set; } = "";

        public void ShowForm(FormWindow window)
        {
            if (user == null)
                throw new VbaException(70, "Permission denied");
            Window = window;
            Work = UseAsync(window);
        }

        async Task UseAsync(FormWindow window)
        {
            await Task.Yield();
            Scene = $"{window.Title} {window.Width.ToString(System.Globalization.CultureInfo.InvariantCulture)}x{window.Height.ToString(System.Globalization.CultureInfo.InvariantCulture)} {ShownDialogSteps.Texts(window.Render())}";
            await user!(window);
        }
    }

    const string Code = """
        Dim d As Object
        Public Log As String
        Sub Prepare()
            Set d = DialogSheets.Add
            d.Name = "Ask"
            d.DialogFrame.Caption = "Who?"
            d.DialogFrame.OnAction = "Began"
            d.EditBoxes.Add(75, 45, 90, 16).Name = "Field"
            d.CheckBoxes.Add(75, 70, 90, 16).Name = "Check"
            d.CheckBoxes("Check").OnAction = "Checked"
            d.OptionButtons.Add(75, 90, 90, 16).Name = "First"
            d.OptionButtons.Add(75, 108, 90, 16).Name = "Second"
            d.OptionButtons("First").Value = True
            d.ListBoxes.Add(175, 70, 80, 60).Name = "List"
            d.ListBoxes("List").List = Array("red", "green", "blue")
            d.ListBoxes("List").LinkedCell = "Data!$A$1"
            d.Buttons(1).OnAction = "Pressed"
        End Sub
        Sub Began()
            Log = Log & "began " & Application.Caller & " " & (ActiveDialog.Name) & "|"
            ActiveDialog.EditBoxes("Field").Text = "start"
        End Sub
        Sub Checked()
            Log = Log & "checked " & ActiveDialog.CheckBoxes("Check").Value & " " & Application.Caller & "|"
            ActiveDialog.DialogFrame.Caption = "Checked"
            ActiveDialog.OptionButtons("Second").Enabled = False
        End Sub
        Sub Pressed()
            Log = Log & "pressed " & ActiveDialog.EditBoxes("Field").Text & "|"
        End Sub
        Function Ask() As String
            Prepare
            Log = ""
            Dim how As Boolean
            how = DialogSheets("Ask").Show
            Ask = how & " " & Log & " " & d.EditBoxes("Field").Text & " " & d.ListBoxes("List").Value & " " & Worksheets("Data").Range("A1").Value & " " & (ActiveDialog Is Nothing)
        End Function
        Function Hidden() As String
            Prepare
            d.CheckBoxes("Check").OnAction = "Leave"
            Hidden = d.Show & " " & d.CheckBoxes("Check").Value
        End Function
        Sub Leave()
            ActiveDialog.Hide
        End Sub
        """;

    static (ExcelApplication Excel, Workbook Book, Host Host) Make(Func<FormWindow, Task>? user)
    {
        var host = new Host(user);
        var book = Workbook.Create("Data");
        book.AddMacros().Add(VbaModuleKind.Standard, "Steps", Code.ReplaceLineEndings("\r\n"));
        var excel = new ExcelApplication(host);
        excel.Open(book);
        excel.EnableMacros(book);
        return (excel, book, host);
    }

    string Shown(string macro, Func<FormWindow, Task> user, Action<Host, Workbook>? then = null)
    {
        var (excel, book, host) = Make(user);
        var result = excel.RunAsync(macro).AsTask().WaitAsync(TimeSpan.FromSeconds(20)).GetAwaiter().GetResult().ToText();
        host.Work.WaitAsync(TimeSpan.FromSeconds(20)).GetAwaiter().GetResult();
        then?.Invoke(host, book);
        return result;
    }

    static async Task ClickAsync(FormWindow window, double x, double y)
    {
        await window.PressAsync(x, y);
        await window.ReleaseAsync(x, y);
    }

    void Dismissed()
    {
        // The places are those of the controls on the sheet, less the frame's corner (68.25, 21) and its title.
        const double Left = 69, Top = 33.75;
        Is("the button that dismisses", "True began Dialog 1 Ask|pressed start| start 0  True", Shown("Ask", w => ClickAsync(w, 273 + 5 - Left, 42 + 5 - Top), (host, _) => Is("the window", "Who? 261x133.5 OK Cancel start Check Box 5 Option Button 6 Option Button 7 red green blue", host.Scene)));
        Is("the button that cancels", "False began Dialog 1 Ask| start 0  True", Shown("Ask", w => ClickAsync(w, 273 + 5 - Left, 63 + 5 - Top)));
        Is("the Esc key", "False began Dialog 1 Ask| start 0  True", Shown("Ask", async w => await w.KeyAsync(27)));
        Is("the Enter key", "True began Dialog 1 Ask|pressed start| start 0  True", Shown("Ask", async w => await w.KeyAsync(13)));
        Is("the cross of the window", "False began Dialog 1 Ask| start 0  True", Shown("Ask", async w => await w.CloseAsync()));
        Is("a macro hides it", "True 1", Shown("Hidden", w => ClickAsync(w, 75 + 5 - Left, 70 + 8 - Top)));
    }

    void Controls()
    {
        const double Left = 69, Top = 33.75;
        var seen = "";
        var result = Shown("Ask", async w =>
        {
            await ClickAsync(w, 75 + 20 - Left, 45 + 8 - Top);
            await w.KeyAsync(35);
            await w.TextAsync("ed");
            await ClickAsync(w, 75 + 5 - Left, 70 + 8 - Top);
            seen = w.Title;
            await ClickAsync(w, 75 + 5 - Left, 108 + 8 - Top);
            await ClickAsync(w, 175 + 20 - Left, 70 + 18 - Top);
            await ClickAsync(w, 273 + 5 - Left, 42 + 5 - Top);
        }, (_, book) =>
        {
            var sheet = book.Sheets.First(s => s.Name == "Ask");
            Is("the option that a macro took out of use stays off", "On Off", $"{Of(sheet, "First").State} {Of(sheet, "Second").State}");
            Is("the check box", ControlState.On, Of(sheet, "Check").State);
        });
        Is("typed, checked and chosen", "True began Dialog 1 Ask|checked 1 Check|pressed started| started 2 2 True", result);
        Is("the title a macro gave it meanwhile", "Checked", seen);
    }

    static SheetControl Of(Worksheet sheet, string name) => sheet.Drawings.First(d => d.Name == name).Control!;

    void Guarded()
    {
        // A host that shows no dialogs: the macro gets an error, and nothing stays open.
        var (excel, book, _) = Make(null);
        Refused<VbaException>("a host without dialogs", () => excel.RunAsync("Ask").AsTask().GetAwaiter().GetResult());
        Is("nothing is shown", 0, book.Sheets.Count(s => s.Kind == SheetKind.Dialog) - 1);
        // The marks of buttons and the kind of input are in the file.
        var sheet = book.Sheets.First(s => s.Name == "Ask");
        var buttons = sheet.Drawings.Where(d => d.Control is { Kind: ControlKind.Button }).Select(d => d.Control!).ToList();
        buttons[1].IsDefault = true;
        Of(sheet, "Field").Input = EditInput.Number;
        var again = Workbook.Open(book.ToArray(WorkbookFormat.OpenXml)).Sheets.First(s => s.Name == "Ask");
        Is("one button alone is the default one", "False True", string.Join(' ', again.Drawings.Where(d => d.Control is { Kind: ControlKind.Button }).Select(d => d.Control!.IsDefault)));
        Is("the kind of input", EditInput.Number, Of(again, "Field").Input);
    }
}
