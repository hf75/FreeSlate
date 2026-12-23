namespace FreeSlate.Vba;

/// <summary>
/// What the program around a macro lets it do. A macro may do nothing outside the workbook unless this allows it: every member
/// here refuses or does nothing until a host says otherwise, so a workbook from anywhere can neither read a file nor start a program nor
/// ask the user for anything. A host implements the members for what it allows, and no others.
/// <para>
/// What the user answers comes as a task: in a browser a message box is answered later, and the macro waits for it without
/// holding a thread. A host that answers at once gives a finished task.
/// </para>
/// <para>
/// To refuse, throw a <see cref="VbaException"/>: the macro may handle it as any error; the members here raise error 70, "Permission
/// denied".
/// </para>
/// </summary>
public interface IVbaHost
{
    /// <summary>MsgBox: shows a message and gives the button the user chose.</summary>
    ValueTask<VbaMessageButton> ShowMessage(VbaMessage message) => throw Refuse("show messages");

    /// <summary>InputBox: asks for a text; null where the user cancels.</summary>
    ValueTask<string?> AskText(VbaQuestion question) => throw Refuse("ask questions");

    /// <summary>Debug.Print: a line for the immediate window, or a piece of one where the statement ends with a semicolon.</summary>
    void Print(string text, bool endsLine)
    {
    }

    /// <summary>
    /// The files macros see: none here. <see cref="VbaMemoryFiles"/> keeps some in memory, <see cref="VbaFolderFiles"/> opens one folder of
    /// the disk.
    /// </summary>
    VbaFiles? Files => null;

    /// <summary>The clock.</summary>
    DateTime Now => DateTime.Now;

    /// <summary>Environ: a variable of the environment by its name, null where there is none.</summary>
    string? GetEnvironment(string name) => null;

    /// <summary>Environ with a number: the names of the variables that <see cref="GetEnvironment"/> knows.</summary>
    IReadOnlyList<string> EnvironmentNames => [];

    /// <summary>Command: what the program was started with.</summary>
    string CommandLine => "";

    /// <summary>Shell: starts a program; the style is that of its window. Gives the number of its task.</summary>
    ValueTask<double> Shell(string command, int windowStyle) => throw Refuse("start programs");

    /// <summary>AppActivate: brings the window of a program to the front, by its title or the number Shell gave.</summary>
    ValueTask Activate(VbaValue program, bool wait) => throw Refuse("activate programs");

    /// <summary>SendKeys: types keys, in the notation of the statement ("%{F4}").</summary>
    ValueTask SendKeys(string keys, bool wait) => throw Refuse("send keys");

    void Beep()
    {
    }

    /// <summary>
    /// UserForm.Show: a dialog of the macro's workbook appears. The host opens a window for it, draws what <see cref="FormWindow.Render"/> gives and passes it the mouse
    /// and the keys; where the dialog is modal the macro waits by itself until the user is done with it.
    /// </summary>
    void ShowForm(FormWindow window) => throw Refuse("show dialogs");

    /// <summary>UserForm.PrintForm: prints a dialog as it looks.</summary>
    void PrintForm(FormWindow window) => throw Refuse("print dialogs");

    /// <summary>The text on the clipboard, for text boxes and a DataObject; null where there is none.</summary>
    ValueTask<string?> ReadClipboard() => throw Refuse("read the clipboard");

    /// <summary>Puts a text on the clipboard.</summary>
    ValueTask WriteClipboard(string text) => throw Refuse("use the clipboard");

    /// <summary>DoEvents: lets the program around the macro work; the macro goes on when the task ends.</summary>
    ValueTask DoEvents() => default;

    /// <summary>
    /// CreateObject and New for classes no library of the machine has: an object of the class ("ADODB.Connection"); null where there is none,
    /// which is error 429 in the macro.
    /// </summary>
    VbaObject? CreateObject(string className, string server) => null;

    /// <summary>GetObject: an object from a file, or one that is there already (no path); null where there is none.</summary>
    ValueTask<VbaObject?> GetObject(string? path, string? className) => new((VbaObject?)null);

    /// <summary>
    /// A procedure of a library of the system, which a Declare statement names. The arguments come as the statement declares them; what is
    /// put into those ByRef reaches the macro's variables.
    /// </summary>
    ValueTask<VbaValue> CallDeclared(VbaDeclaration declaration, VbaArguments arguments) => throw Refuse($"call {declaration.Name} in {declaration.Library}");

    /// <summary>GetSetting: what a macro saved earlier, null where there is nothing.</summary>
    string? GetSetting(string application, string section, string key) => null;

    /// <summary>GetAllSettings: all keys of a section with what was saved.</summary>
    IReadOnlyList<(string Key, string Value)> GetSettings(string application, string section) => [];

    /// <summary>SaveSetting; a value of null takes the key away, a key of null the section, a section of null all of the application's (DeleteSetting).</summary>
    void SaveSetting(string application, string? section, string? key, string? value) => throw Refuse("save settings");

    /// <summary>"Date = …" and "Time = …": sets the clock.</summary>
    void SetClock(DateTime now) => throw Refuse("set the clock");

    /// <summary>
    /// The machine stands: at a breakpoint, behind a step, at Stop, or at an error nobody handles where
    /// <see cref="VbaMachine.PausesAtErrors"/> is set. The host shows it, and says how to go on when the user has decided.
    /// </summary>
    ValueTask<VbaStep> Paused(VbaPause pause) => new(VbaStep.Continue);

    private static VbaException Refuse(string what) => new(VbaErrors.PermissionDenied, $"Permission denied: macros may not {what} here.");
}

/// <summary>A host that allows nothing.</summary>
sealed class VbaNoHost : IVbaHost
{
    public static readonly VbaNoHost Instance = new();
}

/// <summary>The buttons of a message, numbered as MsgBox gives them.</summary>
public enum VbaMessageButton
{
    Ok = 1, Cancel, Abort, Retry, Ignore, Yes, No,
}

/// <summary>The sign beside a message.</summary>
public enum VbaMessageIcon
{
    None, Critical, Question, Exclamation, Information,
}

/// <summary>What MsgBox shows.</summary>
/// <param name="Text">The message; lines end with a line feed or a carriage return.</param>
/// <param name="Style">The number of the statement: buttons, icon and default button added up.</param>
/// <param name="Title">The title; "" where the macro gives none, and the program's name stands there.</param>
/// <param name="HelpFile">A file with help and a number in it, for a help button.</param>
public sealed record VbaMessage(string Text, int Style, string Title, string HelpFile = "", int HelpContext = 0)
{
    /// <summary>The buttons, from left to right.</summary>
    public IReadOnlyList<VbaMessageButton> Buttons => (Style & 7) switch
    {
        1 => [VbaMessageButton.Ok, VbaMessageButton.Cancel],
        2 => [VbaMessageButton.Abort, VbaMessageButton.Retry, VbaMessageButton.Ignore],
        3 => [VbaMessageButton.Yes, VbaMessageButton.No, VbaMessageButton.Cancel],
        4 => [VbaMessageButton.Yes, VbaMessageButton.No],
        5 => [VbaMessageButton.Retry, VbaMessageButton.Cancel],
        _ => [VbaMessageButton.Ok],
    };

    public VbaMessageIcon Icon => (Style >> 4 & 7) switch { 1 => VbaMessageIcon.Critical, 2 => VbaMessageIcon.Question, 3 => VbaMessageIcon.Exclamation, 4 => VbaMessageIcon.Information, _ => VbaMessageIcon.None };

    /// <summary>The button the Enter key means.</summary>
    public VbaMessageButton Default => Buttons[Math.Min(Style >> 8 & 3, Buttons.Count - 1)];
}

/// <summary>What InputBox asks.</summary>
/// <param name="Text">The question.</param>
/// <param name="Title">The title; "" where the macro gives none.</param>
/// <param name="Default">What stands in the box at first.</param>
/// <param name="Left">Where the box stands, in twips from the left of the screen; null for the middle.</param>
/// <param name="Top">Where it stands, from the top.</param>
public sealed record VbaQuestion(string Text, string Title, string Default, double? Left = null, double? Top = null, string HelpFile = "", int HelpContext = 0);

/// <summary>A Declare statement: a procedure in a library of the system.</summary>
/// <param name="Name">The name in the library: its alias, where the statement names one.</param>
/// <param name="Library">The library as written: "kernel32", "user32.dll".</param>
/// <param name="Parameters">The parameters as declared.</param>
/// <param name="IsFunction">Whether it gives something.</param>
/// <param name="ResultType">The name of the type of what it gives.</param>
public sealed record VbaDeclaration(string Name, string Library, IReadOnlyList<VbaParameter> Parameters, bool IsFunction, string ResultType);
