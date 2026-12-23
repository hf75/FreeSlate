using FreeSlate.Vba;

namespace FreeSlate.Xlsx;

/// <summary>
/// What the program around the macros of workbooks lets them do, and what it is told of: all of <see cref="IVbaHost"/> (messages, files, the clock, other
/// programs), and what macros ask of Excel beyond the workbook. Every member refuses or does nothing until a host says otherwise.
/// </summary>
public interface IExcelHost : IVbaHost
{
    /// <summary>
    /// A macro changed a setting of the application: the name is that of the property macros know ("StatusBar", "ScreenUpdating", "Cursor", "Caption"), and
    /// the application has the new value. A program shows of it what it wants to. "OnTime" says that <see cref="ExcelApplication.NextTime"/> is another.
    /// </summary>
    void SettingChanged(ExcelApplication application, string name)
    {
    }

    /// <summary>
    /// Whether the macros of a workbook may run by themselves that another macro opened: its events, its functions in formulas, Workbook_Open. A program asks its user, or looks at who signed them.
    /// </summary>
    bool AllowsMacros(Workbook book, string path) => false;

    /// <summary>
    /// Something Excel itself asks before it does it for a macro: whether a file may be replaced, a sheet deleted, a workbook closed without being saved. With DisplayAlerts off nobody is asked. The answer
    /// here is the one that Enter means.
    /// </summary>
    ValueTask<VbaMessageButton> Confirm(VbaMessage message) => new(message.Default);

    /// <summary>Application.InputBox: asks for a value. What the user typed, a range as its reference; null where the user cancels. The application asks again for what is not of the kind wanted.</summary>
    ValueTask<string?> AskValue(ExcelQuestion question) => throw new VbaException(70, "Permission denied: macros may not ask questions here.");

    /// <summary>GetOpenFilename, GetSaveAsFilename, FileDialog: the whole paths of the files or the folder the user chose; null where the user cancels, as nobody does here.</summary>
    ValueTask<IReadOnlyList<string>?> ChooseFiles(ExcelFileQuestion question) => new((IReadOnlyList<string>?)null);

    /// <summary>PrintOut and PrintPreview: prints sheets or shows how they would be. False where the program does not, which is an error in the macro.</summary>
    ValueTask<bool> Print(ExcelPrintJob job) => new(false);

    /// <summary>ExportAsFixedFormat: the bytes of a PDF with the pages, which the application writes into the files of the host; null where the program makes none, which is an error in the macro.</summary>
    ValueTask<byte[]?> MakePdf(ExcelPrintJob job) => new((byte[]?)null);

    /// <summary>Chart.Export: the bytes of a picture of a chart, which the application writes into the files of the host; null where the program draws none, which is an error in the macro.</summary>
    /// <param name="chart">The chart.</param>
    /// <param name="format">The kind of picture, as the macro names it: PNG, JPG, GIF.</param>
    ValueTask<byte[]?> DrawChart(Chart chart, string format) => new((byte[]?)null);

    /// <summary>A dialog of Excel a macro shows (Dialogs(xlDialogFormatNumber).Show): whether the user left it by its OK button. False here, as if the user had cancelled it.</summary>
    /// <param name="application">The application, whose selection the dialog works on.</param>
    /// <param name="dialog">Its number (XlBuiltInDialog); 0 for the form to fill in a list (ShowDataForm).</param>
    /// <param name="arguments">What the macro fills in.</param>
    ValueTask<bool> ShowDialog(ExcelApplication application, int dialog, IReadOnlyList<VbaValue> arguments) => new(false);

    /// <summary>
    /// A command of the program by the name ribbons have for it ("Copy", "FileSave"), which a macro wants done (CommandBars.ExecuteMso), or which the user chose from a menu macros show. Nothing happens here.
    /// </summary>
    ValueTask DoCommand(ExcelApplication application, string command) => default;

    /// <summary>Shows a menu of macros (CommandBar.ShowPopup), at a place of the screen or where the pointer is; the program calls <see cref="ExcelApplication.ClickAsync(ExcelCommand)"/> for what the user chooses.</summary>
    ValueTask ShowMenu(ExcelApplication application, ExcelCommandBar menu, double? x, double? y) => default;

    /// <summary>FollowHyperlink: opens an address outside of the workbooks that are open. False where the program does not, which is an error in the macro.</summary>
    ValueTask<bool> Follow(string address, string place, bool newWindow) => new(false);

    /// <summary>A macro has ended Excel (Application.Quit): all workbooks are closed. A program may end now, or show that nothing is open.</summary>
    void Quit(ExcelApplication application)
    {
    }
}

/// <summary>What Application.InputBox asks.</summary>
/// <param name="Text">The question.</param>
/// <param name="Title">The title.</param>
/// <param name="Default">What stands in the box at first.</param>
/// <param name="Kinds">What may be given.</param>
/// <param name="Left">Where the box stands, in points from the left of the screen; null for the middle.</param>
/// <param name="Top">Where it stands, from the top.</param>
/// <param name="Again">Whether what the user gave last was not of the kind wanted.</param>
public sealed record ExcelQuestion(string Text, string Title, string Default, ExcelAnswers Kinds, double? Left = null, double? Top = null, bool Again = false);

/// <summary>What may be given to a question of a macro, by Excel's numbers.</summary>
[Flags]
public enum ExcelAnswers
{
    /// <summary>A formula, whose text the macro gets.</summary>
    Formula = 0,
    Number = 1, Text = 2, Logical = 4,

    /// <summary>Cells the user points at, or names by their reference.</summary>
    Cells = 8,

    /// <summary>An error value.</summary>
    Error = 16,

    /// <summary>Several values.</summary>
    Array = 64,
}

/// <summary>What a macro lets the user choose.</summary>
public enum ExcelFileChoice
{
    /// <summary>A file to open.</summary>
    Open,

    /// <summary>The name to save something under.</summary>
    Save,

    /// <summary>A file, for whatever the macro does with it.</summary>
    File,

    Folder,
}

/// <summary>A question of a macro for files.</summary>
/// <param name="Choice">What is chosen.</param>
/// <param name="Title">The title; "" for the usual one.</param>
/// <param name="FileName">The path that is proposed.</param>
/// <param name="Filters">The kinds of files: what each is called and its patterns ("*.xlsx;*.xls").</param>
/// <param name="FilterIndex">The place, from 0, of the kind shown first.</param>
/// <param name="Several">Whether more than one file may be chosen.</param>
/// <param name="ButtonText">What the button says; "" for the usual.</param>
public sealed record ExcelFileQuestion(ExcelFileChoice Choice, string Title, string FileName, IReadOnlyList<(string Name, string Patterns)> Filters, int FilterIndex = 0, bool Several = false, string ButtonText = "");

/// <summary>What a macro prints.</summary>
/// <param name="Book">The workbook.</param>
/// <param name="Sheets">The sheets, in the order of their tabs.</param>
public sealed record ExcelPrintJob(Workbook Book, IReadOnlyList<Worksheet> Sheets)
{
    /// <summary>The cells to print, where a macro prints only some of the one sheet.</summary>
    public RangeRef? Range { get; init; }

    /// <summary>The first and the last page, counted from 1; null for all.</summary>
    public int? First { get; init; }

    /// <inheritdoc cref="First"/>
    public int? Last { get; init; }

    public int Copies { get; init; } = 1;

    /// <summary>Whether whole copies are printed one after the other, not each page as often as wanted.</summary>
    public bool Collates { get; init; } = true;

    /// <summary>Whether the pages are to be shown, not printed.</summary>
    public bool IsPreview { get; init; }

    /// <summary>The printer the macro names; null for the usual one.</summary>
    public string? Printer { get; init; }

    /// <summary>The file it wants the print in, or the PDF.</summary>
    public string? FileName { get; init; }

    /// <summary>Whether whole sheets are printed whatever print areas they have.</summary>
    public bool IgnorePrintAreas { get; init; }
}

/// <summary>A host that allows nothing.</summary>
sealed class ExcelNoHost : IExcelHost
{
    public static readonly ExcelNoHost Instance = new();
}
