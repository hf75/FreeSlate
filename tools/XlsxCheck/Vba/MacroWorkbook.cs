using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

/// <summary>
/// Questions about Excel's objects asked to the engine as Excel is asked: a workbook "Questions.xlsm" with their modules, opened behind an empty one
/// in an application whose host has files in memory and the clock of the day Excel answered on.
/// </summary>
sealed class MacroWorkbook
{
    /// <summary>The folder the workbook lies in.</summary>
    public const string Folder = @"C:\Questions";

    /// <summary>What programs may do: work with files in memory, see the day, print.</summary>
    public sealed class Host(DateTime now) : IExcelHost
    {
        public VbaMemoryFiles Disk { get; } = new();

        public VbaFiles? Files => Disk;

        public DateTime Now { get; } = now;

        public List<string> Printed { get; } = [];

        public void Print(string text, bool endsLine) => Printed.Add(text);

        public bool AllowsMacros(Workbook book, string path) => true;

        public string? GetEnvironment(string name) => name.ToUpperInvariant() is "TEMP" or "TMP" ? Folder : null;

        /// <summary>The dialogs programs show, and what presses keys and the mouse on them.</summary>
        public DialogHands Hands { get; } = new();

        public void ShowForm(FormWindow window) => Hands.Show(window);

        public ValueTask<VbaValue> CallDeclared(VbaDeclaration declaration, VbaArguments arguments) => new(Hands.Call(declaration.Name, arguments));

        string clipboard = "";

        public ValueTask<string?> ReadClipboard() => new(clipboard);

        public ValueTask WriteClipboard(string text)
        {
            clipboard = text;
            return default;
        }
    }

    /// <param name="beside">Files of the corpus that lie in the workbook's folder.</param>
    public MacroWorkbook(IEnumerable<(string Name, string Source)> modules, DateTime now, IReadOnlyList<string>? beside = null)
    {
        Surroundings = new Host(now);
        Surroundings.Disk.CreateFolder(Folder);
        foreach (var file in beside ?? [])
            Surroundings.Disk.Add($@"{Folder}\{Path.GetFileName(file)}", File.ReadAllBytes(file));
        Application = new ExcelApplication(Surroundings);
        var empty = Workbook.Create();
        empty.Culture = Culture.DeDE;
        Application.Open(empty);
        Book = Workbook.Open(MacroBook.Make([.. modules]));
        Book.Culture = Culture.DeDE;
        Book.Clock = () => now;
        Book.FileName = Folder + @"\Questions.xlsm";
        // Read-only as Excel had it.
        Application.Open(Book, isReadOnly: true);
        Application.EnableMacros(Book);
        // What the session that asks Excel sets (ExcelSession).
        Application.ScreenUpdating = false;
        foreach (var (name, value) in (ReadOnlySpan<(string, bool)>)[("AskToUpdateLinks", false), ("IgnoreRemoteRequests", true), ("CalculateBeforeSave", false), ("UserControl", false)])
            Application.AsObject.Let(name, value);
    }

    public Host Surroundings { get; }

    public ExcelApplication Application { get; }

    public Workbook Book { get; }

    /// <summary>Runs a function and gives its answer as text.</summary>
    public string Run(string function)
    {
        Application.Machine(Book)!.StepLimit = 50_000_000;
        AsUsed();
        // Under load a long run lets others work in between; one that does not end is stopped, and one that waits for the user never ends.
        using var limit = new CancellationTokenSource(TimeSpan.FromSeconds(60));
        var task = Application.RunAsync(function, [], limit.Token).AsTask();
        if (!task.IsCompleted && !Task.WhenAny(task, Task.Delay(TimeSpan.FromSeconds(62))).ContinueWith(_ => task.IsCompleted, TaskScheduler.Default).GetAwaiter().GetResult())
            throw new InvalidOperationException("The host answers at once.");
        var answer = task.GetAwaiter().GetResult();
        // What a procedure raised that a key or a click had called.
        if (Surroundings.Hands.Failures is { Count: > 0 } failures)
        {
            var first = failures[0];
            failures.Clear();
            throw new InvalidOperationException("A dialog: " + first.Message, first);
        }
        return answer.ToText();
    }

    /// <summary>The settings that are made before each question (MacroSession): what the function before it left behind does not count.</summary>
    void AsUsed()
    {
        Application.EnableEvents = true;
        Application.AsObject.Let("Calculation", -4105);
        Application.AsObject.Let("ReferenceStyle", 1);
        Application.StatusBar = null;
        Application.DisplayAlerts = false;
        Application.ActiveWorkbook = Book;
    }
}
