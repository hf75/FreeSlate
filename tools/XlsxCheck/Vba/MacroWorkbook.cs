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
    }

    public MacroWorkbook(IEnumerable<(string Name, string Source)> modules, DateTime now)
    {
        Surroundings = new Host(now);
        Surroundings.Disk.CreateFolder(Folder);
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
        // A run that takes longer gives others their turn between its slices; one that does not end is stopped.
        using var limit = new CancellationTokenSource(TimeSpan.FromSeconds(60));
        return Application.RunAsync(function, [], limit.Token).AsTask().GetAwaiter().GetResult().ToText();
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
