using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// The host as the machines of the workbooks see it: what macros ask of Excel itself ("Excel.Application" by CreateObject and GetObject) the application answers,
/// all else goes to the host of the program.
/// </summary>
sealed class MachineHost(ExcelApplication application, IVbaHost host) : IVbaHost
{
    public ValueTask<VbaMessageButton> ShowMessage(VbaMessage message) => host.ShowMessage(message);

    public ValueTask<string?> AskText(VbaQuestion question) => host.AskText(question);

    public void Print(string text, bool endsLine) => host.Print(text, endsLine);

    public VbaFiles? Files => host.Files;

    public DateTime Now => host.Now;

    public string? GetEnvironment(string name) => host.GetEnvironment(name);

    public IReadOnlyList<string> EnvironmentNames => host.EnvironmentNames;

    public string CommandLine => host.CommandLine;

    public ValueTask<double> Shell(string command, int windowStyle) => host.Shell(command, windowStyle);

    public ValueTask Activate(VbaValue program, bool wait) => host.Activate(program, wait);

    public ValueTask SendKeys(string keys, bool wait) => host.SendKeys(keys, wait);

    public void Beep() => host.Beep();

    /// <summary>What waited for its time runs now (measured), and the program does what it has to do.</summary>
    public async ValueTask DoEvents()
    {
        await application.RunDueAsync();
        await host.DoEvents();
    }

    public void ShowForm(FormWindow window) => host.ShowForm(window);

    public void PrintForm(FormWindow window) => host.PrintForm(window);

    public ValueTask<string?> ReadClipboard() => host.ReadClipboard();

    public ValueTask WriteClipboard(string text) => host.WriteClipboard(text);

    public VbaObject? CreateObject(string className, string server) => host.CreateObject(className, server) ?? Own(className);

    public async ValueTask<VbaObject?> GetObject(string? path, string? className) =>
        await host.GetObject(path, className) ?? (string.IsNullOrEmpty(path) ? className != null ? Own(className) : null : await application.OpenBehindAsync(path) is { } book ? new WorkbookObject(book) : null);

    /// <summary>The application, for the name programs of all of Office ask for it by. (Excel would start another one for CreateObject; here macros get theirs.)</summary>
    VbaObject? Own(string className) =>
        className.Equals("Excel.Application", StringComparison.OrdinalIgnoreCase) || className.StartsWith("Excel.Application.", StringComparison.OrdinalIgnoreCase) ? application.Object : null;

    public ValueTask<VbaValue> CallDeclared(VbaDeclaration declaration, VbaArguments arguments) => host.CallDeclared(declaration, arguments);

    public string? GetSetting(string application, string section, string key) => host.GetSetting(application, section, key);

    public IReadOnlyList<(string Key, string Value)> GetSettings(string application, string section) => host.GetSettings(application, section);

    public void SaveSetting(string application, string? section, string? key, string? value) => host.SaveSetting(application, section, key, value);

    public void SetClock(DateTime now) => host.SetClock(now);

    public ValueTask<VbaStep> Paused(VbaPause pause) => host.Paused(pause);
}
