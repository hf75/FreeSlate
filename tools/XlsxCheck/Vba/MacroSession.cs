using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using XlsxCheck.Excel;

namespace XlsxCheck.Vba;

/// <summary>
/// Asks Excel what programs in VBA do: a workbook of our own with the program in it (<see cref="MacroBook"/>), opened with
/// macros allowed, which the session's Excel is told for this one workbook only and forgets when it ends. Runs on a desktop
/// of its own (<see cref="OwnDesktop"/>), where Excel's editor may open and its dialogs are answered.
/// </summary>
[SupportedOSPlatform("windows")]
public static class MacroSession
{
    const int AllowMacros = 1, NoMacros = 3;

    /// <summary>
    /// Runs functions of the modules, which take nothing, and gives what each returns. One that ends in an error gives "failed: " with what
    /// Excel's dialog says; one that does not compile too, and ends the session (<see cref="ExcelSession.Broken"/>).
    /// </summary>
    /// <param name="excel">The session.</param>
    /// <param name="folder">Where the workbook may lie meanwhile.</param>
    /// <param name="modules">The modules, each a name and its source text.</param>
    /// <param name="functions">The functions, each with its module's name.</param>
    /// <param name="inWorkbook">
    /// Whether they are about Excel's objects: events are raised and formulas calculated as for a user, the workbook is called "Questions.xlsm", and what a
    /// function leaves open is closed behind it.
    /// </param>
    /// <param name="after">Called after each function with its name and the number of Excel's process: dialogs it left open are there to be looked at.</param>
    /// <param name="beside">Files that lie in the workbook's folder meanwhile.</param>
    public static List<string> Run(ExcelSession excel, string folder, (string Name, string Source)[] modules, IReadOnlyList<string> functions, bool inWorkbook = false, Action<string, uint>? after = null,
        IReadOnlyList<string>? beside = null)
    {
        if (!OwnDesktop.IsHere)
            throw new InvalidOperationException("Programs in VBA run on a desktop of their own.");
        var own = Directory.CreateDirectory(Path.Combine(folder, Guid.NewGuid().ToString("N"))).FullName;
        var path = Path.Combine(own, inWorkbook ? "Questions.xlsm" : "macros.xlsm");
        File.WriteAllBytes(path, MacroBook.Make(modules));
        foreach (var file in beside ?? [])
            File.Copy(file, Path.Combine(own, Path.GetFileName(file)));
        var app = excel.Application;
        _ = GetWindowThreadProcessId(new IntPtr((int)app.Hwnd), out var process);
        object? book = null;
        var said = "";
        // What waits for a click is read and clicked away meanwhile: the call that shows it does not return before. A program that does not
        // compile leaves the editor standing in it, from where only a user gets it out: that Excel is ended.
        var looking = new Lock();
        using var watch = new Timer(_ =>
        {
            if (!looking.TryEnter())
                return;
            try
            {
                foreach (var (text, close) in OwnDesktop.Dialogs(process))
                {
                    if (said.Length == 0)
                        said = text;
                    if (IsCompileError(text))
                        excel.End();
                    else
                        close();
                }
            }
            finally
            {
                looking.Exit();
            }
        }, null, 60, 60);
        try
        {
            app.AutomationSecurity = AllowMacros;
            book = excel.Open(path);
            var name = (string)((dynamic)book).Name;
            var answers = new List<string>();
            var there = (int)app.Workbooks.Count;
            foreach (var function in functions)
            {
                said = "";
                try
                {
                    if (inWorkbook)
                        AsUsed(app, (dynamic)book);
                }
                catch (COMException e) when (HasFallen(e) && answers.Count > 0)
                {
                    answers[^1] = "failed: Excel fell over";
                    excel.End();
                    break;
                }
                try
                {
                    var answer = excel.Step(() => Convert.ToString((object?)app.Run($"'{name}'!{function}"), System.Globalization.CultureInfo.InvariantCulture) ?? "");
                    answers.Add(said.Length > 0 ? "failed: " + said : answer);
                }
                catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
                {
                    answers.Add("failed: " + (said.Length > 0 ? said : e.Message));
                    if (HasFallen(e))
                        excel.End();
                    if (excel.Broken)
                        break;
                }
                try
                {
                    after?.Invoke(function, process);
                    if (inWorkbook && !excel.Broken)
                        CloseOthers(app, name, there);
                }
                catch (COMException e) when (HasFallen(e))
                {
                    // It did so after the function had ended: by what that left behind.
                    answers[^1] = "failed: Excel fell over";
                    excel.End();
                    break;
                }
            }
            return answers;
        }
        finally
        {
            if (!excel.Broken)
            {
                try
                {
                    if (inWorkbook)
                    {
                        app.EnableEvents = false;
                        app.Calculation = -4135;
                    }
                    app.AutomationSecurity = NoMacros;
                    if (book != null)
                        ExcelSession.Close(book);
                }
                catch (COMException e) when (HasFallen(e))
                {
                    // It gave its answer and fell over behind it.
                    excel.End();
                }
            }
            Directory.Delete(own, recursive: true);
        }
    }

    /// <summary>Excel as a user has it: events, automatic calculation, references as A1, the workbook in front.</summary>
    static void AsUsed(dynamic app, dynamic book)
    {
        app.EnableEvents = true;
        app.Calculation = -4105;
        app.ReferenceStyle = 1;
        app.StatusBar = false;
        app.DisplayAlerts = false;
        book.Activate();
    }

    /// <summary>Whether Excel fell over: nobody answers a call any more.</summary>
    static bool HasFallen(Exception e) => (uint)e.HResult is 0x800706BE or 0x800706BA or 0x8007071A or 0x80010108 or 0x80010105;

    /// <summary>Closes what a function left open: workbooks nobody opened by the session would keep its Excel alive.</summary>
    static void CloseOthers(dynamic app, string name, int there)
    {
        if ((int)app.Workbooks.Count <= there)
            return;
        app.EnableEvents = false;
        for (var i = (int)app.Workbooks.Count; i > there; i--)
        {
            dynamic other = app.Workbooks[i];
            if ((string)other.Name != name)
                other.Close(SaveChanges: false);
        }
    }

    public static bool IsCompileError(string text) => text.StartsWith("Fehler beim Kompilieren", StringComparison.Ordinal) || text.StartsWith("Compile error", StringComparison.Ordinal);

    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
}

/// <summary>Runs functions of a module's source text in Excel, or in the engine, and shows what they return.</summary>
public sealed class VbaRunCommand : ICheckCommand
{
    public string Name => "vba-run";

    public string Help => "vba-run <file.bas> <function>… [--here [--out=<folder>]]     runs functions of a module in VBA with Excel, or with the engine, and shows what they return; what the engine's lay in the module's folder goes to another";

    public int Run(List<string> words, List<string> options)
    {
        if (words.Count >= 2 && options.Remove("--here"))
        {
            var here = new MacroWorkbook([("Module1", File.ReadAllText(words[0]).ReplaceLineEndings("\r\n"))], DateTime.Now, VbaQuestions.BesideIt(File.ReadAllText(words[0])));
            // The folder of the module's file is there, empty.
            var path = Path.GetFullPath(words[0]);
            for (var end = path.IndexOf('\\') + 1; path.IndexOf('\\', end) is > 0 and var next; end = next + 1)
                here.Surroundings.Disk.CreateFolder(path[..next]);
            foreach (var function in words.Skip(1))
                Console.WriteLine($"{function}: {here.Run(function)}");
            if (options.Find(o => o.StartsWith("--out=", StringComparison.Ordinal)) is { } said && options.Remove(said))
            {
                foreach (var file in here.Surroundings.Disk.Paths.Where(p => p.StartsWith(MacroWorkbook.Folder, StringComparison.OrdinalIgnoreCase)))
                    File.WriteAllBytes(Path.Combine(Directory.CreateDirectory(said[6..]).FullName, Path.GetFileName(file)), here.Surroundings.Disk.Read(file));
            }
            return 0;
        }
        if (!OperatingSystem.IsWindows() || words.Count < 2)
        {
            Console.Error.WriteLine(Help);
            return 1;
        }
        if (!OwnDesktop.IsHere)
            return OwnDesktop.RunAgain();
        using var turn = new ExcelTurn();
        turn.WaitOne();
        using var excel = new ExcelSession { StepLimit = TimeSpan.FromSeconds(60) };
        var folder = Directory.CreateTempSubdirectory("freeslate-vba-").FullName;
        try
        {
            foreach (var (function, answer) in words.Skip(1).Zip(MacroSession.Run(excel, folder, [("Module1", File.ReadAllText(words[0]))], words[1..], beside: VbaQuestions.BesideIt(File.ReadAllText(words[0])))))
                Console.WriteLine($"{function}: {answer}");
        }
        finally
        {
            Directory.Delete(folder, recursive: true);
        }
        return 0;
    }
}
