using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;

namespace XlsxCheck.Excel;

/// <summary>
/// Late-bound COM automation of an installed Excel, without windows: an instance of its own that opens workbooks
/// read-only, runs no macros, updates no links and calculates only when asked (manual mode), so that a workbook reads as
/// it was saved. Only the Excel this session started, known by its window's process, is ever quit or ended, never one
/// by its name; where workbooks of someone else have found their way into it (a file opened from the Explorer may land in a
/// running instance), it is shown and left to the user instead of quit. It ends with this program, even if that is stopped.
/// </summary>
[SupportedOSPlatform("windows")]
public sealed class ExcelSession : IDisposable
{
    // XlCalculation, MsoAutomationSecurity, XlCorruptLoad, XlUpdateLinks
    const int CalculationManual = -4135, AutomationSecurityForceDisable = 3, NormalLoad = 0, UpdateNoLinks = 0;

    readonly dynamic app;
    readonly Process? process;
    readonly ProcessLeash? leash;

    /// <summary>An empty workbook that stays open: Excel takes its calculation mode from the first workbook there is.</summary>
    readonly dynamic keeper;

    public ExcelSession()
    {
        var type = Type.GetTypeFromProgID("Excel.Application")
                   ?? throw new InvalidOperationException("Excel is not installed.");
        app = Activator.CreateInstance(type)!;
        _ = GetWindowThreadProcessId(new IntPtr((int)app.Hwnd), out var id);
        try { process = id != 0 ? Process.GetProcessById((int)id) : null; } catch (ArgumentException) { }
        leash = process == null ? null : new ProcessLeash(process);
        Version = $"{(string)app.Version}.{Convert.ToString(app.Build, System.Globalization.CultureInfo.InvariantCulture)}";
        app.Visible = false;
        app.DisplayAlerts = false;
        app.ScreenUpdating = false;
        app.EnableEvents = false;
        app.AskToUpdateLinks = false;
        try { app.AutomationSecurity = AutomationSecurityForceDisable; } catch (COMException) { }
        // Files opened from the Explorer go to an Excel of their own, not into this one (reset before it quits: Excel keeps the option).
        try { app.IgnoreRemoteRequests = true; } catch (COMException) { }
        keeper = app.Workbooks.Add();
        app.Calculation = CalculationManual;
        app.CalculateBeforeSave = false;
    }

    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);

    /// <summary>Excel's version and build, e.g. "16.0.20625".</summary>
    public string Version { get; }

    /// <summary>The application, for what a workbook's object model does not reach.</summary>
    public dynamic Application => app;

    /// <summary>
    /// Limit for each step (opening a workbook and reading it): Excel may wait for a click on a dialog nobody sees. Over
    /// the limit the Excel this session started is ended, which fails the step, and the session is <see cref="Broken"/>.
    /// </summary>
    public TimeSpan StepLimit { get; set; } = TimeSpan.FromSeconds(120);

    /// <summary>Whether the watchdog ended Excel, or it ended itself; a broken session is to be replaced by a new one.</summary>
    public bool Broken { get => field || process is { HasExited: true }; private set; }

    public T Step<T>(Func<T> work)
    {
        if (process == null)
            return work();
        using var watchdog = new Timer(_ =>
        {
            Broken = true;
            try { process.Kill(); } catch (Exception e) when (e is InvalidOperationException or System.ComponentModel.Win32Exception) { }
        }, null, StepLimit, Timeout.InfiniteTimeSpan);
        try
        {
            return work();
        }
        catch (COMException e) when (e.HResult is unchecked((int)0x800706BA) or unchecked((int)0x800706BE))
        {
            // No Excel answers any more: it is about to end where it has not yet.
            process.WaitForExit(5000);
            throw;
        }
    }

    /// <summary>
    /// Ends the Excel this session started at once, where it stands in something it would not come back from (a program that does not compile):
    /// the call that waits for it fails, and the session is <see cref="Broken"/>.
    /// </summary>
    public void End()
    {
        Broken = true;
        try { process?.Kill(); } catch (Exception e) when (e is InvalidOperationException or System.ComponentModel.Win32Exception) { }
    }

    /// <summary>
    /// Opens a workbook read-only as it was saved: no links updated, no repair of a damaged file, no password asked for.
    /// <paramref name="local"/> opens a text file in the notation of the user's language, as a file opened from the
    /// Explorer is, instead of the English one code gets. <paramref name="template"/> opens a template itself and no new
    /// workbook made of it.
    /// </summary>
    public dynamic Open(string path, string? password = null, bool local = false, bool template = false)
    {
        opened.Add(Path.GetFullPath(path));
        dynamic book = template
            ? app.Workbooks.Open(Filename: Path.GetFullPath(path), UpdateLinks: UpdateNoLinks, ReadOnly: true, Password: password ?? "",
                IgnoreReadOnlyRecommended: true, Notify: false, AddToMru: false, Editable: true, CorruptLoad: NormalLoad)
            : app.Workbooks.Open(Filename: Path.GetFullPath(path), UpdateLinks: UpdateNoLinks, ReadOnly: true, Password: password ?? "",
                IgnoreReadOnlyRecommended: true, Notify: false, AddToMru: false, Local: local, CorruptLoad: NormalLoad);
        WaitReady();
        return book;
    }

    /// <summary>
    /// Opens a text file read-only the way code written in English opens it: calls made through the dynamic binder
    /// carry no language, and Excel answers them in the user's (German notation, semicolons); a call that says it
    /// comes in English gets the English notation unless <paramref name="local"/> asks for the user's, as a file opened
    /// from the Explorer gets it.
    /// </summary>
    public object OpenInEnglish(string path, bool local)
    {
        opened.Add(Path.GetFullPath(path));
        var workbooks = (object)app.Workbooks;
        var book = Call(workbooks, "Open", [("Filename", Path.GetFullPath(path)), ("UpdateLinks", UpdateNoLinks), ("ReadOnly", true),
            ("IgnoreReadOnlyRecommended", true), ("Notify", false), ("AddToMru", false), ("Local", local), ("CorruptLoad", NormalLoad)])!;
        Marshal.ReleaseComObject(workbooks);
        WaitReady();
        return book;
    }

    static readonly System.Globalization.CultureInfo English = System.Globalization.CultureInfo.GetCultureInfo("en-US");

    /// <summary>
    /// Calls a method of an object of Excel's in English (LCID 1033), with named arguments; or in the language of Excel
    /// itself, for one that reads or writes texts as the user would (labels of subtotals, texts split into columns).
    /// </summary>
    public static object? Call(object target, string method, (string Name, object Value)[] arguments, bool own = false) =>
        target.GetType().InvokeMember(method, System.Reflection.BindingFlags.InvokeMethod, null, target,
            arguments.Select(a => a.Value).ToArray(), null, own ? System.Globalization.CultureInfo.GetCultureInfo("de-DE") : English, arguments.Select(a => a.Name).ToArray());

    /// <summary>Gives a property of an object of Excel's a value in English (LCID 1033): a number format's code reads as files write it.</summary>
    public static void Set(object target, string property, object value) =>
        target.GetType().InvokeMember(property, System.Reflection.BindingFlags.SetProperty, null, target, [value], null, English, null);

    /// <summary>Reads a property of an object of Excel's in English (LCID 1033); one with arguments (Range) with these.</summary>
    public static object? Get(object target, string property, params object[] arguments) =>
        target.GetType().InvokeMember(property, System.Reflection.BindingFlags.GetProperty, null, target, arguments.Length == 0 ? null : arguments, null, English, null);

    /// <summary>
    /// Waits until Excel takes calls again: a workbook whose pivot tables refresh on opening keeps it busy for a moment,
    /// and a call made meanwhile is turned away (0x8001010A).
    /// </summary>
    public void WaitReady()
    {
        for (var tries = 0; tries < 300; tries++)
        {
            try
            {
                if ((bool)app.Ready)
                    return;
            }
            catch (Exception e) when (IsBusy(e))
            {
            }
            Thread.Sleep(100);
        }
    }

    /// <summary>Whether a failure says that Excel was busy and the call may be made again.</summary>
    public static bool IsBusy(Exception e) =>
        e is COMException { HResult: unchecked((int)0x8001010A) or unchecked((int)0x80010001) }
        || e.Message.Contains("0x8001010A", StringComparison.OrdinalIgnoreCase) || e.Message.Contains("0x80010001", StringComparison.OrdinalIgnoreCase)
        || e is InvalidCastException && e.Message.Contains("0x8001010A", StringComparison.OrdinalIgnoreCase);

    public static void Close(dynamic book)
    {
        book.Close(SaveChanges: false);
        Marshal.FinalReleaseComObject(book);
    }

    /// <summary>Closes the workbooks this session opened and a failed step left open.</summary>
    public void CloseAll()
    {
        for (var i = (int)app.Workbooks.Count; i >= 1; i--)
        {
            dynamic book = app.Workbooks[i];
            if (opened.Contains((string)book.FullName))
                book.Close(SaveChanges: false);
        }
    }

    readonly HashSet<string> opened = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Whether a workbook is someone else's: a file outside of the folders the checks work in, which this session did not open. New
    /// workbooks, and those a step saved under another name, are the session's.
    /// </summary>
    static bool IsForeign(string name, HashSet<string> opened) => Path.IsPathRooted(name) && !opened.Contains(name) && !OwnFolders.Any(f => name.StartsWith(f, StringComparison.OrdinalIgnoreCase));

    static readonly string[] OwnFolders =
        [.. new[] { Path.GetTempPath(), Environment.CurrentDirectory, AppContext.BaseDirectory, Environment.GetEnvironmentVariable("FREESLATE_DATA") }
            .Where(f => !string.IsNullOrEmpty(f)).Select(f => Path.TrimEndingDirectorySeparator(Path.GetFullPath(f!)) + Path.DirectorySeparatorChar)];

    public void Dispose()
    {
        using var held = leash;
        if (Broken)
            return;
        var quit = Shutdown();
        // Excel stays until the last of its objects is given back, and would wait minutes for COM to notice that their
        // holder is gone: those the runtime still holds go now. This has to happen here, not where they were used: code
        // that runs for the first time keeps every object it touched until it returns.
        for (var pass = 0; pass < 3; pass++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            Marshal.CleanupUnusedObjectsInCurrentContext();
        }
        // An instance of our own that does not leave (still busy with a workbook it refreshed, or never told to quit
        // because it took no calls) is ended: it holds nothing but test workbooks opened read-only.
        if (ours && process != null && !process.WaitForExit(quit ? 30_000 : 5_000))
        {
            try { process.Kill(); }
            catch (Exception e) when (e is InvalidOperationException or System.ComponentModel.Win32Exception) { }
        }
    }

    /// <summary>Whether Excel holds nothing but what this session opened: then it is ours to end.</summary>
    bool ours = true;

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    bool Shutdown()
    {
        var quit = false;
        // Excel may be busy with the workbook it opened last (pivot tables that refresh): the calls are made again until it takes them.
        for (var tries = 0; tries < 40 && !quit; tries++)
        {
            try
            {
                var foreign = false;
                for (var i = (int)app.Workbooks.Count; i >= 1; i--)
                {
                    dynamic book = app.Workbooks[i];
                    var name = (string)book.FullName;
                    if (IsForeign(name, opened))
                        foreign = true;
                    else
                        book.Close(SaveChanges: false);
                }
                try { app.IgnoreRemoteRequests = false; } catch (COMException e) when (!IsBusy(e)) { }
                if (foreign)
                {
                    // Excel is theirs from now on.
                    ours = false;
                    leash?.LetGo();
                    app.ScreenUpdating = true;
                    app.DisplayAlerts = true;
                    app.Visible = true;
                    app.UserControl = true;
                    break;
                }
                app.Quit();
                quit = true;
            }
            catch (Exception e) when (IsBusy(e))
            {
                Thread.Sleep(500);
            }
            catch (Exception e) when (e is COMException or InvalidComObjectException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
            {
                break;
            }
        }
        Marshal.FinalReleaseComObject(keeper);
        Marshal.FinalReleaseComObject(app);
        return quit;
    }
}
