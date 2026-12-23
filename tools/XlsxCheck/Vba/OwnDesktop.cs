using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;

namespace XlsxCheck.Vba;

/// <summary>
/// A desktop of this program's own, which is on no screen: a program in VBA that does not compile or runs into an error
/// makes Excel open its editor and ask, and nobody who works at the machine should see that. The command starts itself again
/// there, and Excel, which COM starts where the one who asks for it runs, comes along.
/// </summary>
[SupportedOSPlatform("windows")]
public static class OwnDesktop
{
    const string Mark = "FREESLATE_OWN_DESKTOP";

    /// <summary>Whether this process runs there.</summary>
    public static bool IsHere => Environment.GetEnvironmentVariable(Mark) == "1";

    /// <summary>Runs this program with the same arguments there, its output going where this one's goes, and gives its exit code.</summary>
    public static int RunAgain()
    {
        var name = "FreeSlate-" + Environment.ProcessId;
        var desktop = CreateDesktop(name, null, IntPtr.Zero, 0, 0x10000000, IntPtr.Zero);
        if (desktop == IntPtr.Zero)
            throw new Win32Exception();
        try
        {
            Environment.SetEnvironmentVariable(Mark, "1");
            var info = new StartupInfo
            {
                Size = Marshal.SizeOf<StartupInfo>(), Desktop = name, Flags = 0x100,
                Input = GetStdHandle(-10), Output = GetStdHandle(-11), Error = GetStdHandle(-12),
            };
            foreach (var handle in (IntPtr[])[info.Input, info.Output, info.Error])
                SetHandleInformation(handle, 1, 1);
            var command = new StringBuilder(string.Join(' ', Environment.GetCommandLineArgs().Skip(1).Prepend(Environment.ProcessPath!).Select(Quoted)));
            if (!CreateProcess(null, command, IntPtr.Zero, IntPtr.Zero, true, 0, IntPtr.Zero, null, ref info, out var process))
                throw new Win32Exception();
            CloseHandle(process.Thread);
            WaitForSingleObject(process.Process, -1);
            GetExitCodeProcess(process.Process, out var code);
            CloseHandle(process.Process);
            return code;
        }
        finally
        {
            CloseDesktop(desktop);
        }
    }

    static string Quoted(string word) =>
        word.Length > 0 && !word.AsSpan().ContainsAny(" \t\"") ? word : "\"" + word.Replace("\\\"", "\\\\\"").Replace("\"", "\\\"") + (word.EndsWith('\\') ? "\\" : "") + "\"";

    /// <summary>
    /// The dialogs a process shows on this desktop: their texts, and what presses the button that ends them ("OK", or "End"
    /// where a program in VBA stopped with an error, which would also offer to go on, to its editor or to its help).
    /// </summary>
    public static List<(string Text, Action Close)> Dialogs(uint process)
    {
        var found = new List<(string, Action)>();
        EnumDesktopWindows(GetThreadDesktop(GetCurrentThreadId()), (window, _) =>
        {
            GetWindowThreadProcessId(window, out var owner);
            if (owner == process && IsWindowVisible(window) && ClassOf(window) == "#32770")
            {
                var lines = new List<string>();
                var buttons = new List<(IntPtr Window, string Text)>();
                EnumChildWindows(window, (child, _) =>
                {
                    var text = TextOf(child);
                    if (ClassOf(child) == "Button")
                    {
                        if (IsWindowEnabled(child) && IsWindowVisible(child))
                            buttons.Add((child, text.Replace("&", "")));
                    }
                    else if (text.Length > 0)
                        lines.Add(text);
                    return true;
                }, IntPtr.Zero);
                var button = buttons.Find(b => b.Text is "OK" or "Beenden" or "End").Window;
                if (button == IntPtr.Zero && buttons.Count > 0)
                    button = buttons[0].Window;
                found.Add((string.Join(' ', string.Join(' ', lines).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)), () => PostMessage(button, 0xF5, IntPtr.Zero, IntPtr.Zero)));
            }
            return true;
        }, IntPtr.Zero);
        return found;
    }

    /// <summary>
    /// Closes the window of the editor for VBA a process shows here: after a program did not compile it stands with the procedure marked, and
    /// the call that began it returns when the window is closed (Excel asks before that whether to end the debugger).
    /// </summary>
    public static void CloseEditor(uint process) => EnumDesktopWindows(GetThreadDesktop(GetCurrentThreadId()), (window, _) =>
    {
        GetWindowThreadProcessId(window, out var owner);
        if (owner == process && IsWindowVisible(window) && ClassOf(window) == "wndclass_desked_gsk")
            PostMessage(window, 0x10, IntPtr.Zero, IntPtr.Zero);
        return true;
    }, IntPtr.Zero);

    static string ClassOf(IntPtr window)
    {
        var text = new StringBuilder(256);
        _ = GetClassName(window, text, text.Capacity);
        return text.ToString();
    }

    static string TextOf(IntPtr window)
    {
        var text = new StringBuilder(4096);
        _ = GetWindowText(window, text, text.Capacity);
        return text.ToString();
    }

    delegate bool EachWindow(IntPtr window, IntPtr parameter);

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    struct StartupInfo
    {
        public int Size;
        public string? Reserved;
        public string? Desktop;
        public string? Title;
        public int X, Y, Width, Height, Columns, Rows, Fill, Flags;
        public short Show, More;
        public IntPtr Rest, Input, Output, Error;
    }

    struct Started
    {
        public IntPtr Process, Thread;
        public int ProcessId, ThreadId;
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern IntPtr CreateDesktop(string name, string? device, IntPtr mode, int flags, uint access, IntPtr security);
    [DllImport("user32.dll")] static extern bool CloseDesktop(IntPtr desktop);
    [DllImport("user32.dll")] static extern IntPtr GetThreadDesktop(uint thread);
    [DllImport("user32.dll")] static extern bool EnumDesktopWindows(IntPtr desktop, EachWindow each, IntPtr parameter);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr window, EachWindow each, IntPtr parameter);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] static extern bool IsWindowEnabled(IntPtr window);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr window, StringBuilder text, int size);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr window, StringBuilder text, int size);
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr window, int message, IntPtr first, IntPtr second);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool CreateProcess(string? program, StringBuilder command, IntPtr processSecurity, IntPtr threadSecurity, bool inherit, int flags, IntPtr environment, string? folder, ref StartupInfo info, out Started process);
    [DllImport("kernel32.dll")] static extern IntPtr GetStdHandle(int which);
    [DllImport("kernel32.dll")] static extern bool SetHandleInformation(IntPtr handle, int mask, int flags);
    [DllImport("kernel32.dll")] static extern int WaitForSingleObject(IntPtr handle, int limit);
    [DllImport("kernel32.dll")] static extern bool GetExitCodeProcess(IntPtr process, out int code);
    [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr handle);
    [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
}
