using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using SkiaSharp;
using XlsxCheck.Excel;

namespace XlsxCheck.Vba;

/// <summary>Pictures of the dialogs a program of ours in Excel shows on a desktop of its own: of their insides, without the frame Windows draws around them.</summary>
[SupportedOSPlatform("windows")]
static class DialogPictures
{
    /// <summary>The dialogs and the lists they have dropped, front first: the title of each, or its kind where it has none, and its picture.</summary>
    public static List<(string Title, SKBitmap Picture, int X, int Y, int Dpi)> Take(uint process)
    {
        var windows = new List<IntPtr>();
        EnumDesktopWindows(GetThreadDesktop(GetCurrentThreadId()), (window, _) =>
        {
            GetWindowThreadProcessId(window, out var owner);
            if (owner == process && IsWindowVisible(window) && (ClassOf(window) == "ThunderDFrame" || ClassOf(window).StartsWith("F3", StringComparison.Ordinal)))
                windows.Add(window);
            return true;
        }, IntPtr.Zero);
        SetThreadDpiAwarenessContext(-4);
        var found = new List<(string, SKBitmap, int, int, int)>();
        foreach (var window in windows)
        {
            var isFrame = ClassOf(window) == "ThunderDFrame";
            RedrawWindow(window, 0, 0, 0x181); // all of it, now
            if (!GetClientRect(window, out var inside) || inside.Right <= 0 || inside.Bottom <= 0)
                continue;
            var place = default(Spot);
            ClientToScreen(window, ref place);
            found.Add((isFrame ? TextOf(window) : ClassOf(window), Picture(window, inside.Right, inside.Bottom), place.X, place.Y, GetDpiForWindow(window)));
        }
        return found;
    }

    static SKBitmap Picture(IntPtr window, int width, int height)
    {
        var info = new SKImageInfo(width, height, SKColorType.Bgra8888, SKAlphaType.Opaque);
        var picture = new SKBitmap(info);
        var dc = CreateCompatibleDC(0);
        var header = new BitmapHeader { Size = 40, Width = width, Height = -height, Planes = 1, Bits = 32 };
        var bitmap = CreateDIBSection(dc, ref header, 0, out var bits, 0, 0);
        var before = SelectObject(dc, bitmap);
        PrintWindow(window, dc, 1); // the inside alone
        GdiFlush();
        var pixels = new byte[info.BytesSize];
        Marshal.Copy(bits, pixels, 0, pixels.Length);
        for (var i = 3; i < pixels.Length; i += 4)
            pixels[i] = 0xFF;
        Marshal.Copy(pixels, 0, picture.GetPixels(), pixels.Length);
        SelectObject(dc, before);
        DeleteObject(bitmap);
        DeleteDC(dc);
        return picture;
    }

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

    struct Box
    {
        public int Left, Top, Right, Bottom;
    }

    struct Spot
    {
        public int X, Y;
    }

    struct BitmapHeader
    {
        public int Size, Width, Height;
        public short Planes, Bits;
        public int Compression, ImageSize, AcrossPerMetre, DownPerMetre, Used, Important;
    }

    [DllImport("user32.dll")] static extern IntPtr GetThreadDesktop(uint thread);
    [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
    [DllImport("user32.dll")] static extern bool EnumDesktopWindows(IntPtr desktop, EachWindow each, IntPtr parameter);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr window, StringBuilder text, int size);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr window, StringBuilder text, int size);
    [DllImport("user32.dll")] static extern bool GetClientRect(IntPtr window, out Box box);
    [DllImport("user32.dll")] static extern bool ClientToScreen(IntPtr window, ref Spot spot);
    [DllImport("user32.dll")] static extern int GetDpiForWindow(IntPtr window);
    [DllImport("user32.dll")] static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
    [DllImport("user32.dll")] static extern bool RedrawWindow(IntPtr window, IntPtr box, IntPtr region, uint flags);
    [DllImport("user32.dll")] static extern bool PrintWindow(IntPtr window, IntPtr dc, uint flags);
    [DllImport("gdi32.dll")] static extern IntPtr CreateCompatibleDC(IntPtr dc);
    [DllImport("gdi32.dll")] static extern IntPtr CreateDIBSection(IntPtr dc, ref BitmapHeader header, uint usage, out IntPtr bits, IntPtr section, uint offset);
    [DllImport("gdi32.dll")] static extern IntPtr SelectObject(IntPtr dc, IntPtr item);
    [DllImport("gdi32.dll")] static extern bool DeleteObject(IntPtr item);
    [DllImport("gdi32.dll")] static extern bool DeleteDC(IntPtr dc);
    [DllImport("gdi32.dll")] static extern bool GdiFlush();
}

/// <summary>Runs the functions of a file of questions, wherever it lies, with Excel, shows what they return and keeps pictures of the dialogs they leave open.</summary>
public sealed class DialogTryCommand : ICheckCommand
{
    public string Name => "dialogs-try";

    public string Help => "dialogs-try <file.bas> <folder> [function]…     runs questions about dialogs with Excel, shows the answers, keeps pictures of what is open behind each";

    public int Run(List<string> words, List<string> options)
    {
        if (!OperatingSystem.IsWindows() || words.Count < 2)
        {
            Console.Error.WriteLine(Help);
            return 1;
        }
        var file = VbaQuestions.Read(Path.GetFullPath(words[0]));
        if (!OwnDesktop.IsHere)
        {
            // What the engine cannot make is known before others wait for Excel.
            MacroBook.Make([.. file.Modules]);
            return OwnDesktop.RunAgain();
        }
        var functions = file.Functions.Where(f => words.Count == 2 || words.Skip(2).Contains(f.Function)).ToList();
        Directory.CreateDirectory(words[1]);
        using var turn = new ExcelTurn();
        turn.WaitOne();
        using var excel = new ExcelSession { StepLimit = TimeSpan.FromSeconds(60) };
        var folder = Directory.CreateTempSubdirectory("freeslate-vba-").FullName;
        try
        {
            foreach (var group in file.IsEachAlone ? functions.Select(f => new[] { f }).ToArray() : [.. new[] { functions.ToArray() }])
            {
                var answers = MacroSession.Run(excel, folder, [.. file.Modules], [.. group.Select(f => f.Module + "." + f.Function)], true, (function, process) =>
                {
                    foreach (var (title, picture, x, y, dpi) in DialogPictures.Take(process))
                    {
                        Console.WriteLine($"{function}: a picture of {title}, {picture.Width} x {picture.Height} at {x},{y}, {dpi} dpi");
                        using var to = File.Create(Path.Combine(words[1], $"{function[(function.IndexOf('.') + 1)..]}-{string.Concat(title.Where(char.IsLetterOrDigit))}.png"));
                        picture.Encode(to, SKEncodedImageFormat.Png, 100);
                        picture.Dispose();
                    }
                });
                foreach (var ((_, function), answer) in group.Zip(answers))
                    Console.WriteLine($"== {function}\n{string.Join('\n', VbaQuestions.Lines(answer))}");
                if (excel.Broken)
                    break;
            }
        }
        finally
        {
            Directory.Delete(folder, recursive: true);
        }
        return 0;
    }
}
