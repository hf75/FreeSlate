using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using SkiaSharp;
using XlsxCheck.Excel;
using XlsxCheck.Print;

namespace XlsxCheck.View;

/// <summary>
/// Pictures of sheets as Excel's window shows them, the reference of the check `view`: an Excel of its own opens each
/// workbook as it was saved, its window beside the screens, where nobody sees it, and draws every sheet at the zooms the
/// check looks at. A picture begins at the corner of the headings and is as large as the check's window. Runs take turns
/// at Excel through the oracle's mutex.
/// </summary>
[SupportedOSPlatform("windows")]
public static class ViewReference
{
    public static int Run(List<string> names, bool redo)
    {
        var work = names.Where(n => PrintReference.Skipped(n) == null && (redo || ViewCheck.Info(n) is not { } info || info.Hash != PrintReference.Hash(Repo.File(n)))).ToList();
        if (work.Count == 0)
        {
            Console.WriteLine("view-reference: nothing to do");
            return 0;
        }
        using var turn = new ExcelTurn();
        if (!turn.WaitOne(TimeSpan.FromMinutes(20)))
        {
            Console.Error.WriteLine("view-reference: another run has held Excel for 20 minutes; try again.");
            return 1;
        }
        CountPixels();
        var failed = 0;
        try
        {
            using var excel = new ExcelSession { StepLimit = TimeSpan.FromSeconds(180) };
            excel.Application.ScreenUpdating = true;
            foreach (var name in work)
            {
                try
                {
                    var made = excel.Step(() => Shoot(excel, name));
                    Console.WriteLine($"  {name}: {made} pictures");
                }
                catch (Exception e) when (e is COMException or InvalidOperationException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
                {
                    failed++;
                    Console.WriteLine($"  {name}: failed, {e.Message}");
                    excel.CloseAll();
                }
            }
        }
        finally
        {
            turn.Release();
        }
        return failed > 0 ? 1 : 0;
    }

    static int Shoot(ExcelSession excel, string name)
    {
        var folder = ViewCheck.Folder(name);
        Directory.CreateDirectory(folder);
        foreach (var old in Directory.GetFiles(folder, "*.png"))
            File.Delete(old);
        var app = excel.Application;
        dynamic book = excel.Open(Repo.File(name), Repo.Password(name));
        // The own workbooks were not written by Excel, which strikes their values out until it has calculated them itself.
        if (name.StartsWith("view/", StringComparison.Ordinal) || name.StartsWith("print/v-", StringComparison.Ordinal))
            app.Calculate();
        dynamic window = book.Windows[1];
        var handle = new IntPtr((int)window.Hwnd);
        var made = 0;
        // Excel looks for errors in its spare time, some seconds after a sheet is shown: the pictures of the own workbooks
        // wait until a cell that fails a check has its green corner.
        using var ours = name.StartsWith("view/", StringComparison.Ordinal) ? FreeSlate.Workbook.Open(Repo.File(name), Repo.Password(name)) : null;
        // The width of columns nobody gave one hangs on the language.
        if (ours != null)
            ours.Culture = FreeSlate.Xlsx.Culture.Get(System.Globalization.CultureInfo.CurrentCulture.Name);
        try
        {
            window.WindowState = -4143; // xlNormal
            PutAside(handle);
            for (var s = 1; s <= (int)book.Worksheets.Count; s++)
            {
                dynamic sheet = book.Worksheets[s];
                if ((int)sheet.Visible != -1)
                    continue;
                sheet.Activate();
                foreach (var zoom in ViewCheck.Zooms)
                {
                    window.Zoom = zoom;
                    if (!(bool)window.FreezePanes && !(bool)window.Split)
                    {
                        window.ScrollRow = 1;
                        window.ScrollColumn = 1;
                    }
                    Thread.Sleep(made == 0 ? 2000 : 250);
                    var corners = ours == null ? [] : ViewCheck.Corners(new FreeSlate.Xlsx.SheetWindow(ours.Sheets[s - 1], ViewCheck.Width, ViewCheck.Height) { Zoom = zoom });
                    for (var waited = 0; ; waited++)
                    {
                        using var part = Cells(handle, (bool)sheet.DisplayRightToLeft, () => window.RangeSelection.Select());
                        if (waited < 30 && (corners.Count > 0 && !ViewCheck.Checked(part, corners) || waited < 10 && !Painted(part)))
                        {
                            Thread.Sleep(250);
                            continue;
                        }
                        using var file = File.Create(ViewCheck.PictureOf(name, s, zoom));
                        part.Encode(file, SKEncodedImageFormat.Png, 100);
                        break;
                    }
                    made++;
                }
            }
        }
        finally
        {
            Hide(handle);
            ExcelSession.Close(book);
        }
        ViewCheck.Write(name, new(PrintReference.Hash(Repo.File(name)), excel.Version, System.Globalization.CultureInfo.CurrentCulture.Name));
        return made;
    }

    /// <summary>Pixels are Excel's own from here on, whatever the scale of the screens.</summary>
    internal static void CountPixels() => SetThreadDpiAwarenessContext(-4);

    /// <summary>Puts a window beside the screens, where nobody sees it.</summary>
    internal static void PutAside(IntPtr handle)
    {
        for (var i = 0; i < 2; i++)
        {
            SetWindowPos(handle, 0, -7000, 50, 1500, 1040, 0x14); // no other order, not activated
            ShowWindow(handle, 4); // shown without being activated
        }
    }

    internal static void Hide(IntPtr handle) => ShowWindow(handle, 0);

    /// <summary>A picture of the part of a window that shows the sheet, as large as the check looks at.</summary>
    /// <param name="select">What is done once the window thinks it is the active one.</param>
    internal static SKBitmap Cells(IntPtr handle, bool rightToLeft, Action? select)
    {
        // The window is told that it is the active one, so that it draws its selection; no other window hears of it.
        var desk = FindWindowEx(handle, 0, "XLDESK", null);
        var cells = FindWindowEx(desk, 0, "EXCEL7", null);
        SendMessage(handle, 0x1C, 1, 0);
        SendMessage(handle, 0x86, 1, 0);
        SendMessage(handle, 6, 1, 0);
        SendMessage(cells, 7, 0, 0);
        select?.Invoke();
        RedrawWindow(handle, 0, 0, 0x181); // all of it, now
        Thread.Sleep(350);
        if (!GetWindowRect(handle, out var all) || !GetWindowRect(cells, out var area) || all.Left > -3000)
            throw new InvalidOperationException("Excel's window is not where it was put.");
        using var picture = Picture(handle, all.Right - all.Left, all.Bottom - all.Top);
        // The headings stand at the left of the window, those of a sheet from right to left at its right.
        var left = rightToLeft ? area.Right - ViewCheck.Width : area.Left;
        var cut = SKRectI.Create(left - all.Left, area.Top - all.Top, ViewCheck.Width, ViewCheck.Height);
        using var part = new SKBitmap();
        return picture.ExtractSubset(part, cut) ? part.Copy() : throw new InvalidOperationException("Excel's window is too small.");
    }

    /// <summary>
    /// Whether the window has drawn its cells: now and then (6 of 1,000 pictures) only the ground Windows lays under them is there,
    /// a pale gradient without anything white.
    /// </summary>
    static bool Painted(SKBitmap picture)
    {
        for (var y = 0; y < picture.Height; y += 3)
            for (var x = 0; x < picture.Width; x += 5)
                if (picture.GetPixel(x, y) is { Red: 255, Green: 255, Blue: 255 })
                    return true;
        return false;
    }

    static SKBitmap Picture(IntPtr window, int width, int height)
    {
        var info = new SKImageInfo(width, height, SKColorType.Bgra8888, SKAlphaType.Opaque);
        var picture = new SKBitmap(info);
        var dc = CreateCompatibleDC(0);
        var header = new BitmapHeader { Size = 40, Width = width, Height = -height, Planes = 1, Bits = 32 };
        var bitmap = CreateDIBSection(dc, ref header, 0, out var bits, 0, 0);
        var before = SelectObject(dc, bitmap);
        PrintWindow(window, dc, 2);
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

    struct Box
    {
        public int Left, Top, Right, Bottom;
    }

    struct BitmapHeader
    {
        public int Size, Width, Height;
        public short Planes, Bits;
        public int Compression, ImageSize, AcrossPerMetre, DownPerMetre, Used, Important;
    }

    [DllImport("user32.dll")]
    static extern bool SetWindowPos(IntPtr window, IntPtr after, int x, int y, int width, int height, uint flags);

    [DllImport("user32.dll")]
    static extern bool ShowWindow(IntPtr window, int command);

    [DllImport("user32.dll")]
    static extern bool PrintWindow(IntPtr window, IntPtr dc, uint flags);

    [DllImport("user32.dll")]
    static extern bool GetWindowRect(IntPtr window, out Box box);

    [DllImport("user32.dll")]
    static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);

    [DllImport("user32.dll")]
    static extern IntPtr SendMessage(IntPtr window, uint message, IntPtr word, IntPtr value);

    [DllImport("user32.dll")]
    static extern bool RedrawWindow(IntPtr window, IntPtr box, IntPtr region, uint flags);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string name, string? title);

    [DllImport("gdi32.dll")]
    static extern IntPtr CreateCompatibleDC(IntPtr dc);

    [DllImport("gdi32.dll")]
    static extern IntPtr CreateDIBSection(IntPtr dc, ref BitmapHeader header, uint usage, out IntPtr bits, IntPtr section, uint offset);

    [DllImport("gdi32.dll")]
    static extern IntPtr SelectObject(IntPtr dc, IntPtr item);

    [DllImport("gdi32.dll")]
    static extern bool DeleteObject(IntPtr item);

    [DllImport("gdi32.dll")]
    static extern bool DeleteDC(IntPtr dc);

    [DllImport("gdi32.dll")]
    static extern bool GdiFlush();
}
