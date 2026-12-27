using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// The windows of a workbook that has several (Window.NewWindow). Each has a sheet of its own in front and shows the sheets in its own way: what is selected on them, their panes, zoom,
// gridlines, page breaks. What a macro asks the workbook or a sheet for is told of the window in front (Workbook.FrontWindow).
public sealed partial class ExcelApplication
{
    /// <summary>Counts how often a window of a workbook came to the front.</summary>
    long turns;

    /// <summary>The windows of a workbook by their numbers, as macros hold them; those a file or the program opened are among them.</summary>
    internal List<OpenWindow> WindowsOf(Workbook book)
    {
        var (open, count) = (Find(book).Windows, book.WindowCount);
        while (open.Count < count)
            open.Add(new OpenWindow(book));
        if (open.Count > count)
            open.RemoveRange(count, open.Count - count);
        return open;
    }

    /// <summary>The windows of a workbook, the one that was in front last first.</summary>
    internal IReadOnlyList<OpenWindow> ByFront(Workbook book) => WindowsOf(book) is var open && open.Count > 1 ? [.. open.OrderByDescending(w => w == open[book.FrontWindow]).ThenByDescending(w => w.Turn)] : open;

    /// <summary>The windows as Windows counts them: the one in front first, those of a workbook together. Add-ins have none (measured).</summary>
    internal IReadOnlyList<OpenWindow> AllWindows => [.. BooksByWindow.SelectMany(ByFront)];

    /// <summary>Opens another window onto a workbook, which comes to the front.</summary>
    internal async ValueTask<OpenWindow> NewWindowAsync(Workbook book)
    {
        var place = book.NewWindow();
        var window = WindowsOf(book)[place];
        await ActivateAsync(window);
        return window;
    }

    /// <summary>Closes one of several windows of a workbook; the one behind it comes to the front.</summary>
    internal async ValueTask CloseWindowAsync(OpenWindow window)
    {
        var (book, open) = (window.Book, WindowsOf(window.Book));
        var front = active == book && ByFront(book)[0] == window;
        var next = ByFront(book).First(w => w != window);
        book.CloseWindow(open.IndexOf(window));
        open.Remove(window);
        if (front || !open.Contains(next))
            book.FrontWindow = open.IndexOf(next);
        if (front && Listens("WindowActivate"))
            await RaiseAsync(book, "WindowActivate", "WindowActivate", new WindowObject(book));
    }

    /// <summary>Brings one of the windows of a workbook to the front, as the user does with a click into it, and with it the workbook.</summary>
    /// <param name="window">The window by its place in <see cref="Workbook.Windows"/>.</param>
    /// <exception cref="InvalidOperationException">The workbook is not open in this application.</exception>
    public ValueTask ActivateAsync(Workbook book, int window)
    {
        ArgumentNullException.ThrowIfNull(book);
        var open = WindowsOf(book);
        return (uint)window < (uint)open.Count ? ActivateAsync(open[window]) : throw new ArgumentOutOfRangeException(nameof(window), window, "The workbook has no such window.");
    }

    internal async ValueTask ActivateAsync(OpenWindow window)
    {
        var book = window.Book;
        var before = active == book ? ByFront(book)[0] : window;
        window.Turn = ++turns;
        book.FrontWindow = window.Number;
        if (before == window)
        {
            await ActivateAsync(book);
            return;
        }
        // Another window of the workbook that is in front: the workbook is neither left nor entered.
        if (!Listens("WindowDeactivate") && !Listens("WindowActivate"))
            return;
        await RaiseAsync(book, "WindowDeactivate", "WindowDeactivate", new WindowObject(book, before));
        await RaiseAsync(book, "WindowActivate", "WindowActivate", new WindowObject(book, window));
    }

    /// <summary>Brings the next of the windows that show to the front, as Ctrl+F6 does, or the last (Ctrl+Shift+F6).</summary>
    internal async ValueTask ActivateBesideAsync(OpenWindow window, int step)
    {
        var shown = AllWindows.Where(w => w.Shown).ToList();
        var place = shown.IndexOf(window);
        if (shown.Count < 2 || place < 0)
            return;
        var next = shown[(place + step + shown.Count) % shown.Count];
        if (step > 0 && place == 0)
        {
            // The one that was in front goes behind all others.
            window.Turn = -++turns;
            if (next.Book != window.Book)
            {
                if (WindowsOf(window.Book) is { Count: > 1 } open)
                    window.Book.FrontWindow = open.IndexOf(open.MaxBy(w => w.Turn)!);
                windows.Remove(window.Book);
                windows.Add(window.Book);
            }
        }
        await ActivateAsync(next);
    }
}

/// <summary>A window of a workbook as macros hold it: it stays the same when others close, and its number is its place among them.</summary>
sealed class OpenWindow(Workbook book)
{
    public Workbook Book => book;

    /// <summary>When it came to the front last.</summary>
    public long Turn { get; set; }

    /// <summary>Its place among the windows of the workbook; -1 for one that was closed.</summary>
    public int Number => book.Application is { } excel ? excel.WindowsOf(book).IndexOf(this) : -1;

    public bool Shown => Number is var number && number >= 0 && book.Windows[number].Shown;
}
