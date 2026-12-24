using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate;

// The windows of a workbook: one, or several that show it beside each other.
public sealed partial class Workbook
{
    /// <summary>No more windows are read than anyone opens.</summary>
    const int MostWindows = 255;

    /// <summary>The elements of the windows; none for a workbook that says nothing of them.</summary>
    List<XElement> WindowElements
    {
        get
        {
            var root = markup.Root!;
            var main = root.Name.Namespace;
            return root.Element(main + "bookViews")?.Elements(main + "workbookView").Take(MostWindows).ToList() ?? [];
        }
    }

    /// <summary>
    /// The windows of the workbook in the order of their numbers, one at least. <see cref="ActiveSheet"/>, <see cref="TabsShown"/>
    /// and each sheet's <see cref="Worksheet.View"/> are those of the first.
    /// </summary>
    public IReadOnlyList<BookWindow> Windows => WindowElements is { Count: > 0 } elements ? [.. elements.Select(Read)] : [new BookWindow()];

    /// <summary>How many windows the workbook has.</summary>
    internal int WindowCount => Math.Max(1, WindowElements.Count);

    static BookWindow Read(XElement element)
    {
        // Places and sizes are twentieths of a point.
        double Points(string name, double usual) => SheetSections.Number(element, name) is { } twips && Math.Abs(twips) <= int.MaxValue ? twips / 20 : usual;
        var usual = new BookWindow();
        return new BookWindow
        {
            Left = Points("xWindow", usual.Left), Top = Points("yWindow", usual.Top), Width = Points("windowWidth", usual.Width), Height = Points("windowHeight", usual.Height),
            Minimized = SheetSections.Flag(element, "minimized", false), Shown = (string?)element.Attribute("visibility") is not ("hidden" or "veryHidden"),
            HorizontalScrollBar = SheetSections.Flag(element, "showHorizontalScroll", true), VerticalScrollBar = SheetSections.Flag(element, "showVerticalScroll", true),
            Tabs = SheetSections.Flag(element, "showSheetTabs", true), TabRatio = Math.Clamp((SheetSections.Number(element, "tabRatio") ?? 600) / 1000, 0, 1),
        };
    }

    /// <summary>Gives a window another place, size or other bars: <c>book.ChangeWindow(0, book.Windows[0] with { Width = 600 })</c>.</summary>
    /// <param name="index">The window's place in <see cref="Windows"/>.</param>
    public void ChangeWindow(int index, BookWindow window)
    {
        ArgumentNullException.ThrowIfNull(window);
        var had = Windows;
        CheckWindow(index, had.Count);
        if (!(window.Width > 0 && window.Height > 0 && window.Width <= 100_000 && window.Height <= 100_000 && Math.Abs(window.Left) <= 100_000 && Math.Abs(window.Top) <= 100_000))
            throw new ArgumentOutOfRangeException(nameof(window), "A window has a place and a size a screen can have.");
        if (!(window.TabRatio >= 0 && window.TabRatio <= 1))
            throw new ArgumentOutOfRangeException(nameof(window), window.TabRatio, "The tabs take 0 to 1 of the window's edge.");
        if (window == had[index])
            return;
        var first = EnsureWindow();
        var element = index == 0 ? first : WindowElements[index];
        void Twips(string name, double points, double before)
        {
            if (points != before)
                element.SetAttributeValue(name, ((int)Math.Round(points * 20)).ToString(CultureInfo.InvariantCulture));
        }
        var old = had[index];
        Twips("xWindow", window.Left, old.Left);
        Twips("yWindow", window.Top, old.Top);
        Twips("windowWidth", window.Width, old.Width);
        Twips("windowHeight", window.Height, old.Height);
        SheetSections.Flag(element, "minimized", window.Minimized, false);
        if (window.Shown != old.Shown)
            element.SetAttributeValue("visibility", window.Shown ? null : "hidden");
        SheetSections.Flag(element, "showHorizontalScroll", window.HorizontalScrollBar, true);
        SheetSections.Flag(element, "showVerticalScroll", window.VerticalScrollBar, true);
        SheetSections.Flag(element, "showSheetTabs", window.Tabs, true);
        var ratio = (int)Math.Round(window.TabRatio * 1000);
        element.SetAttributeValue("tabRatio", ratio == 600 ? null : ratio.ToString(CultureInfo.InvariantCulture));
        Touched();
    }

    /// <summary>
    /// Opens another window onto the workbook, as Excel's command New Window does: as large as the first one and a little below it, with the same sheet in front, and with each
    /// sheet shown in it as a new one is, whatever the first window shows of it. (Measured. As in Excel windows are nothing <see cref="History"/> takes back.)
    /// </summary>
    /// <returns>The window's place in <see cref="Windows"/>.</returns>
    public int NewWindow()
    {
        if (Windows.Count >= MostWindows)
            throw new InvalidOperationException("The workbook has no room for another window.");
        var first = EnsureWindow();
        // The place of the sheet in front counts among the sheets as they stand now.
        WriteSheets();
        var had = Windows;
        var (index, last, front) = (had.Count, had[^1], ActiveSheet);
        var element = new XElement(first.Name);
        // Nineteen and a half points to the right and down from the last one, with the usual tabs.
        foreach (var (name, points) in new[] { ("xWindow", last.Left + 19.5), ("yWindow", last.Top + 19.5), ("windowWidth", had[0].Width), ("windowHeight", had[0].Height) })
            element.SetAttributeValue(name, ((int)Math.Round(points * 20)).ToString(CultureInfo.InvariantCulture));
        if (sheets.IndexOf(front) is > 0 and var tab)
            element.SetAttributeValue("activeTab", tab.ToString(CultureInfo.InvariantCulture));
        WindowElements[^1].AddAfterSelf(element);
        foreach (var sheet in sheets)
            sheet.AddView(index, sheet == front);
        Touched();
        return index;
    }

    /// <summary>Closes one of several windows; those behind it move up, and with them how the sheets are shown in them. The last window of a workbook closes with the workbook.</summary>
    public void CloseWindow(int index)
    {
        var elements = WindowElements;
        CheckWindow(index, Math.Max(1, elements.Count));
        if (elements.Count < 2)
            throw new InvalidOperationException("The workbook has no other window.");
        EnsureWindow();
        WriteSheets();
        // What was in front in the first window is said by the workbook too.
        var front = index == 0 && SheetSections.Number(elements[1], "activeTab") is var tab && (int)(tab ?? 0) is var at && at < sheets.Count ? sheets[at] : null;
        elements[index].Remove();
        foreach (var sheet in sheets)
            sheet.RemoveView(index);
        if (front is { Visibility: SheetVisibility.Visible })
            ActiveSheet = front;
        Touched();
    }

    /// <summary>The title of a window: the name the workbook has for its reader, and with several windows the window's number behind it ("Sales.xlsx  -  2").</summary>
    public string WindowCaption(int index, string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        var count = Windows.Count;
        CheckWindow(index, count);
        return count == 1 ? name : name + "  -  " + (index + 1).ToString(CultureInfo.InvariantCulture);
    }

    /// <summary>The sheets in front in the windows behind the first, which the file names by their places, follow the sheets.</summary>
    /// <param name="had">The numbers of the sheets in their order before.</param>
    void WriteFronts(List<string?> had, List<XElement> written)
    {
        foreach (var window in WindowElements.Skip(1))
        {
            var tab = (int)Math.Clamp(SheetSections.Number(window, "activeTab") ?? 0, 0, int.MaxValue);
            var at = tab < had.Count ? written.FindIndex(e => (string?)e.Attribute("sheetId") == had[tab]) : -1;
            at = at >= 0 ? at : Math.Min(tab, written.Count - 1);
            window.SetAttributeValue("activeTab", at <= 0 ? null : at.ToString(CultureInfo.InvariantCulture));
        }
    }

    static void CheckWindow(int index, int count)
    {
        if ((uint)index >= (uint)count)
            throw new ArgumentOutOfRangeException(nameof(index), index, $"The workbook has {count} windows.");
    }
}
