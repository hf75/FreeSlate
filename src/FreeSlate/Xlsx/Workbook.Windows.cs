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
    /// The windows of the workbook in the order of their numbers, one at least. <see cref="ActiveSheet"/> and each sheet's <see cref="Worksheet.View"/>, selection
    /// and panes are those of the <see cref="FrontWindow"/>, <see cref="TabsShown"/> is of the first; a <see cref="SheetWindow"/> is given the number of the one it draws.
    /// </summary>
    public IReadOnlyList<BookWindow> Windows => WindowElements is { Count: > 0 } elements ? [.. elements.Select(Read)] : [new BookWindow()];

    /// <summary>
    /// The window in front among those of the workbook, by its place in <see cref="Windows"/>: <see cref="ActiveSheet"/>, <see cref="SelectedSheets"/> and the <see cref="Worksheet.View"/>,
    /// the selection and the panes of a sheet are told of it and given to it. The first one, unless the program or a macro brings another one to the front; no file says which it was.
    /// Where macros run, <see cref="ExcelApplication.ActivateAsync(Workbook, int)"/> tells them too.
    /// </summary>
    public int FrontWindow
    {
        get => frontWindow == 0 ? 0 : Math.Min(frontWindow, WindowCount - 1);
        set
        {
            CheckWindow(value, WindowCount);
            frontWindow = value;
        }
    }

    int frontWindow;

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
        fronts?.Add(front);
        windowsVersion++;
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
        var (front, selected) = index == 0 ? (FrontOf(1), SelectedSheetsIn(1)) : (null, null);
        frontWindow = FrontWindow is var there && index < there ? there - 1 : Math.Min(there, elements.Count - 2);
        elements[index].Remove();
        fronts?.RemoveAt(Math.Max(0, index - 1));
        windowsVersion++;
        foreach (var sheet in sheets)
            sheet.RemoveView(index);
        if (front != null)
            ToFirst(front, selected);
        Touched();
    }

    /// <summary>
    /// Counts the windows opened and closed: a state of the workbook (<see cref="History"/>) from before knows other windows than there are now, and what they show of the sheets it does
    /// not know.
    /// </summary>
    int windowsVersion;

    /// <summary>What stays of the windows when the workbook goes back to a state: the windows, the sheets in front in those behind the first, and where there are others than there were, what they show.</summary>
    (XElement? Views, List<Worksheet> Fronts, Dictionary<Worksheet, SheetContent>? Shown) KeepWindows(State state, State? window) =>
        (markup.Root!.Element(markup.Root.Name.Namespace + "bookViews"), Fronts(), state.Windows == windowsVersion && (window ?? state).Windows == windowsVersion ? null : sheets.Where(s => s.IsLoaded).ToDictionary(s => s, s => SheetContent.Take(s, null)));

    /// <summary>Puts the windows back into the markup of a state, whose first window had another sheet in front maybe. Whether that is another markup than the state's now.</summary>
    bool PutWindows(XElement? views)
    {
        var root = markup.Root!;
        var there = root.Element(root.Name.Namespace + "bookViews");
        if (views == null || ReferenceEquals(views, there))
            return false;
        views = new XElement(views);
        var window = root.Name.Namespace + "workbookView";
        views.Element(window)?.SetAttributeValue("activeTab", there?.Element(window)?.Attribute("activeTab")?.Value);
        // A workbook that said nothing of its window says nothing again, where the sheet in front was all there was to say.
        if (there == null && views.Elements().Count() == 1 && views.Element(window) is { HasAttributes: false, HasElements: false } || XNode.DeepEquals(views, there))
            return false;
        if (there != null)
            there.ReplaceWith(views);
        else
            root.Element(root.Name.Namespace + "sheets")?.AddBeforeSelf(views);
        return true;
    }

    /// <summary>Brings the sheets to the front of the windows behind the first that were there; one that is gone makes room for that at its place.</summary>
    void PutFronts(List<Worksheet> had)
    {
        if (had.Count == 0)
            return;
        fronts = had;
        fronts = Fronts();
        for (var i = 0; i < fronts.Count; i++)
            WindowElements[i + 1].SetAttributeValue("activeTab", sheets.IndexOf(fronts[i]) is > 0 and var at ? at.ToString(CultureInfo.InvariantCulture) : null);
    }

    /// <summary>
    /// Places the windows of the workbook beside each other or one before the other in a room, as Excel's command Arrange All does on the screen: sizes are whole pixels (three quarters
    /// of a point), and what they leave of the room goes to the last window. Windows that are hidden or minimized stay as they are. The program shows its windows at the places
    /// <see cref="Windows"/> tells then, and scrolls them together where its user wants that.
    /// </summary>
    /// <param name="left">The room's place and size in points.</param>
    /// <param name="order">The windows from the front to the back, by their places in <see cref="Windows"/>: the one in front comes first, of a cascade it is the lowest. Where none are given, the one opened last is in front.</param>
    public void ArrangeWindows(WindowArrangement how, double left, double top, double width, double height, IReadOnlyList<int>? order = null)
    {
        if (!(width > 0 && height > 0 && width <= 100_000 && height <= 100_000 && Math.Abs(left) <= 100_000 && Math.Abs(top) <= 100_000))
            throw new ArgumentOutOfRangeException(nameof(width), "The room has a place and a size a screen can have.");
        var had = Windows;
        foreach (var index in order ?? [])
            CheckWindow(index, had.Count);
        if (order != null && order.Distinct().Count() < order.Count)
            throw new ArgumentException("Each window has one place.", nameof(order));
        var shown = (order ?? [.. Enumerable.Range(0, had.Count).Reverse()]).Where(i => had[i].Shown && !had[i].Minimized).ToList();
        if (shown.Count == 0)
            return;
        // Measured with one to seven windows on a screen of 1920 by 1032 pixels, whose windows reach a pixel over its edges.
        void Place(int at, double x, double y, double wide, double high) =>
            ChangeWindow(shown[at], had[shown[at]] with { Left = left + x, Top = top + y, Width = Math.Max(0.75, wide), Height = Math.Max(0.75, high) });
        static double Whole(double points) => Math.Floor(points / 0.75) * 0.75;
        if (how == WindowArrangement.Cascade)
        {
            // Each window is 22 pixels right of and 23 below the one behind it, and all are as large as the last one has room for; no smaller than half the room, where the steps begin anew.
            const double Aside = 16.5, Below = 17.25;
            var steps = Math.Min(shown.Count - 1, (int)Math.Min(width / 2 / Aside, height / 2 / Below));
            for (var i = 0; i < shown.Count; i++)
            {
                var step = (shown.Count - 1 - i) % (steps + 1);
                Place(i, step * Aside, step * Below, width - steps * Aside, height - steps * Below);
            }
            return;
        }
        var columns = how switch { WindowArrangement.Horizontal => 1, WindowArrangement.Vertical => shown.Count, _ => (int)Math.Ceiling(Math.Sqrt(shown.Count)) };
        var (each, more, next) = (shown.Count / columns, shown.Count % columns, 0);
        for (var column = 0; column < columns; column++)
        {
            // Windows that make no even columns stand in the last ones.
            var rows = each + (column >= columns - more ? 1 : 0);
            for (var row = 0; row < rows; row++)
            {
                var (x, y) = (column * Whole(width / columns), row * Whole(height / rows));
                Place(next++, x, y, column == columns - 1 ? width - x : Whole(width / columns), row == rows - 1 ? height - y : Whole(height / rows));
            }
        }
    }

    // ---------------------------------------------------------------- the sheets in front

    /// <summary>The sheet in front in one of the workbook's windows; <see cref="ActiveSheet"/> is that of the <see cref="FrontWindow"/>.</summary>
    public Worksheet ActiveSheetIn(int window)
    {
        CheckWindow(window, Windows.Count);
        return FrontOf(window);
    }

    /// <summary>The sheets in front in the windows behind the first, from the first change of the sheets on; before that the places the file gives tell them.</summary>
    List<Worksheet>? fronts;

    Worksheet FrontOf(int window)
    {
        if (window == 0)
            return FirstFront;
        if (fronts != null && window <= fronts.Count && fronts[window - 1] is var front && sheets.Contains(front) && front.Visibility == SheetVisibility.Visible)
            return front;
        return Seen((int)Math.Clamp(SheetSections.Number(WindowElements[window], "activeTab") ?? 0, 0, sheets.Count - 1));
    }

    List<Worksheet> Fronts() => [.. Enumerable.Range(1, Math.Max(0, WindowElements.Count - 1)).Select(FrontOf)];

    /// <summary>The windows a sheet is in front in, which another sheet is to be in front in when it goes.</summary>
    List<int> FrontedBy(Worksheet sheet) => [.. Enumerable.Range(0, Windows.Count).Where(w => FrontOf(w) == sheet)];

    /// <summary>The sheet at a place, or where that is hidden or the last one went the next one that shows, else the one before (measured with the last sheet deleted).</summary>
    Worksheet Seen(int at) =>
        sheets.Skip(at).FirstOrDefault(s => s.Visibility == SheetVisibility.Visible) ?? sheets.Take(at).LastOrDefault(s => s.Visibility == SheetVisibility.Visible) ?? sheets[Math.Min(at, sheets.Count - 1)];

    /// <summary>The sheets whose tabs are selected in one of the workbook's windows, in their order; <see cref="SelectedSheets"/> are those of the <see cref="FrontWindow"/>.</summary>
    public IReadOnlyList<Worksheet> SelectedSheetsIn(int window)
    {
        var front = ActiveSheetIn(window);
        return [.. sheets.Where(s => s == front || s.Visibility == SheetVisibility.Visible && s.IsTabSelectedIn(window))];
    }

    void ToFront(int window, Worksheet sheet, IReadOnlyList<Worksheet>? selected = null)
    {
        if (window == 0)
        {
            ToFirst(sheet, selected);
            return;
        }
        Quietly(() =>
        {
            EnsureWindow();
            if (fronts != null && window <= fronts.Count)
                fronts[window - 1] = sheet;
            var index = sheets.IndexOf(sheet);
            WindowElements[window].SetAttributeValue("activeTab", index == 0 ? null : index.ToString(CultureInfo.InvariantCulture));
            foreach (var other in sheets)
                other.SelectTab(other == sheet || selected != null && selected.Contains(other), window);
            Touched();
        });
    }

    /// <summary>The title of a window: the name the workbook has for its reader, and with several windows the window's number behind it ("Sales.xlsx  -  2").</summary>
    public string WindowCaption(int index, string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        var count = Windows.Count;
        CheckWindow(index, count);
        return count == 1 ? name : name + "  -  " + (index + 1).ToString(CultureInfo.InvariantCulture);
    }

    static void CheckWindow(int index, int count)
    {
        if ((uint)index >= (uint)count)
            throw new ArgumentOutOfRangeException(nameof(index), index, $"The workbook has {count} window{(count == 1 ? "" : "s")}.");
    }
}
