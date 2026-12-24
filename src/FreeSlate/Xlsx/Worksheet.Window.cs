using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Rich;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>How the window shows a sheet.</summary>
public enum SheetViewMode
{
    Normal,
    /// <summary>The pages with their breaks, smaller.</summary>
    PageBreaks,
    /// <summary>The pages as they print, headers and margins included.</summary>
    PageLayout,
}

/// <summary>What the window shows of a sheet and how large.</summary>
public sealed record SheetView
{
    public SheetViewMode Mode { get; init; }

    /// <summary>The zoom in percent, 10 to 400.</summary>
    public int Zoom { get; init; } = 100;

    public bool GridLines { get; init; } = true;

    /// <summary>The color of the grid lines, by its number in the palette (<see cref="StyleColor.FromPalette"/>); null for the usual one.</summary>
    public int? GridColor { get; init; }

    /// <summary>The letters of the columns and the numbers of the rows.</summary>
    public bool Headings { get; init; } = true;

    /// <summary>Whether cells that hold 0 show it.</summary>
    public bool Zeros { get; init; } = true;

    /// <summary>Whether cells show their formulas in place of the results.</summary>
    public bool Formulas { get; init; }

    /// <summary>Whether column A stands on the right.</summary>
    public bool RightToLeft { get; init; }

    /// <summary>Whether grouped rows and columns have the buttons that open and close them.</summary>
    public bool OutlineSymbols { get; init; } = true;

    /// <summary>The ruler of the page layout.</summary>
    public bool Ruler { get; init; } = true;

    /// <summary>Whether the page layout shows the pages with their margins, headers and footers.</summary>
    public bool WhiteSpace { get; init; } = true;

    /// <summary>Whether a chart sheet's chart is as large as the window has room for; else its zoom says it.</summary>
    public bool ZoomToFit { get; init; }

    /// <summary>Whether cells that hold a data type (<see cref="RichKind.Entity"/>) show its icon before their text.</summary>
    public bool DataTypeIcons { get; init; } = true;

    /// <summary>The first cell the window shows; of a sheet with panes the first of the upper left one.</summary>
    public CellRef TopLeft { get; init; }
}

// The sheet in the window: how it is shown, frozen panes, what is selected, its tab.
public sealed partial class Worksheet
{
    static readonly string[] ModeNames = ["normal", "pageBreakPreview", "pageLayout"];
    static readonly string[] ZoomNames = ["zoomScaleNormal", "zoomScaleSheetLayoutView", "zoomScalePageLayoutView"];

    XElement? ViewElement => Kind == SheetKind.Chart ? ChartViewElement : SheetSections.Find(this, "sheetViews")?.Elements().FirstOrDefault(e => e.Name.LocalName == "sheetView");

    /// <summary>What the file says of how a window shows the sheet: of the first window its first view, whatever number that has; null where it says nothing.</summary>
    XElement? ViewElementIn(int window) => window == 0 ? ViewElement : ViewsElement?.Elements().FirstOrDefault(e => Of(e, window));

    /// <summary>
    /// How the window shows the sheet: <c>sheet.View = sheet.View with { Zoom = 80, GridLines = false }</c>. A sheet
    /// given another mode is shown in the zoom it had in that mode (60 percent for page breaks at first, as in Excel),
    /// unless it is given one too.
    /// </summary>
    public SheetView View
    {
        get => ReadView(ViewElement);
        set => ChangeView(0, value);
    }

    void ViewChanges(int window, SheetView value)
    {
        ArgumentNullException.ThrowIfNull(value);
        if (value.Zoom is < 10 or > 400)
            throw new ArgumentOutOfRangeException(nameof(value), value.Zoom, "The zoom is 10 to 400 percent.");
        if (value.GridColor is < 0 or > 64)
            throw new ArgumentOutOfRangeException(nameof(value), value.GridColor, "The palette has the colors 0 to 64.");
        Check(value.TopLeft.Row, value.TopLeft.Column);
        var had = ReadView(ViewElementIn(window));
        if (value == had)
            return;
        ChangeView(view =>
        {
            static string? Percent(double zoom, double usual) => zoom == usual ? null : zoom.ToString(CultureInfo.InvariantCulture);
            var zoom = value.Zoom;
            if (value.Mode != had.Mode)
            {
                view.SetAttributeValue("view", value.Mode == SheetViewMode.Normal ? null : ModeNames[(int)value.Mode]);
                // The zoom each mode was left with is kept beside the one shown.
                if (had.Zoom != Usual(had.Mode))
                    view.SetAttributeValue(ZoomNames[(int)had.Mode], had.Zoom);
                if (zoom == had.Zoom)
                    zoom = (int)(SheetSections.Number(view, ZoomNames[(int)value.Mode]) ?? Usual(value.Mode));
            }
            view.SetAttributeValue("zoomScale", Percent(zoom, 100));
            view.SetAttributeValue(ZoomNames[(int)value.Mode], Percent(zoom, Usual(value.Mode)));
            SheetSections.Flag(view, "showGridLines", value.GridLines, true);
            SheetSections.Flag(view, "defaultGridColor", value.GridColor == null, true);
            view.SetAttributeValue("colorId", value.GridColor);
            SheetSections.Flag(view, "showRowColHeaders", value.Headings, true);
            SheetSections.Flag(view, "showZeros", value.Zeros, true);
            SheetSections.Flag(view, "showFormulas", value.Formulas, false);
            SheetSections.Flag(view, "rightToLeft", value.RightToLeft, false);
            SheetSections.Flag(view, "showOutlineSymbols", value.OutlineSymbols, true);
            SheetSections.Flag(view, "showRuler", value.Ruler, true);
            SheetSections.Flag(view, "showWhiteSpace", value.WhiteSpace, true);
            SheetSections.Flag(view, "zoomToFit", value.ZoomToFit, false);
            if (value.DataTypeIcons != had.DataTypeIcons)
                RichMarkup.ShowIcons(view, value.DataTypeIcons);
            view.SetAttributeValue("topLeftCell", value.TopLeft == default ? null : value.TopLeft.ToString());
        }, window: window);
        // The sheet's properties say of the outline's buttons too whether they show (measured).
        if (window == 0 && value.OutlineSymbols != had.OutlineSymbols)
            SetOutline("showOutlineSymbols", value.OutlineSymbols);

        static int Usual(SheetViewMode mode) => mode == SheetViewMode.PageBreaks ? 60 : 100;
    }

    static SheetView ReadView(XElement? view)
    {
        var mode = (SheetViewMode)Math.Max(0, Array.IndexOf(ModeNames, (string?)view?.Attribute("view") ?? "normal"));
        return new SheetView
        {
            Mode = mode, Zoom = (int)(SheetSections.Number(view, "zoomScale") ?? 100), GridLines = SheetSections.Flag(view, "showGridLines", true),
            GridColor = SheetSections.Flag(view, "defaultGridColor", true) ? null : (int)(SheetSections.Number(view, "colorId") ?? 64), Headings = SheetSections.Flag(view, "showRowColHeaders", true),
            Zeros = SheetSections.Flag(view, "showZeros", true), Formulas = SheetSections.Flag(view, "showFormulas", false), RightToLeft = SheetSections.Flag(view, "rightToLeft", false),
            OutlineSymbols = SheetSections.Flag(view, "showOutlineSymbols", true), Ruler = SheetSections.Flag(view, "showRuler", true), DataTypeIcons = RichMarkup.ShowsIcons(view),
            WhiteSpace = SheetSections.Flag(view, "showWhiteSpace", true), ZoomToFit = SheetSections.Flag(view, "zoomToFit", false),
            TopLeft = CellRef.TryParse((string?)view?.Attribute("topLeftCell"), out var corner) ? corner : default,
        };
    }

    /// <param name="selecting">Whether only what is selected changes: what the sheet is drawn from stays as it is.</param>
    /// <param name="window">The window whose view changes.</param>
    internal void ChangeView(Action<XElement> change, bool selecting = false, int window = 0)
    {
        if (Kind == SheetKind.Chart)
        {
            ChangeChartView(change, window);
            return;
        }
        SheetSections.Change(this, "sheetViews", views => change(ViewAmong(views, window)), quiet: selecting);
        if (selecting)
            return;
        LoadColumns();
        showZeros = SheetSections.Flag(ViewElement, "showZeros", true);
        Workbook.Touched();
    }

    // ---------------------------------------------------------------- panes

    /// <summary>The number of rows that stay in place while the others are scrolled; 0 for none.</summary>
    public int FrozenRows => FrozenIn(0).Rows;

    /// <summary>The number of columns that stay in place while the others are scrolled; 0 for none.</summary>
    public int FrozenColumns => FrozenIn(0).Columns;

    internal (int Rows, int Columns) FrozenIn(int window) => Pane(true, window) is { } pane ? ((int)(SheetSections.Number(pane, "ySplit") ?? 0), (int)(SheetSections.Number(pane, "xSplit") ?? 0)) : (0, 0);

    XElement? Pane(bool frozen, int window = 0) =>
        ViewElementIn(window)?.Elements().FirstOrDefault(e => e.Name.LocalName == "pane") is { } pane && (string?)pane.Attribute("state") is "frozen" or "frozenSplit" == frozen ? pane : null;

    /// <summary>The first cell of the part of the window that scrolls: behind frozen rows and columns, else the window's first.</summary>
    internal CellRef ScrolledCell => ScrolledIn(0);

    internal CellRef ScrolledIn(int window) =>
        CellRef.TryParse((string?)(Pane(true, window) ?? Pane(false, window))?.Attribute("topLeftCell"), out var cell) ? cell : ReadView(ViewElementIn(window)).TopLeft;

    /// <summary>The headings' height and width at 100 percent, from which the places a window is split at are counted (see <see cref="SplitPanes"/>).</summary>
    const int HeadingPixels = 20, NumberPixels = 26;

    /// <summary>The pixels at 100 percent the upper and the left panes of a split window show of the cells; 0 where it is not split.</summary>
    internal (double Down, double Across) SplitPixels => SplitPixelsIn(0);

    internal (double Down, double Across) SplitPixelsIn(int window)
    {
        var pane = Pane(false, window);
        double At(string name, int heading) => Math.Max(0, (SheetSections.Number(pane, name) ?? 0) / 15 - heading);
        return (At("ySplit", HeadingPixels), At("xSplit", NumberPixels));
    }

    /// <summary>
    /// Freezes the first rows and columns of the sheet: they stay in place while the others are scrolled. 0 and 0 let
    /// all of them move again.
    /// </summary>
    public void FreezePanes(int rows, int columns) => FreezeIn(0, rows, columns);

    internal void FreezeIn(int window, int rows, int columns)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(rows);
        ArgumentOutOfRangeException.ThrowIfNegative(columns);
        Check(rows, columns);
        Divide(window, rows, columns, rows, columns, frozen: true);
    }

    /// <summary>Lets rows and columns frozen, or a window split, move as one again.</summary>
    public void UnfreezePanes() => FreezePanes(0, 0);

    /// <summary>
    /// Splits the window below a number of rows and right of a number of columns into panes that are scrolled each on
    /// its own; 0 and 0 make it one again.
    /// </summary>
    public void SplitPanes(int rows, int columns) => SplitIn(0, rows, columns);

    internal void SplitIn(int window, int rows, int columns)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(rows);
        ArgumentOutOfRangeException.ThrowIfNegative(columns);
        Check(rows, columns);
        // The places of the lines are written in twentieths of a point from the window's edge, headings included (measured: 26 pixels beside the rows, 20 above the columns).
        var (height, width) = (0.0, 0.0);
        if (rows > 0)
            height = 15 * HeadingPixels + 20 * Enumerable.Range(0, rows).Sum(RowHeight);
        if (columns > 0)
            width = 15 * (NumberPixels + Enumerable.Range(0, columns).Sum(c => IsColumnHidden(c) ? 0 : ColumnPixels(c)));
        Divide(window, rows, columns, height, width, frozen: false);
    }

    void Divide(int window, int rows, int columns, double down, double across, bool frozen) => ChangeView(view =>
    {
        var space = view.Name.Namespace;
        var selected = Selected(view);
        view.Elements().Where(e => e.Name.LocalName is "pane" or "selection").Remove();
        var (above, beside) = (rows > 0, columns > 0);
        var active = (above, beside) switch { (true, true) => "bottomRight", (true, false) => "bottomLeft", (false, true) => "topRight", _ => "topLeft" };
        var made = new List<XElement>();
        if (above || beside)
        {
            var corner = new CellRef(rows, columns);
            made.Add(new XElement(space + "pane", beside ? new XAttribute("xSplit", across.ToString("R", CultureInfo.InvariantCulture)) : null, above ? new XAttribute("ySplit", down.ToString("R", CultureInfo.InvariantCulture)) : null,
                new XAttribute("topLeftCell", corner.ToString()), frozen ? new XAttribute("activePane", active) : null, frozen ? new XAttribute("state", "frozen") : null));
            // Each pane but the first has a cell selected at its corner; the active one has what was selected.
            if (above && beside)
            {
                made.Add(Selection(space, "topRight", new CellRef(0, columns)));
                made.Add(Selection(space, "bottomLeft", new CellRef(rows, 0)));
            }
            made.Add(selected is { } kept && frozen ? kept : Selection(space, active, corner));
            made[^1].SetAttributeValue("pane", active);
        }
        else if (selected != null)
        {
            selected.SetAttributeValue("pane", null);
            made.Add(selected);
        }
        view.AddFirst(made);

        static XElement Selection(XNamespace space, string pane, CellRef cell) => new(space + "selection", new XAttribute("pane", pane), new XAttribute("activeCell", cell.ToString()), new XAttribute("sqref", cell.ToString()));
    }, window: window);

    // ---------------------------------------------------------------- selection

    /// <summary>The selection of the active pane; null where the sheet says nothing of one (A1 is selected).</summary>
    internal static XElement? Selected(XElement? view)
    {
        var active = (string?)view?.Elements().FirstOrDefault(e => e.Name.LocalName == "pane")?.Attribute("activePane") ?? "topLeft";
        return view?.Elements().LastOrDefault(e => e.Name.LocalName == "selection" && ((string?)e.Attribute("pane") ?? "topLeft") == active);
    }

    /// <summary>The ranges selected in the sheet's window.</summary>
    public IReadOnlyList<RangeRef> Selection => SelectionIn(0);

    internal IReadOnlyList<RangeRef> SelectionIn(int window) =>
        (string?)Selected(ViewElementIn(window))?.Attribute("sqref") is { } text && RangeRef.TryParseList(text, out var ranges) && ranges.Count > 0 ? ranges : [new RangeRef(0, 0, 0, 0)];

    /// <summary>The cell that takes what is typed: one of the cells selected.</summary>
    public CellRef ActiveCell => ActiveCellIn(0);

    internal CellRef ActiveCellIn(int window) => CellRef.TryParse((string?)Selected(ViewElementIn(window))?.Attribute("activeCell"), out var cell) ? cell : default;

    /// <summary>Selects ranges; the first cell of the first one is the active cell.</summary>
    public void Select(params RangeRef[] ranges)
    {
        ArgumentNullException.ThrowIfNull(ranges);
        if (ranges.Length == 0)
            throw new ArgumentException("There is always something selected.", nameof(ranges));
        Select(ranges, ranges[0].First);
    }

    /// <summary>Selects ranges, one of whose cells is the active cell, the one that takes what is typed.</summary>
    public void Select(IReadOnlyList<RangeRef> ranges, CellRef active) => SelectIn(0, ranges, active);

    internal void SelectIn(int window, IReadOnlyList<RangeRef> ranges, CellRef active)
    {
        ArgumentNullException.ThrowIfNull(ranges);
        if (ranges.Count == 0)
            throw new ArgumentException("There is always something selected.", nameof(ranges));
        foreach (var range in ranges)
            Checked(range);
        var area = ranges.TakeWhile(r => !r.Contains(active)).Count();
        if (area == ranges.Count)
            throw new ArgumentException($"{active} is none of the cells selected.", nameof(active));
        ChangeView(view =>
        {
            var selection = Selected(view);
            var pane = (string?)view.Elements().FirstOrDefault(e => e.Name.LocalName == "pane")?.Attribute("activePane");
            if (selection == null)
            {
                selection = new XElement(view.Name.Namespace + "selection");
                selection.SetAttributeValue("pane", pane);
                if (view.Elements().LastOrDefault(e => e.Name.LocalName is "pane" or "selection") is { } before)
                    before.AddAfterSelf(selection);
                else
                    view.AddFirst(selection);
            }
            var whole = string.Join(" ", ranges.Select(r => r.ToMarkup()));
            selection.SetAttributeValue("activeCellId", area == 0 ? null : area.ToString(CultureInfo.InvariantCulture));
            selection.SetAttributeValue("activeCell", active == default ? null : active.ToString());
            selection.SetAttributeValue("sqref", whole == "A1" ? null : whole);
            // A1 is what is selected where nothing is said.
            if (whole == "A1" && pane == null)
                selection.Remove();
        }, selecting: true, window: window);
    }

    /// <summary>Selects ranges ("B2:D5", "A1:B2,D4", "B:B").</summary>
    public void Select(string ranges) => Select([.. Ranges(ranges)]);

    // ---------------------------------------------------------------- the tab

    /// <summary>The color of the sheet's tab; null for none.</summary>
    public StyleColor? TabColor
    {
        get => Stylesheet.ReadColor(SheetSections.Find(this, "sheetPr")?.Elements().FirstOrDefault(e => e.Name.LocalName == "tabColor"));
        set
        {
            Refusals.Unshared(Workbook);
            SheetSections.Change(this, "sheetPr", properties =>
            {
                properties.Elements().Where(e => e.Name.LocalName == "tabColor").Remove();
                if (value is not { Kind: not ColorKind.Automatic } color)
                    return;
                SheetSections.Child(properties, "tabColor", PropertyOrder).ReplaceAttributes(Stylesheet.Written("tabColor", color)!.Attributes());
            });
        }
    }

    /// <summary>
    /// Whether the sheet shows among the tabs. As in Excel a workbook keeps one sheet that does, and hiding the sheet in
    /// front brings the next one to the front (the one before it where none follows).
    /// </summary>
    public SheetVisibility Visibility
    {
        get => visibility;
        set
        {
            if (value != visibility)
                Workbook.Show(this, value);
        }
    }

    SheetVisibility visibility;

    /// <summary>Sets whether the sheet shows without any of what follows from it.</summary>
    internal void Shown(SheetVisibility value) => visibility = value;

    /// <summary>Brings the sheet to the front of the workbook's window; one that is hidden cannot be there.</summary>
    public void Activate() => Workbook.ActiveSheet = this;

    /// <summary>Brings the sheet to the front of one of the workbook's windows, by its place in <see cref="FreeSlate.Workbook.Windows"/>; the others keep the sheets they show.</summary>
    public void Activate(int window) => Workbook.SelectSheets([this], this, window);

    /// <summary>Whether the sheet's own view says that its tab is selected.</summary>
    internal bool IsTabSelected => IsTabSelectedIn(0);

    internal bool IsTabSelectedIn(int window) => HasCells && SheetSections.Flag(ViewElementIn(window), "tabSelected", false);

    /// <summary>Says in the sheet's own view of a window whether its tab is one of those selected there.</summary>
    internal void SelectTab(bool selected, int window = 0)
    {
        if (!HasCells || IsTabSelectedIn(window) == selected)
            return;
        SheetSections.Change(this, "sheetViews", views => SheetSections.Flag(ViewAmong(views, window), "tabSelected", selected, false));
    }
}
