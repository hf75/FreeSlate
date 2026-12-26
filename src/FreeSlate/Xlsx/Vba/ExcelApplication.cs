using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

/// <summary>
/// Excel as the macros of workbooks see it: the workbooks that are open, the one in front, what is selected, the settings macros read and change. A
/// program that lets macros run makes one, opens its workbooks in it and tells it what the user does:
/// <code>
/// var excel = new ExcelApplication(host);
/// excel.Open(book);
/// await book.Macros!.RunAsync("Module1.Report", [2026]);
/// </code>
/// <para>
/// Nothing runs by itself: macros that belong to events of a workbook, and functions of its modules in formulas, are switched on by
/// <see cref="EnableMacros"/>, for which a program asks its user, or by running a macro of the workbook. What macros may do outside of their workbooks the
/// <see cref="IExcelHost"/> says.
/// </para>
/// <para>
/// A workbook whose macros are run without an application gets one of its own that holds nothing else.
/// </para>
/// </summary>
public sealed partial class ExcelApplication
{
    readonly List<Opened> opened = [];

    /// <summary>What the application knows of a workbook that is open in it.</summary>
    sealed class Opened(Workbook book)
    {
        public Workbook Book { get; } = book;

        /// <summary>Its windows by their numbers (<see cref="WindowsOf"/>).</summary>
        public List<OpenWindow> Windows { get; } = [];

        /// <summary>The name of one that lies in no file: "Book1".</summary>
        public string Name { get; set; } = "";

        /// <summary>Whether its macros may run by themselves: events, functions in formulas.</summary>
        public bool AllowsMacros { get; set; }

        /// <summary>What runs its project; null before the first macro, and where it has none.</summary>
        public VbaMachine? Machine { get; set; }

        /// <summary>Cells were changed, or names, or sheets, and the formulas are still to be calculated.</summary>
        public bool IsPending { get; set; }

        /// <summary>The kind of file it was read from or saved as last, by Excel's number (XlFileFormat).</summary>
        public int Format { get; set; } = 51;

        /// <summary>Whether it was opened to be read only.</summary>
        public bool IsReadOnly { get; set; }

        /// <summary>The password its file is protected with, where a macro gave it; and whether it has one.</summary>
        public string? Password { get; set; }

        /// <inheritdoc cref="Password"/>
        public bool HasPassword { get; set; }

        /// <summary>Whether it is an add-in: a workbook without a window, which Workbooks does not count, whose functions formulas of all others call.</summary>
        public bool IsAddIn { get; set; }

        /// <summary>What the other open workbooks held when their values were brought over the last time.</summary>
        public Dictionary<Workbook, object> Followed { get; } = [];

        /// <summary>What opens the workbooks its formulas name.</summary>
        public Func<string, Workbook?>? LinkOpener { get; init; }

        /// <summary>The functions of modules its formulas can call.</summary>
        public FormulaFunctions? Functions { get; set; }
    }

    /// <summary>Excel without a workbook.</summary>
    /// <param name="host">What macros may do outside of the workbooks; nothing where none is given.</param>
    public ExcelApplication(IExcelHost? host = null)
    {
        Host = host ?? ExcelNoHost.Instance;
        machineHost = new MachineHost(this, Host);
        Object = new ApplicationObject(this);
        Global = new GlobalObject(this);
    }

    /// <summary>What macros may do outside of the workbooks.</summary>
    public IExcelHost Host { get; }

    readonly MachineHost machineHost;

    /// <summary>The object macros know as Application.</summary>
    internal ApplicationObject Object { get; }

    /// <summary>
    /// The application as macros see it, for a program that wants to read or set what has no member of its own here: <c>AsObject.Call("MaxChange")</c>, <c>AsObject.Let("MaxChange", 0.01)</c>.
    /// </summary>
    public VbaObject AsObject => Object;

    /// <summary>The object whose members macros call without naming one: Range, ActiveSheet.</summary>
    internal GlobalObject Global { get; }

    /// <summary>The application a workbook is open in; one of its own where nobody opened it in any.</summary>
    internal static ExcelApplication Of(Workbook book)
    {
        if (book.Application is { } there)
            return there;
        var own = new ExcelApplication { isProvisional = true };
        own.Open(book);
        return own;
    }

    /// <summary>Whether nobody made the application but a macro that ran without one: a workbook leaves it for the one a program opens it in.</summary>
    bool isProvisional;

    // ---- Workbooks

    /// <summary>The workbooks that are open, in the order they were opened in.</summary>
    public IReadOnlyList<Workbook> Workbooks => opened.ConvertAll(o => o.Book);

    /// <summary>The workbooks as Workbooks counts them: without the add-ins, which it finds by their names all the same.</summary>
    internal IReadOnlyList<Workbook> BooksShown => [.. opened.Where(o => !o.IsAddIn).Select(o => o.Book)];

    /// <summary>
    /// Opens a workbook in the application and brings it to the front: macros find it in Workbooks. Its own macros do not run by that.
    /// </summary>
    /// <param name="book">The workbook.</param>
    /// <param name="isReadOnly">Whether macros may save it only under another name.</param>
    /// <exception cref="InvalidOperationException">The workbook is open in another application.</exception>
    public void Open(Workbook book, bool isReadOnly = false)
    {
        ArgumentNullException.ThrowIfNull(book);
        if (book.Application == this)
        {
            Bring(book);
            return;
        }
        if (book.Application is { isProvisional: true, IsRunning: false } provisional)
            provisional.Close(book);
        if (book.Application != null)
            throw new InvalidOperationException("The workbook is open in another application.");
        var known = new Opened(book)
        {
            Name = book.Culture.Info.NewBook + (++made).ToString(System.Globalization.CultureInfo.InvariantCulture),
            Format = book.FileName is { } path ? FormatOf(path) : book.Format switch { WorkbookFormat.Binary => 50, WorkbookFormat.Excel97 => 56, WorkbookFormat.OpenDocument => 60, _ => book.Macros != null ? 52 : 51 },
            LinkOpener = source => Source(book, source), IsReadOnly = isReadOnly,
        };
        // The workbook opened first says when all are calculated.
        if (opened.Count == 0)
            Calculation = CalculationOf(book.CalculationMode);
        opened.Add(known);
        book.Application = this;
        foreach (var list in customLists)
            book.CustomLists.Add(list);
        book.LinkOpener ??= known.LinkOpener;
        book.Calculator.Macros = known.Functions = new FormulaFunctions(this, known);
        FunctionsChanged();
        Bring(book);
    }

    /// <summary>Puts a workbook before all others without any event.</summary>
    void Bring(Workbook book)
    {
        windows.Remove(book);
        windows.Insert(0, book);
        active = book;
    }

    /// <summary>The workbooks by their windows, the one that was in front last first.</summary>
    readonly List<Workbook> windows = [];

    /// <summary>The workbooks as Windows counts them: the one in front first.</summary>
    internal IReadOnlyList<Workbook> BooksByWindow => windows.Exists(IsAddIn) ? windows.FindAll(w => !IsAddIn(w)) : windows;

    /// <summary>How many workbooks were opened: new ones are numbered by that.</summary>
    int made;

    /// <summary>What macros call a workbook by: the name of its file, else the one a new workbook gets ("Book1").</summary>
    internal string NameOf(Workbook book) => book.FileName is { } path ? path[(path.LastIndexOfAny(['\\', '/']) + 1)..] : Find(book).Name;

    /// <summary>Takes a workbook out of the application: macros do not find it any more, and its own run no longer. The workbook itself stays as it is.</summary>
    /// <exception cref="InvalidOperationException">The workbook is not open in this application.</exception>
    public void Close(Workbook book)
    {
        var known = Find(book);
        opened.Remove(known);
        windows.Remove(book);
        book.Application = null;
        book.Calculator.Macros = null;
        FunctionsChanged();
        if (book.LinkOpener == known.LinkOpener)
            book.LinkOpener = null;
        if (active == book)
            active = windows.Find(w => w.WindowShown);
    }

    Opened Find(Workbook book)
    {
        ArgumentNullException.ThrowIfNull(book);
        return opened.Find(o => o.Book == book) ?? throw new InvalidOperationException("The workbook is not open in this application.");
    }

    Workbook? active;

    /// <summary>The workbook in front; null where none is open.</summary>
    /// <exception cref="InvalidOperationException">The workbook is not open in this application.</exception>
    public Workbook? ActiveWorkbook
    {
        get => active;
        set
        {
            if (value == null)
                active = null;
            else
                Bring(Find(value).Book);
        }
    }

    /// <summary>The sheet in front of the workbook in front.</summary>
    internal Worksheet? ActiveSheet => active?.ActiveSheet;

    // ---- Objects

    /// <summary>The object macros know a sheet as: Worksheet, Chart for a chart sheet and for what the shapes in a chart stand on.</summary>
    internal VbaObject ObjectOf(Worksheet sheet)
    {
        if (sheet.Canvas is { } canvas)
            return ChartObject.Of(canvas.Chart);
        VbaObject? made = null;
        MakeSheet(sheet, ref made);
        return made ?? sheet.Kind switch { SheetKind.Chart => new ChartSheetObject(sheet), SheetKind.Dialog => new DialogSheetObject(sheet), _ => new WorksheetObject(sheet) };
    }

    /// <summary>The object of a sheet that is no worksheet, by whoever describes charts.</summary>
    static partial void MakeSheet(Worksheet sheet, ref VbaObject? made);

    /// <summary>
    /// What is selected on the sheet in front: some of its cells, or what a macro or the user selected on it (a shape, a chart), which
    /// whoever selects it says here. Selecting cells and activating another sheet end it.
    /// </summary>
    internal VbaObject? SelectedObject
    {
        get => ActiveSheet is { } sheet && selected.TryGetValue(sheet, out var one) ? one : null;
        set
        {
            if (ActiveSheet is not { } sheet)
                return;
            if (value == null)
                selected.Remove(sheet);
            else
                selected.AddOrUpdate(sheet, value);
        }
    }

    /// <summary>What is selected on a sheet beside its cells, whichever is in front.</summary>
    internal VbaObject? SelectedOn(Worksheet sheet) => selected.TryGetValue(sheet, out var one) ? one : null;

    /// <summary>What is selected on sheets beside their cells: it stays so while another sheet or workbook is in front (measured).</summary>
    readonly System.Runtime.CompilerServices.ConditionalWeakTable<Worksheet, VbaObject> selected = [];

    /// <summary>What Selection gives: an object that was selected, else the cells of the sheet in front.</summary>
    internal VbaObject? Selection => SelectedObject ?? (ActiveSheet is { HasCells: true } sheet ? new RangeObject(sheet, sheet.Selection) : null);

    /// <summary>The cell the user types into; null where the sheet in front has none.</summary>
    internal RangeObject? ActiveCell => ActiveSheet is { HasCells: true } sheet ? new RangeObject(sheet, new RangeRef(sheet.ActiveCell)) : null;

    // ---- What properties keep that change nothing else

    readonly Dictionary<object, Dictionary<string, VbaValue>> kept = [];

    /// <summary>Where the values of such properties are, by what the object stands for.</summary>
    internal IDictionary<string, VbaValue> KeptOf(object identity)
    {
        if (!kept.TryGetValue(identity, out var values))
            kept[identity] = values = new Dictionary<string, VbaValue>(StringComparer.OrdinalIgnoreCase);
        return values;
    }

    /// <summary>One of them was set: the host is told of those of the application.</summary>
    internal void Told(ExcelObject target, string name)
    {
        if (target is ApplicationObject)
            Host.SettingChanged(this, name);
    }
}
