using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// The options of Excel that all open workbooks have alike, and what a new workbook gets. Excel takes some of them from the workbook it opens first; here each workbook keeps those of its file until a
// macro sets them.
public sealed partial class ExcelApplication
{
    // ---- Calculation

    bool? iterates, calculatesBeforeSaving;

    int? maxIterations;

    double? maxChange;

    ReferenceStyle? referenceStyle;

    /// <summary>Application.Iteration: whether formulas that lead back to themselves are calculated again and again.</summary>
    internal bool Iterates
    {
        get => active?.Iterate ?? iterates ?? false;
        set => SetAll(ref iterates, value, book => book.Iterate = value, "Iteration");
    }

    /// <summary>Application.MaxIterations: how often at most.</summary>
    internal int MaxIterations
    {
        get => active?.MaxIterations ?? maxIterations ?? 100;
        set
        {
            if (value is < 1 or > 32767)
                throw ExcelErrors.CannotSet("MaxIterations", "Application");
            SetAll(ref maxIterations, value, book => book.MaxIterations = value, "MaxIterations");
        }
    }

    /// <summary>Application.MaxChange: the change that ends it. A negative one is taken (measured) and ends nothing, as zero.</summary>
    internal double MaxChange
    {
        get => maxChange ?? active?.MaxChange ?? 0.001;
        set => SetAll(ref maxChange, value, book => book.MaxChange = Math.Max(0, value), "MaxChange");
    }

    /// <summary>Application.CalculateBeforeSave: whether what waits is calculated before a workbook is saved that is calculated by hand.</summary>
    internal bool CalculatesBeforeSaving
    {
        get => active?.CalculatesBeforeSaving ?? calculatesBeforeSaving ?? true;
        set => SetAll(ref calculatesBeforeSaving, value, book => book.CalculatesBeforeSaving = value, "CalculateBeforeSave");
    }

    /// <summary>Application.ReferenceStyle: how formulas name cells where a user sees them.</summary>
    internal ReferenceStyle ReferenceStyle
    {
        get => active?.ReferenceStyle ?? referenceStyle ?? ReferenceStyle.A1;
        set => SetAll(ref referenceStyle, value, book => book.ReferenceStyle = value, "ReferenceStyle");
    }

    /// <summary>Sets an option for all open workbooks, which is no change of theirs that asks to be saved (measured of Iteration), and for those made later.</summary>
    void SetAll<T>(ref T? place, T value, Action<Workbook> set, string name) where T : struct
    {
        place = value;
        foreach (var known in opened)
            known.Book.Quietly(() => set(known.Book));
        Host.SettingChanged(this, name);
    }

    /// <summary>Gives a new workbook the options macros have set.</summary>
    void GiveOptions(Workbook book)
    {
        if (Calculation != Automatically)
            book.CalculationMode = ModeOf(Calculation);
        if (iterates is { } iterate)
            book.Iterate = iterate;
        if (maxIterations is { } most)
            book.MaxIterations = most;
        if (maxChange is { } change)
            book.MaxChange = Math.Max(0, change);
        if (calculatesBeforeSaving is { } before)
            book.CalculatesBeforeSaving = before;
        if (referenceStyle is { } style)
            book.ReferenceStyle = style;
    }

    static CalculationMode ModeOf(int calculation) => calculation switch { Automatically => CalculationMode.Automatic, ExceptTables => CalculationMode.AutomaticExceptTables, _ => CalculationMode.Manual };

    static int CalculationOf(CalculationMode mode) => mode switch { CalculationMode.Automatic => Automatically, CalculationMode.AutomaticExceptTables => ExceptTables, _ => Manually };

    // ---- Separators

    /// <summary>The culture before macros gave numbers other separators; null while they have the system's.</summary>
    Culture? systemCulture;

    (char Decimal, char Group)? ownSeparators;

    /// <summary>
    /// Application.UseSystemSeparators: whether numbers have the separators of the culture; without them those of <see cref="SetSeparator"/>, in all open workbooks: how cells show numbers, how
    /// entries are read, how texts are written. The numbers of VBA itself (CStr, Format) keep the system's. (Not measured: Excel keeps it for the user.)
    /// </summary>
    internal bool UsesSystemSeparators
    {
        get => systemCulture == null;
        set
        {
            if (value == UsesSystemSeparators)
                return;
            if (value)
            {
                var back = systemCulture!;
                systemCulture = null;
                GiveCulture(back);
            }
            else
            {
                systemCulture = Culture;
                GiveCulture(Separated(systemCulture));
            }
            Host.SettingChanged(this, "UseSystemSeparators");
        }
    }

    /// <summary>Application.DecimalSeparator and ThousandsSeparator: they are taken once <see cref="UsesSystemSeparators"/> is off.</summary>
    internal (char Decimal, char Group) Separators => ownSeparators ?? (Culture.DecimalSeparator, Culture.GroupSeparator);

    /// <summary>Sets one of them.</summary>
    internal void SetSeparator(string text, bool isDecimal)
    {
        var name = isDecimal ? "DecimalSeparator" : "ThousandsSeparator";
        if (text.Length == 0)
            throw ExcelErrors.CannotSet(name, "Application");
        ownSeparators = isDecimal ? Separators with { Decimal = text[0] } : Separators with { Group = text[0] };
        if (systemCulture != null)
            GiveCulture(Separated(systemCulture));
        Host.SettingChanged(this, name);
    }

    /// <summary>The culture with the separators macros gave; while they set one after the other, both may be the same: then the other one gives way.</summary>
    Culture Separated(Culture culture)
    {
        var (point, group) = Separators;
        if (point == group)
            group = point == ',' ? '.' : ',';
        try
        {
            return culture.WithSeparators(point, group);
        }
        catch (ArgumentException)
        {
            throw ExcelErrors.CannotSet("DecimalSeparator", "Application");
        }
    }

    void GiveCulture(Culture other)
    {
        var before = Culture;
        Culture = other;
        foreach (var known in opened)
        {
            if (known.Book.Culture == before)
                known.Book.Quietly(() => known.Book.Culture = other);
        }
    }

    // ---- Lists of words

    /// <summary>The lists macros have added to those Excel has (Application.AddCustomList): sorting and filling in all open workbooks know them.</summary>
    readonly List<string[]> customLists = [];

    /// <summary>All lists by their numbers: the days and months in English, then in the language of the application (measured), then the added ones.</summary>
    IReadOnlyList<string[]> Lists
    {
        get
        {
            var known = CustomLists.BuiltIn(Culture).ToList();
            return [.. known.Skip(4), .. known.Take(4), .. customLists];
        }
    }

    internal int ListCount => Lists.Count;

    /// <summary>GetCustomListContents: the words of a list; False for a number there is none of (measured).</summary>
    internal VbaValue ListWords(int number) => number >= 1 && number <= ListCount ? CellValues.List([.. Lists[number - 1].Select(w => VbaValue.Text(w))]) : false;

    /// <summary>GetCustomListNum: the number of the list with just these words, whatever their case; 0 for none.</summary>
    internal int ListNumber(VbaValue words)
    {
        var wanted = Words(words, true);
        var lists = Lists;
        for (var i = 0; i < lists.Count; i++)
        {
            if (lists[i].SequenceEqual(wanted, StringComparer.OrdinalIgnoreCase))
                return i + 1;
        }
        return 0;
    }

    /// <summary>AddCustomList: nothing where the list is there already.</summary>
    /// <param name="words">An array of words, or cells.</param>
    /// <param name="byRow">Whether each row of cells is a list, not each column; null for the way that gives the longer lists.</param>
    internal void AddList(VbaValue words, bool? byRow)
    {
        if (words.AsObject is RangeObject cells)
        {
            var area = cells.Area;
            foreach (var line in Lines(byRow ?? area.Columns > area.Rows))
                Add(line);
        }
        else
        {
            Add(Words(words, true));
        }
        Host.SettingChanged(this, "AddCustomList");

        IEnumerable<string[]> Lines(bool rows)
        {
            var area = cells.Area;
            for (var i = 0; i < (rows ? area.Rows : area.Columns); i++)
            {
                var line = new RangeObject(cells.Sheet, rows ? new RangeRef(area.First.Row + i, area.First.Column, area.First.Row + i, area.Last.Column) : new RangeRef(area.First.Row, area.First.Column + i, area.Last.Row, area.First.Column + i));
                yield return [.. Words(line, false)];
            }
        }

        void Add(string[] list)
        {
            list = [.. list.Where(w => !string.IsNullOrWhiteSpace(w))];
            if (list.Length == 0 || Lists.Any(l => l.SequenceEqual(list, StringComparer.OrdinalIgnoreCase)))
                return;
            customLists.Add(list);
            foreach (var known in opened)
                known.Book.CustomLists.Add(list);
        }
    }

    /// <summary>DeleteCustomList: Excel's own lists stay.</summary>
    internal void DeleteList(int number)
    {
        var own = number - 1 - (ListCount - customLists.Count);
        if (own < 0 || own >= customLists.Count)
            throw ExcelErrors.MethodFailed("DeleteCustomList", "Application");
        var list = customLists[own];
        customLists.RemoveAt(own);
        foreach (var known in opened)
        {
            if (known.Book.CustomLists.FirstOrDefault(l => l.SequenceEqual(list)) is { } there)
                known.Book.CustomLists.Remove(there);
        }
        Host.SettingChanged(this, "AddCustomList");
    }

    /// <summary>The texts of an array or of cells, one after the other.</summary>
    static string[] Words(VbaValue words, bool isNeeded)
    {
        if (words.AsObject is RangeObject cells)
            words = cells.GetDefault();
        if (words.AsArray is { } array)
            return [.. Enumerable.Range(0, array.Length).Select(i => TextOf(array.ElementAt(i)))];
        return isNeeded && !words.IsText ? throw ExcelErrors.Mismatch() : [TextOf(words)];

        static string TextOf(VbaValue value) => value.Kind is VbaKind.Null or VbaKind.Error or VbaKind.Object or VbaKind.Array ? "" : value.ToText();
    }

    // ---- The title

    string title = "Excel";

    /// <summary>Application.Caption: what stands in the title of the program, with the workbook in front before it ("Book1 - Excel"; "Book1  -  Read-Only - Excel": measured in German). What a macro sets takes the place of the program's name.</summary>
    internal string Caption
    {
        get
        {
            if (active == null)
                return title;
            var window = new WindowObject(active).Caption;
            return IsReadOnly(active) ? $"{window}  -  {(Culture.Language.Name == "de" ? "Schreibgeschützt" : "Read-Only")} - {title}" : $"{window} - {title}";
        }
        set
        {
            title = value.Length == 0 ? "Excel" : value;
            Host.SettingChanged(this, "Caption");
        }
    }

    // ---- Where a typical installation has its files

    /// <summary>The folder macros take for that of Excel (Application.Path). Nothing of the machine is told: it is the usual one, whatever the program runs on.</summary>
    public string ProgramFolder { get; set; } = @"C:\Program Files\Microsoft Office\root\Office16";

    /// <summary>The folder macros take for that of the user's settings: the workbooks opened at the start lie below it (Application.StartupPath), templates, add-ins.</summary>
    public string SettingsFolder { get; set; } = @"C:\Users\User\AppData\Roaming\Microsoft";

    /// <summary>Whether something waits to be calculated: xlDone (0) or xlPending (2).</summary>
    internal int CalculationState => opened.Exists(o => o.IsPending || !CalculatesItself && o.Book.NeedsCalculation) ? 2 : 0;
}
