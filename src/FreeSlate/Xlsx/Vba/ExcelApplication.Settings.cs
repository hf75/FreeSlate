namespace FreeSlate.Xlsx;

// The settings of the application that change what macros do, or what the program around them shows.
public sealed partial class ExcelApplication
{
    /// <summary>
    /// Whether the user sees what macros do while they do it. False is the wish of a macro to be quick: a program paints nothing until it is True again, which
    /// it is when the last macro has ended, as in Excel.
    /// </summary>
    public bool ScreenUpdating
    {
        get => screenUpdating;
        set => Set(ref screenUpdating, value, nameof(ScreenUpdating));
    }

    bool screenUpdating = true;

    /// <summary>Whether Excel asks before it does something that cannot be undone or loses something; without it takes the answer it recommends.</summary>
    public bool DisplayAlerts
    {
        get => displayAlerts;
        set => Set(ref displayAlerts, value, nameof(DisplayAlerts));
    }

    bool displayAlerts = true;

    /// <summary>Whether procedures of events are called.</summary>
    public bool EnableEvents
    {
        get => enableEvents;
        set
        {
            // What was put off while nobody could tell is done before anybody can.
            if (value && !enableEvents)
                SettleAll();
            Set(ref enableEvents, value, nameof(EnableEvents));
        }
    }

    bool enableEvents = true;

    /// <summary>What a macro wrote into the status bar; null where Excel writes there itself.</summary>
    public string? StatusBar
    {
        get => statusBar;
        set => Set(ref statusBar, value, nameof(StatusBar));
    }

    string? statusBar;

    /// <summary>The mouse pointer a macro wants, by the number of Excel's constants: -4143 for the one that depends on the place (xlDefault), 2 for the hourglass (xlWait).</summary>
    public int Cursor
    {
        get => cursor;
        set => Set(ref cursor, value, nameof(Cursor));
    }

    int cursor = -4143;

    /// <summary>Whether the user may work with the sheets while macros run; what a macro sets to False it sets to True again itself.</summary>
    public bool Interactive
    {
        get => interactive;
        set => Set(ref interactive, value, nameof(Interactive));
    }

    bool interactive = true;

    /// <summary>When formulas are calculated, by the number of Excel's constants: -4105 after each change, 2 the same but for data tables, -4135 only when a macro or the user wants it.</summary>
    internal int Calculation { get; private set; } = Automatically;

    const int Automatically = -4105, ExceptTables = 2, Manually = -4135;

    /// <summary>Whether formulas are calculated after each change.</summary>
    internal bool CalculatesItself => Calculation != Manually;

    /// <summary>Sets when formulas are calculated. What was left is done when it is no longer up to the user, with its events (measured); a number Excel does not know means manually (measured).</summary>
    internal async ValueTask SetCalculationAsync(int mode)
    {
        mode = mode is Automatically or ExceptTables ? mode : Manually;
        if (mode == Calculation)
            return;
        if (mode == Manually)
            SettleAll();
        var before = CalculatesItself;
        Calculation = mode;
        // All workbooks have the mode, and save it: they ask to be saved for it (measured).
        foreach (var known in opened)
        {
            known.Book.CalculationMode = ModeOf(mode);
            known.Book.Saved = false;
        }
        Host.SettingChanged(this, "Calculation");
        if (!before && CalculatesItself)
            await CalculateAsync();
    }

    /// <summary>
    /// The name of the user, which macros read and change (Application.UserName), and which notes and shared workbooks are signed with. It is the program's to give: the engine does not take it from the machine.
    /// </summary>
    public string UserName
    {
        get => userName;
        set => Set(ref userName, value, nameof(UserName));
    }

    string userName = "User";

    void Set<T>(ref T place, T value, string name)
    {
        if (EqualityComparer<T>.Default.Equals(place, value))
            return;
        place = value;
        Host.SettingChanged(this, name);
    }
}
