using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Sharing;

/// <summary>What was done in a change that a shared workbook keeps.</summary>
public enum TrackedChangeKind
{
    /// <summary>A cell got another value or formula.</summary>
    Cell,
    RowsInserted,
    RowsDeleted,
    ColumnsInserted,
    ColumnsDeleted,

    /// <summary>Cells were cut and put in elsewhere.</summary>
    CellsMoved,
    SheetAdded,
    SheetRenamed,

    /// <summary>A defined name was made, changed or deleted.</summary>
    Name,

    /// <summary>Cells got another format. Excel keeps these, and does not list them.</summary>
    Format,

    /// <summary>A note was put to a cell or taken from it. Excel keeps these, and does not list them.</summary>
    Note,
}

/// <summary>What a change did to another one.</summary>
public enum TrackedChangeOutcome
{
    /// <summary>Nothing: it was made by itself.</summary>
    None,

    /// <summary>It takes back another change that was rejected.</summary>
    Undoing,

    /// <summary>Two people had changed the same cells, and this change was kept instead of the other one.</summary>
    Won,
}

/// <summary>What a cell held before a change or after it: a value or a formula, as the workbook's language writes formulas.</summary>
public readonly record struct TrackedContent(CellValue Value, string? Formula)
{
    /// <summary>The runs of a text that has several fonts.</summary>
    public RichText? Rich { get; init; }

    /// <summary>Whether the cell held nothing.</summary>
    public bool IsEmpty => Formula == null && Value.Kind == ValueKind.Empty;
}

/// <summary>
/// One change of those a shared workbook keeps, as Excel lists them (Review &gt; Track Changes &gt; Highlight Changes, "List
/// changes on a new sheet"): places and formulas are given as they are now, after what was put in, taken out and moved
/// since (measured: a change of B1 is one of C1 once a column went in before it, and =A5*3 is =A6*3).
/// </summary>
public sealed record TrackedChange
{
    /// <summary>The number of the change ("Action Number"); 0 for a kind Excel does not list.</summary>
    public required int Number { get; init; }

    /// <summary>When the change was saved, by the clock of the machine that saved it, and by whom.</summary>
    public required DateTime Time { get; init; }
    public required string Who { get; init; }

    public required TrackedChangeKind Kind { get; init; }

    /// <summary>What was done, in Excel's words ("Cell Change").</summary>
    public required string Change { get; init; }

    /// <summary>The sheet; null where the workbook has it no longer, and for a name of the workbook.</summary>
    public Worksheet? Sheet { get; init; }

    /// <summary>The names the list gives for the sheet: two where cells were moved from one to another ("Data, More"), none for a name of the workbook, where Excel gives the file's.</summary>
    public string SheetNames { get; init; } = "";

    /// <summary>The cells, where they are now; for cells that were moved, where they went. None where they are gone, or for a change of no cells.</summary>
    public IReadOnlyList<RangeRef> Ranges { get; init; } = [];

    /// <summary>Where moved cells came from.</summary>
    public RangeRef? From { get; init; }
    public Worksheet? FromSheet { get; init; }

    /// <summary>What Excel writes for the place: "A1", "3:3", "A9:A10, F9:F10", a defined name.</summary>
    public string Place { get; init; } = "";

    /// <summary>What a cell held before and after.</summary>
    public TrackedContent OldContent { get; init; }
    public TrackedContent NewContent { get; init; }

    /// <summary>What Excel lists as the old and the new value: values as a cell shows them without a format, formulas, "&lt;blank&gt;" for nothing, the names of a sheet that was renamed.</summary>
    public string Old { get; init; } = "";
    public string New { get; init; } = "";

    /// <summary>What the change did to another one, and Excel's word for it ("Action Type"): "Won", "Undo", or nothing.</summary>
    public TrackedChangeOutcome Outcome { get; init; }
    public string Result { get; init; } = "";

    /// <summary>The numbers of the changes this one takes back or won against ("Losing Action").</summary>
    public IReadOnlyList<int> Losing { get; init; } = [];

    /// <summary>Whether the change was accepted or rejected already.</summary>
    public bool Reviewed { get; init; }
}

/// <summary>A user who has a shared workbook open.</summary>
/// <param name="Name">The user's name.</param>
/// <param name="Since">When they opened it, by the clock of their machine.</param>
public sealed record SharedUser(string Name, DateTime Since)
{
    /// <summary>The number Excel gave the session: a user may have the workbook open twice.</summary>
    internal string Id { get; init; } = "";
}

/// <summary>Which tracked changes are meant: the When, Who and Where of Excel's Highlight Changes. Empty, all of them are.</summary>
public sealed record TrackedChangeFilter
{
    /// <summary>Only changes saved at this time or later.</summary>
    public DateTime? Since { get; init; }

    /// <summary>Only changes saved after the last time this user saved the workbook ("Since I last saved").</summary>
    public string? SinceSaveOf { get; init; }

    /// <summary>
    /// Only changes that were neither accepted nor rejected yet ("Not yet reviewed"). Excel leaves accepted ones out of its list only until
    /// the workbook is closed (measured); it does not ask about them again, and nor does the engine.
    /// </summary>
    public bool NotReviewed { get; init; }

    /// <summary>Only the changes of this user.</summary>
    public string? Who { get; init; }

    /// <summary>Not the changes of this user ("Everyone but Me").</summary>
    public string? But { get; init; }

    /// <summary>Only changes that touch these cells of a sheet, by where they are now; the whole sheet where no cells are given.</summary>
    public Worksheet? Sheet { get; init; }
    public IReadOnlyList<RangeRef> Ranges { get; init; } = [];
}
