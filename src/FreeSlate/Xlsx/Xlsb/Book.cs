namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// What the formulas of a binary workbook name by number ([MS-XLSB] 2.2.2, 2.2.7): its sheets in their order, the
/// supporting links and the sheet ranges (XTI) a 3-D reference points into, the defined names, the tables by their
/// numbers. Read from the workbook part and its tables and external links before any formula is turned into text;
/// gathered from the formulas' texts when a workbook is written.
/// </summary>
sealed class Book
{
    public readonly List<string> Sheets = [];

    /// <summary>The identifiers of the sheets, which stay with them wherever they stand.</summary>
    public readonly List<int> SheetIds = [];

    /// <summary>The relationships of the sheets' parts, in the order of the sheets.</summary>
    public readonly List<string?> SheetRelationships = [];

    public readonly List<SupportingLink> Links = [];

    public readonly List<Xti> Xtis = [];

    /// <summary>The defined names in the order of their records (PtgName counts them from one).</summary>
    public readonly List<DefinedName> Names = [];

    /// <summary>The tables by their numbers (idList).</summary>
    public readonly Dictionary<uint, TableShape> Tables = [];

    /// <summary>The sheet a formula being read stands on (a name's scope, a cell's sheet), -1 for none.</summary>
    public int Sheet = -1;

    /// <summary>Whether the formula being read stands on a macro sheet, where IF takes the parameters of the macro language.</summary>
    public bool MacroSheet;

    /// <summary>Whether the formulas being read belong to the history of a shared workbook: they say behind their tokens which sheets and names these mean.</summary>
    public bool Logged;

    /// <summary>Whether the workbook counts its days from 1904.</summary>
    public bool Date1904;

    /// <summary>What the numbers of names in a pivot cache's formula stand for, while one is read.</summary>
    public List<string>? Named;

    /// <summary>The number of the first table whose name is this, ignoring case; null where none is.</summary>
    public uint? Table(string name)
    {
        foreach (var (id, table) in Tables)
            if (string.Equals(table.Name, name, StringComparison.OrdinalIgnoreCase))
                return id;
        return null;
    }
}

enum LinkKind
{
    /// <summary>BrtSupSelf: the workbook itself.</summary>
    Self,

    /// <summary>BrtSupSame: the sheet the formula stands on.</summary>
    Same,

    /// <summary>BrtSupAddin: the functions of add-ins, by name.</summary>
    Addin,

    /// <summary>BrtSupBookSrc: an external workbook, or a DDE or OLE source, in a part of its own.</summary>
    External,
}

/// <summary>A supporting link: where 3-D references and names of other workbooks point.</summary>
sealed class SupportingLink(LinkKind kind)
{
    public readonly LinkKind Kind = kind;

    /// <summary>An external link's place among the workbook's external references, counted from one ([1]Sheet1!A1).</summary>
    public int Number;

    /// <summary>The relationship to an external link's part.</summary>
    public string? RelId;

    /// <summary>An external workbook's sheets, by their place (Xti counts them).</summary>
    public readonly List<string> Sheets = [];

    /// <summary>An external workbook's defined names, or the add-in functions, in their order (PtgNameX counts them from one).</summary>
    public readonly List<ExternalName> Names = [];
}

/// <summary>A name of another workbook: its text, and the sheet it belongs to (-1: the workbook).</summary>
readonly record struct ExternalName(string Name, int Sheet);

/// <summary>A range of sheets of a supporting link: -2 for the workbook as a whole, -1 for a sheet that is gone.</summary>
readonly record struct Xti(int Link, int First, int Last);

/// <summary>A defined name: its text, the sheet it belongs to (-1: the workbook), whether it stands for a function of a newer Excel.</summary>
sealed record DefinedName(string Name, int Scope, bool Future);

/// <summary>A table as formulas name it: its name and its columns' names.</summary>
sealed record TableShape(string Name, string[] Columns);
