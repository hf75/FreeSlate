namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// The two binary formats of workbooks. Their formulas are the same tokens in reverse Polish order; what differs is
/// how wide rows and columns are, which functions have numbers, and what the older one has no token for.
/// </summary>
enum TokenFormat : byte
{
    /// <summary>.xlsb ([MS-XLSB] 2.5.98): 1,048,576 rows and 16,384 columns, tables, the functions of Excel 2007 by number.</summary>
    Xlsb,

    /// <summary>.xls, BIFF8 ([MS-XLS] 2.5.198): 65,536 rows and 256 columns; tables become their cells, newer functions names.</summary>
    Xls,
}

/// <summary>Where a formula stands: how its relative references are kept and what the places in it take depend on it.</summary>
enum TokenPlace : byte
{
    /// <summary>A cell's own formula: every value it takes is one value, a range is cut to the cell beside the formula.</summary>
    Cell,

    /// <summary>An array formula, a dynamic one too: ranges stay whole.</summary>
    Array,

    /// <summary>A formula several cells share: as in a cell, relative references kept as distances from the cell that uses it.</summary>
    Shared,

    /// <summary>A defined name: worked on as an array formula and able to give references; relative references kept as distances from A1.</summary>
    Name,

    /// <summary>A rule of a conditional format: one value in the end, arrays inside; distances from the range's first cell.</summary>
    Rule,

    /// <summary>
    /// A value of a color scale, a data bar or an icon set: as in a rule. .xls names the sheet with every cell there, and
    /// has no relative ones.
    /// </summary>
    Value,

    /// <summary>
    /// A bound or condition of a validation: as in a cell; distances from the range's first cell. The formulas Excel
    /// makes itself for rules about dates are written so too.
    /// </summary>
    Validation,

    /// <summary>The source of a validation's list, which gives a reference; distances from the range's first cell.</summary>
    List,

    /// <summary>What an object or a chart takes from cells: a reference, or several joined; relative references as they are.</summary>
    Object,

    /// <summary>The formula of a calculated field or item of a pivot table: as in a cell, but its names are fields and items, which follow it.</summary>
    Pivot,
}

/// <summary>
/// What formulas name by numbers of the file that holds them: sheets, names, other workbooks, the former add-in's
/// functions, tables. The writer of a file gives the numbers and adds to its tables what a formula is the first to
/// name; the tokens stay as they are whatever comes later.
/// </summary>
abstract class TokenTables
{
    /// <summary>The place of a sheet of this workbook in the file's table of sheets (Xti), as both ends of a range.</summary>
    public abstract int Sheet(Worksheet sheet);

    /// <summary>The place of the sheet the formula stands on in the table of sheets.</summary>
    public abstract int OwnSheet { get; }

    /// <summary>The place that stands for a sheet that is not there any more.</summary>
    public abstract int LostSheet { get; }

    /// <summary>
    /// The place of the sheets a prefix names, of this workbook or another ([1]Sheet1); -1 where this workbook has no
    /// such sheet. What another workbook lacks is added to what the file keeps of it, as Excel does.
    /// </summary>
    public abstract int Sheets(SheetPrefix prefix);

    /// <summary>
    /// The number of a name, from one, as the formula's sheet sees it: its own before the workbook's. A name nothing
    /// defines is added without a formula, as Excel does; so are the functions newer than the format (_xlfn.CONCAT)
    /// and the parameters of LET and LAMBDA (_xlpm.x), marked as what they are.
    /// </summary>
    /// <param name="called">Whether the name is called as a function.</param>
    public abstract int Name(string name, bool called);

    /// <summary>
    /// A name written with its sheet or workbook (Sheet2!Rate, [1]!Rate): the place in the table of sheets of the
    /// workbook it belongs to and its number among that one's names, added where it is not there.
    /// </summary>
    public abstract (int Sheets, int Name) Name(SheetPrefix prefix, string name, bool called);

    /// <summary>A function of the former Analysis ToolPak (EDATE), which .xls files call by the name of an add-in.</summary>
    public abstract (int Sheets, int Name) AddIn(string function);

    /// <summary>A table by its name, or the one around the formula's cell for null; null where there is none.</summary>
    public abstract Table? Table(string? name, int row, int column);

    /// <summary>The number a table has in the file.</summary>
    public abstract uint Number(Table table);

    /// <summary>Whether a part of a cell's formula may give several values as it is written: what an at sign before it cuts to one (see Evaluator.Cuts).</summary>
    public abstract bool Several(Node part, int row, int column);

    /// <summary>Whether a name of the workbook holds a LAMBDA, so that it can be called.</summary>
    public abstract bool MakesFunction(string name);

    /// <summary>Whether the formulas belong to the history of a shared workbook, which know no more of what they cover than they say.</summary>
    public virtual bool Logged => false;

    /// <summary>
    /// What a formula in the history of a shared workbook says behind its tokens for each of them that names sheets or
    /// a name: the sheets by their identifiers, the name in words, as the tables the tokens count in are others with
    /// every save. Null for formulas elsewhere, which say nothing there; nothing at all where a history cannot say it.
    /// </summary>
    /// <param name="sheets">The place in the table of sheets; -1 for a name that stands alone.</param>
    /// <param name="name">The number of the name; 0 for cells.</param>
    public virtual byte[]? Told(int sheets, int name) => null;
}
