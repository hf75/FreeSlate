using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

/// <summary>What a sheet of a workbook is.</summary>
public enum SheetKind
{
    /// <summary>A grid of cells.</summary>
    Worksheet,
    /// <summary>A chart on a sheet of its own.</summary>
    Chart,
    /// <summary>A dialog sheet of Excel 5.</summary>
    Dialog,
    /// <summary>A sheet of Excel 4 macros: a grid of cells whose formulas are commands.</summary>
    Macro,
}

/// <summary>Whether a sheet shows among the workbook's tabs.</summary>
public enum SheetVisibility
{
    Visible,
    /// <summary>Hidden; the user can show it again.</summary>
    Hidden,
    /// <summary>Hidden, and not offered for showing: only a program brings it back.</summary>
    VeryHidden,
}

/// <summary>A child of a sheet part's root other than its cells: its name (empty for elements of other namespaces) and its markup.</summary>
sealed class SheetSection(string name, string? markup)
{
    public string Name = name;
    public string? Markup = markup;
}

/// <summary>
/// A sheet of a workbook: its name, its kind, and for worksheets (and macro sheets) the cells of its grid: values and
/// formulas by row and column, both counted from zero (cell B3 is row 2, column 1), or by the cell's name.
/// A sheet is read from the file when it is first asked for something; a sheet nobody changes is saved as the bytes
/// it was.
/// </summary>
public sealed partial class Worksheet
{
    internal Worksheet(Workbook book, string name, SheetKind kind, SheetVisibility visibility, string? part)
    {
        Workbook = book;
        Name = name;
        Kind = kind;
        this.visibility = visibility;
        Part = part;
        Cells = new CellStore(this);
    }

    /// <summary>What the shapes in a chart stand on: a sheet of its own kind that is not among those of the workbook (see <see cref="Shapes.ChartCanvas"/>).</summary>
    internal Worksheet(Shapes.ChartCanvas canvas) : this(canvas.Chart.Sheet.Workbook, "", SheetKind.Chart, SheetVisibility.VeryHidden, canvas.Chart.ChartPart) => (Canvas, loaded) = (canvas, true);

    /// <summary>The chart whose shapes stand on this sheet; null for a sheet of the workbook.</summary>
    internal Shapes.ChartCanvas? Canvas { get; }

    /// <summary>The sheet itself; for what the shapes in a chart stand on the sheet the chart is on.</summary>
    internal Worksheet Ground => Canvas?.Chart.Sheet ?? this;

    public Workbook Workbook { get; }
    public string Name { get; internal set; }
    public SheetKind Kind { get; }

    /// <summary>The sheet's place among the workbook's sheets, counted from zero.</summary>
    public int Index => Workbook.IndexOf(this);

    /// <summary>The part the sheet is read from; null for a sheet whose part the file does not have.</summary>
    internal string? Part { get; }

    /// <summary>Whether the sheet has a grid of cells.</summary>
    public bool HasCells => Kind is SheetKind.Worksheet or SheetKind.Macro;

    /// <summary>Whether a window shows the sheet as columns and rows: also a dialog sheet, whose cells hold nothing and are the grid its controls stand on.</summary>
    internal bool HasGrid => HasCells || Kind == SheetKind.Dialog;

    // What the part says, read by Load.
    internal readonly CellStore Cells;
    internal readonly List<SheetSection> Sections = [];
    internal readonly CellMap<CellExtra> Extras = new();
    internal readonly CellMap<ArrayFormula> Arrays = new();
    internal readonly CellMap<DataTable> DataTables = new();
    internal string MainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    internal string RootName = "worksheet";
    internal string RootStart = "";
    internal string? DescentPrefix;
    bool loaded;

    /// <summary>Whether the sheet says something else than its part: saving writes the part anew.</summary>
    internal bool Changed { get; set; }

    /// <summary>Reads the sheet's part where that is still to do.</summary>
    internal void Load()
    {
        if (loaded)
            return;
        loaded = true;
        if (HasGrid && Part != null)
        {
            SheetReader.Read(this, Workbook.Package.ReadBytes(Part), Workbook.Strings, Workbook.Date1904);
            Fitting.Opened(this);
        }
        Cells.HidesNew = Sections.Find(s => s.Name == "sheetFormatPr")?.Markup is { } markup && markup.Contains("zeroHeight", StringComparison.Ordinal)
            && SheetSections.Flag(SheetMarkup.Parse(markup), "zeroHeight", false);
        Workbook.Loaded(this);
    }

    internal bool IsLoaded => loaded;

    /// <summary>Marks the sheet as changed, so that saving writes it from what it holds.</summary>
    internal void Touch()
    {
        Load();
        Changed = true;
        ValuesChanged();
        Workbook.Revision++;
    }

    /// <summary>A cell was given another content from outside the calculation: formulas that read it are to be calculated anew.</summary>
    void Edited()
    {
        if (!HasCells)
            throw new InvalidOperationException($"{Name} is no sheet of cells.");
        Load();
        Hold();
        Touch();
        Workbook.Touched();
    }

    /// <summary>A section's markup as it is to be written.</summary>
    internal string Markup(SheetSection section) =>
        section.Markup == null ? "" : Crossed && section.Name == "mergeCells" ? Editing.CrossedMerges.Joined(section.Markup) : section.Markup;

    /// <summary>Whether merged ranges of the sheet share cells, as other programs of OpenDocument have them: they become one where it is saved for Excel.</summary>
    internal bool Crossed { get; set; }

    /// <summary>
    /// The rectangle around the cells that hold something or have a format of their own and the rows the sheet has
    /// (those with a height or format of their own, and those the file lists); null for a sheet without any.
    /// </summary>
    public RangeRef? UsedRange
    {
        get
        {
            Load();
            return Cells.Bounds();
        }
    }

    /// <summary>The number of cells that hold something or have a format of their own.</summary>
    public long CellCount
    {
        get
        {
            Load();
            return Cells.Count();
        }
    }

    /// <summary>A cell's value; an empty value for a cell the sheet does not have. Setting a value takes the cell's formula away.</summary>
    public CellValue this[int row, int column]
    {
        get
        {
            Load();
            ref readonly var cell = ref Cells.Find(row, column);
            return Unsafe.IsNullRef(in cell) ? CellValue.Empty : cell.Value;
        }
        set => SetValue(row, column, value);
    }

    /// <summary>A cell's value by the cell's name, "B3".</summary>
    public CellValue this[string cell]
    {
        get
        {
            var place = CellRef.Parse(cell);
            return this[place.Row, place.Column];
        }
        set
        {
            var place = CellRef.Parse(cell);
            SetValue(place.Row, place.Column, value);
        }
    }

    public CellValue this[CellRef cell]
    {
        get => this[cell.Row, cell.Column];
        set => SetValue(cell.Row, cell.Column, value);
    }

    /// <summary>
    /// A cell's formula as the file writes it, with the equals sign in front ("=SUM(A1:A3)": functions by their English
    /// names, arguments separated by commas); null for a cell without one. In the style R1C1 it is the same formula
    /// with its cells named by numbers, as Excel's FormulaR1C1 gives it ("=SUM(R[-3]C:R[-1]C)").
    /// </summary>
    public string? Formula(int row, int column, ReferenceStyle style = ReferenceStyle.A1)
    {
        Load();
        ref readonly var cell = ref Cells.Find(row, column);
        if (!Unsafe.IsNullRef(in cell) && cell.Formula is { } formula)
            return "=" + (style == ReferenceStyle.A1 && formula.Row == row && formula.Column == column ? formula.Text : FormulaText.At(formula, row, column, style));
        // A cell of an array formula's range reads as the formula itself; a cell of a data table as the table.
        if (Filling(row, column) is not var (first, array, table))
            return null;
        if (table != null)
            return "=" + table.In(Culture.EnUS, style);
        if (array is not { Dynamic: false })
            return null;
        ref readonly var anchor = ref Cells.Find(first.Row, first.Column);
        return !Unsafe.IsNullRef(in anchor) && anchor.Formula is { } whole ? "=" + FormulaText.At(whole, first.Row, first.Column, style) : null;
    }

    /// <inheritdoc cref="Formula(int, int, ReferenceStyle)"/>
    public string? Formula(string cell, ReferenceStyle style = ReferenceStyle.A1)
    {
        var place = CellRef.Parse(cell);
        return Formula(place.Row, place.Column, style);
    }

    /// <summary>
    /// A cell's formula as Excel shows it to a user of the workbook's language, with the equals sign in front: in
    /// German "=SUMME(A1:A3;B1)" for the file's "=SUM(A1:A3,B1)" (functions by their names there, the culture's
    /// separators and decimal sign, none of the prefixes files give newer functions). Null for a cell without one.
    /// </summary>
    /// <param name="style">How cells are named: as the workbook shows them (<see cref="Workbook.ReferenceStyle"/>) where it is left out; by numbers "=SUMME(Z(-3)S:Z(-1)S;Z1S2)" in German.</param>
    /// <param name="culture">Another language than the workbook's: <see cref="Culture.EnUS"/> gives what Excel's Formula2 and Formula2R1C1 do.</param>
    public string? FormulaLocal(int row, int column, ReferenceStyle? style = null, Culture? culture = null) =>
        Shown(row, column, culture ?? Workbook.Culture, braces: false, style ?? Workbook.ReferenceStyle);

    /// <inheritdoc cref="FormulaLocal(int, int, ReferenceStyle?, Culture?)"/>
    public string? FormulaLocal(string cell, ReferenceStyle? style = null, Culture? culture = null)
    {
        var place = CellRef.Parse(cell);
        return FormulaLocal(place.Row, place.Column, style, culture);
    }

    /// <summary>
    /// A cell's formula as a culture shows it; with braces, an array formula entered for a range stands between
    /// them in each of the range's cells ("{=A1:B2*2}"), as the formula bar and FORMULATEXT have it.
    /// </summary>
    /// <param name="signs">Whether an at sign stands where a formula of the older kind takes one value of several: Excel's Formula leaves it out, Formula2 has it.</param>
    internal string? Shown(int row, int column, Culture culture, bool braces, ReferenceStyle style = ReferenceStyle.A1, bool signs = true)
    {
        Load();
        string? text = null;
        var entered = false;
        ref readonly var cell = ref Cells.Find(row, column);
        if (!Unsafe.IsNullRef(in cell) && cell.Formula is { } formula)
        {
            // A plain formula takes one value where there may be several, and Excel shows where: =@A1:A3. Not so on a macro sheet (=RETURN(A1), =ECHO(FALSE)).
            text = Show(formula, row, column, plain: signs && (cell.Flags & CellFlags.ArrayAnchor) == 0 && Kind != SheetKind.Macro);
            entered = (cell.Flags & CellFlags.ArrayAnchor) != 0 && Arrays.TryGetValue(Grid.Key(row, column), out var own) && !own.Dynamic;
        }
        else if (Filling(row, column) is var (first, array, table))
        {
            if (table != null)
                (text, entered) = (table.In(culture, style), true);
            else if (array is { Dynamic: false })
            {
                ref readonly var anchor = ref Cells.Find(first.Row, first.Column);
                if (!Unsafe.IsNullRef(in anchor) && anchor.Formula is { } whole)
                    (text, entered) = (Show(whole, first.Row, first.Column, plain: false), true);
            }
        }
        if (text == null)
            return null;
        return braces && entered ? "{=" + text + "}" : "=" + text;

        string Show(Formula formula, int r, int c, bool plain)
        {
            if (FormulaText.Parts(formula) is not { } parts)
                return FormulaText.At(formula, r, c);
            if (WorkbookPython.CallOf(this, r, c, formula) is { } python)
                return Workbook.Python.AsFormula(python, culture);
            if (Workbook.Tables.At(this, r, c) is { } own)
                parts = new OwnTableNames(own.Name).Of(parts);
            if (formula.Text.Contains('['))
                parts = Workbook.WithPaths(parts);
            if (Kind == SheetKind.Macro)
                parts = Languages.MacroNames.Shown(parts, culture);
            return FormulaWriter.Show(parts, r, c, culture, plain ? Workbook.Calculator.Cuts(parts, this, r, c) : null, style == ReferenceStyle.R1C1);
        }
    }

    /// <summary>
    /// Whether a cell has a formula: one of its own, an array formula entered for a range the cell is part of, or a
    /// data table's. A cell a dynamic array spills into has none (see <see cref="ArrayRange"/>).
    /// </summary>
    public bool HasFormula(int row, int column)
    {
        Load();
        ref readonly var cell = ref Cells.Find(row, column);
        if (!Unsafe.IsNullRef(in cell) && cell.HasFormula)
            return true;
        return Filling(row, column) is var (_, array, _) && array is not { Dynamic: true };
    }

    /// <summary>
    /// The range of the array formula a cell belongs to: the formula stands in the range's first cell and gives every
    /// cell of the range its value. Null for a cell that belongs to none.
    /// </summary>
    public RangeRef? ArrayRange(int row, int column) => Filling(row, column) is var (_, array, _) ? array?.Range : null;

    /// <summary>Whether the array formula a cell belongs to is a dynamic array: one that fills as many cells as its result has.</summary>
    public bool IsDynamicArray(int row, int column) => Filling(row, column) is var (_, array, _) && array is { Dynamic: true };

    /// <summary>
    /// What fills a cell from elsewhere or from the cell itself as the first of a range: the array formula or the data
    /// table whose range the cell lies in, with the range's first cell. Null for a cell on its own.
    /// </summary>
    internal (CellRef First, ArrayFormula? Array, DataTable? Table)? Filling(int row, int column)
    {
        Load();
        if (Arrays.Count + DataTables.Count == 0)
            return null;
        ref readonly var cell = ref Cells.Find(row, column);
        if (!Unsafe.IsNullRef(in cell))
        {
            if ((cell.Flags & (CellFlags.ArrayAnchor | CellFlags.TableAnchor | CellFlags.ArrayPart)) == 0)
                return null;
            var key = Grid.Key(row, column);
            if ((cell.Flags & CellFlags.ArrayAnchor) != 0 && Arrays.TryGetValue(key, out var own))
                return (new CellRef(row, column), own, null);
            if ((cell.Flags & CellFlags.TableAnchor) != 0 && DataTables.TryGetValue(key, out var ownTable))
                return (new CellRef(row, column), null, ownTable);
        }
        foreach (var (key, array) in Arrays)
        {
            if (array.Range.Contains(row, column))
                return (Grid.Cell(key), array, null);
        }
        foreach (var (key, table) in DataTables)
        {
            if (table.Range.Contains(row, column))
                return (Grid.Cell(key), null, table);
        }
        return null;
    }

    /// <summary>After reading: the cells an array formula or a data table fills are marked as filled from elsewhere.</summary>
    internal void MarkFilled()
    {
        foreach (var (key, array) in Arrays)
            Mark(array.Range, key);
        foreach (var (key, table) in DataTables)
            Mark(table.Range, key);

        void Mark(RangeRef range, long first)
        {
            if (range.Row == range.LastRow && range.Column == range.LastColumn)
                return;
            for (var r = range.Row; r <= Math.Min(range.LastRow, Cells.RowCount - 1); r++)
            {
                if (Cells.Edit(r) is not { } row)
                    continue;
                var at = row.Find(range.Column);
                for (var i = at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
                {
                    // A file may have a formula of its own in the middle of an array's range.
                    if (Grid.Key(r, row.Cells[i].Column) != first && !row.Cells[i].HasFormula)
                        row.Cells[i].Flags |= CellFlags.ArrayPart;
                }
            }
        }
    }

    /// <summary>A text value with its formatted runs, for cells that hold such a text; null for others.</summary>
    public RichText? RichText(int row, int column)
    {
        Load();
        ref readonly var cell = ref Cells.Find(row, column);
        return Unsafe.IsNullRef(in cell) ? null : cell.TextItem as RichText;
    }

    /// <summary>The index of a cell's format among the workbook's cell formats; 0, the default format, for a cell the sheet does not have.</summary>
    public int StyleIndex(int row, int column)
    {
        Load();
        ref readonly var cell = ref Cells.Find(row, column);
        return Unsafe.IsNullRef(in cell) ? 0 : cell.Style;
    }

    /// <summary>
    /// Refuses to change cells of an array formula entered for a range, or of a data table, alone, as Excel does: such a
    /// range changes as a whole, or with its first cell, whose new content ends it.
    /// </summary>
    void CheckTied(RangeRef range)
    {
        Load();
        if (Arrays.Count == 0 && DataTables.Count == 0)
            return;
        foreach (var array in Arrays.Values)
        {
            if (!array.Dynamic && array.Range.Intersects(range) && !range.Contains(array.Range.Row, array.Range.Column))
                throw new InvalidOperationException(Refusals.Array);
        }
        foreach (var table in DataTables.Values)
        {
            if (table.Range.Intersects(range) && !range.Contains(table.Range.Row, table.Range.Column))
                throw new InvalidOperationException(Refusals.DataTable);
        }
    }

    /// <summary>
    /// Gives a cell a value in place of what it held; an empty value empties the cell and leaves it its format. As in
    /// Excel a text ends after 32,767 characters, and a number that is none (NaN, infinite) becomes #NUM!. Refused
    /// for a cell in the middle of an array formula entered for a range, or of a data table.
    /// </summary>
    public void SetValue(int row, int column, CellValue value)
    {
        PutValue(row, column, value);
        TableEditor.Written(this, row, column);
    }

    /// <summary>Gives a cell a value and leaves the tables alone, whose headers and totals say what their cells hold.</summary>
    internal void PutValue(int row, int column, CellValue value)
    {
        Check(row, column);
        CheckTied(new RangeRef(row, column, row, column));
        Edited();
        if (value.IsEmpty)
        {
            ref var existing = ref Cells.Edit(row, column);
            if (Unsafe.IsNullRef(in existing))
                return;
            Unlink(ref existing, row, column);
            if (existing.Style == 0)
            {
                // The last cell of a row that is given nothing itself takes the row with it.
                Cells.Remove(row, column);
                Refit(row, row);
                if (Cells.Row(row) is { IsBlank: true })
                    Cells.Drop(row);
            }
            else
            {
                (existing.Kind, existing.Number, existing.Item) = (ValueKind.Empty, 0, null);
                Refit(row, row);
            }
            return;
        }
        ref var cell = ref Formatted(row, column);
        Unlink(ref cell, row, column);
        cell.SetValue(value);
        Round(row, column);
        Refit(row, row);
    }

    /// <summary>
    /// Gives a cell a formula, written as the file writes it (English names, commas between arguments), with or without
    /// the equals sign in front; the prefixes files give newer functions (_xlfn.) may be left out. The cell keeps the
    /// value it has until the workbook is calculated. In the style R1C1 the formula names cells by numbers
    /// ("=R[-1]C*2", Excel's FormulaR1C1); one in A1 that names cells so is read so too, as Excel reads it. A text in A1
    /// that is no formula is kept as it is written, as one of a file is, and calculates to nothing;
    /// <see cref="SetFormulaLocal(int, int, string, ReferenceStyle?, Culture?)"/> refuses it, in English too, as Excel does.
    /// </summary>
    /// <exception cref="FormatException">The formula names cells by numbers and cannot be read, or has more than 8,192 characters.</exception>
    public void SetFormula(int row, int column, string formula, ReferenceStyle style = ReferenceStyle.A1)
    {
        PutFormula(row, column, formula, style);
        TableEditor.Written(this, row, column);
    }

    /// <summary>Gives a cell a formula and leaves the tables alone, whose totals say what their cells hold.</summary>
    /// <param name="style">How the formula names cells, as a program writes it; null for one read before, in the file's own notation.</param>
    internal void PutFormula(int row, int column, string formula, ReferenceStyle? style = ReferenceStyle.A1)
    {
        ArgumentNullException.ThrowIfNull(formula);
        Check(row, column);
        var text = formula.StartsWith('=') ? formula[1..] : formula;
        if (text.Length == 0)
            throw new ArgumentException("The formula is empty.", nameof(formula));
        if (style is { } given)
            text = Notation.Read(text, row, column, given, name => Workbook.Names.Find(name, this) != null);
        text = Workbook.Completed(text, this, row, column);
        if (text.Length > Openable.LongestFormula)
            throw new FormatException("A formula has no more than 8,192 characters, the equals sign among them.");
        CheckTied(new RangeRef(row, column, row, column));
        Edited();
        ref var cell = ref Formatted(row, column);
        Unlink(ref cell, row, column);
        // What the cell held is no result of the formula's: it has none until the workbook calculates.
        cell.SetValue(CellValue.Empty);
        cell.SetFormula(new Formula(text, row, column));
        // Excel marks a formula it calculates every time in the file (ca, measured).
        if (Volatility.Calls(text, row, column, Workbook))
            cell.Flags |= CellFlags.Always;
        else
            cell.Flags &= ~CellFlags.Always;
        Workbook.FormulasChanged = true;
        Refit(row, row);
    }

    /// <inheritdoc cref="SetFormula(int, int, string, ReferenceStyle)"/>
    public void SetFormula(string cell, string formula, ReferenceStyle style = ReferenceStyle.A1)
    {
        var place = CellRef.Parse(cell);
        SetFormula(place.Row, place.Column, formula, style);
    }

    /// <summary>Takes from a cell what ties it to others before it gets a new content: its formula, an array or a data table it begins.</summary>
    void Unlink(ref Cell cell, int row, int column)
    {
        if (Ignoring.Count > 0)
            Checking.IgnoredErrors.Renewed(this, new RangeRef(row, column, row, column));
        if ((cell.Flags & (CellFlags.Formula | CellFlags.ArrayAnchor | CellFlags.TableAnchor)) != 0)
            Workbook.FormulasChanged = true;
        if ((cell.Flags & CellFlags.ArrayAnchor) != 0 && Arrays.Remove(Grid.Key(row, column), out var filling))
            ClearFilled(filling.Range, row, column);
        if ((cell.Flags & CellFlags.TableAnchor) != 0 && DataTables.Remove(Grid.Key(row, column), out var table))
            ClearFilled(table.Range, row, column);
        if ((cell.Flags & CellFlags.Extra) != 0 && Extras.TryGetValue(Grid.Key(row, column), out var extra))
        {
            // A new content is no rich value and no dynamic array any more.
            var rest = extra with { CellMetadata = 0, ValueMetadata = 0, AssignsName = false };
            if (rest.IsEmpty)
            {
                Extras.Remove(Grid.Key(row, column));
                cell.Flags &= ~CellFlags.Extra;
            }
            else
                Extras[Grid.Key(row, column)] = rest;
        }
        cell.SetFormula(null);
        cell.Flags &= ~(CellFlags.ArrayAnchor | CellFlags.TableAnchor | CellFlags.ArrayPart);
    }

    static void Check(int row, int column)
    {
        if ((uint)row >= Grid.Rows)
            throw new ArgumentOutOfRangeException(nameof(row), row, "A sheet has 1,048,576 rows, counted from zero.");
        if ((uint)column >= Grid.Columns)
            throw new ArgumentOutOfRangeException(nameof(column), column, "A sheet has 16,384 columns, counted from zero.");
    }

    /// <summary>A cell of the sheet that holds something, as <see cref="FilledCells"/> lists them.</summary>
    public readonly record struct FilledCell(int Row, int Column, CellValue Value, bool HasFormula)
    {
        public CellRef Cell => new(Row, Column);
    }

    /// <summary>The cells that hold a value or a formula, row by row.</summary>
    public IEnumerable<FilledCell> FilledCells()
    {
        Load();
        for (var r = 0; r < Cells.RowCount; r++)
        {
            if (Cells.Row(r) is not { } row)
                continue;
            for (var i = 0; i < row.Count; i++)
            {
                var cell = row.Cells[i];
                if (cell.Kind != ValueKind.Empty || cell.HasFormula)
                    yield return new FilledCell(r, cell.Column, cell.Value, cell.HasFormula);
            }
        }
    }

    public override string ToString() => Name;
}
