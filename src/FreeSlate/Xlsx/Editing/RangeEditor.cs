using System.Globalization;
using System.Runtime.CompilerServices;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Copies, moves and clears ranges of cells as Excel 16 does it (its Copy and Cut with a destination, its Clear), with
/// what belongs to the cells: formats, merged ranges, formats by condition, validations, hyperlinks, notes, array
/// formulas, tables. What Excel refuses this refuses before anything changes (measured):
/// <list type="bullet">
/// <item>part of a merged range moved, cleared or written over (measured: "We can't do that to a merged cell." for
/// A1:B3 moved or cleared of its contents where B1:C2 is merged); a copy takes a merged range it reaches only partly
/// as far as it reaches it (B1:C2 gives E1:E2 where A1:B3 is copied to D1);</item>
/// <item>part of an array formula or of a data table moved, cleared of its contents or written over;</item>
/// <item>cells of a pivot table moved, cleared or written over;</item>
/// <item>part of a table moved (E6:F8 where E1:E6 is a table);</item>
/// <item>locked cells of a protected sheet changed.</item>
/// </list>
/// </summary>
static partial class RangeEditor
{
    internal const string RelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    internal const string HyperlinkType = RelationshipsNamespace + "/hyperlink";
    const string TableType = RelationshipsNamespace + "/table";
    const string TableContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";
    static readonly XNamespace PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>The elements of a worksheet in the order the format wants them, for sections put in where a sheet had none.</summary>
    static readonly string[] Order =
    [
        "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection",
        "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells",
        "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup",
        "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags",
        "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls",
        "webPublishItems", "tableParts", "extLst",
    ];

    /// <summary>A cell as it is put at its new place: what it holds and its format, with what belongs to it.</summary>
    sealed class Placed
    {
        public int Row, Column;
        public Cell Cell;
        public ArrayFormula? Array;
        public DataTable? Table;
        public CellExtra? Extra;
    }

    /// <summary>A format by condition or a validation as it goes to its new place: its element, its ranges and formulas there.</summary>
    sealed record Piece(XElement Element, string Kind, List<RangeRef> Ranges, string?[] Formulas);

    /// <summary>A hyperlink as it goes to its new place, with the relationship of one that leads out of the workbook.</summary>
    internal sealed record Link(XElement Element, RangeRef Range, Relationship? External);

    // ---------------------------------------------------------------- copy

    public static void Copy(Worksheet sheet, RangeRef range, Worksheet target, CellRef destination)
    {
        var book = sheet.Workbook;
        var placed = Place(range, destination);
        Ready(sheet);
        Ready(target);
        Locked(target, placed);
        Refuse(target, placed, merges: true, contents: true);
        var (down, right) = (placed.Row - range.Row, placed.Column - range.Column);
        // A table the range holds whole goes along as a table of its own, unless it lands on another: then its cells
        // are that one's.
        var tables = book.Tables.Where(t => ReferenceEquals(t.Sheet, sheet) && t.Part != null && range.Contains(t.Range)).ToList();
        var landing = book.Tables.Any(t => ReferenceEquals(t.Sheet, target) && t.Range.Intersects(placed));
        var renamed = TableNames(book, landing ? [] : tables);

        // What goes along, taken before anything is written: the cells may be written over themselves.
        var cells = Copies(sheet, range, down, right, renamed.ToDictionary(t => t.Old, t => t.Name, StringComparer.OrdinalIgnoreCase));
        var formats = Formats(sheet, range, target, placed, cells);
        var merges = Merges(sheet).Select(m => m.Intersect(range)).OfType<RangeRef>().Where(m => !m.IsSingleCell).Select(m => Offset(m, down, right)).ToList();
        var links = Links(sheet, range);
        var pieces = Pieces(sheet, range, down, right);
        var notes = CommentEdits.Notes(sheet, range);
        var sparklines = RangeSparklines.Of(sheet, range);

        Overwrite(target, placed, CellClear.All, erase: true);
        Put(target, cells, formats);
        AddMerges(target, merges);
        AddLinks(sheet, target, links, down, right);
        AddPieces(target, pieces);
        CommentEdits.Copy(sheet, target, notes, down, right);
        RangeSparklines.Copy(sheet, target, sparklines, down, right);
        if (landing)
            TableEditor.Grow(target, placed, right: false);
        RangeTables.Settle(book, null, (target, placed), []);
        if (renamed.Count > 0)
            CopyTables(book, renamed, target, down, right);
        book.ReadLinked(target, placed);
        target.Round(placed);
        Done(book, [target]);
    }

    /// <summary>
    /// The cells of a range as they are copied to their new places: values and formats as they are, formulas written
    /// for the new cells; a cell of an array formula entered elsewhere as an array formula of its own (measured: D2 of
    /// the array D1:D3 with =A1:A3*2, copied to O30, reads =L30:L32*2), a cell of a data table with its value alone.
    /// </summary>
    static List<Placed> Copies(Worksheet sheet, RangeRef range, int down, int right, Dictionary<string, string> tables) =>
        Copies(sheet, range, new Mapping(down, right, new Relocation { Tables = tables.Count > 0 ? tables : null }), []);

    /// <summary>Where the cells of a range are copied to, and how their formulas read there.</summary>
    class Mapping(int down, int right, Relocation relocation)
    {
        public virtual CellRef Cell(int row, int column) => new(row + down, column + right);

        public virtual RangeRef Range(RangeRef range) => Offset(range, down, right);

        /// <summary>A formula of a cell as it is written for the cell's copy; null where it reads there as written.</summary>
        public virtual ParsedFormula? Formula(ParsedFormula formula, int row, int column) => relocation.At(formula, row, column, row + down, column + right);
    }

    /// <param name="made">The formulas written so far, by the one they are copied from and how they read: copies that read alike share one.</param>
    static List<Placed> Copies(Worksheet sheet, RangeRef range, Mapping mapping, Dictionary<(Formula, string), Formula> made)
    {
        var list = new List<Placed>();
        var cells = sheet.Cells;
        for (var r = range.Row; r <= Math.Min(range.LastRow, cells.RowCount - 1); r++)
        {
            if (cells.Row(r) is not { } row)
                continue;
            var at = row.Find(range.Column);
            for (var i = at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
            {
                var cell = row.Cells[i];
                int c = cell.Column;
                var (newRow, newColumn) = (mapping.Cell(r, c).Row, mapping.Cell(r, c).Column);
                var key = Grid.Key(r, c);
                var copy = new Cell { Style = cell.Style, Column = (ushort)newColumn, Kind = cell.Kind, Number = cell.Number, Item = cell.TextItem };
                var placed = new Placed { Row = newRow, Column = newColumn };
                if ((cell.Flags & CellFlags.Extra) != 0 && sheet.Extras.TryGetValue(key, out var extra))
                {
                    placed.Extra = Clone(extra);
                    copy.Flags |= CellFlags.Extra;
                }
                var formula = cell.Formula;
                var own = false;
                if ((cell.Flags & CellFlags.ArrayAnchor) != 0 && sheet.Arrays.TryGetValue(key, out var array))
                {
                    // An array the range holds whole goes along whole; a dynamic one spills anew from its first cell.
                    own = !array.Dynamic && !range.Contains(array.Range);
                    placed.Array = new ArrayFormula
                    {
                        Range = own || array.Dynamic ? new RangeRef(newRow, newColumn, newRow, newColumn) : mapping.Range(array.Range),
                        Always = array.Always, Dynamic = array.Dynamic,
                    };
                    copy.Flags |= CellFlags.ArrayAnchor;
                }
                else if ((cell.Flags & CellFlags.ArrayPart) != 0)
                {
                    switch (sheet.Filling(r, c))
                    {
                        case ({ } first, { } filling, null) when filling.Dynamic:
                            // What a dynamic array spills is no content of the cell: with its first cell it spills anew.
                            if (range.Contains(first))
                                copy.Kind = ValueKind.Empty;
                            break;
                        case ({ } first, { } filling, null) when !range.Contains(filling.Range):
                            // A cell of an array formula entered elsewhere is one of its own, reading the formula from where it is.
                            formula = cells.TryGet(first.Row, first.Column, out var anchor) ? anchor.Formula : null;
                            own = formula != null;
                            if (own)
                            {
                                placed.Array = new ArrayFormula { Range = new RangeRef(newRow, newColumn, newRow, newColumn), Always = filling.Always };
                                copy.Flags |= CellFlags.ArrayAnchor;
                            }
                            break;
                        case (_, { }, null):
                            copy.Flags |= CellFlags.ArrayPart;
                            break;
                    }
                }
                if ((cell.Flags & CellFlags.TableAnchor) != 0)
                    formula = null;
                if (copy.Kind == ValueKind.Empty)
                    (copy.Number, copy.Item) = (0, null);
                if (formula != null)
                {
                    Formula written;
                    if (FormulaText.Parts(formula) is { } parts)
                    {
                        var moved = mapping.Formula(parts, r, c);
                        var text = moved == null ? "" : FormulaWriter.Write(moved, 0, 0);
                        // Cells that held one formula hold one still where it reads alike from each of them; an array
                        // formula is one cell's own.
                        if (own || !made.TryGetValue((formula, text), out written!))
                        {
                            written = new Formula(FormulaWriter.Write(moved ?? parts, newRow, newColumn), newRow, newColumn) { Parsed = moved ?? parts };
                            if (!own)
                                made[(formula, text)] = written;
                        }
                    }
                    else
                        written = new Formula(FormulaText.At(formula, r, c), newRow, newColumn);
                    copy.SetFormula(written);
                    copy.Flags |= cell.Flags & CellFlags.Always;
                }
                placed.Cell = copy;
                list.Add(placed);
            }
        }
        return list;
    }

    // ---------------------------------------------------------------- move

    public static void Move(Worksheet sheet, RangeRef range, Worksheet target, CellRef destination)
    {
        var book = sheet.Workbook;
        var to = Place(range, destination);
        Ready(sheet);
        Ready(target);
        foreach (var each in book.Sheets)
            each.Load();
        Locked(sheet, range);
        Locked(target, to);
        Refuse(sheet, range, merges: true, contents: true);
        Refuse(target, to, merges: false, contents: true);
        if (RangeTables.Refused(sheet, range))
            throw new InvalidOperationException(Refusals.Table);
        // Cells moved onto part of a merged range part it; the block itself cannot take one in part (measured: A43:G43
        // is no more once A1:B3 is moved to A42, while A1:B3 holding part of B1:C2 is not moved).
        Unmerge(target, m => Partly(to, m) && !(ReferenceEquals(sheet, target) && range.Contains(m)));
        // Tables the block holds whole go with it, unless they land on another table: then they are gone.
        var tables = book.Tables.Where(t => ReferenceEquals(t.Sheet, sheet) && t.Part != null && range.Contains(t.Range)).ToList();
        var edit = new BlockMove(sheet, range, target, destination);
        book.Sharing(edit);
        var landing = book.Tables.Any(t => ReferenceEquals(t.Sheet, target) && !tables.Contains(t) && t.Range.Intersects(edit.Destination));
        var gone = landing ? tables.Select(t => t.Name).ToHashSet(StringComparer.OrdinalIgnoreCase) : [];

        // What goes to another sheet besides the cells, taken before the sheets are rewritten.
        var away = !edit.OnItsSheet;
        var merges = away ? Merges(sheet).Where(range.Contains).Select(m => Offset(m, edit.Down, edit.Right)).ToList() : [];
        var links = away ? Links(sheet, range).Where(l => range.Contains(l.Range)).ToList() : [];
        var pieces = away ? Pieces(sheet, range, edit.Down, edit.Right) : [];
        var notes = away ? CommentEdits.Notes(sheet, range) : [];
        var sparklines = away ? RangeSparklines.Of(sheet, range) : [];
        var filled = away ? book.QueryTableParts.Within(sheet, range) : [];

        // Cells that leave their table keep its looks where all of them come from it (measured).
        if (book.Tables.Any(t => ReferenceEquals(t.Sheet, sheet) && t.Part != null && t.Range != range && t.Range.Contains(range) && !(ReferenceEquals(sheet, target) && t.Range.Intersects(edit.Destination))))
            TableEditor.OwnLooks(sheet, range, alone: true);

        var rewriter = new ReferenceRewriter(book, edit) { Tables = gone.Count > 0 ? RangeTables.Gone(book, gone) : null };
        foreach (var each in book.Sheets)
        {
            if (each.HasCells && CellEditor.Formulas(each, edit, rewriter))
                each.Touch();
        }
        MoveCells(edit);
        CellEditor.Names(book, rewriter);
        foreach (var each in book.Sheets)
        {
            if (each.HasCells && SheetMarkup.Rewrite(each, edit, rewriter))
                each.Touch();
        }
        if (away)
        {
            AddMerges(target, merges);
            AddLinks(sheet, target, links, edit.Down, edit.Right);
            AddPieces(target, pieces);
            book.QueryTableParts.Moved(filled, target);
        }
        if (gone.Count > 0)
        {
            RangeTables.Remove(book, tables);
            TableEditor.Grow(target, edit.Destination, right: false);
        }
        else
            MoveTables(edit, tables, rewriter);
        RangeTables.Settle(book, (sheet, range), (target, edit.Destination), tables.Select(t => t.Name).ToHashSet(StringComparer.OrdinalIgnoreCase));
        MoveDrawings(edit);
        CommentEdits.Rewrite(edit);
        CommentEdits.Copy(sheet, target, notes, edit.Down, edit.Right, moved: true);
        RangeSparklines.Move(sheet, target, sparklines, edit.Down, edit.Right, rewriter);
        ChartEdits.Rewrite(book, rewriter);
        PivotEdits.Rewrite(edit);
        XmlData.XmlBindings.Rewrite(edit);
        Sorting.NamedViewPart.Rewrite(edit);
        Done(book, edit.Sheets);
    }

    /// <summary>
    /// Moves the cells of the block, with their formulas already written for their new places, array formulas, data
    /// tables and what few cells have; the cells written over go, and the block is left empty. The cells the block
    /// left empty take the formats of their rows and columns again (measured: F10:G11 moved has no format of its own
    /// left there).
    /// </summary>
    static void MoveCells(BlockMove edit)
    {
        var (sheet, target) = (edit.Sheet, edit.Target);
        var cells = sheet.Cells;
        var list = new List<Placed>();
        for (var r = edit.Block.Row; r <= Math.Min(edit.Block.LastRow, cells.RowCount - 1); r++)
        {
            if (cells.Row(r) is not { } row)
                continue;
            var at = row.Find(edit.Block.Column);
            var from = at < 0 ? ~at : at;
            var to = from;
            while (to < row.Count && row.Cells[to].Column <= edit.Block.LastColumn)
                to++;
            for (var i = from; i < to; i++)
            {
                var cell = row.Cells[i];
                var key = Grid.Key(r, cell.Column);
                var placed = new Placed { Row = r + edit.Down, Column = cell.Column + edit.Right, Cell = cell };
                placed.Cell.Column = (ushort)placed.Column;
                if (sheet.Arrays.Remove(key, out var array))
                {
                    placed.Array = array with { Range = array.Dynamic ? new RangeRef(placed.Row, placed.Column, placed.Row, placed.Column) : Offset(array.Range, edit.Down, edit.Right) };
                }
                if (sheet.DataTables.Remove(key, out var table))
                {
                    var ((one, lost1), (two, lost2)) = (Input(table.Input1, table.Deleted1), Input(table.Input2, table.Deleted2));
                    placed.Table = table with { Range = Offset(table.Range, edit.Down, edit.Right), Input1 = one, Deleted1 = lost1, Input2 = two, Deleted2 = lost2 };
                }
                if (sheet.Extras.Remove(key, out var extra))
                    placed.Extra = extra;
                list.Add(placed);
            }
            if (to > from)
                cells.Edit(r)!.RemoveAt(from, to - from);
            sheet.Refit(r, r);
            if (row.IsBlank)
                cells.Drop(r);
        }
        Relined(sheet, edit.Block.Row, edit.Block.LastRow);
        var formats = Formats(sheet, edit.Block, target, edit.Destination, list);
        Erase(target, edit.Destination);
        Put(target, list, formats);

        // A data table's input cell, where it is after the move.
        (string? Input, bool Deleted) Input(string? input, bool deleted)
        {
            if (input == null || deleted || !CellRef.TryParse(input, out var cell))
                return (input, deleted);
            var (named, area) = (sheet, new RangeRef(cell));
            var fate = edit.Map(ref named, ref area, true);
            return (fate == Fate.Moved && ReferenceEquals(named, target) ? area.First.ToString() : input, fate == Fate.Lost);
        }
    }

    /// <summary>
    /// Tables the block holds whole go with it (measured: Sales, G1:I8, is M1:O8 once G1:I8 is moved to M1), with their
    /// filters and sorts; their calculated columns follow the cells they name. A table moved to another sheet belongs
    /// to that sheet.
    /// </summary>
    static void MoveTables(BlockMove edit, List<Table> tables, ReferenceRewriter rewriter)
    {
        if (tables.Count == 0)
            return;
        var book = edit.Sheet.Workbook;
        var package = book.Package;
        foreach (var table in tables)
        {
            var document = package.ReadXml(table.Part!);
            var root = document.Root!;
            var range = Offset(table.Range, edit.Down, edit.Right);
            root.SetAttributeValue("ref", range.ToMarkup());
            foreach (var element in root.Descendants().Where(e => e.Name.LocalName is "autoFilter" or "sortState" or "sortCondition").ToList())
            {
                if ((string?)element.Attribute("ref") is { } text && RangeRef.TryParse(text, out var area))
                    element.SetAttributeValue("ref", Offset(area, edit.Down, edit.Right).ToMarkup());
            }
            var (first, moved) = (new CellRef(table.Range.Row + table.HeaderRows, table.Range.Column), new CellRef(range.Row + table.HeaderRows, range.Column));
            foreach (var formula in root.Descendants().Where(e => e.Name.LocalName is "calculatedColumnFormula" or "totalsRowFormula"))
            {
                if (FormulaParser.TryParse(formula.Value, first.Row, first.Column) is { } parsed
                    && rewriter.Cell(parsed, edit.Sheet, first.Row, first.Column, edit.Target, moved.Row, moved.Column) is { } rewritten)
                    formula.Value = FormulaWriter.Write(rewritten, moved.Row, moved.Column);
            }
            RangeTables.Calculated(edit.Target, root, range);
            package.Replace(table.Part!, PackageParts.Bytes(document));
            if (!edit.OnItsSheet && edit.Sheet.Part != null && edit.Target.Part != null
                && package.Relationships(edit.Sheet.Part).FirstOrDefault(r => r.Is("table") && string.Equals(r.Target, table.Part, StringComparison.OrdinalIgnoreCase)) is { } relationship)
            {
                Unrelate(package, edit.Sheet.Part, relationship.Id);
                TableEdits.TableParts(edit.Sheet, relationship.Id);
                var id = AddRelationship(package, edit.Target.Part, TableType, SheetParts.Relative(edit.Target.Part, table.Part!), false);
                AddTablePart(edit.Target, id);
            }
        }
        book.TablesChanged();
    }

    /// <summary>
    /// Drawings anchored to cells that lie in the block go with it on its sheet (measured: a shape from B12 to D16
    /// moves with B12:D16; a shape of fixed place stays).
    /// </summary>
    static void MoveDrawings(BlockMove edit)
    {
        var sheet = edit.Sheet;
        if (!edit.OnItsSheet || sheet.Part == null)
            return;
        var package = sheet.Workbook.Package;
        foreach (var relationship in package.Relationships(sheet.Part).Where(r => r.Is("drawing") && !r.External && package.Exists(r.Target)).ToList())
        {
            var document = package.ReadXml(relationship.Target);
            var changed = false;
            foreach (var anchor in document.Root!.Elements().Where(e => e.Name.LocalName is "twoCellAnchor" or "oneCellAnchor"))
            {
                if ((string?)anchor.Attribute("editAs") == "absolute")
                    continue;
                var from = anchor.Elements().FirstOrDefault(e => e.Name.LocalName == "from");
                var to = anchor.Elements().FirstOrDefault(e => e.Name.LocalName == "to");
                if (from == null || Marker(from) is not var (fromRow, fromColumn, _, _))
                    continue;
                var (lastRow, lastColumn) = (fromRow, fromColumn);
                if (to != null)
                {
                    if (Marker(to) is not var (toRow, toColumn, rowOffset, columnOffset))
                        continue;
                    // A shape that ends at a cell's very edge does not reach into it.
                    (lastRow, lastColumn) = (rowOffset == 0 && toRow > fromRow ? toRow - 1 : toRow, columnOffset == 0 && toColumn > fromColumn ? toColumn - 1 : toColumn);
                }
                if (!edit.Block.Contains(fromRow, fromColumn) || !edit.Block.Contains(lastRow, lastColumn))
                    continue;
                foreach (var marker in new[] { from, to })
                {
                    if (marker == null)
                        continue;
                    Shift(marker, "row", edit.Down);
                    Shift(marker, "col", edit.Right);
                }
                changed = true;
            }
            if (changed)
                package.Replace(relationship.Target, PackageParts.Bytes(document));
        }

        static (int Row, int Column, long RowOffset, long ColumnOffset)? Marker(XElement marker)
        {
            var values = marker.Elements().ToDictionary(e => e.Name.LocalName, e => e.Value.Trim());
            return values.TryGetValue("row", out var row) && values.TryGetValue("col", out var column)
                && int.TryParse(row, NumberStyles.Integer, CultureInfo.InvariantCulture, out var r) && int.TryParse(column, NumberStyles.Integer, CultureInfo.InvariantCulture, out var c)
                ? (r, c, Long(values.GetValueOrDefault("rowOff")), Long(values.GetValueOrDefault("colOff")))
                : null;
        }

        static long Long(string? text) => long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : 0;

        static void Shift(XElement marker, string name, int by)
        {
            if (by == 0 || marker.Elements().FirstOrDefault(e => e.Name.LocalName == name) is not { } element
                || !int.TryParse(element.Value.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value))
                return;
            element.Value = (value + by).ToString(CultureInfo.InvariantCulture);
        }
    }

    // ---------------------------------------------------------------- clear

    public static void Clear(Worksheet sheet, RangeRef range, CellClear what)
    {
        Ready(sheet);
        Locked(sheet, range);
        // Pivot tables all of whose cells are cleared of their contents, their filters among them, are taken away.
        var reports = what == CellClear.Formats ? [] : sheet.PivotTables.Where(t => range.Contains(t.TableRange)).ToList();
        Refuse(sheet, range, merges: true, contents: what != CellClear.Formats, reports);
        if (what != CellClear.Formats)
            TableEditor.Emptied(sheet, range);
        reports.ForEach(r => r.Remove());
        Overwrite(sheet, range, what);
        if (what == CellClear.Contents)
            sheet.Workbook.QueryTableParts.Emptied(sheet, range);
        else
        {
            TableEditor.Formatted(sheet, range, null);
            Pivot.PivotFormats.Cleared(sheet, range);
        }
        if (what != CellClear.Formats)
            RangeTables.Settle(sheet.Workbook, (sheet, range), null, []);
        Done(sheet.Workbook, [sheet]);
    }

    /// <summary>
    /// Takes from cells what a Clear takes, or what cells written over lose (all of it, the cells themselves erased):
    /// their contents with the array formulas and data tables they hold; their formats, merged ranges and formats by
    /// condition; their validations, hyperlinks and notes. Formats by condition and validations keep their other cells,
    /// their formulas written for their first cell anew (measured: C1:C5 with A1 is C4:C5 with A4 once A1:C3 is cleared
    /// of everything). In a shared workbook merged ranges, formats by condition, validations and hyperlinks stay as they
    /// are, and cells merged are not cleared of their formats alone (measured: A1:F3 cleared of everything keeps all
    /// four; cleared of its formats only the merged C1:C2 stay yellow).
    /// </summary>
    /// <param name="erase">Whether the cells themselves go, for others to be put there.</param>
    /// <param name="notes">Whether notes go with everything else (a fill leaves them).</param>
    internal static void Overwrite(Worksheet sheet, RangeRef range, CellClear what, bool erase = false, bool notes = true)
    {
        var all = what == CellClear.All;
        Checking.IgnoredErrors.Renewed(sheet, range);
        if (erase)
            Erase(sheet, range);
        else
        {
            if (what != CellClear.Formats)
                Contents(sheet, range);
            if (what != CellClear.Contents)
            {
                List<RangeRef> areas = [range];
                foreach (var merge in what == CellClear.Formats && sheet.Workbook.Refuses ? Merges(sheet) : [])
                    areas = [.. areas.SelectMany(a => Outside(a, merge))];
                areas.ForEach(a => ClearFormats(sheet, a));
            }
        }
        if (sheet.Workbook.Refuses)
        {
            if (all && notes)
                CommentEdits.Rewrite(new Overwrite(sheet, range));
            if (all)
                RangeSparklines.Remove(sheet, range);
            return;
        }
        if (what != CellClear.Contents)
            RemoveMerges(sheet, range);
        var kinds = what switch
        {
            CellClear.Formats => SheetMarkup.Kinds.Conditions,
            CellClear.All => SheetMarkup.Kinds.Conditions | SheetMarkup.Kinds.Validations,
            _ => (SheetMarkup.Kinds)0,
        };
        if (kinds != 0)
        {
            Pivot.PivotConditions.Cleared(sheet, range);
            var edit = new Overwrite(sheet, range);
            SheetMarkup.Rewrite(sheet, edit, new ReferenceRewriter(sheet.Workbook, edit), kinds);
            if (all && notes)
                CommentEdits.Rewrite(edit);
        }
        if (all)
            RangeSparklines.Remove(sheet, range);
        // Hyperlinks go with the contents (measured: the link of C6 is gone once B2:C6 is cleared of its contents).
        if (what != CellClear.Formats)
            RemoveLinks(sheet, range);
    }

    /// <summary>Takes the values and formulas of cells away, with the arrays and data tables they hold; the cells keep their formats.</summary>
    internal static void Contents(Worksheet sheet, RangeRef range)
    {
        Checking.IgnoredErrors.Renewed(sheet, range);
        var cells = sheet.Cells;
        var dynamic = sheet.Arrays.Where(a => a.Value.Dynamic && range.Contains(Grid.Cell(a.Key))).Select(a => a.Value.Range).ToList();
        for (var r = range.Row; r <= Math.Min(range.LastRow, cells.RowCount - 1); r++)
        {
            if (cells.Row(r) is not { Count: > 0 } || cells.Edit(r) is not { } row)
                continue;
            var at = row.Find(range.Column);
            for (var i = at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn;)
            {
                ref var cell = ref row.Cells[i];
                var key = Grid.Key(r, cell.Column);
                if ((cell.Flags & CellFlags.ArrayAnchor) != 0)
                    sheet.Arrays.Remove(key);
                if ((cell.Flags & CellFlags.TableAnchor) != 0)
                    sheet.DataTables.Remove(key);
                if ((cell.Flags & CellFlags.Extra) != 0)
                    sheet.Extras.Remove(key);
                if (cell.Style != 0 || sheet.Inherited(r, cell.Column) != 0)
                {
                    cell.SetFormula(null);
                    (cell.Kind, cell.Number, cell.Item) = (ValueKind.Empty, 0, null);
                    cell.Flags = CellFlags.None;
                    i++;
                }
                else
                    row.RemoveAt(i);
            }
            if (row.IsBlank)
                cells.Drop(r);
        }
        // What a dynamic array cleared from its first cell had spilled goes with it.
        foreach (var spilled in dynamic)
        {
            for (var r = spilled.Row; r <= Math.Min(spilled.LastRow, cells.RowCount - 1); r++)
            {
                if (cells.Edit(r) is not { } row)
                    continue;
                var at = row.Find(spilled.Column);
                for (var i = at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= spilled.LastColumn; i++)
                {
                    ref var cell = ref row.Cells[i];
                    if ((cell.Flags & CellFlags.ArrayPart) == 0)
                        continue;
                    cell.Flags &= ~CellFlags.ArrayPart;
                    (cell.Kind, cell.Number, cell.Item) = (ValueKind.Empty, 0, null);
                }
            }
        }
    }

    /// <summary>Cells cleared of their formats show the default format, even in a row or column of another (they get it as their own).</summary>
    static void ClearFormats(Worksheet sheet, RangeRef range)
    {
        var cells = sheet.Cells;
        for (var r = range.Row; r <= Math.Min(range.LastRow, cells.RowCount - 1); r++)
        {
            if (cells.Edit(r) is not { } row)
                continue;
            var at = row.Find(range.Column);
            for (var i = at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn;)
            {
                ref var cell = ref row.Cells[i];
                cell.Style = 0;
                if (cell.Kind == ValueKind.Empty && (cell.Flags & ~CellFlags.Dirty) == 0 && sheet.Inherited(r, cell.Column) == 0)
                    row.RemoveAt(i);
                else
                    i++;
            }
            sheet.Refit(r, r);
            if (row.IsBlank)
                cells.Drop(r);
        }
        // Cells the sheet does not have that show the format of their row or column get the default as their own.
        foreach (var (r, c, _) in Inherited(sheet, range))
            cells.Ensure(r, c).Style = 0;
        Relined(sheet, range.Row, range.LastRow);
        sheet.Round(range);
    }

    /// <summary>The cells of a range the sheet does not have whose row or column gives them a format, with it; of a whole column the rows of a format alone.</summary>
    internal static List<(int Row, int Column, int Style)> Inherited(Worksheet sheet, RangeRef range)
    {
        var columns = Enumerable.Range(range.Column, range.Columns).Where(c => sheet.ColumnStyle(c) != 0).ToList();
        var rows = range.Rows <= 1 << 16 && columns.Count > 0
            ? Enumerable.Range(range.Row, range.Rows)
            : Enumerable.Range(range.Row, Math.Max(0, Math.Min(range.LastRow, sheet.Cells.RowCount - 1) - range.Row + 1))
                .Where(r => sheet.Cells.Row(r) is { } line && (line.Flags & RowFlags.CustomFormat) != 0);
        var made = new List<(int, int, int)>();
        foreach (var r in rows)
        {
            var styled = sheet.Cells.Row(r) is { } line && (line.Flags & RowFlags.CustomFormat) != 0 && line.Style != 0;
            foreach (var c in styled ? Enumerable.Range(range.Column, range.Columns) : columns)
            {
                if (!Unsafe.IsNullRef(in sheet.Cells.Find(r, c)))
                    continue;
                if (sheet.Inherited(r, c) is var style and not 0)
                    made.Add((r, c, style));
            }
        }
        return made;
    }

    // ---------------------------------------------------------------- cells

    /// <summary>
    /// The formats the cells of a range the sheet does not have give the cells they are put onto: those of their rows
    /// and columns, where they read otherwise there (a cell copied shows the format it showed).
    /// </summary>
    static List<(int Row, int Column, int Style)> Formats(Worksheet sheet, RangeRef range, Worksheet target, RangeRef placed, List<Placed> cells)
    {
        var (down, right) = (placed.Row - range.Row, placed.Column - range.Column);
        var had = cells.Select(c => Grid.Key(c.Row - down, c.Column - right)).ToHashSet();
        var formats = new List<(int, int, int)>();
        var columns = Enumerable.Range(0, range.Columns).Where(k => sheet.ColumnStyle(range.Column + k) != target.ColumnStyle(placed.Column + k)).ToList();
        var rows = range.Rows <= 1 << 16 && columns.Count > 0
            ? Enumerable.Range(range.Row, range.Rows)
            : Enumerable.Range(range.Row, range.Rows).Where(r => Styled(sheet, r) || Styled(target, r + down));
        foreach (var r in rows)
        {
            var whole = Styled(sheet, r) || Styled(target, r + down);
            foreach (var k in whole ? Enumerable.Range(0, range.Columns) : columns)
            {
                var (c, at) = (range.Column + k, placed.Column + k);
                if (had.Contains(Grid.Key(r, c)))
                    continue;
                var style = sheet.Inherited(r, c);
                if (style != target.Inherited(r + down, at))
                    formats.Add((r + down, at, style));
            }
        }
        return formats;

        static bool Styled(Worksheet sheet, int row) => row < sheet.Cells.RowCount && sheet.Cells.Row(row) is { } line && (line.Flags & RowFlags.CustomFormat) != 0;
    }

    /// <summary>Takes the cells of a range away, with the arrays, data tables and extras they hold.</summary>
    static void Erase(Worksheet sheet, RangeRef range)
    {
        var cells = sheet.Cells;
        for (var r = range.Row; r <= Math.Min(range.LastRow, cells.RowCount - 1); r++)
        {
            if (cells.Row(r) is not { } row)
                continue;
            var at = row.Find(range.Column);
            var from = at < 0 ? ~at : at;
            var to = from;
            while (to < row.Count && row.Cells[to].Column <= range.LastColumn)
            {
                var key = Grid.Key(r, row.Cells[to].Column);
                sheet.Arrays.Remove(key);
                sheet.DataTables.Remove(key);
                sheet.Extras.Remove(key);
                to++;
            }
            if (to > from)
                cells.Edit(r)!.RemoveAt(from, to - from);
            sheet.Refit(r, r);
            if (row.IsBlank)
                cells.Drop(r);
        }
        Relined(sheet, range.Row, range.LastRow);
    }

    /// <summary>Puts cells at their places (which hold nothing), with what belongs to them, and gives the others there their formats.</summary>
    static void Put(Worksheet sheet, List<Placed> list, List<(int Row, int Column, int Style)> formats)
    {
        foreach (var placed in list)
        {
            ref var cell = ref sheet.Cells.Ensure(placed.Row, placed.Column);
            cell = placed.Cell;
            var key = Grid.Key(placed.Row, placed.Column);
            if (placed.Array != null)
                sheet.Arrays[key] = placed.Array;
            if (placed.Table != null)
                sheet.DataTables[key] = placed.Table;
            if (placed.Extra != null)
                sheet.Extras[key] = placed.Extra;
        }
        foreach (var (r, c, style) in formats)
            sheet.Cells.Ensure(r, c).Style = style;
        var rows = list.Select(p => p.Row).Concat(formats.Select(f => f.Row)).Distinct().ToList();
        foreach (var row in rows)
            sheet.Refit(row, row);
        if (rows.Count > 0)
            Relined(sheet, rows.Min(), rows.Max());
        sheet.Workbook.FormulasChanged = true;
    }

    /// <summary>Marks rows anew for the wide lines above and below their cells after cells came or went with their formats.</summary>
    static void Relined(Worksheet sheet, int first, int last)
    {
        if (sheet.Workbook.Styles.CellFormats.Any(Fitting.Wide))
            sheet.Refit(first, last, lines: true);
    }

    static CellExtra Clone(CellExtra extra) => new()
    {
        CellMetadata = extra.CellMetadata, ValueMetadata = extra.ValueMetadata, Phonetic = extra.Phonetic, AssignsName = extra.AssignsName,
        Extensions = extra.Extensions,
    };

    // ---------------------------------------------------------------- refusals

    /// <summary>The rectangle a range takes once its first cell is put at a place.</summary>
    static RangeRef Place(RangeRef range, CellRef destination)
    {
        if (!destination.IsValid)
            throw new ArgumentOutOfRangeException(nameof(destination), destination, "The place lies outside the sheet.");
        var placed = new RangeRef(destination.Row, destination.Column, destination.Row + range.Rows - 1, destination.Column + range.Columns - 1);
        if (placed.LastRow >= Grid.Rows || placed.LastColumn >= Grid.Columns)
            throw new ArgumentOutOfRangeException(nameof(destination), destination, "The cells would reach beyond the sheet's last row or column.");
        return placed;
    }

    internal static void Ready(Worksheet sheet)
    {
        if (!sheet.HasCells)
            throw new InvalidOperationException($"{sheet.Name} is no sheet of cells.");
        sheet.Load();
    }

    /// <summary>Locked cells of a protected sheet cannot be changed.</summary>
    internal static void Locked(Worksheet sheet, RangeRef range)
    {
        if (!sheet.CanEdit(range))
            throw new InvalidOperationException(Refusals.Protected);
    }

    /// <summary>
    /// What cannot be taken from cells in part: a merged range, and of their contents an array formula or a data table;
    /// nor can cells of a pivot table, or those of its filters.
    /// </summary>
    /// <param name="whole">The pivot tables that are taken as a whole.</param>
    internal static void Refuse(Worksheet sheet, RangeRef range, bool merges, bool contents, List<Pivot.PivotTable>? whole = null)
    {
        if (merges && Merges(sheet).Any(m => Partly(range, m)))
            throw new InvalidOperationException(Refusals.Merged);
        if (!contents)
            return;
        foreach (var array in sheet.Arrays.Values)
        {
            if (!array.Dynamic && !array.Range.IsSingleCell && Partly(range, array.Range))
                throw new InvalidOperationException(Refusals.Array);
        }
        foreach (var table in sheet.DataTables.Values)
        {
            if (Partly(range, table.Range))
                throw new InvalidOperationException(Refusals.DataTable);
        }
        foreach (var report in sheet.PivotTables)
        {
            if (whole?.Contains(report) != true && (range.Intersects(report.Location) || report.FilterCells.Any(range.Intersects)))
                throw new InvalidOperationException(Refusals.Pivot);
        }
    }

    /// <summary>Whether a range takes some cells of another and not all of them.</summary>
    static bool Partly(RangeRef range, RangeRef other) => range.Intersects(other) && !range.Contains(other);

    static RangeRef Offset(RangeRef range, int down, int right) => new(range.Row + down, range.Column + right, range.LastRow + down, range.LastColumn + right);

    internal static void Done(Workbook book, IEnumerable<Worksheet> sheets)
    {
        foreach (var sheet in sheets)
        {
            sheet.MarkupChanged();
            sheet.Touch();
        }
        book.FormulasChanged = true;
        book.Touched();
    }

    // ---------------------------------------------------------------- merged ranges

    internal static List<RangeRef> Merges(Worksheet sheet)
    {
        var merges = new List<RangeRef>();
        foreach (var section in sheet.Sections)
        {
            if (section.Name != "mergeCells" || section.Markup == null || SheetMarkup.Parse(section.Markup) is not { } element)
                continue;
            foreach (var merge in element.Elements().Where(e => e.Name.LocalName == "mergeCell"))
            {
                if ((string?)merge.Attribute("ref") is { } text && RangeRef.TryParse(text, out var range))
                    merges.Add(range);
            }
        }
        return merges;
    }

    /// <summary>Merged ranges within cells cleared of their formats, or written over, are merged no longer.</summary>
    static void RemoveMerges(Worksheet sheet, RangeRef range) => Unmerge(sheet, range.Contains);

    /// <summary>Takes away the merged ranges of a sheet that are to go.</summary>
    internal static void Unmerge(Worksheet sheet, Func<RangeRef, bool> going)
    {
        foreach (var section in sheet.Sections.Where(s => s.Name == "mergeCells" && s.Markup != null).ToList())
        {
            if (SheetMarkup.Parse(section.Markup!) is not { } element)
                continue;
            var gone = element.Elements().Where(e => e.Name.LocalName == "mergeCell" && (string?)e.Attribute("ref") is { } text
                && RangeRef.TryParse(text, out var merged) && going(merged)).ToList();
            if (gone.Count == 0)
                continue;
            gone.ForEach(e => e.Remove());
            Write(sheet, section, element, "mergeCell");
        }
    }

    /// <summary>Merges ranges as others are; not in a shared workbook, where a copy of merged cells is not merged (measured).</summary>
    internal static void AddMerges(Worksheet sheet, List<RangeRef> merges)
    {
        if (merges.Count == 0 || sheet.Workbook.Refuses)
            return;
        var (section, element) = Section(sheet, "mergeCells");
        foreach (var merge in merges)
            element.Add(new XElement(element.Name.Namespace + "mergeCell", new XAttribute("ref", merge.ToMarkup())));
        Write(sheet, section, element, "mergeCell");
    }

    // ---------------------------------------------------------------- hyperlinks

    /// <summary>The hyperlinks of cells of a range, each as far as the range reaches it (measured: the link of B1:C2 gives E1:E2 where A1:B3 is copied to D1).</summary>
    internal static List<Link> Links(Worksheet sheet, RangeRef range)
    {
        var links = new List<Link>();
        var package = sheet.Workbook.Package;
        foreach (var section in sheet.Sections.Where(s => s.Name == "hyperlinks" && s.Markup != null))
        {
            if (SheetMarkup.Parse(section.Markup!) is not { } element)
                continue;
            foreach (var link in element.Elements().Where(e => e.Name.LocalName == "hyperlink"))
            {
                if ((string?)link.Attribute("ref") is not { } text || !RangeRef.TryParse(text, out var area) || area.Intersect(range) is not { } inner)
                    continue;
                var id = (string?)link.Attribute(XName.Get("id", RelationshipsNamespace));
                var relationship = id != null && sheet.Part != null ? package.Relationship(sheet.Part, id) : null;
                links.Add(new Link(new XElement(link), inner, relationship));
            }
        }
        return links;
    }

    /// <summary>
    /// Hyperlinks go to their new cells and lead where they led (measured: the link of C3 to Data!A10 is one of O32 to
    /// Data!A10); in a shared workbook a copy has none (measured).
    /// </summary>
    static void AddLinks(Worksheet sheet, Worksheet target, List<Link> links, int down, int right)
    {
        if (links.Count == 0 || target.Workbook.Refuses)
            return;
        var (section, element) = Section(target, "hyperlinks");
        var package = target.Workbook.Package;
        foreach (var link in links)
        {
            var made = new XElement(link.Element);
            made.SetAttributeValue("ref", Offset(link.Range, down, right).ToMarkup());
            made.Attributes().Where(a => a.Name.LocalName == "uid").Remove();
            if (link.External != null && !ReferenceEquals(sheet, target) && target.Part != null)
                made.SetAttributeValue(XName.Get("id", RelationshipsNamespace), AddRelationship(package, target.Part, HyperlinkType, link.External.Target, true));
            element.Add(made);
        }
        Write(target, section, element, "hyperlink");
    }

    /// <summary>Hyperlinks of cells cleared of everything go; one that reaches beyond them keeps its other cells.</summary>
    internal static void RemoveLinks(Worksheet sheet, RangeRef range)
    {
        foreach (var section in sheet.Sections.Where(s => s.Name == "hyperlinks" && s.Markup != null).ToList())
        {
            if (SheetMarkup.Parse(section.Markup!) is not { } element)
                continue;
            var changed = false;
            foreach (var link in element.Elements().Where(e => e.Name.LocalName == "hyperlink").ToList())
            {
                if ((string?)link.Attribute("ref") is not { } text || !RangeRef.TryParse(text, out var area) || !area.Intersects(range))
                    continue;
                changed = true;
                foreach (var rest in Outside(area, range))
                {
                    var kept = new XElement(link);
                    kept.SetAttributeValue("ref", rest.ToMarkup());
                    link.AddBeforeSelf(kept);
                }
                link.Remove();
            }
            if (changed)
                Write(sheet, section, element, "hyperlink");
        }
    }

    /// <summary>The cells of an area outside a range, as rectangles: rows above, beside, below.</summary>
    internal static IEnumerable<RangeRef> Outside(RangeRef area, RangeRef range)
    {
        if (area.Intersect(range) is not { } inner)
        {
            yield return area;
            yield break;
        }
        if (area.Row < inner.Row)
            yield return area with { LastRow = inner.Row - 1 };
        if (area.Column < inner.Column)
            yield return new RangeRef(inner.Row, area.Column, inner.LastRow, inner.Column - 1);
        if (area.LastColumn > inner.LastColumn)
            yield return new RangeRef(inner.Row, inner.LastColumn + 1, inner.LastRow, area.LastColumn);
        if (area.LastRow > inner.LastRow)
            yield return area with { Row = inner.LastRow + 1 };
    }

    // ---------------------------------------------------------------- formats by condition, validations

    /// <summary>
    /// The formats by condition and validations of cells of a range as they are copied, with formulas written as a
    /// copy of a cell's formula is (measured: C1:C30 with $C1&gt;MAX($A$1:$A$10), of which C3:C4 are moved to H5 of
    /// another sheet, gives H5:H6 with $C5&gt;MAX($A$1:$A$10) there; B2:B20 with B2&gt;A2 copied from A1:C5 to M30 gives
    /// N31:N34 with N31&gt;M31). Pieces whose rules are alike and whose formulas read alike from their cells go together,
    /// from one format of the sheet or from several (measured: F3:F123 and G3:G123, each with MIN(F$6:F$123)*1.1 for its
    /// own column, give one format of A3:B3 where F3:G3 is copied to A3); others go apart.
    /// </summary>
    static List<Piece> Pieces(Worksheet sheet, RangeRef range, int down, int right) =>
        Pieces(sheet, range, part => [Offset(part, down, right)], new Mapping(down, right, new Relocation()));

    /// <param name="places">Where the cells of a part of the range go, once or more often; the mapping is that to the first.</param>
    static List<Piece> Pieces(Worksheet sheet, RangeRef range, Func<RangeRef, IEnumerable<RangeRef>> places, Mapping mapping)
    {
        var groups = new List<(string Key, XElement Entry, string Kind, ParsedFormula?[] Trees, string?[] Formulas, List<RangeRef> Ranges)>();
        List<string>? differential = null;
        var count = 0;
        foreach (var section in sheet.Sections.Where(s => s.Name is "conditionalFormatting" or "dataValidations" && s.Markup != null))
        {
            if (SheetMarkup.Parse(section.Markup!) is not { } element)
                continue;
            var conditions = section.Name == "conditionalFormatting";
            foreach (var whole in conditions ? [element] : element.Elements().Where(e => e.Name.LocalName == "dataValidation").ToList())
            {
                if ((string?)whole.Attribute("sqref") is not { } text || !RangeRef.TryParseList(text, out var ranges) || ranges.Count == 0)
                    continue;
                var parts = ranges.Select(r => r.Intersect(range)).OfType<RangeRef>().ToList();
                if (parts.Count == 0)
                    continue;
                if (conditions)
                    differential ??= sheet.Workbook.DifferentialMarkup();
                count++;
                // Each rule of a format by condition goes on its own, joining those alike in what they set; scales of
                // colors, data bars and icons stay apart (measured: E3 and E4:E5, of two formats with the same rule
                // and the same look by two numbers, copy to one of B4:B6; F6 and G6, of formats with alike rules
                // "less than" and alike color scales, copy to one rule "less than" of A3:B3 and color scales of A3
                // and of B3).
                foreach (var entry in conditions ? Rules(whole) : [whole])
                {
                    var formulas = FormulaTexts(entry, conditions);
                    var (top, left) = (ranges.Min(r => r.Row), ranges.Min(r => r.Column));
                    var parsed = formulas.Select(f => f is { Length: > 0 } ? FormulaParser.TryParse(f, top, left) : null).ToArray();
                    var signature = section.Name + "\u0002" + Signature(entry, conditions, differential);
                    if (conditions && entry.Elements().Any(e => e.Name.LocalName == "cfRule" && (string?)e.Attribute("type") is "colorScale" or "dataBar" or "iconSet"))
                        signature += "\u0002" + count.ToString(CultureInfo.InvariantCulture);
                    foreach (var part in parts)
                    {
                        var trees = parsed.Select(t => t == null ? null : mapping.Formula(t, part.Row, part.Column) ?? t).ToArray();
                        var key = signature + "\u0002" + string.Join("\u0001", trees.Select((t, i) => t == null ? formulas[i] ?? "" : FormulaWriter.Write(t, 0, 0)));
                        var group = groups.FindIndex(g => g.Key == key);
                        if (group < 0)
                            groups.Add((key, entry, section.Name, trees, formulas, [.. places(part)]));
                        else
                            groups[group].Ranges.AddRange(places(part));
                    }
                }
            }
        }
        var pieces = new List<Piece>();
        foreach (var (_, entry, kind, trees, formulas, made) in groups)
        {
            var merged = Blocks.Merge(made);
            var (newTop, newLeft) = (merged.Min(r => r.Row), merged.Min(r => r.Column));
            var texts = trees.Select((t, i) => t == null ? formulas[i] : FormulaWriter.Write(t, newTop, newLeft)).ToArray();
            pieces.Add(new Piece(new XElement(entry), kind, merged, texts));
        }
        return pieces;
    }

    /// <summary>A format by condition for each of its rules.</summary>
    static IEnumerable<XElement> Rules(XElement format)
    {
        var count = format.Elements().Count(e => e.Name.LocalName == "cfRule");
        if (count <= 1)
        {
            yield return format;
            yield break;
        }
        for (var i = 0; i < count; i++)
        {
            var single = new XElement(format);
            var rules = single.Elements().Where(e => e.Name.LocalName == "cfRule").ToList();
            for (var j = 0; j < rules.Count; j++)
            {
                if (j != i)
                    rules[j].Remove();
            }
            yield return single;
        }
    }

    /// <summary>
    /// A format by condition or a validation without its ranges, formulas, priorities and ids, and with the formats
    /// its rules set in place of their numbers: what two alike share.
    /// </summary>
    static string Signature(XElement entry, bool conditions, List<string>? differential = null)
    {
        var copy = new XElement(entry);
        copy.SetAttributeValue("sqref", null);
        foreach (var rule in copy.Elements().Where(e => e.Name.LocalName == "cfRule"))
        {
            if (differential != null && int.TryParse((string?)rule.Attribute("dxfId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var id) && id >= 0 && id < differential.Count)
                rule.SetAttributeValue("dxfId", differential[id]);
        }
        foreach (var element in copy.DescendantsAndSelf())
        {
            element.Attributes().Where(a => a.Name.LocalName is "uid" or "priority").Remove();
            if (element.Name.LocalName is "formula" or "formula1" or "formula2")
                element.Value = "";
        }
        if (conditions)
        {
            foreach (var holder in SheetMarkup.Formulas(copy))
                holder.Set("");
        }
        return copy.ToString(SaveOptions.DisableFormatting);
    }

    /// <summary>The formulas of a format by condition (its rules' formulas and thresholds) or of a validation, in order.</summary>
    static string?[] FormulaTexts(XElement entry, bool conditions) => conditions
        ? SheetMarkup.Formulas(entry).Select(h => (string?)h.Text).ToArray()
        : [Child(entry, "formula1")?.Value, Child(entry, "formula2")?.Value];

    static XElement? Child(XElement element, string name) => element.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    /// <summary>
    /// Puts the formats by condition and validations copied in place: each format by condition as a format of its own
    /// (measured: A1:A10 copied from A1:C5 to M30 gives a second format of M30:M34), a validation with one of the sheet
    /// that reads alike where there is one (B1:B10 gives B1:B10 N30:N34), else as one of its own. In a shared workbook
    /// copies have neither (measured).
    /// </summary>
    static void AddPieces(Worksheet sheet, List<Piece> pieces, bool given = false)
    {
        if (pieces.Count == 0 || sheet.Workbook.Refuses)
            return;
        var priority = sheet.Sections.Where(s => s.Name == "conditionalFormatting" && s.Markup != null)
            .Select(s => SheetMarkup.Parse(s.Markup!)).OfType<XElement>()
            .SelectMany(e => e.Elements().Where(r => r.Name.LocalName == "cfRule"))
            .Select(r => int.TryParse((string?)r.Attribute("priority"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var p) ? p : 0)
            .DefaultIfEmpty(0).Max();
        foreach (var piece in pieces.Where(p => p.Kind == "conditionalFormatting"))
        {
            var made = new XElement(piece.Element);
            made.SetAttributeValue("sqref", SheetMarkup.Sqref(piece.Ranges));
            // Cells copied from a pivot table are cells of the sheet.
            made.SetAttributeValue("pivot", null);
            var holders = SheetMarkup.Formulas(made);
            for (var i = 0; i < holders.Count && i < piece.Formulas.Length; i++)
            {
                if (piece.Formulas[i] != null)
                    holders[i].Set(piece.Formulas[i]!);
            }
            foreach (var rule in made.Elements().Where(r => r.Name.LocalName == "cfRule"))
            {
                rule.SetAttributeValue("priority", ++priority);
                // A newer kind's part of the rule (a data bar's) lives in the sheet's extensions with the ranges it had.
                rule.Elements().Where(e => e.Name.LocalName == "extLst").Remove();
            }
            Insert(sheet, "conditionalFormatting", made.ToString(SaveOptions.DisableFormatting));
        }
        var validations = pieces.Where(p => p.Kind == "dataValidations").ToList();
        if (validations.Count == 0)
            return;
        var (section, element) = Section(sheet, "dataValidations");
        foreach (var piece in validations)
        {
            var made = new XElement(piece.Element);
            made.Attributes().Where(a => a.Name.LocalName == "uid").Remove();
            var alike = element.Elements().Where(e => e.Name.LocalName == "dataValidation").FirstOrDefault(e => Alike(e, made, piece));
            if (alike == null)
            {
                made.SetAttributeValue("sqref", SheetMarkup.Sqref(piece.Ranges));
                SetFormulas(made, piece.Formulas);
                element.Add(made);
                continue;
            }
            // Joined: the formulas are written for the first cell of all the ranges.
            RangeRef.TryParseList((string?)alike.Attribute("sqref") ?? "", out var had);
            var (top, left) = (had!.Min(r => r.Row), had!.Min(r => r.Column));
            var trees = FormulaTexts(alike, false).Select(f => f is { Length: > 0 } ? FormulaParser.TryParse(f, top, left) : null).ToArray();
            // A rule given to more cells names them beside those it has, column by column (measured: A1:A3 A4:A5 B1:B3).
            var all = given ? had!.Concat(piece.Ranges).OrderBy(r => r.Column).ThenBy(r => r.Row).ToList() : Blocks.Merge(had!.Concat(piece.Ranges).ToList());
            var (newTop, newLeft) = (all.Min(r => r.Row), all.Min(r => r.Column));
            alike.SetAttributeValue("sqref", SheetMarkup.Sqref(all));
            SetFormulas(alike, trees.Select((t, i) => t == null ? null : FormulaWriter.Write(t, newTop, newLeft)).ToArray());
        }
        Write(sheet, section, element, "dataValidation");

        static void SetFormulas(XElement validation, string?[] formulas)
        {
            string[] names = ["formula1", "formula2"];
            for (var i = 0; i < names.Length && i < formulas.Length; i++)
            {
                if (formulas[i] != null && Child(validation, names[i]) is { } formula)
                    formula.Value = formulas[i]!;
            }
        }
    }

    /// <summary>Adds a validation for cells: to one of the sheet that reads alike, else as one of its own.</summary>
    internal static void AddValidation(Worksheet sheet, XElement element, IReadOnlyList<RangeRef> ranges, string?[] formulas) => AddPieces(sheet, [new Piece(element, "dataValidations", [.. ranges], formulas)], given: true);

    /// <summary>Whether a validation of the sheet is the one copied: alike but for its ranges, its formulas reading alike from the cells.</summary>
    static bool Alike(XElement validation, XElement made, Piece piece)
    {
        if (!RangeRef.TryParseList((string?)validation.Attribute("sqref") ?? "", out var ranges) || ranges.Count == 0)
            return false;
        var (a, b) = (new XElement(validation), new XElement(made));
        foreach (var each in new[] { a, b })
        {
            each.SetAttributeValue("sqref", null);
            each.Attributes().Where(x => x.Name.LocalName == "uid").Remove();
            foreach (var formula in each.Elements().Where(e => e.Name.LocalName is "formula1" or "formula2"))
                formula.Value = "";
        }
        if (!XNode.DeepEquals(a, b))
            return false;
        // The formulas as they read from the first cell of each.
        var (top, left) = (ranges.Min(r => r.Row), ranges.Min(r => r.Column));
        var (pieceTop, pieceLeft) = (piece.Ranges.Min(r => r.Row), piece.Ranges.Min(r => r.Column));
        var theirs = FormulaTexts(validation, false);
        for (var i = 0; i < theirs.Length && i < piece.Formulas.Length; i++)
        {
            var one = theirs[i] is { Length: > 0 } t ? FormulaParser.TryParse(t, top, left) : null;
            var other = piece.Formulas[i] is { Length: > 0 } p ? FormulaParser.TryParse(p, pieceTop, pieceLeft) : null;
            if ((one == null) != (other == null) || one != null && FormulaWriter.Write(one, 0, 0) != FormulaWriter.Write(other!, 0, 0))
                return false;
        }
        return true;
    }

    // ---------------------------------------------------------------- tables

    /// <summary>
    /// The tables copied, with the ids and names of their copies: the next ids after the workbook's highest, the name
    /// with a number one above the new id (measured: Sales gives Sales3 beside one table, as a copied sheet's does).
    /// </summary>
    static List<(Table Table, string Old, string Name, int Id)> TableNames(Workbook book, List<Table> tables)
    {
        var made = new List<(Table, string, string, int)>();
        if (tables.Count == 0)
            return made;
        var names = book.Tables.Select(t => t.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var id = TableMaker.NextId(book) - 1;
        foreach (var table in tables)
        {
            var number = ++id + 1;
            while (names.Contains(table.Name + number.ToString(CultureInfo.InvariantCulture)))
                number++;
            var name = table.Name + number.ToString(CultureInfo.InvariantCulture);
            names.Add(name);
            made.Add((table, table.Name, name, id));
        }
        return made;
    }

    /// <summary>The copies of tables, each a part of its own named by the sheet the copy lies on.</summary>
    static void CopyTables(Workbook book, List<(Table Table, string Old, string Name, int Id)> tables, Worksheet target, int down, int right)
    {
        if (target.Part == null)
            return;
        var package = book.Package;
        var names = tables.ToDictionary(t => t.Old, t => t.Name, StringComparer.OrdinalIgnoreCase);
        var renamer = new Relocation { Tables = names };
        var made = new List<string>();
        foreach (var (table, _, name, id) in tables)
        {
            var document = package.ReadXml(table.Part!);
            var root = document.Root!;
            root.SetAttributeValue("id", id);
            root.SetAttributeValue("name", name);
            root.SetAttributeValue("displayName", name);
            XmlData.XmlBindings.Unbind(root);
            root.Attributes().Where(a => a.Name.LocalName == "uid").Remove();
            var range = Offset(table.Range, down, right);
            root.SetAttributeValue("ref", range.ToMarkup());
            foreach (var element in root.Descendants().Where(e => e.Name.LocalName is "autoFilter" or "sortState" or "sortCondition").ToList())
            {
                if ((string?)element.Attribute("ref") is { } text && RangeRef.TryParse(text, out var area))
                    element.SetAttributeValue("ref", Offset(area, down, right).ToMarkup());
            }
            var first = new CellRef(table.Range.Row + table.HeaderRows, table.Range.Column);
            var moved = new CellRef(range.Row + table.HeaderRows, range.Column);
            foreach (var formula in root.Descendants().Where(e => e.Name.LocalName is "calculatedColumnFormula" or "totalsRowFormula"))
            {
                if (FormulaParser.TryParse(formula.Value, first.Row, first.Column) is { } parsed && renamer.At(parsed, first.Row, first.Column, moved.Row, moved.Column) is { } rewritten)
                    formula.Value = FormulaWriter.Write(rewritten, moved.Row, moved.Column);
            }
            RangeTables.Calculated(target, root, range);
            var part = SheetParts.Free(package, "/xl/tables/table", ".xml");
            var relationship = SheetParts.Add(package, target.Part, part, PackageParts.Bytes(document), TableType, TableContentType);
            AddTablePart(target, relationship);
            book.NewTable(part);
            made.Add(part);
        }
        book.TablesChanged();
        for (var i = 0; i < made.Count; i++)
        {
            if (Array.Find(book.QueryTableParts.All, q => ReferenceEquals(q.Table, tables[i].Table)) is { } query)
                book.QueryTableParts.Copied(query, made[i], target);
        }
    }

    /// <summary>Lists a table part among the sheet's tables.</summary>
    internal static void AddTablePart(Worksheet sheet, string id)
    {
        var (section, element) = Section(sheet, "tableParts");
        element.Add(new XElement(element.Name.Namespace + "tablePart", new XAttribute(XName.Get("id", RelationshipsNamespace), id)));
        Write(sheet, section, element, "tablePart");
    }

    // ---------------------------------------------------------------- sections and relationships

    /// <summary>A section of the sheet as an element to change, one put in at its place where the sheet has none.</summary>
    internal static (SheetSection Section, XElement Element) Section(Worksheet sheet, string name)
    {
        if (sheet.Sections.Find(s => s.Name == name && s.Markup != null) is { } section && SheetMarkup.Parse(section.Markup!) is { } element)
            return (section, element);
        var main = XNamespace.Get(sheet.MainNamespace);
        var made = new XElement(main + name, new XAttribute(XNamespace.Xmlns + "r", RelationshipsNamespace));
        return (Insert(sheet, name, made.ToString(SaveOptions.DisableFormatting)), made);
    }

    /// <summary>Puts a section in at its place among the sheet's sections: after the last of its kind, or of a kind before it.</summary>
    internal static SheetSection Insert(Worksheet sheet, string name, string markup)
    {
        var rank = Array.IndexOf(Order, name);
        var at = 0;
        for (var i = 0; i < sheet.Sections.Count; i++)
        {
            var other = Array.IndexOf(Order, sheet.Sections[i].Name);
            if (other >= 0 && other <= rank)
                at = i + 1;
        }
        var section = new SheetSection(name, markup);
        sheet.Sections.Insert(at, section);
        return section;
    }

    /// <summary>Writes a changed section back, with its count of children; a section left without children goes.</summary>
    internal static void Write(Worksheet sheet, SheetSection section, XElement element, string child)
    {
        var count = element.Elements().Count(e => e.Name.LocalName == child);
        if (count == 0)
        {
            sheet.Sections.Remove(section);
            return;
        }
        if (element.Attribute("count") != null || child is "mergeCell" or "tablePart" or "dataValidation")
            element.SetAttributeValue("count", count);
        section.Markup = element.ToString(SaveOptions.DisableFormatting);
    }

    /// <summary>Takes a relationship of a part away, leaving the part it names.</summary>
    internal static void Unrelate(OpcPackage package, string source, string id)
    {
        var part = OpcPackage.RelationshipsPart(source);
        if (!package.Exists(part))
            return;
        var document = package.ReadXml(part);
        document.Root!.Elements(PackageRelationships + "Relationship").Where(r => (string?)r.Attribute("Id") == id).Remove();
        package.Replace(part, PackageParts.Bytes(document));
    }

    /// <summary>Adds a relationship of a part; gives its id.</summary>
    internal static string AddRelationship(OpcPackage package, string source, string type, string target, bool external)
    {
        var part = OpcPackage.RelationshipsPart(source);
        var document = package.Exists(part) ? package.ReadXml(part) : new XDocument(new XElement(PackageRelationships + "Relationships"));
        var ids = document.Root!.Elements(PackageRelationships + "Relationship").Select(r => (string?)r.Attribute("Id")).ToHashSet();
        var number = ids.Count + 1;
        while (ids.Contains("rId" + number.ToString(CultureInfo.InvariantCulture)))
            number++;
        var id = "rId" + number.ToString(CultureInfo.InvariantCulture);
        var relationship = new XElement(PackageRelationships + "Relationship", new XAttribute("Id", id), new XAttribute("Type", type), new XAttribute("Target", target));
        if (external)
            relationship.SetAttributeValue("TargetMode", "External");
        document.Root.Add(relationship);
        package.Replace(part, PackageParts.Bytes(document));
        return id;
    }
}
