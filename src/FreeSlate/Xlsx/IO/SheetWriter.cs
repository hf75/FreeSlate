using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

/// <summary>
/// Writes a sheet's part from what the sheet holds now: the root's start tag as it was read, the sections in their
/// order (those the sheet did not change as the markup they were), the cells row by row. Texts go to the workbook's
/// table of texts, formulas several cells hold as shared formulas.
/// </summary>
static class SheetWriter
{
    sealed class Group
    {
        public int Index = -1;
        public RangeRef Range;
    }

    /// <param name="sheet">The sheet.</param>
    /// <param name="strings">Where its texts go.</param>
    /// <param name="holder">The workbook whose part it becomes; its own where none is given.</param>
    public static byte[] Write(Worksheet sheet, SharedStrings strings, Workbook? holder = null)
    {
        var output = new XmlOut();
        output.Raw(XmlOut.Declaration).Raw(sheet.RootStart);
        var bounds = sheet.Cells.Bounds();
        var wrote = false;
        // Where the part writes its elements with a prefix, the elements written here name their namespace themselves.
        var space = " xmlns=\"" + XmlOut.Escape(sheet.MainNamespace, attribute: true) + "\"";
        var own = sheet.RootName.Contains(':') && !sheet.RootStart.Contains(space, StringComparison.Ordinal) ? space : "";
        var silent = SaysNothingOfColumns(sheet);
        foreach (var section in sheet.Sections)
        {
            if (silent && section.Name is "cols" or "sheetData")
            {
                var digits = sheet.Workbook.Culture.Words.ColumnDigits;
                output.Raw("<sheetFormatPr").Raw(own).Raw(digits == 8 ? "" : FormattableString.Invariant($" baseColWidth=\"{digits}\"")).Raw(" defaultRowHeight=\"15\"/>");
                silent = false;
            }
            switch (section.Name)
            {
                case "sheetData":
                    WriteData(output, sheet, strings, own, holder);
                    wrote = true;
                    break;
                case "dimension":
                    output.Raw("<dimension").Raw(own).Raw(" ref=\"").Raw((bounds ?? new RangeRef(0, 0, 0, 0)).ToMarkup()).Raw("\"/>");
                    break;
                default:
                    output.Raw(sheet.Markup(section));
                    break;
            }
        }
        if (!wrote && bounds != null)
            throw new InvalidOperationException("The sheet has cells and no place for them.");
        output.Raw("</").Raw(sheet.RootName).Raw(">");
        return output.ToArray();
    }

    /// <summary>
    /// Whether a sheet of a new workbook does not say how wide its columns are; its file does then. Each Excel gives a sheet that says
    /// nothing about it the width its own language has for new ones: columns of 8 digits would have 10 in German (measured), and the
    /// charts above them would be wider.
    /// </summary>
    public static bool SaysNothingOfColumns(Worksheet sheet) =>
        sheet.Workbook.New && sheet is { HasCells: true, Part: not null } && !sheet.Sections.Exists(s => s.Name == "sheetFormatPr");

    static void WriteData(XmlOut output, Worksheet sheet, SharedStrings strings, string own, Workbook? holder)
    {
        var cells = sheet.Cells;
        // A sheet shown in a named view is written with the rows hidden it hides itself.
        var ownRows = Sorting.NamedViewPart.OwnRows(sheet);
        var groups = Groups(cells);
        var next = 0;
        Span<char> place = stackalloc char[16];
        output.Raw("<sheetData").Raw(own).Raw(">");
        for (var r = 0; r < cells.RowCount; r++)
        {
            if (cells.Row(r) is not { } row)
                continue;
            output.Raw("<row r=\"").Number(r + 1).Raw("\"");
            if (row.Style != 0)
                output.Attribute("s", row.Style);
            if ((row.Flags & RowFlags.CustomFormat) != 0)
                output.Raw(" customFormat=\"1\"");
            if (!double.IsNaN(row.Height))
                output.Attribute("ht", row.Height);
            var hidden = (row.Flags & RowFlags.Hidden) != 0;
            if (ownRows?.Invoke(r, hidden) ?? hidden)
                output.Raw(" hidden=\"1\"");
            if ((row.Flags & RowFlags.CustomHeight) != 0)
                output.Raw(" customHeight=\"1\"");
            if (row.OutlineLevel != 0)
                output.Attribute("outlineLevel", row.OutlineLevel);
            if ((row.Flags & RowFlags.Collapsed) != 0)
                output.Raw(" collapsed=\"1\"");
            if ((row.Flags & RowFlags.ThickTop) != 0)
                output.Raw(" thickTop=\"1\"");
            if ((row.Flags & RowFlags.ThickBottom) != 0)
                output.Raw(" thickBot=\"1\"");
            if ((row.Flags & RowFlags.Phonetic) != 0)
                output.Raw(" ph=\"1\"");
            if (!double.IsNaN(row.Descent) && sheet.DescentPrefix is { Length: > 0 } prefix)
                output.Raw(" ").Raw(prefix).Raw(":dyDescent=\"").Number(row.Descent).Raw("\"");
            if (row.Count == 0)
            {
                output.Raw("/>");
                continue;
            }
            output.Raw(">");
            for (var i = 0; i < row.Count; i++)
            {
                ref readonly var cell = ref row.Cells[i];
                var c = cell.Column;
                output.Raw("<c r=\"").Raw(place[..new CellRef(r, c).Write(place)]).Raw("\"");
                if (cell.Style != 0)
                    output.Attribute("s", cell.Style);
                var formula = cell.Formula;
                var text = cell.TextItem;
                // A calculated text is written with its cell: one that points into the shared texts reads as an error there.
                var calculated = formula != null || (cell.Flags & (CellFlags.ArrayPart | CellFlags.TableAnchor)) != 0;
                switch (cell.Kind)
                {
                    case ValueKind.Text: output.Raw(calculated ? " t=\"str\"" : " t=\"s\""); break;
                    case ValueKind.Logical: output.Raw(" t=\"b\""); break;
                    case ValueKind.Error: output.Raw(" t=\"e\""); break;
                }
                var extra = (cell.Flags & CellFlags.Extra) != 0 ? sheet.Extras.GetValueOrDefault(Grid.Key(r, c)) : null;
                // Another workbook has metadata of its own, where these numbers mean something else.
                var (cm, vm) = holder != null ? (0u, 0u) : (extra?.CellMetadata ?? 0, extra?.ValueMetadata ?? 0);
                // What the cell's own markup cannot say stands in the workbook's metadata: that a formula is a dynamic array, which rich value the cell holds, which of the newer errors a value is.
                if (cm == 0 && (cell.Flags & CellFlags.ArrayAnchor) != 0 && sheet.Arrays.GetValueOrDefault(Grid.Key(r, c)) is { Dynamic: true })
                    cm = (holder ?? sheet.Workbook).Metadata.DynamicArray();
                if (cell.Rich is { } rich)
                    vm = (holder ?? sheet.Workbook).Metadata.NumberOf(rich);
                // The connection of a cube is this workbook's alone.
                else if (holder == null && cell.Cube is { } cube)
                    vm = sheet.Workbook.Metadata.CubeValue(cube);
                else if (vm == 0 && cell.Kind == ValueKind.Error)
                    vm = (holder ?? sheet.Workbook).Metadata.ErrorValue((CellError)(byte)cell.Number);
                if (cm != 0)
                    output.Attribute("cm", (int)cm);
                if (vm != 0)
                    output.Attribute("vm", (int)vm);
                if (extra is { Phonetic: true })
                    output.Raw(" ph=\"1\"");
                var table = (cell.Flags & CellFlags.TableAnchor) != 0 ? sheet.DataTables.GetValueOrDefault(Grid.Key(r, c)) : null;
                // A cell an array formula fills says with an empty formula that it is calculated every time.
                var always = formula == null && table == null && (cell.Flags & CellFlags.Always) != 0;
                if (cell.Kind == ValueKind.Empty && formula == null && table == null && !always && extra?.Extensions == null)
                {
                    output.Raw("/>");
                    continue;
                }
                output.Raw(">");
                if (formula != null)
                    WriteFormula(output, sheet, in cell, formula, r, c, groups, ref next, extra);
                else if (table != null)
                {
                    output.Raw("<f t=\"dataTable\"").Attribute("ref", table.Range.ToMarkup());
                    if (table.TwoDimensional) output.Raw(" dt2D=\"1\"");
                    if (table.RowInput) output.Raw(" dtr=\"1\"");
                    if (table.Deleted1) output.Raw(" del1=\"1\"");
                    if (table.Deleted2) output.Raw(" del2=\"1\"");
                    if (table.Input1 != null) output.Attribute("r1", table.Input1);
                    if (table.Input2 != null) output.Attribute("r2", table.Input2);
                    if (table.Always) output.Raw(" ca=\"1\"");
                    output.Raw("/>");
                }
                else if (always)
                    output.Raw("<f ca=\"1\"/>");
                switch (cell.Kind)
                {
                    case ValueKind.Number:
                        output.Raw("<v>").Number(cell.Number).Raw("</v>");
                        break;
                    case ValueKind.Logical:
                        output.Raw(cell.Number != 0 ? "<v>1</v>" : "<v>0</v>");
                        break;
                    case ValueKind.Error:
                        output.Raw("<v>").Raw(cell.StoredError.Stored()).Raw("</v>");
                        break;
                    case ValueKind.Text when calculated:
                        var characters = XString.Encode(text!.ToString()!);
                        output.Raw(NeedsPreserve(characters) ? "<v xml:space=\"preserve\">" : "<v>").Text(characters).Raw("</v>");
                        break;
                    case ValueKind.Text:
                        output.Raw("<v>").Number(strings.Place(text!)).Raw("</v>");
                        break;
                }
                if (extra?.Extensions != null)
                    output.Raw(extra.Extensions);
                output.Raw("</c>");
            }
            output.Raw("</row>");
        }
        output.Raw("</sheetData>");
    }

    static bool NeedsPreserve(string text) => text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1]));

    /// <summary>Writes a cell's formula, but for one that is longer than a file may hold it: the cell then has its value alone.</summary>
    static void WriteFormula(XmlOut output, Worksheet sheet, in Cell cell, Formula formula, int r, int c, Dictionary<Formula, Group>? groups, ref int next, CellExtra? extra)
    {
        var own = formula.Row == r && formula.Column == c;
        var array = (cell.Flags & CellFlags.ArrayAnchor) != 0 ? sheet.Arrays.GetValueOrDefault(Grid.Key(r, c)) : null;
        var group = array == null ? groups?.GetValueOrDefault(formula) : null;
        var assigned = extra is { AssignsName: true } ? MacroSheetText.Assigned(formula.Text) : null;
        var written = group is { Index: >= 0 };
        var text = written ? "" : assigned ?? sheet.Workbook.SavedFormula(own ? formula.Text : FormulaText.At(formula, r, c));
        if (text.Length > Openable.LongestFormula)
            return;
        output.Raw("<f");
        if (array != null)
        {
            output.Raw(" t=\"array\"").Attribute("ref", array.Range.ToMarkup());
            if (array.Always)
                output.Raw(" aca=\"1\"");
        }
        else if (group != null)
        {
            output.Raw(" t=\"shared\"");
            if (!written)
            {
                // The first cell of those that hold the formula writes it; the others name it.
                group.Index = next++;
                output.Attribute("ref", group.Range.ToMarkup());
            }
            output.Attribute("si", group.Index);
        }
        if ((cell.Flags & CellFlags.Always) != 0)
            output.Raw(" ca=\"1\"");
        if (assigned != null)
            output.Raw(" bx=\"1\"");
        if (written)
        {
            output.Raw("/>");
            return;
        }
        output.Raw(NeedsPreserve(text) ? " xml:space=\"preserve\">" : ">").Text(text).Raw("</f>");
    }

    /// <summary>The formulas more than one cell holds, each with the rectangle around its cells; null where there are none.</summary>
    static Dictionary<Formula, Group>? Groups(CellStore cells)
    {
        Dictionary<Formula, Group>? groups = null;
        for (var r = 0; r < cells.RowCount; r++)
        {
            if (cells.Row(r) is not { } row)
                continue;
            for (var i = 0; i < row.Count; i++)
            {
                ref readonly var cell = ref row.Cells[i];
                if ((cell.Flags & (CellFlags.Formula | CellFlags.ArrayAnchor)) != CellFlags.Formula || cell.Formula is not { } formula)
                    continue;
                var c = cell.Column;
                // One that reads another workbook Excel writes for every cell (measured).
                if (formula.Row == r && formula.Column == c || ExternalLinks.NamesOne(formula.Text))
                    continue;
                groups ??= new Dictionary<Formula, Group>(ReferenceEqualityComparer.Instance);
                if (groups.TryGetValue(formula, out var group))
                    group.Range = group.Range.Union(new RangeRef(r, c, r, c));
                else
                    groups[formula] = new Group { Range = new RangeRef(r, c, r, c) };
            }
        }
        if (groups == null)
            return null;
        // The cell the formula's text was written for is one of them where it still holds the formula.
        foreach (var (formula, group) in groups)
        {
            ref readonly var home = ref cells.Find(formula.Row, formula.Column);
            if (!System.Runtime.CompilerServices.Unsafe.IsNullRef(in home) && (home.Flags & CellFlags.ArrayAnchor) == 0 && ReferenceEquals(home.Formula, formula))
                group.Range = group.Range.Union(new RangeRef(formula.Row, formula.Column, formula.Row, formula.Column));
        }
        return groups;
    }
}
