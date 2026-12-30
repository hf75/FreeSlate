using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;
using FreeSlate.Xlsx.Xlsb;

namespace FreeSlate.Xlsx.Ods;

// A sheet as a table: its columns, its rows with their cells, and what lies over them.
sealed partial class OdsWriter
{
    /// <summary>What a column has: its width, format and place in the outline.</summary>
    readonly record struct ColumnState(double Points, int Format, bool Hidden, int Level, bool Breaks, bool Title);

    /// <summary>What a range of cells is besides its cells.</summary>
    enum AreaKind
    {
        Validation,
        Condition,
        Merged,
        Styled,
    }

    readonly record struct Area(RangeRef Range, AreaKind Kind, int Index);

    /// <summary>Columns next to each other whose cells in a row all lie in the same areas.</summary>
    readonly record struct Stretch(int First, int Last, int Conditions, string? Validation, RangeRef? Merged, bool Styled);

    /// <summary>What a row has besides its cells.</summary>
    readonly record struct RowState(string Style, bool Hidden, bool Filtered, int Level, bool Title);

    /// <summary>The sheet being written, and what is looked up again and again while it is.</summary>
    sealed class Sheet
    {
        public required Worksheet Of;
        public ColumnState[] Columns = [];
        public string[] ColumnStyles = [];
        /// <summary>For each column the last one of the run it begins or is in, whose cells without anything are alike.</summary>
        public int[] ColumnEnds = [];
        public List<Area> Areas = [];
        public List<string> Validations = [];
        public IReadOnlyList<ConditionalFormat> Conditions = [];
        public (string Condition, string Style, string? Base, string Print)?[] Maps = [];
        public readonly Dictionary<string, int> ConditionSets = new(StringComparer.Ordinal);
        public readonly SortedDictionary<int, SortedDictionary<int, Special>> Specials = [];
        public readonly Dictionary<long, Hyperlink> Links = [];
        public readonly List<Hyperlink> WideLinks = [];

        /// <summary>The drawings that hang on no cell, each with the number of those that lie below it.</summary>
        public readonly List<(SheetDrawing Drawing, int Height)> Loose = [];
        public SheetTables? Styled;

        public Special At(int row, int column)
        {
            if (!Specials.TryGetValue(row, out var line))
                Specials[row] = line = [];
            if (!line.TryGetValue(column, out var special))
                line[column] = special = new Special();
            return special;
        }

        public Hyperlink? Link(int row, int column) =>
            Links.TryGetValue(Grid.Key(row, column), out var link) ? link : WideLinks.Count == 0 ? null : WideLinks.Find(l => l.Range.Contains(row, column));
    }

    /// <summary>What is fastened to a cell: a note, the arrows of the auditing and a circle, and the drawings that begin in it.</summary>
    sealed class Special
    {
        public CellNote? Note;
        public System.Xml.Linq.XElement? Comment;
        public SheetNotes.Box? Box;
        public DateTime? Written;
        public readonly List<Auditing.SheetMarks.Arrow> Arrows = [];
        public bool Circled;
        public List<(SheetDrawing Drawing, int Height)> Drawings = [];
    }

    void Table(Worksheet of)
    {
        of.Load();
        told?.Tables.Add(new OdsTable(of.Origin)
        {
            Reach = (from, across, down) => Reached(Exactly(of), from, across, down) is { } end
                ? (OdsFormulaWriter.Address(of, new RangeRef(end.Row, end.Column, end.Row, end.Column)), end.Left, end.Top) : null,
            Corner = cell => Exactly(of).Place((cell.Column, 0, cell.Row, 0)) is var (left, top) ? (left / Odf.OdfUnits.EmuPerPoint, top / Odf.OdfUnits.EmuPerPoint) : default,
        });
        var visible = of.Visibility == SheetVisibility.Visible;
        var tab = of.TabColor is { } color ? book.Styles.Resolve(color) : null;
        var page = Page(of);
        body.Start("table:table").Attr("table:name", of.Name).Attr("table:style-name", styles.Table(page, visible, tab, of.HasCells && of.View.RightToLeft));
        var locked = Refusals.ProtectionOf(of) != null;
        if (locked)
            body.Attr("table:protected", "true");
        Said(Key(of));
        if (!of.HasCells)
        {
            // OpenDocument has no sheets without cells: the chart stands on an empty one.
            if (!of.IsPrinted)
                body.Attr("table:print", "false");
            Forms(of);
            Overlay(of, [.. of.Drawings.Select((d, i) => (d, i))]);
            body.Start("table:table-column").End().Start("table:table-row").Start("table:table-cell").End().End().End();
            return;
        }
        var print = PrintSettings.Read(of);
        if (print.Areas.Count > 0)
            body.Attr("table:print-ranges", string.Join(" ", print.Areas.Select(a => OdsFormulaWriter.Address(of, a))));
        if (!of.IsPrinted)
            body.Attr("table:print", "false");
        if (locked)
            Allow(of.Allowances);
        var sheet = new Sheet { Of = of };
        Gather(sheet);
        Forms(of);
        Overlay(of, sheet.Loose);
        Columns(sheet, print);
        Rows(sheet, print);
        Names(of);
        Conditions(of, sheet.Conditions);
        Sparklines(of);
        var hidden = of.Scenarios.Count > 0 ? styles.Table(page, false, null, false) : "";
        if (told == null)
        {
            body.End();
            Scenarios(of, hidden);
            return;
        }
        // What is told of a sheet stands in it, that the tables are those of the sheets.
        if (of.Scenarios.Count > 0)
        {
            body.Start("fs:scenarios");
            Scenarios(of, hidden);
            body.End();
        }
        body.End();
    }

    /// <summary>What users of a protected sheet may be allowed to do: LibreOffice's words for it, and our own for what it does not know. Excel reads none of them and allows to select cells.</summary>
    internal static readonly (SheetAllowances Allowance, string Word, bool Own)[] Allowed =
    [
        (SheetAllowances.SelectLockedCells, "select-protected-cells", false), (SheetAllowances.SelectUnlockedCells, "select-unprotected-cells", false),
        (SheetAllowances.InsertColumns, "insert-columns", false), (SheetAllowances.InsertRows, "insert-rows", false), (SheetAllowances.DeleteColumns, "delete-columns", false),
        (SheetAllowances.DeleteRows, "delete-rows", false), (SheetAllowances.AutoFilter, "use-autofilter", false), (SheetAllowances.PivotTables, "use-pivot", false),
        (SheetAllowances.FormatCells, "format-cells", true), (SheetAllowances.FormatColumns, "format-columns", true), (SheetAllowances.FormatRows, "format-rows", true),
        (SheetAllowances.InsertHyperlinks, "insert-hyperlinks", true), (SheetAllowances.Sort, "sort", true), (SheetAllowances.EditObjects, "edit-objects", true),
        (SheetAllowances.EditScenarios, "edit-scenarios", true),
    ];

    void Allow(SheetAllowances allowances)
    {
        var said = Allowed.Where(a => (allowances & a.Allowance) != 0).ToList();
        body.Start("loext:table-protection").Attr("xmlns:fs", told == null && said.Exists(a => a.Own) ? Docx.Wml.Own.NamespaceName : null);
        foreach (var (_, word, own) in said)
            body.Attr((own ? "fs:" : "loext:") + word, "true");
        body.End();
    }

    /// <summary>The ranges with rules, the merged cells, notes, links and drawings.</summary>
    void Gather(Sheet sheet)
    {
        var of = sheet.Of;
        foreach (var (ranges, name) in validations[of])
        {
            sheet.Validations.Add(name);
            sheet.Areas.AddRange(ranges.Select(r => new Area(r, AreaKind.Validation, sheet.Validations.Count - 1)));
        }
        sheet.Conditions = of.ConditionalRules;
        sheet.Maps = new (string, string, string?, string)?[sheet.Conditions.Count];
        for (var i = 0; i < sheet.Conditions.Count; i++)
        {
            if ((sheet.Maps[i] = Map(of, sheet.Conditions[i])) == null)
                continue;
            var index = i;
            sheet.Areas.AddRange(sheet.Conditions[i].Ranges.Select(r => new Area(r, AreaKind.Condition, index)));
        }
        sheet.Areas.AddRange(of.MergedRanges.Select(r => new Area(r, AreaKind.Merged, 0)));
        if (!of.StyledTables.IsEmpty)
        {
            sheet.Styled = of.StyledTables;
            sheet.Areas.AddRange(sheet.Styled.Areas.Select(r => new Area(r, AreaKind.Styled, 0)));
        }
        sheet.Areas.Sort((a, b) => a.Range.Row.CompareTo(b.Range.Row));
        var notes = of.Notes;
        foreach (var note in notes)
            sheet.At(note.Cell.Row, note.Cell.Column).Note = note;
        if (notes.Count > 0)
        {
            foreach (var note in CommentEdits.Notes(of, new RangeRef(0, 0, Grid.Rows - 1, Grid.Columns - 1)))
                sheet.At(note.Cell.Row, note.Cell.Column).Comment = note.Comment;
            foreach (var box in SheetNotes.Read(of)?.Boxes ?? [])
                sheet.At(box.Cell.Row, box.Cell.Column).Box = box;
        }
        // A thread of comments, for which the format has no words, comes as a note of all that was written.
        foreach (var thread in of.Comments)
        {
            var special = sheet.At(thread.Cell.Row, thread.Cell.Column);
            (special.Comment, special.Box) = (null, null);
            special.Note = new CellNote(thread.Cell, string.Join('\n', thread.Comments.Select(c => of.Workbook.Person(c.Author) + ": " + c.Text)), thread.Author, false);
            special.Written = thread.Comments.FirstOrDefault()?.Date;
        }
        Marks(sheet);
        foreach (var (drawing, height) in of.Drawings.Select((d, i) => (d, i)))
            (told == null && Hangs(drawing) && Begins(of, drawing) is { } from ? sheet.At(from.Row, from.Column).Drawings : sheet.Loose).Add((drawing, height));
        foreach (var link in of.Hyperlinks)
        {
            if (link.Range.Count > 1000)
            {
                sheet.WideLinks.Add(link);
                continue;
            }
            for (var r = link.Range.Row; r <= link.Range.LastRow; r++)
            {
                for (var c = link.Range.Column; c <= link.Range.LastColumn; c++)
                    sheet.Links[Grid.Key(r, c)] = link;
            }
        }
    }

    // ---------------------------------------------------------------- columns

    void Columns(Sheet sheet, PrintSettings print)
    {
        var of = sheet.Of;
        var columns = sheet.Columns = new ColumnState[Grid.Columns];
        var standard = of.ColumnPixels(Grid.Columns - 1) is > 0 and var last ? last : of.OwnPixels(Grid.Columns - 1);
        Array.Fill(columns, new ColumnState(standard * 0.75, 0, false, 0, false, false));
        foreach (var (first, end, look) in ColumnList.Read(of).Runs)
            Array.Fill(columns, new ColumnState(of.OwnPixels(first) * 0.75, look.Style, look.Hidden, Math.Min(look.Level, 7), false, false), first, end - first + 1);
        foreach (var at in print.ColumnBreaks.Where(b => b < Grid.Columns))
            columns[at] = columns[at] with { Breaks = true };
        if (print.TitleColumns is { } titles)
        {
            for (var c = titles.First; c <= titles.Last; c++)
                columns[c] = columns[c] with { Title = true };
        }
        sheet.ColumnStyles = new string[Grid.Columns];
        sheet.ColumnEnds = new int[Grid.Columns];
        var outline = new Outline(told == null ? body : null, "table:table-column-group", "table:table-header-columns");
        for (var c = 0; c < Grid.Columns;)
        {
            var state = columns[c];
            var end = c + 1;
            while (end < Grid.Columns && columns[end] == state)
                end++;
            var style = styles.Cell(state.Format).Name;
            Array.Fill(sheet.ColumnStyles, style, c, end - c);
            Array.Fill(sheet.ColumnEnds, end - 1, c, end - c);
            outline.To(state.Level, state.Title, level => All(columns, c, s => s.Level >= level, s => s.Hidden));
            var (look, shown) = (styles.Column(state.Points, state.Breaks), state.Hidden ? "collapse" : null);
            if (told != null)
                told.Tables[^1].Columns.Add(new OdsLines(c, end - c, look, style, shown, outline.Path, ""));
            else
                body.Start("table:table-column").Attr("table:style-name", look).Attr("table:number-columns-repeated", end - c, 1).Attr("table:default-cell-style-name", style).Attr("table:visibility", shown).End();
            c = end;
        }
        outline.To(0, false, _ => false);
    }

    /// <summary>Whether everything from a place on that belongs to the same group is hidden.</summary>
    static bool All(ColumnState[] states, int from, Func<ColumnState, bool> belongs, Func<ColumnState, bool> hidden)
    {
        for (var i = from; i < states.Length && belongs(states[i]); i++)
        {
            if (!hidden(states[i]))
                return false;
        }
        return true;
    }

    /// <summary>The elements around rows or columns: a group for each level of the outline, within them those that repeat on every page.</summary>
    /// <param name="output">Where they are written; null where only the way to a row or column is asked for.</param>
    sealed class Outline(Markup? output, string group, string header)
    {
        int depth;
        bool titled;
        readonly StringBuilder groups = new();

        /// <summary>The groups what comes next stands in, the outermost first, 1 for a closed one, and t where it repeats.</summary>
        public string Path => titled ? groups + "t" : groups.ToString();

        public void To(int level, bool title, Func<int, bool> closed)
        {
            if (titled && (!title || level != depth))
            {
                output?.End();
                titled = false;
            }
            for (; depth > level; depth--)
            {
                output?.End();
                groups.Length--;
            }
            while (depth < level)
            {
                depth++;
                var shut = closed(depth);
                output?.Start(group).Attr("table:display", shut ? "false" : null);
                groups.Append(shut ? '1' : '0');
            }
            if (title && !titled)
            {
                output?.Start(header);
                titled = true;
            }
        }
    }

    // ---------------------------------------------------------------- rows

    /// <summary>The cells of a row, and of the row before it, which the next is held against: rows alike are written once.</summary>
    Markup line = Markup.Piece(), before = Markup.Piece();

    void Rows(Sheet sheet, PrintSettings print)
    {
        var of = sheet.Of;
        var cells = of.Cells;
        var filters = FilteredAreas(of);
        var fitting = new Fitting(of);
        var outline = new Outline(told == null ? body : null, "table:table-row-group", "table:table-header-rows");
        var titles = print.TitleRows ?? (-1, -1);

        // The rows where something begins or ends that makes the next row unlike this one.
        var edges = new SortedSet<int> { Grid.Rows };
        foreach (var area in sheet.Areas)
        {
            edges.Add(area.Range.Row);
            edges.Add(area.Range.LastRow + 1);
            // The first row of merged cells has the cell that covers the others.
            if (area.Kind == AreaKind.Merged)
                edges.Add(area.Range.Row + 1);
        }
        foreach (var row in sheet.Specials.Keys)
        {
            edges.Add(row);
            edges.Add(row + 1);
        }
        foreach (var row in print.RowBreaks)
        {
            edges.Add(row);
            edges.Add(row + 1);
        }
        if (titles.Item1 >= 0)
        {
            edges.Add(titles.Item1);
            edges.Add(titles.Item2 + 1);
        }
        var stops = edges.Where(e => e <= Grid.Rows).ToArray();
        var stop = 0;
        var breaks = print.RowBreaks.ToHashSet();
        var nextArea = 0;
        var active = new List<Area>();
        var stretches = new List<Stretch> { new(0, Grid.Columns - 1, 0, null, null, false) };

        var held = (State: default(RowState), Count: 0, Once: false);
        void Flush()
        {
            if (held.Count == 0)
                return;
            var (state, count, _) = held;
            outline.To(state.Level, state.Title, level => RowsHidden(of, written, level));
            var shown = state.Filtered ? "filter" : state.Hidden ? "collapse" : null;
            if (told != null)
                told.Tables[^1].Rows.Add(new OdsLines(written, count, state.Style, null, shown, outline.Path, Encoding.UTF8.GetString(before.Written)));
            else
                body.Start("table:table-row").Attr("table:style-name", state.Style).Attr("table:number-rows-repeated", count, 1).Attr("table:visibility", shown).Raw(before.Written).End();
            written += count;
            held.Count = 0;
        }
        written = 0;
        // A sheet shown in a named view is written with the rows hidden it hides itself.
        var ownRows = Sorting.NamedViewPart.OwnRows(of);
        for (var r = 0; r < Grid.Rows;)
        {
            while (stop < stops.Length && stops[stop] <= r)
                stop++;
            var until = stop < stops.Length ? stops[stop] : Grid.Rows;
            if (sheet.Areas.Count > 0 && (r == 0 || stops.AsSpan().BinarySearch(r) >= 0))
            {
                active.RemoveAll(a => a.Range.LastRow < r);
                while (nextArea < sheet.Areas.Count && sheet.Areas[nextArea].Range.Row <= r)
                {
                    if (sheet.Areas[nextArea].Range.LastRow >= r)
                        active.Add(sheet.Areas[nextArea]);
                    nextArea++;
                }
                Split(sheet, active, stretches);
            }
            var row = cells.Row(r);
            var count = 1;
            if (row == null)
            {
                // Rows the sheet has nothing of, up to the next it has something of. Those of a table show its stripes one by one.
                if (!stretches.Exists(s => s.Styled))
                {
                    while (r + count < until && cells.Row(r + count) == null)
                    {
                        if (r + count >= cells.RowCount)
                        {
                            count = until - r;
                            break;
                        }
                        count++;
                    }
                }
            }
            var hidden = row == null ? cells.HidesNew : (row.Flags & RowFlags.Hidden) != 0;
            hidden = ownRows?.Invoke(r, hidden) ?? hidden;
            var own = row != null && !double.IsNaN(row.Height);
            var fits = row != null && fitting.Follows(row);
            var height = own ? row!.Height : fits ? fitting.Row(r) * 0.75 : fitting.UnlistedPoints;
            var custom = own ? (row!.Flags & RowFlags.CustomHeight) != 0 : fitting.SetsRows && !fits;
            var state = new RowState(styles.Row(height, !custom, breaks.Contains(r)), hidden, hidden && filters.Exists(f => r > f.Row && r <= f.LastRow), Math.Min((int)(row?.OutlineLevel ?? 0), 7), r >= titles.Item1 && r <= titles.Item2 && titles.Item1 >= 0);
            line.Clear();
            var once = Cells(sheet, r, row, stretches);
            if (held.Count > 0 && !once && !held.Once && state == held.State && line.Written.SequenceEqual(before.Written))
                held.Count += count;
            else
            {
                Flush();
                (line, before) = (before, line);
                held = (state, count, once);
            }
            r += count;
        }
        Flush();
        outline.To(0, false, _ => false);
    }

    /// <summary>The number of rows written of the sheet.</summary>
    int written;

    static bool RowsHidden(Worksheet sheet, int from, int level)
    {
        for (var r = from; sheet.Cells.Row(r) is { } row && row.OutlineLevel >= level; r++)
        {
            if ((row.Flags & RowFlags.Hidden) == 0)
                return false;
        }
        return true;
    }

    /// <summary>The ranges whose hidden rows a filter hides.</summary>
    static List<RangeRef> FilteredAreas(Worksheet sheet)
    {
        static bool Filters(System.Xml.Linq.XElement? filter) => filter != null && filter.Elements().Any(e => e.Name.LocalName == "filterColumn");
        var areas = new List<RangeRef>();
        if (sheet.AutoFilterRange is { } own && Filters(Sorting.Filtering.Markup(sheet)))
            areas.Add(own);
        areas.AddRange(sheet.Tables.Where(t => Filters(Sorting.Filtering.Markup(t))).Select(t => t.Range));
        return areas;
    }

    /// <summary>Divides the columns of a row where the areas it crosses begin and end.</summary>
    void Split(Sheet sheet, List<Area> active, List<Stretch> stretches)
    {
        stretches.Clear();
        if (active.Count == 0)
        {
            stretches.Add(new Stretch(0, Grid.Columns - 1, 0, null, null, false));
            return;
        }
        var ordered = active.OrderBy(a => a.Range.Column).ToList();
        var points = new SortedSet<int> { 0 };
        foreach (var area in ordered)
        {
            points.Add(area.Range.Column);
            if (area.Range.LastColumn + 1 < Grid.Columns)
                points.Add(area.Range.LastColumn + 1);
        }
        var over = new List<Area>();
        var next = 0;
        var bounds = points.ToArray();
        for (var i = 0; i < bounds.Length; i++)
        {
            var (from, to) = (bounds[i], i + 1 < bounds.Length ? bounds[i + 1] - 1 : Grid.Columns - 1);
            over.RemoveAll(a => a.Range.LastColumn < from);
            while (next < ordered.Count && ordered[next].Range.Column <= from)
                over.Add(ordered[next++]);
            string? validation = null;
            RangeRef? merged = null;
            var styled = false;
            List<int>? conditions = null;
            foreach (var area in over)
            {
                switch (area.Kind)
                {
                    case AreaKind.Validation:
                        validation ??= sheet.Validations[area.Index];
                        break;
                    case AreaKind.Condition:
                        (conditions ??= []).Add(area.Index);
                        break;
                    case AreaKind.Merged:
                        merged = area.Range;
                        break;
                    default:
                        styled = true;
                        break;
                }
            }
            stretches.Add(new Stretch(from, to, conditions == null ? 0 : Set(sheet, conditions), validation, merged, styled));
        }
    }

    /// <summary>The number the styles know a set of conditions by.</summary>
    int Set(Sheet sheet, List<int> rules)
    {
        rules.Sort();
        var key = string.Join(",", rules);
        if (!sheet.ConditionSets.TryGetValue(key, out var set))
            sheet.ConditionSets[key] = set = styles.Conditions([.. rules.Distinct().Select(i => sheet.Maps[i]!.Value)]);
        return set;
    }

    // ---------------------------------------------------------------- cells

    /// <summary>Cells alike without anything in them, not written yet.</summary>
    (string? Style, string? Validation, bool Covered, int Count) blanks;

    void FlushBlanks()
    {
        if (blanks.Count == 0)
            return;
        line.Start(blanks.Covered ? "table:covered-table-cell" : "table:table-cell").Attr("table:number-columns-repeated", blanks.Count, 1).Attr("table:style-name", blanks.Style)
            .Attr("table:content-validation-name", blanks.Validation).End();
        blanks.Count = 0;
    }

    /// <summary>Writes the cells of a row; true where the row cannot stand for one like it (it has a formula, a note, a merged range).</summary>
    bool Cells(Sheet sheet, int r, Row? row, List<Stretch> stretches)
    {
        var once = false;
        var cells = row == null ? default : row.Cells;
        var index = 0;
        // A row's own format counts for the cells that are not there; those that are have theirs.
        var rowFormat = row != null && (row.Flags & RowFlags.CustomFormat) != 0 ? row.Style : -1;
        var specials = sheet.Specials.GetValueOrDefault(r);
        var special = specials == null ? null : specials.Keys.ToArray();
        var nextSpecial = 0;
        blanks.Count = 0;
        foreach (var stretch in stretches)
        {
            if (stretch.Merged is { } merged && r == merged.Row)
                once = true;
            for (var c = stretch.First; c <= stretch.Last;)
            {
                while (index < cells.Length && cells[index].Column < c)
                    index++;
                while (special != null && nextSpecial < special.Length && special[nextSpecial] < c)
                    nextSpecial++;
                var here = index < cells.Length && cells[index].Column == c;
                var fastened = special != null && nextSpecial < special.Length && special[nextSpecial] == c ? specials![c] : null;
                var format = here ? cells[index].Style : rowFormat >= 0 ? rowFormat : sheet.Columns[c].Format;
                var anchor = stretch.Merged is { } range && range.Row == r && range.Column == c;
                var covered = stretch.Merged != null && !anchor;
                var (style, type) = stretch.Styled || anchor ? styles.Cell(Shown(sheet, r, c, format, stretch, anchor), stretch.Conditions) : styles.Cell(format, stretch.Conditions);
                var said = told == null && style == sheet.ColumnStyles[c] ? null : style;
                if (anchor || fastened != null || here && (cells[index].Kind != ValueKind.Empty || cells[index].HasFormula))
                {
                    FlushBlanks();
                    line.Start(covered ? "table:covered-table-cell" : "table:table-cell").Attr("table:style-name", said).Attr("table:content-validation-name", stretch.Validation);
                    if (anchor)
                        line.Attr("table:number-columns-spanned", stretch.Merged!.Value.Columns).Attr("table:number-rows-spanned", stretch.Merged.Value.Rows);
                    if (here)
                        once |= Content(sheet, r, c, in cells[index], format, type, fastened);
                    else if (fastened != null)
                        Fastened(sheet, r, c, fastened, null);
                    once |= fastened != null;
                    line.End();
                    c++;
                    continue;
                }
                // As far as nothing changes.
                var end = stretch.Last;
                if (stretch.Styled)
                    end = c;
                else if (here)
                    end = c;
                else
                {
                    if (index < cells.Length)
                        end = Math.Min(end, cells[index].Column - 1);
                    if (special != null && nextSpecial < special.Length)
                        end = Math.Min(end, special[nextSpecial] - 1);
                    end = Math.Min(end, sheet.ColumnEnds[c]);
                }
                if (blanks.Count > 0 && (blanks.Style != said || blanks.Validation != stretch.Validation || blanks.Covered != covered))
                    FlushBlanks();
                blanks = (said, stretch.Validation, covered, blanks.Count + end - c + 1);
                c = end + 1;
            }
        }
        FlushBlanks();
        return once;
    }

    /// <summary>
    /// A cell's format as it shows: with what its table's style makes of it, and for the first cell of a merged range with
    /// the lines at the range's far edges, which other cells of the range have.
    /// </summary>
    CellFormat Shown(Sheet sheet, int r, int c, int format, Stretch stretch, bool anchor)
    {
        var of = sheet.Of;
        var shown = book.Styles.CellFormat(format);
        if (stretch.Styled)
            shown = sheet.Styled!.Apply(r, c, shown);
        if (!anchor || stretch.Merged is not { } merged)
            return shown;
        CellFormat At(int row, int column)
        {
            var own = of.Style(row, column);
            return stretch.Styled ? sheet.Styled!.Apply(row, column, own) : own;
        }
        var (right, bottom) = (merged.Columns > 1 ? At(r, merged.LastColumn).Border.Right : shown.Border.Right, merged.Rows > 1 ? At(merged.LastRow, c).Border.Bottom : shown.Border.Bottom);
        if (right == shown.Border.Right && bottom == shown.Border.Bottom)
            return shown;
        return new CellFormat(shown.Styles)
        {
            NumberFormatId = shown.NumberFormatId, Font = shown.Font, Fill = shown.Fill, Border = shown.Border with { Right = right, Bottom = bottom },
            Alignment = shown.Alignment, Protection = shown.Protection, NamedFormatIndex = shown.NamedFormatIndex,
        };
    }

    /// <summary>What a cell holds: its formula, its value and the text it shows; true where a cell like it may not be the same.</summary>
    bool Content(Sheet sheet, int r, int c, in Cell cell, int format, string type, Special? fastened)
    {
        var of = sheet.Of;
        var parts = cell.Formula is { } own ? FormulaText.Parts(own) : null;
        var formula = parts != null ? OdsFormulaWriter.Write(book, of, parts, r, c) : null;
        if (formula != null)
        {
            line.Attr("table:formula", "of:=" + formula);
            if (of.Arrays.TryGetValue(Grid.Key(r, c), out var array))
                line.Attr("table:number-matrix-columns-spanned", array.Range.Columns).Attr("table:number-matrix-rows-spanned", array.Range.Rows);
        }
        var value = cell.Value;
        // LibreOffice passes over an error without a formula, and writes one typed into a cell as the formula of it.
        if (formula == null && value.Kind == ValueKind.Error && (of.Arrays.Count == 0 || !of.Arrays.Values.Any(a => a.Range.Contains(r, c))))
            line.Attr("table:formula", "of:=" + (value is { IsRichError: false, Error: >= CellError.Null and <= CellError.NotAvailable } ? value.Error : CellError.Value).Text());
        var text = "";
        switch (value.Kind)
        {
            case ValueKind.Number:
                Number(value.Number, type);
                text = book.Styles.CellFormat(format).NumberFormat(culture).Format(value, culture, book.Date1904).Text;
                break;
            case ValueKind.Logical:
                line.Attr("office:value-type", "boolean").Attr("office:boolean-value", value.Logical ? "true" : "false");
                text = culture.Logical(value.Logical);
                break;
            case ValueKind.Error:
                // The newer errors are #VALUE! there, as entities and pictures are (measured: #CALC!, #FIELD!, #BLOCKED!).
                var error = value.IsRichError ? CellError.Value : value.Error;
                line.Attr("office:value-type", "error").Attr("office:string-value", error.Text());
                // A formula that is nothing but an error (=#REF!, of cells deleted since) stands without the error's type, as Excel writes it: so it is told from one typed in.
                if (formula == null || parts?.Root is not ErrorNode)
                    line.Attr("calcext:value-type", "error");
                text = culture.ErrorText(error);
                break;
            case ValueKind.Text:
                line.Attr("office:value-type", "string");
                if (cell.HasFormula)
                    line.Attr("office:string-value", Clean(value.Text));
                break;
        }
        if (value.Kind == ValueKind.Text)
        {
            var (link, item) = (sheet.Link(r, c), cell.TextItem);
            Fastened(sheet, r, c, fastened, () => Texts(sheet, item, format, link));
        }
        else if (value.Kind != ValueKind.Empty || fastened != null)
        {
            var link = sheet.Link(r, c);
            Fastened(sheet, r, c, fastened, () =>
            {
                if (text.Length == 0)
                    return;
                line.Start("text:p");
                Linked(link == null ? null : Target(link, sheet.Of), link, text);
                line.End();
            });
        }
        return cell.HasFormula;
    }

    /// <summary>A number by the kind of its format: a date, a time, a percentage, a currency, or a number.</summary>
    void Number(double value, string type)
    {
        // The first day whose number all programs agree on and the day after the last, 31 December 9999: before March 1900
        // LibreOffice counts one day more than Excel, so that those days are written as numbers in a date's format.
        var (days, end) = book.Date1904 ? (0, 2957004) : (61, 2958466);
        if (type == "date" && value >= days && value < end)
            line.Attr("office:value-type", "date").Attr("office:date-value", Date(value));
        else if ((type == "time" || type == "date" && value < 1) && value > 0 && value < end)
            line.Attr("office:value-type", "time").Attr("office:time-value", Time(value));
        else
            line.Attr("office:value-type", type is "date" or "time" ? "float" : type).Attr("office:value", value.ToString("R", CultureInfo.InvariantCulture));
    }

    /// <summary>A day of the workbook's calendar, with its time of day where it has one.</summary>
    string Date(double serial)
    {
        var (day, ticks) = Parts(serial);
        // The day Excel's calendar has and no other: 29 February 1900.
        var date = !book.Date1904 && day == 60 ? "1900-02-29"
            : (book.Date1904 ? new DateTime(1904, 1, 1).AddDays(day) : new DateTime(1899, 12, 31).AddDays(day > 60 ? day - 1 : day)).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        if (ticks == 0)
            return date;
        var time = new TimeSpan(ticks);
        return date + "T" + time.ToString(ticks % TimeSpan.TicksPerSecond == 0 ? "hh\\:mm\\:ss" : "hh\\:mm\\:ss\\.fffffff", CultureInfo.InvariantCulture);
    }

    /// <summary>A time as a duration: PT36H30M0S for a day and a half and half an hour. Excel takes what stands behind the point for thousandths of a second: it needs three places at least.</summary>
    static string Time(double serial)
    {
        var (day, ticks) = Parts(serial);
        var time = new TimeSpan(ticks);
        var seconds = (ticks % TimeSpan.TicksPerMinute) / (decimal)TimeSpan.TicksPerSecond;
        return $"PT{(day * 24 + time.Hours).ToString(CultureInfo.InvariantCulture)}H{time.Minutes.ToString(CultureInfo.InvariantCulture)}M{seconds.ToString(seconds % 1 == 0 ? "0" : "0.000####", CultureInfo.InvariantCulture)}S";
    }

    static (long Day, long Ticks) Parts(double serial)
    {
        var day = (long)Math.Floor(serial);
        // To the nearest thousandth of a second where that is what was meant: 0.6 of a day is 14:24:00, not 14:23:59.9999999.
        var ticks = (long)Math.Round((serial - day) * TimeSpan.TicksPerDay);
        var near = (ticks + TimeSpan.TicksPerMillisecond / 2) / TimeSpan.TicksPerMillisecond * TimeSpan.TicksPerMillisecond;
        if (day + (double)near / TimeSpan.TicksPerDay is var again && Math.Abs(again - serial) <= Math.BitIncrement(Math.Abs(serial)) - Math.Abs(serial))
            ticks = near;
        return ticks >= TimeSpan.TicksPerDay ? (day + 1, 0) : (day, ticks);
    }

    /// <summary>A cell's text, a paragraph for each of its lines, the runs of a rich text in their fonts.</summary>
    void Texts(Sheet sheet, object? item, int format, Hyperlink? link)
    {
        var font = book.Styles.CellFormat(format).Font;
        var runs = item is RichText rich ? rich.Runs(font, book.Styles.DefaultFont) : [];
        var target = link == null ? null : Target(link, sheet.Of);
        if (runs.Count == 0)
        {
            var text = item is RichText plain ? plain.Text : (string?)item ?? "";
            foreach (var each in text.ReplaceLineEndings("\n").Split('\n'))
            {
                line.Start("text:p");
                Linked(target, link, each);
                line.End();
            }
            return;
        }
        var paragraphs = new List<List<(string Text, string? Style)>> { new() };
        foreach (var run in runs)
        {
            var (lines, style) = (run.Text.ReplaceLineEndings("\n").Split('\n'), styles.Run(run.Font, font));
            for (var i = 0; i < lines.Length; i++)
            {
                if (i > 0)
                    paragraphs.Add([]);
                if (lines[i].Length > 0)
                    paragraphs[^1].Add((lines[i], style));
            }
        }
        foreach (var paragraph in paragraphs)
        {
            line.Start("text:p");
            // Beside letters with a look of their own LibreOffice gives a link of none theirs: there the cell's is said (measured).
            if (target != null && paragraph.Exists(p => p.Style != paragraph[0].Style) && paragraph.Exists(p => p.Style == null))
            {
                var usual = styles.TextStyle(styles.Properties(font));
                Linked(target, link, paragraph.ConvertAll(p => (p.Text, (string?)(p.Style ?? usual))));
            }
            else
                Linked(target, link, paragraph);
            line.End();
        }
    }

    /// <summary>Writes a paragraph's letters that have the cell's look, within a link where they lead somewhere.</summary>
    void Linked(string? target, Hyperlink? link, string text)
    {
        if (target == null)
            Characters(line, text);
        else if (text.Length > 0)
            Linked(target, link, [(text, null)]);
    }

    /// <summary>
    /// Writes a paragraph's letters by their looks, within links where they lead somewhere. Of a link in a cell LibreOffice shows the characters that stand directly in it and nothing else:
    /// each look has one of its own, within its span, as LibreOffice writes them. For Excel a cell is a link where one holds all of its text; of a text in several looks it keeps the letters (measured).
    /// </summary>
    void Linked(string? target, Hyperlink? link, List<(string Text, string? Style)> pieces)
    {
        var open = true;
        for (var i = 0; i < pieces.Count;)
        {
            var style = pieces[i].Style;
            if (style != null)
                line.Start("text:span").Attr("text:style-name", style);
            if (target != null)
                line.Start("text:a").Attr("xlink:href", target).Attr("xlink:type", "simple").Attr("office:title", string.IsNullOrEmpty(link?.Tip) ? null : Clean(link.Tip));
            for (; i < pieces.Count && pieces[i].Style == style; i++)
                open = Characters(line, pieces[i].Text, open || target == null && pieces[i - 1].Text.EndsWith(' '), i == pieces.Count - 1, linked: target != null);
            if (target != null)
                line.End();
            if (style != null)
                line.End();
        }
    }

    /// <summary>Where a link leads: an address, a file beside the workbook (which is one step up from within the file), or a place in the workbook.</summary>
    static string? Target(Hyperlink link, Worksheet on)
    {
        var location = link.Location is { Length: > 0 } said ? said : null;
        if (string.IsNullOrEmpty(link.Address))
            return location == null ? null : "#" + (Place(location, on) ?? location);
        // A path on a server is an address of its own, file://server/share/x: LibreOffice takes file://///server for one beside the workbook.
        var address = link.Address.Replace('\\', '/');
        if (address.StartsWith("file://///", StringComparison.OrdinalIgnoreCase))
            address = "file://" + address["file://///".Length..];
        else if (address.StartsWith("//", StringComparison.Ordinal))
            address = "file:" + address;
        var absolute = address.Contains(':') || address.StartsWith('/') || address.StartsWith('#');
        // A place in another workbook stays in Excel's words: LibreOffice follows them, too, and Excel changes them only within a workbook.
        return (absolute ? address : "../" + address) + (location == null ? "" : "#" + location);
    }

    /// <summary>
    /// A place as a link names it, 'Sheet 2'!B2:C5, in the words both programs follow, 'Sheet 2'.B2:C5: neither knows the points of a formula's
    /// range (.B2:.C5), and LibreOffice finds no cell without its sheet (measured). Null for a name, or what is no place.
    /// </summary>
    static string? Place(string location, Worksheet on)
    {
        if (FormulaParser.TryParse(location, 0, 0) is not { Root: RefNode reference } || reference.Sheet is { } of && (of.Book is not (null or "0") || of.Last != null))
            return null;
        var cells = reference.Resolve(0, 0);
        var (left, right) = (CellRef.ColumnName(cells.Column), CellRef.ColumnName(cells.LastColumn));
        var (top, bottom) = ((cells.Row + 1).ToString(CultureInfo.InvariantCulture), (cells.LastRow + 1).ToString(CultureInfo.InvariantCulture));
        return OdsFormulaWriter.Quoted(reference.Sheet?.First ?? on.Name) + "." + reference.Kind switch
        {
            RefKind.Columns => $"{left}:{right}",
            RefKind.Rows => $"{top}:{bottom}",
            _ => cells.IsSingleCell ? left + top : $"{left}{top}:{right}{bottom}",
        };
    }

    /// <summary>What stands in a cell besides its value: the note first, then the paragraphs, then the drawings.</summary>
    void Fastened(Sheet sheet, int r, int c, Special? special, Action? paragraphs)
    {
        if (special?.Note is { } note)
            Annotation(sheet.Of, note, special);
        Marks(sheet, special);
        paragraphs?.Invoke();
        foreach (var (drawing, height) in special?.Drawings ?? [])
            Draw(line, sheet.Of, drawing, height);
    }
}
