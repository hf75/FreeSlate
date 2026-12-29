using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Puts ranges of several sheets together in one (see <see cref="Worksheet.Consolidate(RangeRef, IReadOnlyList{SheetRange}, PivotFunction, bool, bool, bool)"/>).
/// All of its rules are measured: tests/corpus/xlsx/questions/make/31-consolidate.
/// </summary>
static class Consolidator
{
    /// <summary>A range to be taken in; the name that stands for it where it was given by one, with the sheet whose name it is.</summary>
    public sealed record Source(Worksheet Sheet, RangeRef Range, string? Name = null, Worksheet? Scope = null);

    /// <summary>What an element of the format is called for a sheet that another workbook holds, and the type of its relationship.</summary>
    const string LinkPath = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";

    /// <summary>The functions formulas have for the summaries, in the order of <see cref="PivotFunction"/>.</summary>
    static readonly string[] formulas = ["SUM", "COUNTA", "AVERAGE", "MAX", "MIN", "PRODUCT", "COUNT", "STDEV", "STDEVP", "VAR", "VARP"];

    /// <summary>The cells a text names, as a formula of the sheet would.</summary>
    public static Source Named(Worksheet sheet, string text)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(text);
        var book = sheet.Workbook;
        switch (FormulaParser.TryParse(text.Trim().TrimStart('='), 0, 0)?.Root)
        {
            case RefNode { Sheet: null } own:
                return new(sheet, own.Resolve(0, 0));
            case RefNode { Sheet: { Book: null, First: { } name, Last: null } } node when book.Sheet(name) is { HasCells: true } other:
                return new(other, node.Resolve(0, 0));
            case NameNode { Sheet: null or { Book: null, Last: null } } node:
                {
                    var scope = node.Sheet?.First is { } name ? book.Sheet(name) : null;
                    if (PivotSource.Named(book, node.Name, scope ?? sheet) is not var (named, range))
                        break;
                    var local = book.Names.FirstOrDefault(n => n.Sheet != null && n.Sheet == (scope ?? sheet) && n.Name.Equals(node.Name, StringComparison.OrdinalIgnoreCase));
                    return new(named, range, local?.Name ?? node.Name, local?.Sheet);
                }
        }
        throw new ArgumentException($"'{text}' names no cells of a sheet.", nameof(text));
    }

    /// <summary>What the sheet keeps of the last time.</summary>
    public static Consolidation? Kept(Worksheet sheet)
    {
        if (!sheet.HasCells || SheetSections.Find(sheet, "dataConsolidate") is not { } element)
            return null;
        var sources = new List<string>();
        foreach (var source in element.Descendants().Where(e => e.Name.LocalName == "dataRef"))
        {
            var owner = (string?)source.Attribute("sheet") is { } text ? XString.Decode(text) : null;
            var cells = (string?)source.Attribute("name") is { } name ? XString.Decode(name) : (string?)source.Attribute("ref");
            if (cells == null)
                continue;
            // Another workbook is named by its file, which the relationship leads to.
            var file = source.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value is { } id && sheet.Part is { } part
                ? sheet.Workbook.Package.Relationship(part, id)?.Target : null;
            sources.Add(file != null ? $"'[{file[(file.LastIndexOfAny(['/', '\\']) + 1)..]}]{owner?.Replace("'", "''")}'!{cells}" : owner != null ? $"{Culture.EnUS.SheetName(owner)}!{cells}" : cells);
        }
        return new(PivotDefinition.FunctionOf((string?)element.Attribute("function")), SheetSections.Flag(element, "topLabels", false), SheetSections.Flag(element, "leftLabels", false) || SheetSections.Flag(element, "startLabels", false),
            SheetSections.Flag(element, "link", false), sources);
    }

    // ---------------------------------------------------------------- the lines of the result

    /// <summary>A row or a column of the result, with its label where labels are matched.</summary>
    sealed class Line
    {
        public CellValue Label;

        /// <summary>Whether the label is new to the destination and to be written.</summary>
        public bool New;

        /// <summary>What a label with * or ? in it stands for beside itself.</summary>
        public Wildcards? Pattern;

        /// <summary>Its place among the lines, once they are all there.</summary>
        public int Place;
    }

    /// <summary>The rows or the columns of the result, and which of them each line of a source goes to: by its place, or by its label.</summary>
    sealed class Side(Culture culture)
    {
        public readonly List<Line> Lines = [];

        /// <summary>The lines by what their label is the same as, and those whose label is a pattern.</summary>
        readonly Dictionary<object, List<Line>> known = [];
        readonly List<Line> patterns = [];

        /// <summary>How many more labels there is room for in the cells the destination has.</summary>
        int room = int.MaxValue;

        /// <summary>
        /// What a label is compared by: a number, a logical value, a text whatever its case, also one of digits, which is
        /// no number, and an empty one; null for a blank cell and for an error, which is like no other.
        /// </summary>
        static object? Key(CellValue label) => label.Kind switch
        {
            ValueKind.Number => label.Number,
            ValueKind.Logical => label.Logical,
            ValueKind.Text => Casing.Folded(label.Text),
            _ => null,
        };

        /// <summary>
        /// Takes the cells for labels a destination has: those with a label stay, up to the last of them, and a blank one
        /// among them stays blank; the cells after it take new labels.
        /// </summary>
        public void Give(IReadOnlyList<CellValue> labels)
        {
            var given = labels.Count;
            while (given > 0 && labels[given - 1].IsEmpty)
                given--;
            for (var i = 0; i < given; i++)
                Add(Lines.Count, labels[i], false);
            room = labels.Count - given;
        }

        Line Add(int at, CellValue label, bool made)
        {
            var line = new Line { Label = label, New = made };
            Lines.Insert(at, line);
            if (Key(label) is { } key)
            {
                if (!known.TryGetValue(key, out var same))
                    known[key] = same = [];
                same.Add(line);
                if (label.IsText && Wildcards.Has(label.Text))
                {
                    line.Pattern = new Wildcards(label.Text);
                    patterns.Add(line);
                }
            }
            return line;
        }

        List<Line>? Same(CellValue label) => Key(label) is { } key ? known.GetValueOrDefault(key) : null;

        /// <summary>
        /// The lines a label belongs to: that with the same label, all of them where the destination has it more than
        /// once, and those whose pattern it fits, a source's labels being patterns, too ("P*" takes what stands beside
        /// Pens in another source, and Pens is there, too).
        /// </summary>
        public List<Line> Of(CellValue label)
        {
            var same = Same(label) ?? [];
            if (patterns.Count == 0 || !label.IsText)
                return same;
            return [.. same, .. patterns.Where(p => !same.Contains(p) && p.Pattern!.Match(label.Text, culture))];
        }

        /// <summary>
        /// Takes in the labels of a source: one that is new goes before the next one of the source that other sources
        /// brought already, else to the end (measured: Clips, Pens after Pens, Ink gives Clips, Pens, Ink; a, b, a of
        /// one source stays a, b). Where the destination limits the lines, those that come when it is full are left out,
        /// and labels it had itself stay before all new ones.
        /// </summary>
        public void Take(List<CellValue> labels)
        {
            // For each label the next one that is there already.
            var next = new Line?[labels.Count];
            Line? follower = null;
            for (var i = labels.Count - 1; i >= 0; i--)
            {
                next[i] = follower;
                if (Same(labels[i]) is { } same && same[0].New)
                    follower = same[0];
            }
            for (var i = 0; i < labels.Count && room > 0; i++)
            {
                if (labels[i].IsEmpty || Same(labels[i]) != null)
                    continue;
                Add(next[i] is { } before ? Lines.IndexOf(before) : Lines.Count, labels[i], true);
                if (room != int.MaxValue)
                    room--;
            }
        }

        /// <summary>As many lines as the destination or the largest source has, matched by their places.</summary>
        public void Count(int lines)
        {
            for (var i = 0; i < lines; i++)
                Lines.Add(new Line());
        }

        public void Settle()
        {
            for (var i = 0; i < Lines.Count; i++)
                Lines[i].Place = i;
        }
    }

    // ---------------------------------------------------------------- the values

    /// <summary>What comes together in a cell of the result.</summary>
    sealed class Total
    {
        public PivotAccumulator Sum;

        /// <summary>The number format of the first of its cells.</summary>
        public string? Format;

        /// <summary>The cells it is made of, where links to them are asked for: by source and row, in their order.</summary>
        public List<(int Source, int Row, int Column)>? Cells;
    }

    static PivotValue Taken(CellValue value) => value.Kind switch
    {
        ValueKind.Number => PivotValue.FromNumber(value.Number),
        ValueKind.Error => PivotValue.FromError(value.Error),
        ValueKind.Logical => PivotValue.FromLogical(value.Logical),
        ValueKind.Text => PivotValue.FromText(value.Text),
        _ => default,
    };

    /// <summary>The part of a range the sheet uses, at least its first cell.</summary>
    static RangeRef Used(Worksheet sheet, RangeRef range)
    {
        var used = sheet.UsedRange ?? default;
        return range with { LastRow = Math.Max(range.Row, Math.Min(range.LastRow, used.LastRow)), LastColumn = Math.Max(range.Column, Math.Min(range.LastColumn, used.LastColumn)) };
    }

    public static RangeRef Run(Worksheet sheet, RangeRef destination, List<Source> sources, PivotFunction function, bool top, bool left, bool links)
    {
        var book = sheet.Workbook;
        RangeEditor.Ready(sheet);
        if (sources.Count == 0)
            throw new ArgumentException("There is nothing to consolidate.", nameof(sources));
        for (var i = 0; i < sources.Count; i++)
        {
            RangeEditor.Ready(sources[i].Sheet);
            sources[i] = sources[i] with { Range = Worksheet.Checked(sources[i].Range) };
        }
        if (links && sources.Exists(s => s.Sheet == sheet))
            throw new InvalidOperationException("Links cannot lead to the sheet they stand on.");
        if (sources.Exists(s => s.Sheet == sheet && s.Range.Intersects(destination)))
            throw new InvalidOperationException("A source overlaps the destination.");
        var culture = book.Culture;
        // Other workbooks first; then by the sheets' names, on each the ranges by their places and the names it has; the workbook's names at the end.
        var texts = Comparer<string>.Create(culture.Compare);
        sources = [.. sources.OrderBy(s => s.Sheet.Workbook == book ? 1 : 0).ThenBy(s => s.Sheet.Workbook == book ? "" : s.Sheet.Workbook.BookName(culture) ?? "", texts)
            .ThenBy(s => s.Name != null && s.Scope == null ? 1 : 0).ThenBy(s => s.Name != null && s.Scope == null ? "" : (s.Scope ?? s.Sheet).Name.Replace("'", ""), texts)
            .ThenBy(s => s.Name ?? "", texts).ThenBy(s => s.Range.Row).ThenBy(s => s.Range.Column)];
        var parts = sources.Select(s => Used(s.Sheet, s.Range)).ToList();

        // The lines of the result. The destination's own labels hold where it has more than one of them, or one that is
        // written over: a cell with a label takes what belongs to it alone (measured).
        Side Lines(bool labelled, bool rows)
        {
            var side = new Side(culture);
            var room = rows ? destination.Rows : destination.Columns;
            var corner = rows ? top : left;
            if (!labelled)
            {
                var most = parts.Max(p => (rows ? p.Rows : p.Columns) - (corner ? 1 : 0));
                side.Count(Math.Max(0, room > 1 ? Math.Min(most, room - (corner ? 1 : 0)) : most));
                return side;
            }
            var first = (rows ? destination.Row : destination.Column) + (corner ? 1 : 0);
            var count = room - (corner ? 1 : 0);
            CellValue Label(int line) => rows ? sheet[line, destination.Column] : sheet[destination.Row, line];
            if (room > 1 || count == 1 && !Label(first).IsEmpty)
                side.Give([.. Enumerable.Range(first, count).Select(Label)]);
            for (var i = 0; i < sources.Count; i++)
                side.Take(Labels(sources[i].Sheet, parts[i], rows, corner));
            return side;
        }
        var (rowLines, columnLines) = (Lines(left, true), Lines(top, false));
        rowLines.Settle();
        columnLines.Settle();

        var (above, beside) = (top ? 1 : 0, left ? 1 : 0);
        var height = rowLines.Lines.Count + above;
        var width = columnLines.Lines.Count + beside;
        if (height == 0 || width == 0)
            return new RangeRef(destination.Row, destination.Column, destination.Row, destination.Column);
        if (destination.Row + (long)height > Grid.Rows || destination.Column + width > Grid.Columns)
            throw new InvalidOperationException("The result reaches beyond the sheet's last row or column.");
        var target = new RangeRef(destination.Row, destination.Column, destination.Row + height - 1, destination.Column + width - 1);
        // The totals, cell by cell of the sources.
        var totals = new Dictionary<(int Row, int Column), Total>();
        for (var i = 0; i < sources.Count; i++)
        {
            var (from, part) = (sources[i].Sheet, parts[i]);
            List<Line>[] Goals(Side side, bool labelled, bool rows, int corner)
            {
                var count = (rows ? part.Rows : part.Columns) - corner;
                if (labelled)
                    return [.. Labels(from, part, rows, corner > 0).Select(side.Of)];
                return [.. Enumerable.Range(0, Math.Max(0, count)).Select(n => n < side.Lines.Count ? new List<Line> { side.Lines[n] } : [])];
            }
            var (downwards, sideways) = (Goals(rowLines, left, true, above), Goals(columnLines, top, false, beside));
            for (var r = 0; r < downwards.Length; r++)
            {
                if (downwards[r].Count == 0)
                    continue;
                for (var c = 0; c < sideways.Length; c++)
                {
                    if (sideways[c].Count == 0)
                        continue;
                    var (row, column) = (part.Row + above + r, part.Column + beside + c);
                    var value = from[row, column];
                    if (value.IsEmpty || function != PivotFunction.Count && !(value.IsNumber || value.IsError))
                        continue;
                    foreach (var down in downwards[r])
                    {
                        foreach (var side in sideways[c])
                        {
                            if (!totals.TryGetValue((down.Place, side.Place), out var total))
                                totals[(down.Place, side.Place)] = total = new Total();
                            total.Sum.Add(Taken(value));
                            total.Format ??= from.Style(row, column).NumberFormatCode;
                            if (links)
                                (total.Cells ??= []).Add((i, row, column));
                        }
                    }
                }
            }
        }

        RangeEditor.Locked(sheet, target);
        RangeEditor.Refuse(sheet, target, merges: false, contents: true);
        var tables = book.Tables.Any(t => t.Sheet == sheet && t.Range.Intersects(target));
        if (links && !tables && sources.Exists(s => s.Sheet.Workbook != book && string.IsNullOrEmpty(s.Sheet.Workbook.FileName)))
            throw new InvalidOperationException("Links lead to files: the other workbook has no file name.");

        foreach (var line in rowLines.Lines.Where(l => l.New))
            sheet.SetValue(target.Row + above + line.Place, target.Column, line.Label);
        foreach (var line in columnLines.Lines.Where(l => l.New))
            sheet.SetValue(target.Row, target.Column + beside + line.Place, line.Label);
        for (var r = 0; r < rowLines.Lines.Count; r++)
        {
            for (var c = 0; c < columnLines.Lines.Count; c++)
            {
                var (row, column) = (target.Row + above + r, target.Column + beside + c);
                if (!totals.TryGetValue((r, c), out var total))
                {
                    sheet.SetValue(row, column, CellValue.Empty);
                    continue;
                }
                sheet.SetValue(row, column, total.Sum.Result(function, onlyCounts: true));
                if (!links || tables)
                    sheet.PutNumberFormat(row, column, total.Format!);
            }
        }
        if (links && !tables)
        {
            // The links read their values from the workbooks that are given as sources.
            var opener = book.LinkOpener;
            book.LinkOpener = path => sources.Select(s => s.Sheet.Workbook).FirstOrDefault(b => b != book && b.FileName is { } file && Xlsx.LinkPath.Same(file, path)) ?? opener?.Invoke(path);
            try
            {
                target = Link(sheet, target, sources, rowLines.Lines.Count, columnLines.Lines.Count, totals, formulas[(int)function], above, beside);
            }
            finally
            {
                book.LinkOpener = opener;
            }
        }
        Keep(sheet, sources, function, top, left, links);
        book.Consolidated = (sheet, target.First);
        RangeEditor.Done(book, [sheet]);
        return target;
    }

    /// <summary>The labels of a source: its first column's or its first row's, without the corner where it has both.</summary>
    static List<CellValue> Labels(Worksheet sheet, RangeRef part, bool rows, bool corner)
    {
        var labels = new List<CellValue>();
        for (var i = corner ? 1 : 0; i < (rows ? part.Rows : part.Columns); i++)
            labels.Add(rows ? sheet[part.Row + i, part.Column] : sheet[part.Row, part.Column + i]);
        return labels;
    }

    // ---------------------------------------------------------------- links

    /// <summary>
    /// Makes formulas of the result: above each of its rows as many are put in as the sources have rows with values
    /// for it, each cell a link to the source's, folded away under the row, which sums them up; where labels stand at
    /// the left, a column behind them names the workbook in the first row of each source.
    /// </summary>
    static RangeRef Link(Worksheet sheet, RangeRef target, List<Source> sources, int rows, int columns, Dictionary<(int Row, int Column), Total> totals, string function, int above, int beside)
    {
        if (beside > 0)
        {
            // The labels, which run on into the new column, keep 20 pixels of their width, the new column gets the others;
            // a column of up to 40 pixels stays as it is, and the new one is as wide (measured: 40 pixels, 41).
            var pixels = sheet.OwnPixels(target.Column);
            sheet.InsertColumns(target.Column + 1);
            var list = ColumnList.Read(sheet);
            var (label, rest) = pixels > 40 ? (20, pixels - 20) : (pixels, pixels);
            list.Change(target.Column, target.Column, look => look with { Width = sheet.FileWidth(label), Custom = true, BestFit = false });
            list.Change(target.Column + 1, target.Column + 1, look => look with { Width = sheet.FileWidth(rest), Custom = true, BestFit = false });
            list.Write();
            target = target with { LastColumn = target.LastColumn + 1 };
        }
        var first = target.Column + beside * 2;
        var names = sources.Select(s => FileWords(s.Sheet.Workbook)).ToList();
        var added = 0;
        // From the last row up: what is put in looks like the row above it, as the destination was before (measured).
        for (var r = rows - 1; r >= 0; r--)
        {
            // The rows of the sources with values for this one; what a source has twice for a column takes another line.
            var lines = new List<(int Source, int Row, List<(int Column, int From)> Cells)>();
            for (var c = 0; c < columns; c++)
            {
                foreach (var row in totals.GetValueOrDefault((r, c))?.Cells?.GroupBy(cell => (cell.Source, cell.Row)) ?? [])
                {
                    var times = 0;
                    foreach (var cell in row)
                    {
                        var line = lines.Where(l => (l.Source, l.Row) == row.Key).Skip(times++).FirstOrDefault();
                        if (line.Cells == null)
                            lines.Add(line = (cell.Source, cell.Row, []));
                        line.Cells.Add((c, cell.Column));
                    }
                }
            }
            if (lines.Count == 0)
                continue;
            lines = [.. lines.OrderBy(l => l.Source).ThenBy(l => l.Row)];
            var at = target.Row + above + r;
            // One step deeper than what they stand among.
            var level = Math.Min(Math.Max(sheet.RowOutlineLevel(at), at > 0 ? sheet.RowOutlineLevel(at - 1) : 0) + 1, 7);
            sheet.InsertRows(at, lines.Count);
            added += lines.Count;
            for (var i = 0; i < lines.Count; i++)
            {
                var from = sources[lines[i].Source].Sheet;
                foreach (var (c, column) in lines[i].Cells)
                {
                    sheet.SetFormula(at + i, first + c, $"{Named(sheet, from)}!${CellRef.ColumnName(column)}${(lines[i].Row + 1).ToString(CultureInfo.InvariantCulture)}");
                    sheet.PutNumberFormat(at + i, first + c, totals[(r, c)].Format!);
                }
                if (beside > 0 && (i == 0 || lines[i].Source != lines[i - 1].Source) && names[lines[i].Source] is { Length: > 0 } name)
                    sheet.SetValue(at + i, target.Column + 1, name);
                var row = sheet.Cells.EnsureRow(at + i);
                row.OutlineLevel = (byte)level;
                row.Flags |= RowFlags.Hidden;
                if (i > 0)
                    row.Flags |= RowFlags.Collapsed;
            }
            sheet.Cells.EnsureRow(at + lines.Count).Flags |= RowFlags.Collapsed;
            for (var c = 0; c < columns; c++)
            {
                if (!totals.TryGetValue((r, c), out var total))
                    continue;
                sheet.SetFormula(at + lines.Count, first + c, $"{function}({new RangeRef(at, first + c, at + lines.Count - 1, first + c).ToMarkup()})");
                sheet.PutNumberFormat(at + lines.Count, first + c, total.Format!);
            }
        }
        SheetSections.OutlineDepth(sheet, rows: true);
        return target with { LastRow = target.LastRow + added };
    }

    /// <summary>A sheet as the formula of a link names it: with the path of its file where that is another workbook.</summary>
    static string Named(Worksheet sheet, Worksheet from)
    {
        if (from.Workbook == sheet.Workbook)
            return Culture.EnUS.SheetName(from.Name);
        var (folder, file) = Xlsx.LinkPath.Split(from.Workbook.FileName!);
        return $"'{$"{folder}[{file}]{from.Name}".Replace("'", "''", StringComparison.Ordinal)}'";
    }

    /// <summary>A workbook as the rows of links call it: its file's name without its ending, each word with a capital (measured: "alpha-beta GAMMA" is Alpha-Beta Gamma); nothing where it has none.</summary>
    static string FileWords(Workbook book)
    {
        var name = book.BookName(book.Culture) ?? "";
        if (book.FileName != null && name.LastIndexOf('.') is > 0 and var dot)
            name = name[..dot];
        var words = new StringBuilder(name.Length);
        var inside = false;
        for (var i = 0; i < name.Length; i++)
        {
            words.Append(inside ? Casing.LowerAt(name, i) : Casing.Upper(name[i]));
            inside = char.IsLetter(name[i]);
        }
        return words.ToString();
    }

    // ---------------------------------------------------------------- what is kept

    internal static void Keep(Worksheet sheet, List<Source> sources, PivotFunction function, bool top, bool left, bool links) => SheetSections.Change(sheet, "dataConsolidate", element =>
    {
        element.RemoveNodes();
        element.SetAttributeValue("function", function == PivotFunction.Sum ? null : PivotDefinition.FunctionName(function));
        // Excel writes leftLabels and reads startLabels, so it forgets the choice in files of its own (measured): here stand both.
        SheetSections.Flag(element, "startLabels", left, false);
        SheetSections.Flag(element, "leftLabels", left, false);
        SheetSections.Flag(element, "topLabels", top, false);
        SheetSections.Flag(element, "link", links, false);
        var main = element.Name.Namespace;
        var all = new XElement(main + "dataRefs", new XAttribute("count", sources.Count));
        foreach (var source in sources)
        {
            var made = new XElement(main + "dataRef");
            if (source.Name != null)
                made.SetAttributeValue("name", XString.Encode(source.Name));
            else
                made.SetAttributeValue("ref", source.Range.ToMarkup());
            if (source.Name == null || source.Scope != null)
                made.SetAttributeValue("sheet", XString.Encode((source.Scope ?? source.Sheet).Name));
            if (source.Sheet.Workbook != sheet.Workbook && sheet.Part != null)
                made.SetAttributeValue(XName.Get("id", RangeEditor.RelationshipsNamespace), RangeEditor.AddRelationship(sheet.Workbook.Package, sheet.Part!, LinkPath, FileOf(source.Sheet.Workbook), external: true));
            all.Add(made);
        }
        element.Add(all);
    });

    /// <summary>The sources on a renamed sheet are named anew with it (measured; they stay where they are when cells are put in or the sheet is deleted).</summary>
    public static void Renamed(Workbook book, string before, string name)
    {
        foreach (var sheet in book.Sheets)
        {
            if (!sheet.HasCells || SheetSections.Find(sheet, "dataConsolidate") is not { } kept || !References(kept, before).Any())
                continue;
            SheetSections.Change(sheet, "dataConsolidate", element =>
            {
                foreach (var source in References(element, before).ToList())
                    source.SetAttributeValue("sheet", XString.Encode(name));
            });
        }
    }

    /// <summary>The sources on a sheet of this workbook.</summary>
    static IEnumerable<XElement> References(XElement element, string sheet) => element.Descendants().Where(e => e.Name.LocalName == "dataRef"
        && (string?)e.Attribute("sheet") is { } name && XString.Decode(name).Equals(sheet, StringComparison.OrdinalIgnoreCase) && !e.Attributes().Any(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None));

    static string FileOf(Workbook book) => Uri.EscapeDataString(book.BookName(book.Culture) ?? "Book1");
}
