using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.XmlData;

/// <summary>Puts what an XML document holds into the cells and tables bound to a map (see <see cref="XmlMap.Import"/>).</summary>
static class XmlImporter
{
    /// <summary>
    /// How wide an import makes a column at most, in pixels. Excel's documentation names two thirds of the screen's width (measured:
    /// it is the screen that counts and not the window; without a window it is the sheet's standard width). This has no screen and
    /// takes one of 1920 pixels.
    /// </summary>
    const int Widest = 1280;

    internal const string NotBound = "No cell of the workbook is bound to the XML map.";

    // ---------------------------------------------------------------- the rows of a table

    /// <summary>The paths of a table's columns put together: what is bound at an element, and further in.</summary>
    sealed class Branch(XName name, bool repeats)
    {
        public readonly XName Name = name;
        public readonly bool Repeats = repeats;
        public readonly List<int> Values = [];
        public readonly List<(XName Name, int Column)> Attributes = [];
        public readonly List<Branch> Elements = [];

        /// <summary>Whether anything in it may come more than once.</summary>
        public bool Many => Elements.Any(e => e.Repeats || e.Many);
    }

    static Branch Together(SchemaSet schemas, XmlMap map, IReadOnlyList<List<Step>?> paths, XName root)
    {
        var top = new Branch(root, false);
        for (var column = 0; column < paths.Count; column++)
        {
            if (paths[column] is not { } steps || steps[0].Name != root)
                continue;
            var branch = top;
            for (var i = 1; i < steps.Count; i++)
            {
                if (steps[i].IsAttribute)
                {
                    branch.Attributes.Add((steps[i].Name, column));
                    branch = null;
                    break;
                }
                if (branch.Elements.Find(b => b.Name == steps[i].Name) is not { } next)
                {
                    XmlBindings.Find(schemas, map, steps[..(i + 1)], out var repeated);
                    next = new Branch(steps[i].Name, repeated == i);
                    branch.Elements.Add(next);
                }
                branch = next;
            }
            branch?.Values.Add(column);
        }
        return top;
    }

    /// <summary>What an element holds itself: its text without that of the elements in it.</summary>
    static string Text(XElement element) => element.HasElements ? string.Concat(element.Nodes().OfType<XText>().Select(t => t.Value)) : element.Value;

    /// <summary>
    /// The rows an element gives (measured): one for each element in it that repeats, the values around it said again in each;
    /// where several kinds repeat beside each other, the rows of one below those of the other; an element nothing repeats in
    /// is one row, and none where it has nothing of what is bound.
    /// </summary>
    static List<string?[]> Rows(Branch branch, XElement element, int columns)
    {
        var (own, any, rows) = (new string?[columns], false, new List<string?[]>());
        foreach (var column in branch.Values)
            (own[column], any) = (Text(element), true);
        foreach (var (name, column) in branch.Attributes)
        {
            if (element.Attribute(name) is { } attribute)
                (own[column], any) = (attribute.Value, true);
        }
        foreach (var inner in branch.Elements)
        {
            foreach (var child in element.Elements(inner.Name))
            {
                var found = Rows(inner, child, columns);
                if (inner.Repeats || inner.Many)
                    rows.AddRange(found);
                else if (found.Count > 0)
                {
                    any = true;
                    for (var c = 0; c < columns; c++)
                        own[c] ??= found[0][c];
                }
                if (!inner.Repeats)
                    break;
            }
        }
        if (rows.Count == 0)
            return any ? [own] : [];
        foreach (var row in rows)
        {
            for (var c = 0; c < columns; c++)
                row[c] ??= own[c];
        }
        return rows;
    }

    // ---------------------------------------------------------------- the import

    public static XmlImportResult Import(Workbook book, XmlMap map, XElement document, bool overwrite)
    {
        var bound = book.Sheets.SelectMany(XmlBindings.Of).Where(b => b.Map == map.Id).ToList();
        if (bound.Count == 0)
            throw new InvalidOperationException(NotBound);
        bound.ForEach(b => RangeEditor.Ready(b.Sheet));
        if (bound.Any(b => Refusals.Protection(b.Sheet) != null))
            throw new InvalidOperationException(Refusals.Protected);
        var part = book.XmlMaps.Part;
        var schemas = part.SetOf(map.Element);
        var root = schemas.Roots.FirstOrDefault(r => r.Name.LocalName == map.RootElement);
        var fits = root != null && XmlChecker.Fits(schemas, root, document);
        var steps = bound.Select(b => part.Steps(b.Path)).ToList();
        var (cut, widths) = (false, new Dictionary<(Worksheet Sheet, int Column), (int First, int Last)>());
        void Wide(Worksheet sheet, RangeRef range)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
                widths[(sheet, c)] = widths.TryGetValue((sheet, c), out var known) ? (Math.Min(known.First, range.Row), Math.Max(known.Last, range.LastRow)) : (range.Row, range.LastRow);
        }

        // What an import adds below the rows that are there leaves the cells by themselves as they are (measured).
        for (var i = 0; i < bound.Count && overwrite; i++)
        {
            if (bound[i].Table != null)
                continue;
            var rows = steps[i] is { } path && path[0].Name == document.Name ? Rows(Together(schemas, map, [path], document.Name), document, 1) : [];
            Put(bound[i], bound[i].Cell.Row, bound[i].Cell.Column, rows.Count > 0 ? rows[0][0] : null);
            Wide(bound[i].Sheet, bound[i].Range);
        }
        var filled = new List<(Table Table, List<(Bound Bound, List<Step>? Steps)> Columns, List<string?[]> Rows)>();
        foreach (var group in bound.Select((b, i) => (Bound: b, Steps: steps[i])).Where(b => b.Bound.Table != null).GroupBy(b => b.Bound.Table!))
        {
            var columns = group.ToList();
            var rows = Rows(Together(schemas, map, [.. columns.Select(c => c.Steps)], document.Name), document, columns.Count);
            filled.Add((group.Key, columns, rows));
            // What Excel refuses is refused before anything changes.
            if (Room(group.Key, (overwrite ? 0 : Held(group.Key)) + rows.Count) is { } room)
                Refusals.Check(room);
        }
        foreach (var (table, columns, all) in filled)
        {
            var rows = all;
            var (first, last) = table.DataRows;
            var there = Held(table);
            var from = overwrite ? 0 : there;
            // The sheet's last row is the end of a table.
            var space = Grid.Rows - first - table.TotalsRows - from;
            if (rows.Count > space)
                (cut, rows) = (true, rows[..space]);
            var wanted = from + rows.Count;
            if (wanted > there)
            {
                if (Room(table, wanted) is { } room)
                    CellEditor.Apply(room);
                TableEditor.AddRows(table, wanted - there, insert: table.TotalsRows > 0);
            }
            else if (wanted < there && table.TotalsRows > 0)
                TableEditor.DeleteRows(table, Math.Max(wanted, 1), there - Math.Max(wanted, 1));
            else if (wanted < there && there > 1)
                TableEditor.Shrink(table, Math.Max(wanted, 1));
            if (wanted == 0)
                RangeEditor.Overwrite(table.Sheet, table.DataRange, CellClear.All);
            for (var c = 0; c < columns.Count; c++)
            {
                var one = columns[c].Bound;
                for (var r = 0; r < rows.Count; r++)
                    Put(one, first + from + r, table.Range.Column + one.Column, rows[r][c]);
            }
            // A table that lost its rows waits for the first; one that had a single row keeps it empty, and so does one that another kind of
            // document left empty (measured; the name counts without its namespace).
            if (wanted == 0 && there > 1 && root != null && document.Name.LocalName == root.Name.LocalName)
                TableEditor.Wait(table);
            Wide(table.Sheet, table.Range);
            // What the table's filter shows is found out anew (measured, with PreserveColumnFilter and without).
            Filtering.Reapply(table);
        }
        if (map.AdjustColumnWidth)
        {
            foreach (var ((sheet, column), (first, last)) in widths)
                sheet.AutoFitColumns(new RangeRef(first, column, last, column), Widest);
        }
        foreach (var sheet in bound.Select(b => b.Sheet).Distinct())
        {
            sheet.MarkupChanged();
            sheet.Touch();
        }
        book.Edited();
        book.Revision++;
        return !fits ? XmlImportResult.ValidationFailed : cut ? XmlImportResult.ElementsTruncated : XmlImportResult.Success;
    }

    /// <summary>The rows of data a table has.</summary>
    static int Held(Table table) => table.IsEmpty ? 0 : table.DataRows.Last - table.DataRows.First + 1;

    /// <summary>
    /// What has to go down for a table to have a number of rows: empty cells below it are used up first (measured: with A8 taken, a
    /// table A5:E6 that gets three rows moves A8 down by one). Null where nothing has to.
    /// </summary>
    static LineEdit? Room(Table table, int rows)
    {
        var (sheet, range) = (table.Sheet, table.Range);
        var more = rows - (table.DataRows.Last - table.DataRows.First + 1);
        if (more <= 0 || table.TotalsRows > 0)
            return null;
        var free = 0;
        while (free < more && range.LastRow + 1 + free < Grid.Rows && Enumerable.Range(range.Column, range.Columns).All(c => sheet[range.LastRow + 1 + free, c].IsEmpty && !sheet.HasFormula(range.LastRow + 1 + free, c)))
            free++;
        return free == more || range.LastRow + 1 + free >= Grid.Rows ? null : new LineEdit(sheet, true, true, range.LastRow + 1 + free, more - free, range.Column, range.LastColumn);
    }

    /// <summary>
    /// Puts a value into a cell. The cell takes the number format of its type where it has none; one it was given stays, also where
    /// the map does not preserve them (measured). A text with more lines wraps, an address is a hyperlink too.
    /// </summary>
    static void Put(Bound bound, int row, int column, string? text)
    {
        var sheet = bound.Sheet;
        if (XmlValue.Format(bound.Type) is { } format && sheet.Style(row, column).NumberFormatId == 0)
            sheet.PutNumberFormat(row, column, format);
        var value = text == null ? CellValue.Empty : XmlValue.Of(bound.Type, text, sheet.Workbook.Date1904).Value;
        sheet.PutValue(row, column, value);
        if (!value.IsText)
            return;
        var cell = new RangeRef(row, column, row, column);
        if (value.Text.Contains('\n'))
            sheet.Format(cell, new FormatChange { WrapText = true });
        if (bound.Type == "anyURI" && value.Text.Contains("://", StringComparison.Ordinal))
            sheet.SetHyperlink(cell, value.Text);
    }

    // ---------------------------------------------------------------- a document without a map

    /// <summary>
    /// Imports a document into cells nothing is bound to yet: a map is made of what the document shows, and where an element
    /// repeats a table with a column for each value, in the order they come; else the values stand side by side in a row,
    /// each cell bound by itself, without headers (measured).
    /// </summary>
    public static XmlMap New(Worksheet sheet, CellRef at, XElement document)
    {
        var map = Place(sheet, at, document);
        Import(sheet.Workbook, map, document, true);
        return map;
    }

    /// <summary>Makes the map of a document, and the table or the cells its values are to stand in.</summary>
    public static XmlMap Place(Worksheet sheet, CellRef at, XElement document)
    {
        var book = sheet.Workbook;
        RangeEditor.Ready(sheet);
        if (Refusals.Protection(sheet) != null)
            throw new InvalidOperationException(Refusals.Protected);
        var schemas = SchemaSet.Of(document);
        var set = new SchemaSet(schemas);
        var leaves = new List<(List<Step> Path, string Type)>();
        var root = set.Roots.First();
        var repeats = Leaves(set, root, [new Step(root.Name, false)], leaves);
        if (leaves.Count == 0)
            throw new InvalidOperationException("The document has no values.");
        var area = new RangeRef(at.Row, at.Column, at.Row + (repeats ? 1 : 0), at.Column + leaves.Count - 1);
        if (!area.Last.IsValid)
            throw new InvalidOperationException(Refusals.OffSheet);
        for (var r = area.Row; r <= area.LastRow; r++)
        {
            for (var c = area.Column; c <= area.LastColumn; c++)
            {
                if (!sheet[r, c].IsEmpty || sheet.HasFormula(r, c))
                    throw new InvalidOperationException("The cells the document is to be put into are not empty.");
            }
        }
        var map = book.XmlMaps.Add(schemas, root.Name.LocalName);
        var part = book.XmlMaps.Part;
        if (repeats)
        {
            for (var i = 0; i < leaves.Count; i++)
                sheet.PutValue(at.Row, at.Column + i, CellValue.From(Header(part, leaves[i].Path)));
            var table = TableMaker.Make(sheet, area with { LastRow = at.Row }, null, true);
            for (var i = 0; i < leaves.Count; i++)
                XmlBindings.Column(table, i, map.Id, part.Path(leaves[i].Path), leaves[i].Type);
        }
        else
        {
            for (var i = 0; i < leaves.Count; i++)
                XmlBindings.Cell(sheet, new CellRef(at.Row, at.Column + i), map.Id, part.Path(leaves[i].Path), leaves[i].Type, Header(part, leaves[i].Path));
        }
        return map;
    }

    /// <summary>What a column is called after the element or attribute it takes, with the prefix its path has (measured: ns1:name).</summary>
    static string Header(MapPart part, List<Step> path) => XmlBindings.Named(part.Path(path));

    /// <summary>All an element holds that has a value, in the order it comes. Whether anything of it repeats.</summary>
    static bool Leaves(SchemaSet schemas, SchemaNode node, List<Step> path, List<(List<Step> Path, string Type)> leaves)
    {
        var (repeats, content) = (false, schemas.Content(node));
        if (!content.Exists(c => !c.IsAttribute) && schemas.TypeOf(node) is { } type)
            leaves.Add((path, type));
        foreach (var child in content)
        {
            List<Step> further = [.. path, new Step(child.Name, child.IsAttribute)];
            repeats |= child.Repeats;
            if (child.IsAttribute)
                leaves.Add((further, schemas.TypeOf(child) ?? "string"));
            else
                repeats |= Leaves(schemas, child, further, leaves);
        }
        return repeats;
    }
}
