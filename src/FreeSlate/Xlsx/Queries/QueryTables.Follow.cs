using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Queries;

// What becomes of query tables where the user edits the cells they fill (measured with columns added, taken out, resized
// over and moved, sheet columns put in and taken out, headers hidden, tables and sheets copied, cleared and deleted):
// - A column of the user's own is one the part knows as such, with the next number. One that is taken out is listed among
//   the deleted ones where the source had filled it; the next refresh brings it back.
// - The hidden name of the cells reaches from the first column that is filled to the last, headers and data.
// - Where a table is gone, or a range emptied, the part and the name go with it. The connection stays in the workbook, in
//   the form of one that loads nothing, and so does the query, which loads nowhere from then on.
// - A copy of a table, with its sheet or with a range, is filled by a query and a connection of its own; a plain range that
//   is copied is nothing but cells.
sealed partial class QueryTables
{
    /// <summary>What a refresh fills just now, which writes the parts itself.</summary>
    readonly HashSet<QueryTable> held = [];

    /// <summary>Whether the parts are being brought in line, so that what this changes is no edit of its own.</summary>
    bool busy;

    /// <summary>Fills a place without its being followed.</summary>
    public T Hold<T>(QueryTable one, Func<T> work)
    {
        var added = held.Add(one);
        try
        {
            return work();
        }
        finally
        {
            if (added)
                held.Remove(one);
        }
    }

    void Quietly(Action work)
    {
        busy = true;
        try
        {
            work();
        }
        finally
        {
            busy = false;
        }
    }

    /// <summary>The parts of query tables by their names, those no table and no sheet names any more among them.</summary>
    List<string> Parts() => [.. book.Package.PartNames.Where(p => known.ContainsKey(p) || p.StartsWith("/xl/queryTables/", StringComparison.OrdinalIgnoreCase) && !p.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))];

    /// <summary>Whether nothing is filled from outside, which is found out without reading a part, or what is done is no edit.</summary>
    bool None => busy || Parts().Count == 0;

    /// <summary>Brings the parts in line with the tables after an edit of these. (Tables that are as the file has them are left alone.)</summary>
    public void Follow()
    {
        if (None)
            return;
        Quietly(() =>
        {
            foreach (var one in All.Where(q => q.Table != null && !held.Contains(q)).ToList())
            {
                if (book.Package.Changes.Replaced.ContainsKey(one.Table!.Part))
                    Follow(one, one.Table);
            }
            var living = All.Select(q => q.Part).ToHashSet(StringComparer.OrdinalIgnoreCase);
            foreach (var part in Parts().Where(p => !living.Contains(p)))
                Orphaned(part);
        });
    }

    void Follow(QueryTable one, Table table)
    {
        one.Query?.Follow(table);
        var fields = QueryFields.Read(one);
        // A part that names no columns is one of before the first refresh, or of a program that knows none.
        if (fields.List.Count == 0)
            return;
        var (next, made, own) = (fields.Next, new List<QueryField>(), new Dictionary<int, int>());
        foreach (var column in table.Columns)
        {
            var field = fields.Of(column);
            if (field == null)
                own[column.Id] = (field = new QueryField(next++, null, column.Id)).Id;
            made.Add(field);
        }
        if (own.Count > 0)
        {
            var document = book.Package.ReadXml(table.Part);
            foreach (var element in document.Root!.Descendants().Where(e => e.Name.LocalName == "tableColumn"))
            {
                if (!int.TryParse((string?)element.Attribute("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var id) || !own.TryGetValue(id, out var field))
                    continue;
                element.SetAttributeValue("uniqueName", id);
                element.SetAttributeValue("queryTableFieldId", field);
            }
            book.Package.Replace(table.Part, PackageParts.Bytes(document));
            book.TablesChanged();
        }
        var now = fields;
        if (!made.SequenceEqual(fields.List))
        {
            now = new QueryFields { List = made, Next = next, Deleted = [.. fields.List.Where(f => f.Bound && !made.Contains(f)).Select(f => f.Name!)] };
            now.Write(one);
        }
        if ((table.HeaderRows > 0) != one.HeadersSaid)
            one.HeadersSaid = table.HeaderRows > 0;
        if (!made.Exists(f => f.Filled))
            return;
        // The name belongs to the sheet: a table that was moved to another one has it there.
        var (name, cells) = (CellsName(one.Name), now.Filled(table));
        foreach (var other in book.Names.Where(n => n is { Hidden: true, Sheet: not null } && !ReferenceEquals(n.Sheet, one.Sheet) && string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase)).ToList())
        {
            if (Places.Read(book, other.Text, other.Sheet!) is { } place && ReferenceEquals(place.Sheet, one.Sheet))
                book.Names.Remove(name, other.Sheet);
        }
        var known = book.Names.FirstOrDefault(n => ReferenceEquals(n.Sheet, one.Sheet) && string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase));
        if (known == null || Places.Read(book, known.Text, one.Sheet) is not { } said || said.Range != cells || !ReferenceEquals(said.Sheet, one.Sheet))
            one.Cells(cells, known?.Hidden ?? true);
    }

    /// <summary>Takes away what is left of a query table whose table is gone.</summary>
    void Orphaned(string part)
    {
        var root = book.Package.ReadXml(part).Root!;
        var name = CellsName((string?)root.Attribute("name") is { } said ? XString.Decode(said) : "");
        PackageEdits.Remove(book.Package, "/", new Relationship("", RelationshipType, part, false));
        foreach (var other in book.Names.Where(n => n is { Hidden: true, Sheet: not null } && string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase)).ToList())
            Unname(other.Sheet!, name);
        if (int.TryParse((string?)root.Attribute("connectionId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var id) && book.Connections.Find(id) is { } connection)
            Left(connection);
    }

    /// <summary>Takes the name of cells off a sheet where no query table of the sheet has it any more.</summary>
    void Unname(Worksheet sheet, string name)
    {
        if (!All.Any(q => ReferenceEquals(q.Sheet, sheet) && string.Equals(CellsName(q.Name), name, StringComparison.OrdinalIgnoreCase)))
            book.Names.Remove(name, sheet);
    }

    /// <summary>A connection fills one place less: where it was the last one, it and its query say that they load nothing.</summary>
    public static void Left(WorkbookConnection connection)
    {
        connection.Unused();
        if (!connection.Used)
            connection.Query?.OnlyConnected();
    }

    /// <summary>The connections that fill something on a sheet.</summary>
    public List<WorkbookConnection> Filling(Worksheet sheet) => book.Connections.Count == 0 ? []
        : [.. All.Where(q => ReferenceEquals(q.Sheet, sheet)).Select(q => q.Connection).OfType<WorkbookConnection>().Distinct()];

    /// <summary>The sheet with what connections filled is gone: those that fill nothing any more say so, and their queries.</summary>
    public static void Left(IEnumerable<WorkbookConnection> connections)
    {
        foreach (var connection in connections.Where(c => c.Exists && !c.Used))
            Left(connection);
    }

    /// <summary>
    /// Has the notes of queries say what pivot tables they load into, once a sheet or one of these has another name or is gone
    /// (measured). Their connections stay as they are, also those no pivot table needs any more.
    /// </summary>
    public void Reports()
    {
        if (book.Connections.Count == 0 || book.Queries.Count == 0)
            return;
        var known = book.PivotCaches.Where(c => c.PivotTables.Count > 0).ToList();
        foreach (var query in book.Queries.Where(q => q.Pivot != null))
        {
            if (known.Find(c => c.Connection is { QueryName: { } name } && name == query.Name) is { } cache)
                query.Follow(Refreshing.Named(cache));
            else
                query.OnlyConnected();
        }
    }

    /// <summary>Carries the cells from which parameters of connections take their values through an edit, as it carries the workbook's names.</summary>
    /// <param name="rewrite">What a formula reads after the edit; null where it stays as it is.</param>
    public void Parameters(Func<ParsedFormula, ParsedFormula?> rewrite)
    {
        if (book.Connections.Count == 0)
            return;
        string? After(XElement parameter) => (string?)parameter.Attribute("cell") is { } cell && FormulaParser.TryParse(XString.Decode(cell), 0, 0) is { } parsed && rewrite(parsed) is { } rewritten
            ? XString.Encode(FormulaWriter.Write(rewritten, 0, 0)) : null;
        foreach (var connection in book.Connections.Where(c => c.ParameterElements.Any(e => After(e) != null)).ToList())
        {
            connection.Change(element =>
            {
                foreach (var parameter in element.Elements().Where(e => e.Name.LocalName == "parameters").Elements())
                {
                    if (After(parameter) is { } cell)
                        parameter.SetAttributeValue("cell", cell);
                }
            });
        }
    }

    /// <summary>The plain ranges that lie in a block of cells.</summary>
    public List<QueryTable> Within(Worksheet sheet, RangeRef block) => None ? [] : [.. All.Where(q => q.Table == null && ReferenceEquals(q.Sheet, sheet) && q.Range is { } range && block.Contains(range))];

    /// <summary>
    /// Has plain ranges belong to the sheet their cells were moved to, and the names of these with them (measured by cutting
    /// one out). Where the other sheet has the name for another range it gets the next one, which is not measured.
    /// </summary>
    public void Moved(List<QueryTable> ranges, Worksheet to)
    {
        foreach (var one in ranges)
        {
            var (package, from, name, hidden) = (book.Package, one.Sheet, CellsName(one.Name), false);
            if (from.Part == null || to.Part == null || package.Relationships(from.Part).FirstOrDefault(r => r.Is("queryTable") && string.Equals(r.Target, one.Part, StringComparison.OrdinalIgnoreCase)) is not { } relationship)
                continue;
            RangeRef? cells = null;
            foreach (var known in book.Names.Where(n => ReferenceEquals(n.Sheet, from) && string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase)).ToList())
            {
                (cells, hidden) = (Places.Read(book, known.Text, from)?.Range, known.Hidden);
                book.Names.Remove(name, from);
            }
            var taken = All.Any(q => ReferenceEquals(q.Sheet, to) && string.Equals(CellsName(q.Name), name, StringComparison.OrdinalIgnoreCase));
            var free = taken ? FreeName(to) : null;
            RangeEditor.Unrelate(package, from.Part, relationship.Id);
            RangeEditor.AddRelationship(package, to.Part, RelationshipType, SheetParts.Relative(to.Part, one.Part), false);
            seen = default;
            if (All.Length > 0 && free != null)
                one.Change(root => root.SetAttributeValue("name", XString.Encode(free)));
            if (cells is { } range)
                one.Cells(range, hidden);
        }
    }

    /// <summary>
    /// Takes the plain ranges away whose contents are all taken out, and what filled them. (Measured: not where their formats
    /// go as well, which leaves a query table over empty cells.)
    /// </summary>
    public void Emptied(Worksheet sheet, RangeRef cells)
    {
        if (None)
            return;
        foreach (var one in All.Where(q => q.Table == null && ReferenceEquals(q.Sheet, sheet) && q.Range is { } range && cells.Contains(range)).ToList())
            Quietly(() => Drop(one));
    }

    void Drop(QueryTable one)
    {
        var (connection, sheet, name) = (one.Connection, one.Sheet, CellsName(one.Name));
        Remove(one);
        Unname(sheet, name);
        if (connection != null)
            Left(connection);
    }

    /// <summary>
    /// Carries columns put into the sheet or taken out of it through the plain ranges they lie in, before the names of
    /// their cells move. (In tables the tables themselves tell.)
    /// </summary>
    public void Edited(LineEdit edit)
    {
        if (None)
            return;
        foreach (var one in All.Where(q => q.Table == null && ReferenceEquals(q.Sheet, edit.Sheet) && !held.Contains(q)).ToList())
        {
            if (one.Range is not { } range || edit.BandFirst > (edit.Rows ? range.Column : range.Row) || edit.BandLast < (edit.Rows ? range.LastColumn : range.LastRow))
                continue;
            if (edit.Rows)
            {
                if (!edit.Insert && edit.At <= range.Row && edit.Last >= range.LastRow)
                    Quietly(() => Drop(one));
                continue;
            }
            var fields = QueryFields.Read(one);
            // The name begins with the first column that is filled; the user's own may lie before it.
            var first = range.Column - fields.List.TakeWhile(f => !f.Filled).Count();
            var (list, next, deleted) = (fields.List.ToList(), fields.Next, new List<string>());
            if (edit.Insert)
            {
                if (list.Count == 0 || edit.At <= range.Column || edit.At > range.LastColumn)
                    continue;
                list.InsertRange(edit.At - first, Enumerable.Range(0, edit.Count).Select(_ => new QueryField(next++, null, 0) { Formulas = true }));
            }
            else
            {
                if (edit.At <= range.Column && edit.Last >= range.LastColumn)
                {
                    Quietly(() => Drop(one));
                    continue;
                }
                for (var i = list.Count - 1; i >= 0; i--)
                {
                    if (first + i < edit.At || first + i > edit.Last)
                        continue;
                    if (list[i].Bound)
                        deleted.Insert(0, list[i].Name!);
                    list.RemoveAt(i);
                }
                if (list.Count == fields.List.Count)
                    continue;
            }
            new QueryFields { List = list, Next = next, Deleted = deleted }.Write(one);
        }
    }

    // ---------------------------------------------------------------- copies

    /// <summary>
    /// Gives the copy of a table a query of its own, called after its own ("Sales (2)"), and a connection for it (measured by
    /// copying a sheet and a range); a table filled by another connection gets a copy of that.
    /// </summary>
    /// <param name="from">What fills the table.</param>
    /// <param name="part">The part of the table's copy, which lies on the sheet already.</param>
    public void Copied(QueryTable from, string part, Worksheet sheet)
    {
        Quietly(() => Copy(new XElement(from.Now), from.Connection, part, sheet, FreeName(sheet)));
    }

    void Copy(XElement root, WorkbookConnection? connection, string part, Worksheet sheet, string name)
    {
        root.Attributes().Where(a => a.Name.LocalName == "uid").Remove();
        root.SetAttributeValue("name", XString.Encode(name));
        var made = SheetParts.Free(book.Package, "/xl/queryTables/queryTable", ".xml");
        SheetParts.Add(book.Package, part, made, PackageParts.Bytes(new XDocument(root)), RelationshipType, ContentType);
        var copy = All.First(q => string.Equals(q.Part, made, StringComparison.OrdinalIgnoreCase));
        if (connection != null)
            copy.Connection = book.Connections.Copy(connection, connection.Query is { } query ? book.Queries.Copy(query, copy.Table!.Name) : null);
        copy.Cells(QueryFields.Read(copy).Filled(copy.Table!), hidden: true);
    }

    /// <summary>Gives the tables of a sheet that was copied with its parts what fills them, and makes its plain ranges nothing but cells.</summary>
    public void Copied(Worksheet copy)
    {
        if (None)
            return;
        Quietly(() =>
        {
            foreach (var one in All.Where(q => ReferenceEquals(q.Sheet, copy)).ToList())
            {
                var (root, connection, name, table) = (new XElement(one.Now), one.Connection, one.Name, one.Table);
                Remove(one);
                if (table != null)
                    Copy(root, connection, table.Part, copy, name);
            }
        });
    }
}
