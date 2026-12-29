using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Odf;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Databases;

// What the content of the file says of a database that has changed: its queries, how its tables are shown, and the names tables have now wherever the file names them.
sealed partial class DatabaseSaving
{
    static readonly XNamespace Db = OdfNs.Database;

    bool isContentChanged;

    XElement? Body => file.Body;

    void Set(XElement element, XName name, string? value)
    {
        if ((string?)element.Attribute(name) == value)
            return;
        element.SetAttributeValue(name, value);
        isContentChanged = true;
    }

    // ---------------------------------------------------------------- queries and views

    /// <summary>A view or a query of the file, and what it is called and asks now.</summary>
    sealed class Asked(string name, string statement, string? description, XElement? element)
    {
        public string Known { get; } = name;
        public string Before { get; } = statement;
        public string? Remarked { get; } = description;

        /// <summary>What the content says of a query; null for a view.</summary>
        public XElement? Element { get; } = element;

        public string Name { get; set; } = name;
        public string Statement { get; set; } = statement;
        public string? Description { get; set; } = description;
        public bool IsGone { get; set; }
    }

    void Queries()
    {
        var (was, now) = (database.Asked, DatabaseSheets.Queries(book));
        List<Asked> all = [.. file.Tables.Where(t => t.Statement != null).Select(t => new Asked(t.Name, t.Statement!, t.Description, null)), .. file.Queries.Select(q => new Asked(q.Name, q.Statement, q.Description, q.Element))];
        // The workbook has the first of a name, and none whose name no query of a workbook may have: the others stay as they are.
        var taken = new HashSet<string>(StringComparer.Ordinal);
        foreach (var one in all)
        {
            if (!taken.Add(one.Known) || was.FirstOrDefault(q => q.Name == one.Known) is not { } old)
                continue;
            // One with another name that asks the same is the same one.
            if ((now.Find(q => q.Name == one.Known) ?? now.Find(q => q.Statement == old.Statement && was.All(w => w.Name != q.Name))) is not { } found)
            {
                one.IsGone = true;
                continue;
            }
            now.Remove(found);
            one.Name = found.Name;
            if (found.Statement != old.Statement)
                one.Statement = found.Statement;
            if (found.Description != old.Description)
                one.Description = found.Description;
            if (one.Name != one.Known)
                names.TryAdd(one.Known, one.Name);
        }
        foreach (var one in all)
            one.Statement = Followed(one.Statement);
        Views([.. all.Where(a => a.Element == null)], [.. all.Where(a => a.Element != null)], now);
        foreach (var one in all)
        {
            if (one.Element is not { } element)
                continue;
            if (one.IsGone)
            {
                element.Remove();
                isContentChanged = true;
                continue;
            }
            if (one.Name != one.Known)
            {
                var (folder, known) = (one.Name.LastIndexOf('/'), one.Known.LastIndexOf('/'));
                if (one.Name[..(folder + 1)] != one.Known[..(known + 1)] && Folder(one.Name, out _) is { } holder)
                {
                    element.Remove();
                    holder.Add(element);
                }
                Set(element, Db + "name", one.Name[(folder + 1)..]);
            }
            if (one.Statement != one.Before)
                Set(element, Db + "command", one.Statement);
            if (one.Description != one.Remarked)
                Set(element, Db + "description", one.Description);
        }
        foreach (var query in now)
            Add(query.Name, Followed(query.Statement), query.Description);
    }

    /// <summary>What becomes of the views: a database whose views can not be worked out can not be opened, so that such a one becomes a query.</summary>
    void Views(List<Asked> all, List<Asked> queries, List<DatabaseQuery> fresh)
    {
        if (all.Count == 0 || !changes.Exists(c => c.IsShaped || c.IsGone || c.IsRenamed) && all.TrueForAll(a => !a.IsGone && a.Name == a.Known && a.Statement == a.Before))
            return;
        var dialect = file.IsFirebird ? OdfDialect.Firebird : file.IsCollated ? OdfDialect.Hsql : OdfDialect.HsqlPlain;
        // One row of each table is enough to see whether a statement knows what it asks.
        DatabaseRows? Try(string statement, IEnumerable<(string Name, DatabaseRows Rows)> tables, IEnumerable<(string Name, string Statement)> asked)
        {
            List<Database.Source> sources = [.. tables.Select(t => new Database.Source(t.Name, () => t.Rows, null)), .. asked.Select(a => new Database.Source(a.Name, null, a.Statement))];
            try
            {
                return OdfStatement.Ask(statement, Database.Asking(() => sources, dialect, _ => null, book.Culture));
            }
            catch (FormatException)
            {
                return null;
            }
        }
        var tables = changes.FindAll(c => !c.IsGone).ConvertAll(c => (c.Name, new DatabaseRows(c.Columns, [.. c.Current.Take(1)])));
        var old = file.Tables.FindAll(t => t.Statement == null).ConvertAll(t => (t.Name, new DatabaseRows(t.Fields, [.. t.Rows.Take(1)])));
        // Columns nobody has any more: a statement that names one is worth nothing, whether a row gets as far as that or not.
        var gone = changes.Where(c => c.Known != null).SelectMany(c => c.Known!.Fields.Select(f => f.Name).Where(n => c.IsGone || c.Called(n) != n)).ToHashSet(StringComparer.Ordinal);
        gone.ExceptWith(changes.Where(c => !c.IsGone).SelectMany(c => c.Columns).Select(c => c.Name));
        var left = all.FindAll(a => !a.IsGone);
        var columns = new Dictionary<Asked, DatabaseRows?>();
        for (var isSettled = false; !isSettled;)
        {
            isSettled = true;
            foreach (var one in left.ToList())
            {
                var isNew = one.Statement != one.Before;
                var rows = Try(one.Statement, tables, left.Where(l => l != one).Select(l => (l.Name, l.Statement)));
                // A view the file's own rows were too much for is none of ours to judge.
                if (rows == null && !isNew && Try(one.Before, old, all.Select(a => (a.Known, a.Before))) == null && !gone.Overlaps(OdfStatement.Names(one.Statement)))
                    continue;
                columns[one] = rows;
                if (rows != null && !gone.Overlaps(OdfStatement.Names(one.Statement)) && !(isNew && OdfStatement.IsPeculiar(one.Statement)))
                    continue;
                left.Remove(one);
                isSettled = false;
            }
        }
        foreach (var one in all)
        {
            if (one.IsGone)
                views[one.Known] = null;
            else if (!left.Contains(one) || file.IsFirebird && (one.Name != one.Known || one.Statement != one.Before))
            {
                views[one.Known] = null;
                if (!queries.Exists(q => !q.IsGone && q.Name == one.Name) && !fresh.Exists(q => q.Name == one.Name))
                    Add(one.Name, one.Statement, one.Description);
            }
            else if (one.Name != one.Known || one.Statement != one.Before)
                views[one.Known] = new(one.Name, one.Statement, columns.GetValueOrDefault(one)?.Columns.Select(c => c.Name).ToList() ?? []);
        }
    }

    void Add(string name, string statement, string? description)
    {
        if (Folder(name, out var bare) is not { } holder)
            return;
        holder.Add(new XElement(Db + "query", new XAttribute(Db + "name", bare), new XAttribute(Db + "command", statement), description is { Length: > 0 } ? new XAttribute(Db + "description", description) : null));
        isContentChanged = true;
    }

    /// <summary>The folder of the queries a name names before its last slash, made where there is none.</summary>
    XElement? Folder(string name, out string bare)
    {
        var parts = name.Split('/');
        bare = parts[^1];
        if (Place("queries") is not { } holder)
            return null;
        foreach (var part in parts[..^1])
        {
            var folder = holder.Elements(Db + "query-collection").FirstOrDefault(f => (string?)f.Attribute(Db + "name") == part);
            if (folder == null)
                holder.Add(folder = new XElement(Db + "query-collection", new XAttribute(Db + "name", part)));
            holder = folder;
        }
        return holder;
    }

    /// <summary>A part of what the content says of the database, made at its place where there is none; null for a file without content.</summary>
    XElement? Place(string part)
    {
        if (Body is not { } body)
            return null;
        if (body.Element(Db + part) is { } known)
            return known;
        string[] order = ["data-source", "forms", "reports", "queries", "table-representations", "schema-definition"];
        var made = new XElement(Db + part);
        if (body.Elements().LastOrDefault(e => Array.IndexOf(order, e.Name.LocalName) is >= 0 and var at && at < Array.IndexOf(order, part)) is { } last)
            last.AddAfterSelf(made);
        else
            body.AddFirst(made);
        return made;
    }

    // ---------------------------------------------------------------- how tables are shown

    /// <summary>Writes how a table is shown, as far as it is shown otherwise than when it was opened.</summary>
    void Look(DatabaseChange change)
    {
        if (Body is not { } body)
            return;
        var known = change.Known;
        var shown = known != null ? OdfDatabase.Shown(body, known.Name) : null;
        if (change.IsGone)
        {
            Gone(known!, shown);
            return;
        }
        if (change.Columns.Count == 0)
            return;
        var now = change.Now!;
        var (was, shapes) = (now.Known?.Shape, DatabaseShape.Of(now, change.Columns.Count));
        if (known != null && (change.IsShaped || change.IsRenamed))
            Rename(change, shown);
        XElement Shown() => shown ??= Made(change);
        for (var c = 0; c < shapes.Columns.Count; c++)
        {
            var (column, from) = (change.Columns[c], change.From[c]);
            var usual = DatabaseSheets.Format(column, book.Culture) ?? "General";
            var (shape, bare) = (shapes.Columns[c], now.Sheet.DefaultPixels());
            var old = was != null && from >= 0 && from < was.Columns.Count ? was.Columns[from] : new DatabaseColumnShape(bare, false, usual, HorizontalAlignment.General);
            // A column that has moved on the sheet stands where another was, whose width that place still has. Texts and bytes have no format of numbers.
            var isWide = shape.Width > 0 && shape.Width != old.Width && !(was != null && change.IsShaped && shape.Width == (c < was.Columns.Count ? was.Columns[c].Width : bare));
            string? Meant(string? code) => code is null or "General" or "@" || code == usual ? null : code;
            var isOther = column.Type is not (DatabaseType.Text or DatabaseType.Bytes) && shape.Format != null && Meant(shape.Format) != Meant(old.Format);
            if (!isWide && !isOther && shape.IsHidden == old.IsHidden && (shape.Horizontal == old.Horizontal || shape.Format == null))
                continue;
            var said = Said(Shown(), column.Name);
            if (shape.IsHidden != old.IsHidden)
                Set(said, Db + "visible", shape.IsHidden ? "false" : null);
            if (isWide || isOther)
            {
                var format = isOther && Meant(shape.Format) != null ? now.Sheet.Style(now.Filled(c), now.First + c).NumberFormat(book.Culture) : null;
                Set(said, Db + "style-name", Styled("table-column", "co", (string?)said.Attribute(Db + "style-name"), style =>
                {
                    if (isWide)
                    {
                        var centimeters = new PrintMetrics(book).Column(shape.Width) / 600.0 * 2.54;
                        Inner(style, "table-column-properties").SetAttributeValue(OdfNs.Style + "column-width", centimeters.ToString("0.###", CultureInfo.InvariantCulture) + "cm");
                    }
                    if (isOther)
                        style.SetAttributeValue(OdfNs.Style + "data-style-name", format != null ? DataStyle(format) : null);
                }));
            }
            // The first style of the cells says a number format too where that of the column has none.
            if (shape.Format != null && shape.Horizontal != old.Horizontal || isOther && (string?)said.Attribute(Db + "default-cell-style-name") is { } cells && Automatic(cells, "table-cell")?.Attribute(OdfNs.Style + "data-style-name") != null)
            {
                Set(said, Db + "default-cell-style-name", Styled("table-cell", "ce", (string?)said.Attribute(Db + "default-cell-style-name"), style =>
                {
                    if (isOther)
                        style.SetAttributeValue(OdfNs.Style + "data-style-name", null);
                    if (shape.Horizontal == old.Horizontal)
                        return;
                    // By itself each value stands where its type has it.
                    var side = shape.Horizontal switch { HorizontalAlignment.Right => "end", HorizontalAlignment.Center => "center", HorizontalAlignment.Left => "start", _ => null };
                    Inner(style, "paragraph-properties").SetAttributeValue(OdfNs.Fo + "text-align", side);
                    Inner(style, "table-cell-properties").SetAttributeValue(OdfNs.Style + "text-align-source", side != null ? "fix" : null);
                }));
            }
        }
        string? Own(int c) => c >= 0 && c < change.Columns.Count ? change.Columns[c].Name : null;
        string? Before(int c) => c >= 0 && c < known!.Fields.Count ? change.Called(known.Fields[c].Name) : null;
        var isOtherwise = known != null && (change.IsShaped && known.Fields.Exists(f => change.Called(f.Name) != f.Name));
        var order = Order(shapes, Own);
        if (order != (was != null ? Order(was, Before) : null) || isOtherwise && order != null)
            Say(order, "order-statement", ref shown, change);
        var isFiltered = false;
        for (var c = 0; c < shapes.Filters.Count; c++)
            isFiltered |= !AreAlike(shapes.Filters[c], was != null && change.From[c] is >= 0 and var from && from < was.Filters.Count ? was.Filters[from] : null);
        for (var c = 0; was != null && c < was.Filters.Count; c++)
            isFiltered |= was.Filters[c] != null && Before(c) == null;
        var filter = isFiltered || isOtherwise ? Filter(now, change, shapes) : null;
        if (!isFiltered && filter == null)
            return;
        if (filter != null)
            Say(filter, "filter-statement", ref shown, change);
        else if (isOtherwise)
            shown?.Elements(Db + "filter-statement").Remove();
        if (filter != null || shown != null)
        {
            Set(Shown(), Db + "apply-filter", filter != null ? "true" : "false");
            if (Shown().Element(Db + "filter-statement") is { } statement && statement.Attribute(Db + "apply-command") != null)
                Set(statement, Db + "apply-command", filter != null ? "true" : "false");
        }
    }

    /// <summary>What the content says of a table that has gone goes with it.</summary>
    void Gone(DatabaseTable table, XElement? shown)
    {
        foreach (var said in Defined(table.Name).Append(shown).OfType<XElement>().ToList())
        {
            said.Remove();
            isContentChanged = true;
        }
    }

    IEnumerable<XElement> Defined(string table) => Body!.Elements(Db + "schema-definition").Elements(Db + "table-definitions").Elements(Db + "table-definition").Where(d => (string?)d.Attribute(Db + "name") == table);

    /// <summary>Has what the content says of a table and its columns name them as they are called now.</summary>
    void Rename(DatabaseChange change, XElement? shown)
    {
        var known = change.Known!;
        void Columns(IEnumerable<XElement> columns)
        {
            foreach (var column in columns.ToList())
            {
                if ((string?)column.Attribute(Db + "name") is not { } name || !known.Fields.Exists(f => f.Name == name))
                    continue;
                if (change.Called(name) is { } called)
                    Set(column, Db + "name", called);
                else
                {
                    column.Remove();
                    isContentChanged = true;
                }
            }
        }
        foreach (var definition in Defined(known.Name).ToList())
        {
            Columns(definition.Elements(Db + "column-definitions").Elements(Db + "column-definition"));
            Columns(definition.Elements(Db + "keys").Elements(Db + "key").Elements(Db + "key-columns").Elements(Db + "key-column"));
            Set(definition, Db + "name", change.Name);
        }
        foreach (var key in Body!.Elements(Db + "schema-definition").Descendants(Db + "key").Where(k => (string?)k.Attribute(Db + "referenced-table-name") == known.Name))
            Set(key, Db + "referenced-table-name", change.Name);
        if (shown == null)
            return;
        Columns(shown.Elements(Db + "columns").Elements(Db + "column"));
        if (change.IsRenamed && (string?)shown.Attribute(Db + "name") is { } said)
            Set(shown, Db + "name", said.EndsWith(known.Name, StringComparison.Ordinal) ? said[..^known.Name.Length] + change.Name : change.Name);
    }

    XElement Made(DatabaseChange change)
    {
        var shown = new XElement(Db + "table-representation", new XAttribute(Db + "name", change.Name));
        Place("table-representations")!.Add(shown);
        isContentChanged = true;
        return shown;
    }

    /// <summary>What is said of a column.</summary>
    XElement Said(XElement shown, string column)
    {
        var columns = shown.Element(Db + "columns");
        if (columns == null)
            shown.Add(columns = new XElement(Db + "columns"));
        var said = columns.Elements(Db + "column").FirstOrDefault(c => (string?)c.Attribute(Db + "name") == column);
        if (said == null)
        {
            columns.Add(said = new XElement(Db + "column", new XAttribute(Db + "name", column)));
            isContentChanged = true;
        }
        return said;
    }

    /// <summary>Has a table be shown by an order or a condition; null for none.</summary>
    void Say(string? statement, string part, ref XElement? shown, DatabaseChange change)
    {
        if (statement == null)
        {
            if (shown?.Element(Db + part) is { } old)
            {
                old.Remove();
                isContentChanged = true;
            }
            return;
        }
        shown ??= Made(change);
        var said = shown.Element(Db + part);
        if (said == null)
        {
            said = new XElement(Db + part);
            if (part == "filter-statement" && shown.Element(Db + "order-statement") is { } order)
                order.AddAfterSelf(said);
            else
                shown.AddFirst(said);
        }
        Set(said, Db + "command", statement);
    }

    // ---------------------------------------------------------------- styles

    readonly Dictionary<string, string> made = new(StringComparer.Ordinal);

    XElement? Styles(bool isNeeded)
    {
        var root = file.Content!.Root!;
        var styles = root.Element(OdfNs.Office + "automatic-styles");
        if (styles == null && isNeeded)
            root.Element(OdfNs.Office + "body")!.AddBeforeSelf(styles = new XElement(OdfNs.Office + "automatic-styles"));
        return styles;
    }

    XElement? Automatic(string name, string family) => Styles(false)?.Elements(OdfNs.Style + "style").FirstOrDefault(s => (string?)s.Attribute(OdfNs.Style + "name") == name && (string?)s.Attribute(OdfNs.Style + "family") == family);

    /// <summary>The name of a style like another one but for some changes.</summary>
    string Styled(string family, string prefix, string? like, Action<XElement> change)
    {
        var style = like != null && Automatic(like, family) is { } old ? new XElement(old) : new XElement(OdfNs.Style + "style", new XAttribute(OdfNs.Style + "name", ""), new XAttribute(OdfNs.Style + "family", family));
        change(style);
        style.SetAttributeValue(OdfNs.Style + "name", "");
        var key = style.ToString(SaveOptions.DisableFormatting);
        if (made.TryGetValue(key, out var name))
            return name;
        var number = 1;
        while (Automatic(prefix + number, family) != null)
            number++;
        style.SetAttributeValue(OdfNs.Style + "name", name = prefix + number);
        Styles(true)!.Add(style);
        isContentChanged = true;
        return made[key] = name;
    }

    /// <summary>The name of the data style of a number format.</summary>
    string DataStyle(NumberFormat format)
    {
        if (made.TryGetValue(format.Code, out var known))
            return known;
        var styles = Styles(true)!;
        var number = 1;
        while (styles.Elements().Attributes(OdfNs.Style + "name").Any(a => a.Value.StartsWith($"F{number}", StringComparison.Ordinal)))
            number++;
        var (elements, name) = OdfReportValues.DataStyles(format, $"F{number}", book.Culture);
        styles.Add(elements);
        isContentChanged = true;
        return made[format.Code] = name;
    }

    /// <summary>The properties of a kind in a style, made at their place where there are none.</summary>
    static XElement Inner(XElement style, string properties)
    {
        var inner = style.Element(OdfNs.Style + properties);
        if (inner != null)
            return inner;
        inner = new XElement(OdfNs.Style + properties);
        if (properties == "paragraph-properties" && style.Element(OdfNs.Style + "table-cell-properties") is { } cells)
            cells.AddAfterSelf(inner);
        else
            style.AddFirst(inner);
        return inner;
    }

    // ---------------------------------------------------------------- orders and filters

    /// <summary>The order a table was put into last, as a statement; null for none, or one no statement says.</summary>
    static string? Order(DatabaseShape shape, Func<int, string?> name)
    {
        var keys = shape.Order.Select(k => (Name: name(k.Column), k.Descending)).ToList();
        return keys.Count == 0 || keys.Exists(k => k.Name == null) ? null : string.Join(", ", keys.Select(k => OdfStatement.NameText(k.Name!) + (k.Descending ? " DESC" : "")));
    }

    static bool AreAlike(ColumnFilter? one, ColumnFilter? other) => one == null || other == null ? one == other
        : (one.Kind, one.Field, one.Blanks, one.Criteria1, one.Criteria2, one.Or, one.Bottom, one.Percent, one.Count, one.Dynamic, one.Color, one.IconSet, one.Icon)
            == (other.Kind, other.Field, other.Blanks, other.Criteria1, other.Criteria2, other.Or, other.Bottom, other.Percent, other.Count, other.Dynamic, other.Color, other.IconSet, other.Icon)
            && one.Values.SequenceEqual(other.Values) && one.Dates.SequenceEqual(other.Dates);

    /// <summary>What the filters of a table keep, as a condition; null for none, or such as no condition says: the ten greatest, a color.</summary>
    static string? Filter(GatheredTable table, DatabaseChange change, DatabaseShape shape)
    {
        var parts = new List<string>();
        for (var c = 0; c < shape.Filters.Count; c++)
        {
            if (shape.Filters[c] is { } filter && Condition(filter, table, c, change.Columns[c]) is { } condition)
                parts.Add(condition);
        }
        return parts.Count > 0 ? string.Join(" AND ", parts) : null;
    }

    static string? Condition(ColumnFilter filter, GatheredTable table, int c, DatabaseColumn column)
    {
        var name = OdfStatement.NameText(column.Name);
        if (filter.Field != null)
            return null;
        var parts = new List<string>();
        if (filter.Kind == ColumnFilterKind.Values)
        {
            foreach (var value in Meant(filter.Values, table, c, column))
                parts.Add($"{name} = {Valued(value)}");
            if (filter.Blanks)
                parts.Add($"{name} IS NULL");
            foreach (var (grouping, date) in filter.Dates)
            {
                var from = grouping switch
                {
                    DateGrouping.Year => new DateTime(date.Year, 1, 1), DateGrouping.Month => new DateTime(date.Year, date.Month, 1), DateGrouping.Day => date.Date, DateGrouping.Hour => date.Date.AddHours(date.Hour),
                    DateGrouping.Minute => date.Date.AddMinutes(Math.Floor(date.TimeOfDay.TotalMinutes)), _ => date.Date.AddSeconds(Math.Floor(date.TimeOfDay.TotalSeconds)),
                };
                var to = grouping switch
                {
                    DateGrouping.Year => from.AddYears(1), DateGrouping.Month => from.AddMonths(1), DateGrouping.Day => from.AddDays(1), DateGrouping.Hour => from.AddHours(1), DateGrouping.Minute => from.AddMinutes(1), _ => from.AddSeconds(1),
                };
                parts.Add($"( {name} >= {OdfStatement.ValueText(from)} AND {name} < {OdfStatement.ValueText(to)} )");
            }
        }
        else if (filter.Kind == ColumnFilterKind.Criteria)
        {
            foreach (var criteria in new[] { filter.Criteria1, filter.Criteria2 }.OfType<string>())
            {
                if (Test(name, criteria, table, c, column) is not { } test)
                    return null;
                parts.Add(test);
            }
            if (!filter.Or)
                return parts.Count > 0 ? string.Join(" AND ", parts) : null;
        }
        return parts.Count switch { 0 => null, 1 => parts[0], _ => $"( {string.Join(" OR ", parts)} )" };
    }

    /// <summary>The values cells of a column show as some texts.</summary>
    static IEnumerable<object> Meant(IReadOnlyList<string> texts, GatheredTable table, int c, DatabaseColumn column)
    {
        var (wanted, found, place) = (new HashSet<string>(texts, StringComparer.OrdinalIgnoreCase), new HashSet<object>(), table.First + c);
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var row = table.Data?.Row ?? 0; row <= (table.Data?.LastRow ?? -1); row++)
        {
            if (table.Sheet[row, place] is { IsEmpty: false } cell && table.Sheet.Text(row, place) is var text && wanted.Contains(text) && DatabaseSheets.Value(cell, column, table.Sheet, row, place) is { } value and not byte[])
            {
                seen.Add(text);
                found.Add(value);
            }
        }
        // What no cell shows any more is a text by itself at most.
        return found.Concat(column.Type == DatabaseType.Text ? wanted.Where(w => !seen.Contains(w)) : []);
    }

    /// <summary>A criterion of a filter (=a*, &gt;5, &lt;&gt;) as a test of a statement; null for one that asks a column for what it can not hold.</summary>
    static string? Test(string name, string criteria, GatheredTable table, int c, DatabaseColumn column)
    {
        var sign = Array.Find(["<>", "<=", ">=", "<", ">", "="], criteria.StartsWith) ?? "";
        var said = criteria[sign.Length..];
        sign = sign.Length == 0 ? "=" : sign;
        if (said.Length == 0)
            return sign switch { "=" => $"{name} IS NULL", "<>" => $"{name} IS NOT NULL", _ => null };
        if (column.Type == DatabaseType.Text)
        {
            var (text, isPattern) = (new System.Text.StringBuilder(), false);
            for (var i = 0; i < said.Length; i++)
            {
                if (said[i] == '~' && i + 1 < said.Length && said[i + 1] is '*' or '?' or '~')
                    text.Append(said[++i]);
                else if (said[i] is '*' or '?' && sign is "=" or "<>")
                {
                    text.Append(said[i] == '*' ? '%' : '_');
                    isPattern = true;
                }
                else
                    text.Append(said[i]);
            }
            return $"{name} {(isPattern ? sign == "=" ? "LIKE" : "NOT LIKE" : sign)} {OdfStatement.ValueText(text.ToString())}";
        }
        var cell = double.TryParse(said, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? CellValue.From(number)
            : column.Type is DatabaseType.Date or DatabaseType.Moment && DateTime.TryParse(said, CultureInfo.InvariantCulture, DateTimeStyles.None, out var moment) ? DatabaseSheets.Cell(moment) : CellValue.From(said);
        return DatabaseSheets.Value(cell, column, table.Sheet, table.Data?.Row ?? 0, table.First + c) is { } value and not byte[] ? $"{name} {sign} {Valued(value)}" : null;
    }

    /// <summary>A value as a condition writes it, a number without zeros behind its last digit.</summary>
    static string Valued(object value) => OdfStatement.ValueText(value is decimal number ? number / 1.0000000000000000000000000000m : value);

    // ---------------------------------------------------------------- forms and reports

    /// <summary>Has the forms and reports name the tables, views and queries that have other names now by these.</summary>
    void Documents()
    {
        if (names.Count == 0)
            return;
        foreach (var component in file.Forms.Concat(file.Reports))
        {
            if (component.Folder == null)
            {
                isContentChanged |= Followed(component.Element);
                continue;
            }
            // The charts of a report lie in folders of its own, and each asks for its rows itself.
            foreach (var name in package.Names.Where(n => n.StartsWith(component.Folder, StringComparison.Ordinal) && n.EndsWith("/content.xml", StringComparison.Ordinal)).ToList())
            {
                if (files.ContainsKey(name) || package.TryRead(name) is not { Length: > 0 } bytes)
                    continue;
                try
                {
                    if (OdfPackage.Xml(bytes).Root is { } root && Followed(root))
                        files[name] = OdfPackageWriter.Bytes(root);
                }
                catch (System.Xml.XmlException)
                {
                    // One that can not be read stays as it is.
                }
            }
        }
    }

    /// <summary>Has a document name tables as they are called now.</summary>
    /// <returns>Whether it named one.</returns>
    bool Followed(XElement document)
    {
        var isChanged = false;
        void Change(XElement element, XName name, bool isStatement)
        {
            if ((string?)element.Attribute(name) is not { } said)
                return;
            var now = isStatement ? Followed(said) : names.GetValueOrDefault(said) ?? said;
            if (now == said)
                return;
            element.SetAttributeValue(name, now);
            isChanged = true;
        }
        foreach (var element in document.DescendantsAndSelf())
        {
            var (space, isForm, isReport) = (element.Name.Namespace, element.Name == OdfNs.Form + "form", element.Name == OdfNs.Office + "report");
            if (isForm || isReport)
            {
                space = isForm ? OdfNs.Form : OdfNs.Report;
                Change(element, space + "command", ((string?)element.Attribute(space + "command-type") ?? "command") == "command");
                Change(element, space + "filter", true);
                Change(element, space + "order", true);
            }
            else if (space == OdfNs.Form && element.Attribute(OdfNs.Form + "list-source") != null)
                Change(element, OdfNs.Form + "list-source", (string?)element.Attribute(OdfNs.Form + "list-source-type") is "sql" or "sql-pass-through");
        }
        return isChanged;
    }
}
