using System.Globalization;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Model;

/// <summary>Why a table of the data model could not be refreshed; it kept its rows.</summary>
public sealed record ModelRefreshFault(ModelTable Table, string Reason)
{
    public override string ToString() => $"{Table}: {Reason}";
}

// Tables and ranges of the workbook in its model: "Add to Data Model", and getting their rows anew. All measured (questions/make/40-model).
public sealed partial class DataModel
{
    /// <summary>
    /// Puts a table of the workbook into the model, as Excel's command "Add to Data Model" does, with all its rows, also those a filter hides, but
    /// not that of the totals. The model's table has its name, with a number behind it where the model has one of the name ("Sales 1"). Columns get
    /// the type their values have; <see cref="SheetColumns"/> says how.
    /// </summary>
    /// <exception cref="InvalidOperationException">The table is in another workbook, or in none any more.</exception>
    public ModelTable AddTable(Table table)
    {
        ArgumentNullException.ThrowIfNull(table);
        if (Book == null || table.Sheet.Workbook != Book || Book.Tables[table.Name] is not { } own)
            throw new InvalidOperationException("The table is not in the workbook of the model.");
        return Load(own.Name, own.Name, SheetColumns.Read(own));
    }

    /// <summary>
    /// Puts a range of a sheet into the model, whose first row has the names of the columns, as Excel does for a pivot table made with "Add this
    /// data to the Data Model". The table is called "Range", in the workbook's language; the next one "Range 1".
    /// </summary>
    /// <exception cref="InvalidOperationException">The range is in another workbook, has no row below the names, or a column has no name.</exception>
    public ModelTable AddTable(Worksheet sheet, RangeRef range)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        if (Book == null || sheet.Workbook != Book)
            throw new InvalidOperationException("The range is not in the workbook of the model.");
        return Load(Book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "Bereich" : "Range",
            Written(sheet, range), SheetColumns.Read(sheet, range));
    }

    /// <summary>The same with the range as text ("A1:C20").</summary>
    public ModelTable AddTable(Worksheet sheet, string range) => AddTable(sheet, RangeRef.Parse(range));

    /// <summary>A range as names and connections of the model write it: "Data!$A$1:$C$4".</summary>
    internal static string Written(Worksheet sheet, RangeRef range)
    {
        return $"{Culture.EnUS.SheetName(sheet.Name)}!{Absolute(range.First)}:{Absolute(range.Last)}";

        static string Absolute(CellRef cell) => $"${CellRef.ColumnName(cell.Column)}${cell.Row + 1}";
    }

    /// <summary>Makes a table of what a query gave.</summary>
    internal ModelTable Load(Queries.Query query, List<(string Name, ModelData Data)> columns) => Load(query.Name, query.Name, columns, ModelSourceKind.Query);

    ModelTable Load(string name, string source, List<(string Name, ModelData Data)> columns, ModelSourceKind kind = ModelSourceKind.Worksheet)
    {
        // The name all measures of a model stand under is none for a table: Excel calls the table Measures of a sheet "A".
        if (Same(name, "Measures"))
            name = "A";
        var free = name = name.Length > LongestName ? name[..LongestName] : name;
        for (var number = 1; this[free] != null; number++)
        {
            var behind = " " + number.ToString(CultureInfo.InvariantCulture);
            free = name[..Math.Min(name.Length, LongestName - behind.Length)] + behind;
        }
        var table = AddTable(free);
        table.Take(columns);
        (table.SourceKind, table.Source) = (kind, source);
        if (kind == ModelSourceKind.Query)
            table.Connection = Book!.Connections.Free(Book.Connections.QueryName(source));
        // From now on a hidden name follows what happens to the cells.
        Book!.SettleModel();
        return table;
    }

    /// <summary>
    /// Reads the rows of all tables that come from the workbook's sheets anew, and calculates the columns and tables formulas give. A table whose
    /// source is gone or cannot be read keeps its rows, the others get theirs.
    /// </summary>
    /// <returns>The tables that kept their rows, and why.</returns>
    /// <exception cref="InvalidOperationException">
    /// A table would have values twice, or blanks, in a column by which others are related to it. No table is changed then.
    /// </exception>
    public IReadOnlyList<ModelRefreshFault> Refresh() => Refresh(tables.FindAll(t => t.SourceKind == ModelSourceKind.Worksheet));

    /// <param name="which">The tables to fill.</param>
    /// <param name="given">The columns of those whose rows were fetched already; the others are read from their sheets.</param>
    internal List<ModelRefreshFault> Refresh(List<ModelTable> which, IReadOnlyDictionary<ModelTable, List<(string Name, ModelData Data)>>? given = null)
    {
        // Formulas of the cells are calculated first, and the workbook knows the places of ranges once it is in step with the model.
        Book?.Recalculate();
        Book?.SettleModel();
        var faults = new List<ModelRefreshFault>();
        var before = Take(null);
        try
        {
            foreach (var table in which)
            {
                try
                {
                    table.Take(given != null && given.TryGetValue(table, out var fetched) ? fetched : table.Read());
                }
                catch (ModelSourceException e)
                {
                    faults.Add(new ModelRefreshFault(table, e.Message));
                }
            }
            var read = which.FindAll(t => !faults.Exists(f => f.Table == t));
            foreach (var table in read)
                table.CheckKeys();
            if (read.Count > 0)
                Reckon(read, before);
            // The pivot tables on the model show what it says now; where one does not fit any longer, the model keeps its rows.
            Book?.RenewModelPivots();
        }
        catch
        {
            Restore(before);
            throw;
        }
        return faults;
    }

    /// <summary>
    /// Calculates the columns and tables formulas give. A column whose formula is wrong now is blank (measured). Where other tables are related to
    /// one that is blank then or has a value twice, Excel keeps the relationship and answers nothing over it: here the refresh is refused.
    /// </summary>
    /// <param name="read">The tables with other rows than before.</param>
    /// <param name="before">What the model said then.</param>
    /// <exception cref="InvalidOperationException">
    /// Other tables cannot be related to a calculated column any more; or one needs a function the engine does not have: nobody can say what its new
    /// rows show.
    /// </exception>
    void Reckon(List<ModelTable> read, Kept before)
    {
        var columns = tables.SelectMany(t => t.Columns).Where(c => c.Formula != null).ToList();
        // One that fails keeps its type, or gets the one its formula has now: [Qty]*[Price] gives decimal numbers once Qty holds texts.
        foreach (var column in columns)
            column.Clear(column.Table.Rows, null);
        foreach (var fault in Recalculate())
        {
            if (columns.Find(c => c.Written == fault.Object) is not { } column)
                continue;
            if (fault.Error is not (DaxError.Missing or DaxError.Limit))
            {
                column.Clear(column.Table.Rows, Dax.Recalculation.TypeOf(column.Table, column.Formula!));
                continue;
            }
            if (read.Contains(column.Table))
                throw new InvalidOperationException($"The column {column} cannot be calculated for the new rows: {fault.Message}");
            column.Restore(before.Tables.SelectMany(t => t.Columns).First(c => c.Column == column));
        }
        if (relationships.Select(r => r.To).FirstOrDefault(c => c.Formula != null && c.KeyFault != null) is { } key)
            throw new InvalidOperationException(key.KeyFault);
    }

    /// <summary>Takes the relationships of a column away.</summary>
    internal void Unrelate(ModelColumn column)
    {
        if (relationships.RemoveAll(r => r.From == column || r.To == column) > 0)
            Changed();
    }
}

/// <summary>What a table's rows come from is gone, or cannot be a table of the model.</summary>
sealed class ModelSourceException(string message) : InvalidOperationException(message);

public sealed partial class ModelTable
{
    /// <summary>
    /// Reads the rows of the table anew from the table or range of the workbook it was made of, as Excel's "Refresh" does. Columns are found again by
    /// their names; a new name takes the place of one that is gone: the first of the new ones that of the first gone, with all that is said about
    /// the column and the relationships it has. Formulas that name it are not changed.
    /// </summary>
    /// <exception cref="InvalidOperationException">
    /// The source is gone, a column has no name or that of a measure or hierarchy, or a column by which other tables are related to this one has
    /// values twice, or blanks. The table is what it was then.
    /// </exception>
    public void Refresh()
    {
        if (SourceKind != ModelSourceKind.Worksheet)
            throw new InvalidOperationException($"The rows of the table {Name} do not come from a sheet of the workbook.");
        if (Model.Refresh([this]) is [var fault, ..])
            throw new InvalidOperationException(fault.Reason);
    }

    /// <summary>What the table's columns are in the workbook now.</summary>
    /// <exception cref="ModelSourceException">Its source is gone, or cannot be a table of the model.</exception>
    internal List<(string Name, ModelData Data)> Read()
    {
        var book = Model.Book ?? throw new ModelSourceException("The model is in no workbook.");
        var gone = new ModelSourceException($"The table or range the table {Name} was made of is not in the workbook any more.");
        if (book.ModelPlace(this) is not { } place)
            throw gone;
        try
        {
            if (place.EndsWith("[]", StringComparison.Ordinal))
                return SheetColumns.Read(book.Tables[place[..^2]] ?? throw gone);
            var (sheet, range) = PivotSource.Named(book, place, null) ?? throw gone;
            return SheetColumns.Read(sheet, range);
        }
        catch (InvalidOperationException e) when (e is not ModelSourceException)
        {
            throw new ModelSourceException(e.Message);
        }
    }

    /// <summary>Takes over the columns its source has now.</summary>
    /// <exception cref="ModelSourceException">A column has the name of a measure or a hierarchy; then nothing is changed.</exception>
    internal void Take(List<(string Name, ModelData Data)> made)
    {
        // A column that a formula gives keeps its name, the source's gets a number behind it.
        var calculated = columns.FindAll(c => c.Formula != null);
        var names = made.ConvertAll(m => m.Name);
        for (var i = 0; i < names.Count; i++)
        {
            var free = names[i];
            for (var number = 2; calculated.Exists(c => DataModel.Same(c.Name, free)) || free != names[i] && names.Exists(n => DataModel.Same(n, free)); number++)
                free = SheetColumns.Numbered(names[i], number);
            names[i] = free;
            if (measures.Exists(m => DataModel.Same(m.Name, free)) || hierarchies.Exists(h => DataModel.Same(h.Name, free)))
                throw new ModelSourceException($"The table {Name} has a measure or a hierarchy called as its column {free} would be.");
        }
        var before = columns.FindAll(c => c.Formula == null);
        var now = names.ConvertAll(n => before.Find(c => DataModel.Same(c.Name, n)));
        before.RemoveAll(now.Contains);
        for (var i = 0; i < now.Count && before.Count > 0; i++)
        {
            if (now[i] != null)
                continue;
            now[i] = before[0];
            before.RemoveAt(0);
        }
        foreach (var gone in before)
            Forget(gone);
        columns.Clear();
        for (var i = 0; i < made.Count; i++)
        {
            var column = now[i] ?? new ModelColumn(this, names[i], made[i].Data.Loaded());
            if (now[i] != null)
            {
                // Relationships need columns of one type: those of a column that has another now are gone, without a word.
                if (column.Type != made[i].Data.Type)
                    Model.Unrelate(column);
                column.Name = names[i];
                column.Data = made[i].Data;
            }
            columns.Add(column);
        }
        columns.AddRange(calculated);
        // Columns that formulas give are blank until they are calculated for the new rows.
        foreach (var column in calculated)
            column.Clear(made.Count == 0 ? 0 : made[0].Data.Count, null);
        Model.Changed();
    }

    /// <summary>Takes away what the model says of a column that goes.</summary>
    void Forget(ModelColumn gone)
    {
        Model.Unrelate(gone);
        foreach (var column in columns)
        {
            if (column.SortBy == gone)
                column.sortBy = null;
        }
        if (dateColumn == gone)
            dateColumn = null;
        // A hierarchy without a level is none any more.
        foreach (var hierarchy in hierarchies)
        {
            for (var i = hierarchy.Levels.Count - 1; i >= 0; i--)
            {
                if (hierarchy.Levels[i].Column == gone)
                    hierarchy.Levels.RemoveAt(i);
            }
        }
        hierarchies.RemoveAll(h => h.Levels.Count == 0);
    }

    /// <summary>Makes sure that the rows fit what the model says of the table: the keys other tables are related by, and its dates.</summary>
    /// <exception cref="InvalidOperationException">They do not.</exception>
    internal void CheckKeys()
    {
        foreach (var relationship in Model.Relationships)
        {
            if (relationship.To.Table == this && relationship.To.Formula == null && relationship.To.KeyFault is { } fault)
                throw new InvalidOperationException(fault);
        }
        if (dateColumn is { Formula: null, Type: not ModelType.Date })
            throw new InvalidOperationException($"The column {dateColumn} is that of the table's dates, and has other values than dates now.");
    }
}

public sealed partial class ModelColumn
{
    /// <summary>The column as formulas write it.</summary>
    internal string Written => Dax.DaxLexer.Table(Table.Name) + Dax.DaxLexer.Bracket(Name);

    /// <summary>Has no value in any of the table's rows.</summary>
    /// <param name="type">Its type; null for the one it has.</param>
    internal void Clear(int rows, ModelType? type) => Data = ModelData.From(type ?? Type, Enumerable.Repeat(ModelValue.Blank, rows));

    /// <summary>Why other tables cannot be related to this one by the column: a blank in it, or a value twice; null where they can.</summary>
    internal string? KeyFault => Repeated is { } fault ? $"The column {this} has {fault}: other tables cannot be related to it." : null;

    /// <summary>"blanks" for a column with one, "the value Pens twice"; null where each row has a value of its own.</summary>
    internal string? Repeated
    {
        get
        {
            var data = Data;
            var seen = new bool[data.Distinct.Length];
            foreach (var code in data.Codes)
            {
                if (data.Distinct[code].IsBlank)
                    return "blanks";
                if (seen[code])
                    return $"the value {(Type == ModelType.Binary ? "of the row" : Dax.Conversion.Text(data.Distinct[code], Table.Model.Book?.Culture ?? Culture.EnUS))} twice";
                seen[code] = true;
            }
            return null;
        }
    }
}
