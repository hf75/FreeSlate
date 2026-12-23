using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Queries;

// Places that are made before anything is fetched, as macros make them: QueryTables.Add and ListObjects.Add over a source.
public sealed partial class WorkbookConnection
{
    /// <summary>
    /// Makes the place for the connection's rows without asking for them: they come with the first refresh
    /// (<see cref="QueryTable.RefreshAsync"/>). As Excel does it for macros (measured), the place counts among those of the sheet
    /// at once, and a table stands there with one column and a row that waits. A connection that fills something already gets
    /// one like it for the place.
    /// </summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="cell">The first cell.</param>
    /// <param name="table">The name of the table; null for a plain range, which is all a text file and a page can fill.</param>
    /// <exception cref="InvalidOperationException">The sheet is protected, a table stands there, or the name is none for a table.</exception>
    public QueryTable Reserve(Worksheet sheet, CellRef cell, string? table = null)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        _ = Now;
        if (Refusals.Protection(sheet) != null)
            throw new InvalidOperationException(Refusals.Protected);
        QueryTable? made = null;
        Workbook.AllOrNothing(() =>
        {
            var connection = Used ? connections.Copy(this, Query) : this;
            RangeEditor.Ready(sheet);
            var source = sheet.Part!;
            if (table != null)
            {
                var list = TableEditor.Placed(sheet, cell, table);
                list.StyleName = Loading.TableStyle;
                source = list.Part;
            }
            made = Workbook.QueryTableParts.Add(source, QueryTables.FreeName(sheet), connection, headers: true, pane: false);
            if (table == null)
                made.Cells(new RangeRef(cell), hidden: false);
        });
        return made!;
    }

    /// <summary>Whether nothing was ever fetched through the connection.</summary>
    internal bool IsFresh => Number(Now, "refreshedVersion", 0) == 0;
}

public sealed partial class QueryTable
{
    /// <summary>Whether the place was made (<see cref="WorkbookConnection.Reserve"/>) and nothing has come yet.</summary>
    public bool IsWaiting => Connection is { IsFresh: true }
        && (Table is { } table ? table.Columns.Count == 1 && table.IsEmpty : Range is { Rows: 1, Columns: 1 } cell && Sheet[cell.Row, cell.Column].IsEmpty && !Sheet.HasFormula(cell.Row, cell.Column));

    /// <summary>
    /// Gives it another name and its cells the name that goes with it. Where the sheet has the name already, a number is put behind it (decided without measuring, after what macros leave that fetch a
    /// file again and again: names, names_1, names_2).
    /// </summary>
    void Rename(string name)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        var old = Name;
        if (name == old)
            return;
        var others = Workbook.QueryTableParts.All.Where(q => ReferenceEquals(q.Sheet, Sheet) && q.Part != Part).Select(q => Workbook.QueryTableParts.CellsName(q.Name)).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var free = name;
        for (var n = 1; others.Contains(Workbook.QueryTableParts.CellsName(free)); n++)
            free = $"{name}_{n.ToString(CultureInfo.InvariantCulture)}";
        Workbook.AllOrNothing(() =>
        {
            var range = Table == null ? Range : null;
            Workbook.Names.Remove(Workbook.QueryTableParts.CellsName(old), Sheet);
            Change(root => root.SetAttributeValue("name", XString.Encode(free)));
            if (range is { } cells)
                Cells(cells, hidden: false);
        });
    }
}
