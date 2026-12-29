using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Databases;

/// <summary>How a column is shown on its sheet: how wide it is, in pixels, whether it is hidden, the number format of its first value, and where that stands.</summary>
readonly record struct DatabaseColumnShape(int Width, bool IsHidden, string? Format, HorizontalAlignment Horizontal);

/// <summary>How a table is shown on its sheet. What it was when its file was opened is held against what it is when that is saved.</summary>
sealed class DatabaseShape
{
    public required IReadOnlyList<DatabaseColumnShape> Columns { get; init; }

    /// <summary>What its rows were put into their order by last; empty for nothing, or for what no statement says: a color, an icon.</summary>
    public required IReadOnlyList<(int Column, bool Descending)> Order { get; init; }

    /// <summary>The filter of each column; null for one without.</summary>
    public required IReadOnlyList<ColumnFilter?> Filters { get; init; }

    /// <param name="columns">How many columns the table has.</param>
    public static DatabaseShape Of(GatheredTable table, int columns)
    {
        var sheet = table.Sheet;
        var shown = Math.Min(columns, Grid.Columns - table.First);
        DatabaseColumnShape Column(int c)
        {
            var (place, row) = (table.First + c, table.Filled(c));
            var style = row >= 0 ? sheet.Style(row, place) : null;
            return new(sheet.OwnPixels(place), sheet.IsColumnHidden(place), style?.NumberFormatCode, style?.Alignment.Horizontal ?? HorizontalAlignment.General);
        }
        List<(int, bool)> order = [];
        if (table.Listed is { } listed && KeptSort.Read(sheet.Workbook, KeptSort.Markup(listed)) is { Columns: false } sort)
            order.AddRange(sort.Keys.Where(k => k.Field.On == SortOn.Values).Select(k => (k.Cells.Column - table.First, k.Field.Descending)));
        return new()
        {
            Columns = [.. Enumerable.Range(0, shown).Select(Column)], Order = order, Filters = [.. Enumerable.Range(0, shown).Select(c => table.Listed?.FilterOf(c + 1))],
        };
    }
}
