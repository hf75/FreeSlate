namespace FreeSlate.Xlsx.Pivot;

public sealed partial class PivotTable
{
    /// <summary>
    /// Shows an item by another field of the data model, as Excel's Quick Explore does ("Drill To Product"): the other field
    /// takes the place of the item's on the rows or the columns, the item's goes above the table and lets the item alone
    /// through. A field that stood above the table before keeps the items chosen there (measured: make 59).
    /// </summary>
    /// <param name="item">An item of a field on the rows or the columns.</param>
    /// <param name="field">The other field, column or hierarchy of the model: "Products[Product]", "[Dates].[Calendar]".</param>
    /// <returns>The field that shows now.</returns>
    /// <exception cref="InvalidOperationException">
    /// The table is not on the data model, the item stands above it or belongs to a set, its field is not the only one there, or the other one
    /// stands on the rows or columns already.
    /// </exception>
    public PivotField DrillTo(PivotItem item, string field)
    {
        ArgumentNullException.ThrowIfNull(item);
        var from = item.Field;
        if (!IsOnModel)
            throw new InvalidOperationException("Only a PivotTable report on the data model shows an item by another field.");
        if (!ReferenceEquals(from.Table, this) || from.Meaning is not { } source)
            throw new ArgumentException("The item is none of the table's.", nameof(item));
        var axis = from.Orientation;
        if (axis is not (PivotAxis.Row or PivotAxis.Column) || source.Entry.Set != null)
            throw new InvalidOperationException("Only an item of a field on the rows or the columns is shown by another field.");
        var (entry, first) = Meant(field);
        if (entry.IsMeasure || entry.Set != null)
            throw new InvalidOperationException("An item is shown by a column or a hierarchy, not by a measure or a set.");
        if (entry == source.Entry)
            throw new InvalidOperationException("The field shows the item already.");
        // Measured, make 59: "an outer item of two fields", "a field on the other side".
        if ((axis == PivotAxis.Row ? RowFields : ColumnFields).Any(f => !f.IsValues && f.Meaning?.Entry != source.Entry))
            throw new InvalidOperationException("An item is shown by another field only where its own stands alone on the rows or the columns.");
        if (RowFields.Concat(ColumnFields).Any(f => !f.IsValues && f.Meaning?.Entry == entry))
            throw new InvalidOperationException("The PivotTable report shows that field already.");
        var (place, level) = (from.Position, source.Level);
        var member = Named(Workbook, source.Entry, level, [item.Name])[0];
        PivotField? made = null;
        // The one item chosen above the table shows alone below as well (measured with DrillTo there and back; moved by hand a field shows all again).
        var alone = Cache.Fields.FirstOrDefault(f => f.Name == entry.Field(1)) is { } above ? PivotMarkup.Decode((string?)PageElement(above.Index)?.Attribute("name")) : null;
        Workbook.AllOrNothing(() =>
        {
            Change(() =>
            {
                PlaceEntry(source.Entry, PivotAxis.Page);
                PlaceEntry(entry, axis);
                if (alone != null && alone != entry.All)
                    Choose(entry, first, [alone], except: false);
                ChoosePage(source.Entry, level, member.UniqueName, member.Caption);
            });
            made = Fields.First(f => f.SourceName == entry.Field(first));
            if (made.Position != place && place < (axis == PivotAxis.Row ? RowFields : ColumnFields).Count)
                made.Position = place;
        });
        return made!;
    }
}
