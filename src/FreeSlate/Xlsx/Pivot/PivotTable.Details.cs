using System.Globalization;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Pivot;

// What a double click on a cell of a table shows: the records behind a value, or what lies inside an item.
public sealed partial class PivotTable
{
    /// <summary>Whether the records behind a value may be shown (<see cref="ShowDetails"/>).</summary>
    public bool AllowDetails
    {
        get => PivotMarkup.Flag(Root, "enableDrill", true);
        set => SetFlag("enableDrill", value, true);
    }

    /// <summary>
    /// Shows the records behind a value of the table on a new sheet in front of the table's, as a double click on the value
    /// does: a table (<see cref="Table"/>) with all columns of the source and those records the value summarizes, whatever
    /// the data field makes of them. A subtotal has the records of its item, the grand total those of all items the table
    /// shows; filters of values do not keep any away. The records are those the cache holds: what was changed in the source
    /// since the last refresh is not among them. A value without any gives a table with an empty row. Of a table on the data
    /// model the records are the first 1000 of the model's table the measure belongs to.
    /// </summary>
    /// <param name="cell">A cell of the table's values, "B5".</param>
    /// <returns>The new sheet, in front, its table selected.</returns>
    /// <exception cref="InvalidOperationException">The cell shows no value of the table, details are not allowed (<see cref="AllowDetails"/>), the table was saved without its records, or a sheet cannot be added.</exception>
    public Worksheet ShowDetails(string cell)
    {
        var at = CellRef.Parse(cell);
        RangeEditor.Ready(Sheet);
        if (Refusals.Protection(Sheet) is { } protection && (string?)protection.Attribute("pivotTables") is not ("0" or "false"))
            throw new InvalidOperationException(Refusals.Protected);
        if (!AllowDetails)
            throw new InvalidOperationException("The PivotTable report does not allow to show the details of its values.");
        var items = new PivotReport(this).Items(at) ?? throw new InvalidOperationException("The cell shows no value of the PivotTable report.");
        if (IsOnModel)
            return ModelDetails(at, items);
        if (!Cache.HasRecords)
            throw new InvalidOperationException(NoData);
        var records = PivotLayout.Details(this, items);
        var fields = Cache.Fields.Where(f => f.IsDatabaseField).ToList();
        if (records.Length >= Grid.Rows || fields.Count > Grid.Columns)
            throw new InvalidOperationException("The records behind the value are more than a sheet holds.");
        return Details(fields, records);
    }

    /// <summary>The sheet with a table of records of the cache.</summary>
    Worksheet Details(List<PivotCacheField> fields, int[] records)
    {
        var (book, styles, cache) = (Workbook, Workbook.Styles, Cache);
        var sheet = book.AddDetailsSheet(Sheet);
        try
        {
            // The built-in formats of a date, of one with a time, and of a time alone.
            const int day = 14, moment = 22, time = 21;
            var formatted = new List<(int Column, string Code)>();
            for (var c = 0; c < fields.Count; c++)
            {
                var field = fields[c];
                sheet.SetPivotCell(0, c, CellValue.From(field.Name), 0);
                // Of the formats of the source nothing is left: each date is shown as what it is; the table says the format
                // of its column where more than half of its cells have the same one (measured: make p5 and p11, "records
                // with dates", "times", "values of every type").
                var dates = new Dictionary<int, int>();
                for (var r = 0; r < records.Length; r++)
                {
                    var value = cache.Value(records[r], field.Index);
                    if (value.Kind == PivotValueKind.Missing)
                        continue;
                    var format = value.Kind != PivotValueKind.Date ? 0 : value.Number < 1 ? time : value.Number == Math.Floor(value.Number) ? day : moment;
                    if (format != 0)
                        dates[format] = dates.GetValueOrDefault(format) + 1;
                    sheet.SetPivotCell(r + 1, c, value.ToCell(), format == 0 ? 0 : styles.EnsureCellFormat(0, format));
                }
                foreach (var (format, count) in dates)
                {
                    if (2 * count > records.Length)
                        formatted.Add((c, styles.Code(format)));
                }
            }
            var table = TableMaker.Make(sheet, new RangeRef(0, 0, records.Length, fields.Count - 1), null, headers: true);
            if (formatted.Count > 0)
                Format(table, formatted);
            // All columns are fitted as soon as something below the headers takes more than a column has anyway; none becomes
            // narrower than that and a pixel (measured: make p5, "grouped items", p11, "details of whole days", whose dates
            // fit, and p12, "details of long texts and numbers").
            var usual = sheet.DefaultPixels();
            if (Array.Exists(new Fitting(sheet).Columns(0, fields.Count - 1, 1, records.Length), p => p > usual))
            {
                sheet.AutoFitColumns(table.Range, needed =>
                {
                    for (var c = 0; c < needed.Length; c++)
                        needed[c] = Math.Max(needed[c], usual + 1);
                });
            }
            sheet.Select([table.Range], default);
            book.ActiveSheet = sheet;
            return sheet;
        }
        catch
        {
            book.DeleteSheet(sheet);
            throw;
        }
    }

    /// <summary>Has columns of a table say the number format of their data, by which rows added later are shown.</summary>
    static void Format(Table table, List<(int Column, string Code)> formatted)
    {
        var book = table.Sheet.Workbook;
        var document = book.Package.ReadXml(table.Part);
        var columns = document.Root!.Descendants().Where(e => e.Name.LocalName == "tableColumn").ToList();
        // Excel numbers the formats from the last column on.
        foreach (var (column, code) in Enumerable.Reverse(formatted))
            columns[column].SetAttributeValue("dataDxfId", book.Styles.AddDifferentialFormat(new FormatChange { NumberFormat = code }, null, pattern: false, whole: false).ToString(CultureInfo.InvariantCulture));
        book.Package.Replace(table.Part, PackageParts.Bytes(document));
        book.TablesChanged();
    }

    /// <summary>
    /// Opens or closes the item a label of the table names, as the button before it does: open, it shows the items of the
    /// fields inside it, closed it stands for all of them.
    /// </summary>
    /// <param name="cell">A cell with an item's label, "A5".</param>
    /// <exception cref="InvalidOperationException">The cell names no item, or one no other field lies inside of: <see cref="ShowDetail(string, string)"/> puts one there.</exception>
    public void ShowDetail(string cell, bool open)
    {
        var item = Named(cell);
        var fields = item.Field.Orientation == PivotAxis.Row ? Definition.RowFields : Definition.ColumnFields;
        if (item.Field.Index == fields.FindLast(f => f >= 0))
            throw new InvalidOperationException("No field lies inside the item that could be shown or hidden.");
        item.ShowDetail = open;
    }

    /// <summary>
    /// Shows the items of a further field inside the one item a label names, as a double click on the label of an
    /// innermost item does once the field is chosen: the field goes to the innermost place on the item's axis, the other
    /// items of the label's field are closed.
    /// </summary>
    /// <param name="cell">A cell with an item's label, "A5".</param>
    /// <param name="field">The field to show, by its name or caption: one the table does not have on its rows, columns or filters.</param>
    /// <exception cref="InvalidOperationException">The cell names no item, or the field stands on the table already.</exception>
    public void ShowDetail(string cell, string field)
    {
        // Excel asks for the field in a dialog, so that this was not measured but written after its description.
        var item = Named(cell);
        var shown = Need(field);
        if (shown.Orientation is PivotAxis.Row or PivotAxis.Column or PivotAxis.Page)
            throw new InvalidOperationException($"The field {field} stands on the PivotTable report already.");
        var (outer, place) = (item.Field.Index, item.Place);
        var axis = item.Field.Orientation;
        Change(() =>
        {
            Place(shown.Index, axis);
            var items = Definition.Fields[outer].Items;
            for (var i = 0; i < items.Count; i++)
            {
                if (items[i].Type == "data")
                    items[i].Element!.SetAttributeValue("sd", i == place ? null : "0");
            }
        });
    }

    /// <summary>The item a label of the table names.</summary>
    PivotItem Named(string cell)
    {
        var (field, item) = new PivotReport(this).Label(CellRef.Parse(cell)) ?? throw new InvalidOperationException("The cell names no item of the PivotTable report.");
        return new PivotItem(Fields[field], item);
    }
}
