using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Slicers;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Pivot;

// Commands that change more than a setting: several fields placed at once, another source, a sheet for each item of a
// filter, a sheet that lists the formulas (measured: tests/corpus/xlsx/questions/make, p8 and p12).
public sealed partial class PivotTable
{
    /// <summary>
    /// Puts fields on the rows, on the columns and into the filters in one go, in place of all that stand there or, with
    /// <paramref name="add"/>, behind them. The data fields stay.
    /// </summary>
    /// <param name="rows">The names or captions of the fields on the rows, outermost first.</param>
    /// <param name="columns">Those on the columns.</param>
    /// <param name="filters">Those above the table.</param>
    /// <param name="add">Whether the fields there stay.</param>
    public void PlaceFields(IReadOnlyList<string>? rows, IReadOnlyList<string>? columns = null, IReadOnlyList<string>? filters = null, bool add = false)
    {
        var placed = new[] { (rows, PivotAxis.Row), (columns, PivotAxis.Column), (filters, PivotAxis.Page) }
            .SelectMany(given => (given.Item1 ?? []).Select(name => (Entry: IsOnModel ? Meant(name).Entry : null, Index: IsOnModel ? -1 : Need(name).Index, Axis: given.Item2))).ToList();
        if (placed.Select(p => (p.Entry, p.Index)).Distinct().Count() < placed.Count)
            throw new ArgumentException("A field stands in one place.");
        Change(() =>
        {
            if (!add)
            {
                var definition = Definition;
                foreach (var index in definition.RowFields.Concat(definition.ColumnFields).Concat(definition.PageFields.Select(p => p.Field)).Where(f => f >= 0).ToList())
                    Place(index, PivotAxis.None);
            }
            foreach (var (entry, index, axis) in placed)
            {
                if (entry != null)
                    PlaceEntry(entry, axis);
                else
                    Place(index, axis);
            }
        });
    }

    /// <summary>Exchanges the fields of the rows with those of the columns, the data fields among them.</summary>
    public void SwapAxes() => Change(() =>
    {
        var definition = Definition;
        var (rows, columns) = (definition.RowFields.Where(f => f >= 0).ToList(), definition.ColumnFields.Where(f => f >= 0).ToList());
        // Where data fields stand on an axis they keep their place among its fields.
        var values = definition.DataFields.Count > 1 ? (Row: definition.RowFields.IndexOf(-2), Column: definition.ColumnFields.IndexOf(-2)) : (Row: -1, Column: -1);
        foreach (var index in rows.Concat(columns))
            Place(index, PivotAxis.None);
        foreach (var index in columns)
            Place(index, PivotAxis.Row);
        foreach (var index in rows)
            Place(index, PivotAxis.Column);
        if (values != (-1, -1))
            Place(-2, values.Row >= 0 ? PivotAxis.Column : PivotAxis.Row, Math.Max(values.Row, values.Column) + 1);
    });

    /// <summary>
    /// Has this table summarize something else in the workbook, with a new cache of its own: it keeps the fields the new
    /// source has columns of the same names for, and what is set for the items it finds there. Other tables on its cache
    /// keep theirs. To change the source of all of them, change that of the cache (<see cref="PivotCache.SetSource(string)"/>).
    /// The slicers and timelines of the table go along with it.
    /// </summary>
    /// <param name="source">What it summarizes: "Data!A1:F61", "Data!A:F", "Sales".</param>
    /// <exception cref="InvalidOperationException">As for <see cref="PivotCache.Refresh()"/>, or slicers or timelines connect the table to others.</exception>
    public void SetSource(string source)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(source);
        var before = Cache;
        SlicerSync.Alone(this);
        if (before.SourceKind is not (PivotSourceKind.Range or PivotSourceKind.Table or PivotSourceKind.Name) || !before.HasRecords)
        {
            // Nothing of a cache whose records come from elsewhere is of use to the new one but what the table sets.
            var made = PivotMaker.AddCache(Workbook, Main, new XElement(Main + "cacheSource", new XAttribute("type", "worksheet"), PivotMaker.Source(Workbook, Sheet, source, Main)));
            try
            {
                SetCache(made);
            }
            catch
            {
                if (made.PivotTables.Count == 0)
                    PivotMaker.Take(made);
                throw;
            }
            return;
        }
        // Calculated fields and items and the groups go along; items the new source does not hold are forgotten, whatever the
        // cache keeps else (measured: make p13, "another source, …" and "the only table gets another source").
        if (before.PivotTables.Count < 2)
        {
            before.SetSource(source, forget: true);
            return;
        }
        var kept = Keep();
        var own = PivotMaker.Copy(before);
        PivotMaker.Relate(this, own);
        SlicerSync.Moved(this, own);
        try
        {
            own.SetSource(source, forget: true);
        }
        catch
        {
            Restore(kept);
            PivotMaker.Relate(this, before);
            SlicerSync.Moved(this, before);
            PivotMaker.Take(own);
            throw;
        }
    }

    /// <summary>
    /// Has the table summarize the records of another cache of the workbook, which other tables may share: it keeps the
    /// fields the cache has ones of the same names for, with their items, and its slicers and timelines. A cache nothing
    /// shows any longer goes.
    /// </summary>
    /// <exception cref="InvalidOperationException">The cache has no records, or slicers or timelines connect the table to others.</exception>
    public void SetCache(PivotCache cache)
    {
        ArgumentNullException.ThrowIfNull(cache);
        if (!ReferenceEquals(cache.Workbook, Workbook))
            throw new ArgumentException("The pivot cache is one of another workbook.", nameof(cache));
        var before = Cache;
        if (ReferenceEquals(cache, before))
            return;
        if (!cache.HasRecords)
            throw new InvalidOperationException(NoData);
        SlicerSync.Alone(this);
        var kept = Keep();
        try
        {
            PivotChange.Run(Workbook, [this], cache, () =>
            {
                // The fields the table shows list their values as items in the other cache, too.
                foreach (var field in Definition.Fields.Select((f, i) => (f.Items.Count, Index: i)).Where(f => f.Count > 0 && f.Index < before.Fields.Count))
                {
                    if (cache.Fields.FirstOrDefault(c => string.Equals(c.Name, before.Fields[field.Index].Name, StringComparison.OrdinalIgnoreCase)) is { } there)
                        cache.Share(there.Index);
                }
                var map = before.To(cache);
                PivotMaker.Relate(this, cache);
                SlicerSync.Moved(this, cache);
                Follow(map);
                // Of a calculated field the table did not know nothing is said about subtotals (measured: make p13).
                for (var f = 0; f < cache.Fields.Count; f++)
                {
                    if (cache.Fields[f].IsCalculated && Array.IndexOf(map.Fields, f) < 0)
                        FieldElement(f).SetAttributeValue("defaultSubtotal", null);
                }
            });
        }
        catch
        {
            Restore(kept);
            PivotMaker.Relate(this, before);
            SlicerSync.Moved(this, before);
            throw;
        }
        // A cache is listed among those of tables or, where only slicers show it, among the others; one nothing shows goes.
        // The table's slicers have gone along, as they do with another source; Excel leaves them, and the cache with them,
        // where the table was, though they name it still (make p14, "a table with a slicer takes the cache of another").
        Workbook.ListPivotCache(cache);
        if (SlicerSync.Keeps(before))
            Workbook.ListPivotCache(before);
        else if (before.PivotTables.Count == 0)
            PivotMaker.Take(before);
    }

    /// <summary>
    /// Makes a sheet for each item a filter above the table can show ("Show report filter pages"), with a copy of the table
    /// that shows this item alone. The sheets stand before the table's own in the order of the items, the first of them in
    /// front; each is named like its item, unless no sheet can be named so. Items hidden one by one get none, nor does the one
    /// the filter shows already. The copies begin in A1; they share the table's cache and keep its formats, but none of its
    /// conditional formats.
    /// </summary>
    /// <param name="field">The filter, by its field's name or caption.</param>
    /// <returns>The new sheets, in their order.</returns>
    /// <exception cref="InvalidOperationException">The field is no filter above the table, or the workbook's structure is protected.</exception>
    public IReadOnlyList<Worksheet> ShowFilterPages(string field)
    {
        var index = Need(field).Index;
        var filter = Definition.PageFields.FindIndex(p => p.Field == index);
        if (filter < 0)
            throw new InvalidOperationException("Only a filter above the table has pages to show.");
        var (book, shown) = (Workbook, Definition.PageFields[filter].Item);
        var items = Fields[index].Items.Where(i => i.Visible && i.Place != shown).Select(i => (i.Place, i.Name)).ToList();
        var made = new List<Worksheet>();
        // Excel counts the names it gives sheets and tables on from one to the next, the last item's first (measured: make
        // p12, "a sheet for each item, names of all kinds": Tabelle4 and PivotTable3 for the third one from the end).
        try
        {
            for (var i = items.Count - 1; i >= 0; i--)
            {
                var sheet = book.AddSheet(items[i].Name, made.Count > 0 ? made[0] : Sheet);
                made.Insert(0, sheet);
                var copy = PivotMaker.Copy(this, sheet, "PivotTable" + made.Count.ToString(CultureInfo.InvariantCulture));
                copy.ShowPage(filter, items[i].Place);
            }
        }
        catch
        {
            foreach (var sheet in made)
                book.DeleteSheet(sheet);
            throw;
        }
        if (made.Count > 0)
            book.ActiveSheet = made[0];
        return made;
    }

    /// <summary>Has a filter show one item, for a table just copied, and lays the table out in the sheet's first cell.</summary>
    void ShowPage(int filter, int item)
    {
        var field = Definition.PageFields[filter].Field;
        FieldElement(field).SetAttributeValue("multipleItemSelectionAllowed", null);
        PageElement(field)!.SetAttributeValue("item", PivotMarkup.Text(item));
        var location = Location;
        Root.Element(Main + "location")!.SetAttributeValue("ref", new RangeRef(Definition.FilterRoom.Rows + 1, 0, Definition.FilterRoom.Rows + location.Rows, location.Columns - 1).ToMarkup());
        Changed();
        Write();
        PivotLayout.Apply([(this, null)]);
        Sheet.MarkupChanged();
        Sheet.Touch();
    }

    /// <summary>
    /// Lays the table out as Excel does a new one (the default layout of its options as it comes): compact with subtotals and grand totals, without empty lines, repeated or merged labels. Its style, its
    /// texts for errors and empty values and its filters stay (measured).
    /// </summary>
    public void UseDefaultLayout() => Change(() =>
    {
        (ClassicLayout, MergeLabels, PrintTitles, RepeatItemsOnPrintedPages, FiltersAcross) = (false, false, false, true, false);
        (RowGrandTotals, ColumnGrandTotals, AutoFit, PreserveFormatting, ShowErrorCaption, ShowValuesRow, ShowHeaders, ShowButtons) = (true, true, true, true, false, false, true, true);
        CompactRowIndent = 1;
        // Fields that stand on no axis keep the form they had (measured).
        var others = Fields.Where(f => f.Orientation is not (PivotAxis.Row or PivotAxis.Column) && f.Definition?.Element is { } element).Select(f => (Field: f.Definition!.Element!, Compact: (string?)f.Definition!.Element!.Attribute("compact"),
            Outline: (string?)f.Definition!.Element!.Attribute("outline"))).ToList();
        SetForm(PivotForm.Compact);
        foreach (var (field, compact, outline) in others)
        {
            field.SetAttributeValue("compact", compact);
            field.SetAttributeValue("outline", outline);
        }
        RepeatLabels(false);
        foreach (var field in RowFields.Concat(ColumnFields).Where(f => !f.IsValues).ToList())
        {
            field.Subtotals = [];
            field.AutomaticSubtotal = true;
            field.BlankLines = false;
        }
        PlaceSubtotals(true);
    });

    /// <summary>
    /// Makes a sheet before the table's that lists the formulas of its calculated fields and items, in the order they are
    /// solved in, and brings it to the front.
    /// </summary>
    /// <returns>The new sheet.</returns>
    public Worksheet ListFormulas()
    {
        var (book, words) = (Workbook, PivotWords.For(Workbook.Culture));
        var cached = Cache.Fields;
        var fields = cached.Where(f => f.IsCalculated).Select(f => (f.Name, Formula: f.Formula ?? "")).ToList();
        var items = Cache.CalculatedItems.Where(i => (uint)i.Field < (uint)cached.Count && (uint)i.Item < (uint)cached[i.Field].Items.Count)
            .Select(i => (Name: PivotText.Label(cached[i.Field].Items[i.Item], book), Formula: Shown(i.Formula, cached[i.Field].Name))).ToList();
        var sheet = book.AddSheet(before: Sheet);
        try
        {
            var row = 0;
            void List(string title, string kind, IReadOnlyList<(string Name, string Formula)> formulas)
            {
                sheet.SetValue(row, 0, title);
                sheet.Format(new RangeRef(row, 0, row, 0), new FormatChange { Bold = true, Italic = true });
                row++;
                sheet.SetValue(row, 0, words.SolveOrder);
                sheet.SetValue(row, 1, kind);
                sheet.SetValue(row, 2, words.Formula);
                var heading = new RangeRef(row, 0, row, 2);
                sheet.Format(heading, new FormatChange { Bold = true });
                sheet.SetBorder(heading, BorderSides.Bottom, BorderStyle.Thin, StyleColor.FromPalette(8));
                row++;
                for (var i = 0; i < formulas.Count; i++, row++)
                {
                    sheet.SetValue(row, 0, i + 1);
                    sheet.SetValue(row, 1, formulas[i].Name);
                    sheet.SetValue(row, 2, "=" + formulas[i].Formula);
                }
            }
            List(words.CalculatedField, words.Field, fields);
            row++;
            List(words.CalculatedItem, words.Item, items);
            sheet.AutoFitColumns(0, 2);
            row += 2;
            sheet.SetValue(row, 0, words.Note);
            sheet.Format(new RangeRef(row, 0, row, 0), new FormatChange { Bold = true, Italic = true });
            foreach (var line in words.SolvingNote)
            {
                if (line.Length > 0)
                    sheet.SetValue(row, 1, line);
                row++;
            }
        }
        catch
        {
            book.DeleteSheet(sheet);
            throw;
        }
        book.ActiveSheet = sheet;
        return sheet;

        // Items of the formula's own field stand without its name.
        static string Shown(string formula, string own) => PivotFormula.Items(formula, (field, item) =>
            (field == null || string.Equals(field, own, StringComparison.OrdinalIgnoreCase) ? "" : PivotFormula.Quoted(field) + "[") + PivotFormula.Quoted(item)
            + (field == null || string.Equals(field, own, StringComparison.OrdinalIgnoreCase) ? "" : "]")) ?? formula;
    }
}
