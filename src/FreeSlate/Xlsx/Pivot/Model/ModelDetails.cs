using System.Globalization;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Pivot;

// The records of the model behind a value of a table on it.
public sealed partial class PivotTable
{
    /// <summary>The most records of the model that are shown behind a value, and the format of dates among them.</summary>
    const int MostRecords = 1000, DayFormat = 14;

    /// <summary>
    /// The sheet with the records behind a value: the rows of the table the measure belongs to, as many as Excel shows, their columns that are not
    /// hidden by name, under a line that says of what they are (measured: make 41, "the records of a value"). Excel ties the table to the model by a
    /// query; ours holds the records alone.
    /// </summary>
    Worksheet ModelDetails(CellRef at, List<(int Field, int Item)> items)
    {
        var (book, view) = (Workbook, ModelView.Read(this, ModelFields.Of(Cache)));
        // Excel refuses it as well (not measured but known from what it says then).
        if (view.Pages.Concat(view.Sliced).Any(p => p.Chosen.Count > 1 || p is { Except: true, Chosen.Count: > 0 }))
            throw new InvalidOperationException("The details of a value cannot be shown while a filter of the PivotTable report or a slicer shows several items: choose a single one.");
        var data = Math.Max(new PivotReport(this).DataAt(at), 0);
        var measure = view.Data[data].Measure!;
        var table = ModelFields.Summarized(measure)?.Column.Table ?? measure.Table;
        var captions = new List<string> { Definition.DataFields[data].Name };
        var filters = new List<DaxFilter>();
        var model = ModelFields.Of(Cache);
        foreach (var (field, place) in items)
        {
            var (entry, level) = model.Find(Cache.Fields[field].Name)!.Value;
            (entry, level) = entry.Set is { } set ? (set.Hierarchies[level - 1], ModelRenewal.LevelOf(set.Hierarchies[level - 1], ModelView.Names(Cache.Fields[field])[Definition.Fields[field].Items[place].Index])) : (entry, level);
            Within(entry, level, ModelView.Names(Cache.Fields[field])[Definition.Fields[field].Items[place].Index], shown: true);
        }
        foreach (var page in view.Pages.Where(p => p is { Several: false, Page.Length: > 0 } && p.Page != p.Entry!.All))
            Within(page.Entry!, ModelRenewal.LevelOf(page.Entry!, page.Page), page.Page, shown: false);
        foreach (var part in view.Pages.Where(p => p.Several).Concat(view.Sliced).Where(p => p.Chosen.Count == 1))
            Within(part.Entry!, ModelRenewal.LevelOf(part.Entry!, part.Chosen[0]), part.Chosen[0], shown: false);

        var records = book.Model.Evaluate($"EVALUATE '{table.Name.Replace("'", "''", StringComparison.Ordinal)}'", filters);
        var columns = table.Columns.Where(c => !c.Hidden).OrderBy(c => c.Name, StringComparer.OrdinalIgnoreCase)
            .Select(c => (Column: c, Place: records.Columns.ToList().FindIndex(r => r.Name.EndsWith($"[{c.Name.Replace("]", "]]", StringComparison.Ordinal)}]", StringComparison.OrdinalIgnoreCase)))).Where(c => c.Place >= 0).ToList();
        if (columns.Count == 0)
            throw new InvalidOperationException($"All columns of the table {table.Name} are hidden.");
        var rows = Math.Min(records.Rows, MostRecords);
        var sheet = book.AddDetailsSheet(Sheet);
        try
        {
            sheet["A1"] = PivotWords.For(book.Culture).Records(string.Join(", ", captions), MostRecords);
            sheet.Format("A1", new FormatChange { Bold = true });
            const int header = 2;
            var date = book.Styles.EnsureCellFormat(0, DayFormat);
            for (var c = 0; c < columns.Count; c++)
            {
                var (column, place) = columns[c];
                sheet.SetPivotCell(header, c, CellValue.From($"{table.Name}[{column.Name}]"), 0);
                for (var r = 0; r < rows; r++)
                {
                    var value = records[r, place];
                    if (!value.IsBlank)
                        sheet.SetPivotCell(header + 1 + r, c, ModelAnswers.Shown(value), value.Kind == ModelValue.DateKind ? date : 0);
                }
            }
            var made = TableMaker.Make(sheet, new RangeRef(header, 0, header + rows, columns.Count - 1), null, headers: true);
            sheet.AutoFitColumns(made.Range);
            book.ActiveSheet = sheet;
            return sheet;
        }
        catch
        {
            book.DeleteSheet(sheet);
            throw;
        }

        // A member with those above it.
        void Within(ModelEntry entry, int level, string name, bool shown)
        {
            var member = Members(book, entry, level).Find(m => string.Equals(m.UniqueName, name, StringComparison.OrdinalIgnoreCase)) ?? throw new InvalidOperationException($"The data model no longer has the item {name}.");
            if (shown)
                captions.Add(member.Caption);
            for (var m = member; m is { Depth: > 0 }; m = m.Parent)
            {
                if (entry.Hierarchy!.Levels[m.Depth].Column?.Model is { } column)
                    filters.Add(DaxFilter.Of(column, m.Value));
            }
        }
    }
}
