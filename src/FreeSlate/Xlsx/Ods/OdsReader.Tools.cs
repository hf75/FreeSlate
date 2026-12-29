using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Ods;

// What a spreadsheet keeps of the tools beside its cells: the arrows and circles of the auditing, the scenarios of its tables, the last consolidation.
sealed partial class OdsReader
{
    // ---------------------------------------------------------------- arrows and circles

    /// <summary>The cells of the table being read that have arrows or a circle.</summary>
    readonly List<(int Row, int Column, XElement Marks)> traced = [];

    /// <summary>The most cells of a table whose arrows are taken in.</summary>
    const int MostTraced = 10_000;

    void Trace(XElement marks, OdsRow row, int column, int count)
    {
        // What it says of the commands that drew them, LibreOffice needs to draw them again.
        if (!marks.Elements(OdsNs.XTable + "highlighted-range").Any())
            return;
        for (var r = row.First; r < row.First + row.Count; r++)
        {
            for (var c = column; c < column + count; c++)
            {
                if (traced.Count >= MostTraced)
                    return;
                traced.Add((r, c, marks));
            }
        }
    }

    static void Trace(OdsSheet from, Worksheet sheet)
    {
        if (from.Traced.Count == 0)
            return;
        var marks = sheet.Marking();
        foreach (var (row, column, element) in from.Traced)
        {
            var cell = new CellRef(row, column);
            foreach (var range in element.Elements(OdsNs.XTable + "highlighted-range"))
            {
                string? Said(string name) => (string?)range.Attribute(OdsNs.XTable + name);
                var error = Said("contains-error") == "true";
                if (Said("marked-invalid") == "true")
                    marks.Circle(cell);
                else if (Said("direction") == "from-another-table")
                    marks.Take(new RangeRef(cell), cell, TraceDirection.FromOtherSheets, error);
                else if (Said("direction") == "to-another-table")
                    marks.Take(new RangeRef(cell), cell, TraceDirection.ToOtherSheets, error);
                else if (Addresses(Said("cell-range-address")) is [var source])
                    marks.Take(source.Range, cell, TraceDirection.Cells, error);
            }
        }
    }

    // ---------------------------------------------------------------- scenarios

    /// <summary>The most cells a scenario of a workbook changes.</summary>
    const int MostChanging = 32;

    /// <summary>
    /// Takes in the scenarios of a table: tables of their own behind it, whose cells in some areas are the values. A workbook names the cells one by one: of larger areas
    /// those that hold something in the scenario or in the table. One with more of them than a workbook's scenario may have is left out, and stays in the file.
    /// </summary>
    void Scenarios(OdsSheet from, Worksheet sheet)
    {
        foreach (var (told, values) in from.Scenarios)
        {
            Try(() =>
            {
                string? Said(string name) => (string?)told.Attribute(OdsNs.XTable + name);
                var areas = Addresses(Said("scenario-ranges")).ConvertAll(a => a.Range);
                var cells = new Dictionary<CellRef, CellValue>();
                Within(values, areas, (cell, held) => cells[cell] = held);
                if (areas.Sum(a => a.Count) <= MostChanging)
                    areas.ForEach(a => Each(a, cell => cells.TryAdd(cell, CellValue.Empty)));
                else
                    Within(from, areas, (cell, _) => cells.TryAdd(cell, CellValue.Empty));
                if (cells.Count is 0 or > MostChanging)
                    return;
                var places = cells.Keys.OrderBy(c => areas.FindIndex(a => a.Contains(c.Row, c.Column))).ThenBy(c => c.Row).ThenBy(c => c.Column).ToList();
                var name = (string?)told.Attribute(Docx.Wml.Own + "name") ?? values.Source;
                var note = Said("comment");
                sheet.Scenarios.Add(name, [.. places.Select(p => new RangeRef(p))], [.. places.Select(p => cells[p])], note?.Length > 255 ? note[..255] : note,
                    locked: Said("protected") == "true", hidden: (string?)told.Attribute(Docx.Wml.Own + "hidden") == "true");
                sheet.Workbook.Valued = true;
            });
        }
    }

    static void Each(RangeRef range, Action<CellRef> take)
    {
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
                take(new CellRef(r, c));
        }
    }

    /// <summary>Goes through the cells of a table in some areas that hold something, a few more than count at most.</summary>
    void Within(OdsSheet table, List<RangeRef> areas, Action<CellRef, CellValue> take)
    {
        var left = MostChanging + 1;
        foreach (var row in table.Rows)
        {
            foreach (var cell in row.Cells)
            {
                if (cell.Covered || cell.ValueType == null && cell.Formula == null && cell.Paragraphs is not { Count: > 0 })
                    continue;
                foreach (var area in areas)
                {
                    if (area.Intersect(new RangeRef(row.First, cell.First, row.First + row.Count - 1, cell.First + cell.Count - 1)) is not { } shared)
                        continue;
                    for (var r = shared.Row; r <= shared.LastRow; r++)
                    {
                        for (var c = shared.Column; c <= shared.LastColumn; c++)
                        {
                            if (left-- == 0)
                                return;
                            take(new CellRef(r, c), Value(cell));
                        }
                    }
                }
            }
        }
    }

    /// <summary>What a cell holds, whatever makes it so.</summary>
    CellValue Value(OdsCell cell) => (cell.ExtType == "error" ? "error" : cell.ValueType) switch
    {
        "float" or "percentage" or "currency" when double.TryParse(cell.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number) => number,
        "date" when cell.DateValue is { } date && Serial(date) is { } serial => serial,
        "time" when cell.TimeValue is { } time && Duration(time) is { } days => days,
        "boolean" => cell.BooleanValue == "true",
        "error" when CellErrors.TryParse(Error((cell.StringValue is { Length: > 0 } said ? said : Text(cell) ?? "").Trim()), out var error) => CellValue.From(error),
        _ when (cell.StringValue ?? Text(cell)) is { Length: > 0 } text => text,
        _ => CellValue.Empty,
    };

    // ---------------------------------------------------------------- the last consolidation

    /// <summary>What the file keeps of the last consolidation; it has one for all its tables.</summary>
    XElement? consolidation;

    void Consolidation(Workbook book)
    {
        if (consolidation == null)
            return;
        string? Said(string name) => (string?)consolidation.Attribute(OdsNs.XTable + name);
        Worksheet? Named(string name) => sheets.FindIndex(s => s.Source == name) is >= 0 and var at && at < book.Sheets.Count ? book.Sheets[at] : null;
        if (Addresses(Said("target-cell-address")) is not [var target] || Named(target.Sheet) is not { } sheet)
            return;
        var sources = new List<Consolidator.Source>();
        foreach (var (name, range) in Addresses(Said("source-cell-range-addresses")))
        {
            if (Named(name) is { } source)
                sources.Add(new(source, range));
        }
        if (sources.Count == 0)
            return;
        // The standard has the name with an s, LibreOffice without.
        var by = Said("use-labels") ?? Said("use-label");
        sheet.Load();
        Consolidator.Keep(sheet, sources, Function(Said("function"), consolidation) ?? PivotFunction.Sum, by is "column" or "both", by is "row" or "both", Said("link-to-source-data") == "true");
        book.Consolidated = (sheet, target.Range.First);
    }
}
