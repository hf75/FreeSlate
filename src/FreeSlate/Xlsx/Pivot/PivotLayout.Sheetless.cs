namespace FreeSlate.Xlsx.Pivot;

// Tables without a sheet: their cells stand on a sheet of their own that is none of the workbook's, their values in the
// table's part.
sealed partial class PivotLayout
{
    /// <summary>The cells of values a table without a sheet shows at most; a file may name many more lines than any reader wants.</summary>
    const long MaxShown = 1 << 24;

    /// <summary>Shows the cells of a table without a sheet as its definition has them, which stays as it is.</summary>
    public static void Show(PivotTable table)
    {
        var layout = new PivotLayout(table);
        if ((long)layout.Rows.Lines.Count * layout.Columns.Lines.Count > MaxShown)
            return;
        layout.Geometry();
        layout.cells = layout.ValueCells();
        if (layout.Empty)
            return;
        layout.Captions();
        layout.RowLabels();
        layout.ColumnLabels();
        foreach (var (row, column, value, style) in layout.cells)
            layout.Cell(row, column, value, style);
    }

    /// <summary>Keeps the values of the table's lines in its definition.</summary>
    void KeepValues()
    {
        var values = new CellValue[Rows.Lines.Count, Columns.Lines.Count];
        foreach (var (row, column, value, _) in cells)
            values[row - top - firstDataRow, column - left - firstDataColumn] = value;
        KeptAnswers.Write(table, values);
    }

    /// <summary>
    /// What a chart shows of a table: the names of its series, one for each column but the totals, the names of its
    /// categories, one for each row but the totals, and the values and number formats of the series.
    /// </summary>
    public static (List<string> Series, List<string> Categories, List<CellValue[]> Values, List<string> Formats) Plotted(PivotTable table)
    {
        var layout = new PivotLayout(table);
        var (rows, columns) = (Plain(layout.Rows), Plain(layout.Columns));
        var (series, values, formats) = (new List<string>(), new List<CellValue[]>(), new List<string>());
        foreach (var column in columns)
        {
            var data = layout.Rows.DataLevel >= 0 ? -1 : Math.Max(column.Data, 0);
            series.Add(column.Path.Count == 0 ? layout.words.TotalColumn : string.Join(" - ", column.Path.Select(layout.StepText)));
            values.Add([.. rows.Select(r => data < 0 && r.Data < 0 || layout.dataCount == 0 ? default : layout.Value(r, column, data < 0 ? r.Data : data))]);
            formats.Add(layout.dataCount == 0 ? "General" : layout.Styles.NumberFormats.GetValueOrDefault(layout.definition.DataFields[Math.Max(data, 0)].NumberFormatId ?? 0, "General"));
        }
        return (series, [.. rows.Select(r => r.Path.Count == 0 ? layout.words.TotalColumn : string.Join(" ", r.Path.Select(layout.StepText)))], values, formats);

        static List<Line> Plain(Axis axis) => axis.Lines.FindAll(l => l.Type == "data" && l.Values);
    }

    string StepText(Step step) => step.Node is { } node ? ItemText(node) : DataName(step.Data);
}
