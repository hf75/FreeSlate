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
        // A field on the rows alone has no values, not even empty ones (measured: make 58).
        var (rows, columns) = dataCount == 0 && (Rows.Fields.Count == 0 || Columns.Fields.Count == 0) ? (0, 0) : (Rows.Lines.Count, Columns.Lines.Count);
        var (values, formats) = (new CellValue[rows, columns], new string?[rows, columns]);
        foreach (var (row, column, value, _) in cells)
        {
            var (i, j) = (row - top - firstDataRow, column - left - firstDataColumn);
            values[i, j] = value;
            var data = Rows.DataLevel >= 0 ? Rows.Lines[i].Data : Columns.DataLevel >= 0 ? Columns.Lines[j].Data : 0;
            formats[i, j] = answers?.ServerFormat(data);
        }
        KeptAnswers.Write(table, values, formats);
    }

    /// <summary>
    /// What a chart shows of a table: the names of its series, one for each column but the totals, the names of its
    /// categories, one for each row but the totals, and the values and number formats of the series.
    /// </summary>
    public static PivotPlot Plotted(PivotTable table)
    {
        var layout = new PivotLayout(table);
        var (rows, columns) = (Plain(layout.Rows), Plain(layout.Columns));
        var (series, values, formats) = (new List<string>(), new List<CellValue[]>(), new List<string>());
        // Without values a chart shows the names of the fields' items where both the rows and the columns have some, and nothing else (measured: make 58).
        if (layout.dataCount == 0 && (layout.Rows.Fields.Count == 0 || layout.Columns.Fields.Count == 0))
            return new(series, [], [], values, formats, [], []);
        foreach (var column in columns)
        {
            var data = layout.Rows.DataLevel >= 0 ? -1 : Math.Max(column.Data, 0);
            series.Add(column.Path.Count == 0 ? layout.words.TotalColumn : string.Join(" - ", column.Path.Select(layout.StepText)));
            values.Add([.. rows.Select(r => data < 0 && r.Data < 0 || layout.dataCount == 0 ? default : layout.Value(r, column, data < 0 ? r.Data : data))]);
            // The format is the data field's own, else what the model gives the measure.
            var format = layout.dataCount == 0 ? 0 : layout.definition.DataFields[Math.Max(data, 0)].NumberFormatId
                ?? (rows.Count > 0 ? layout.answers?.Format(rows[0].Node, column.Node, Math.Max(data, 0)) : null) ?? 0;
            formats.Add(layout.Styles.Code(format));
        }
        // Names of several fields stand below one another, the innermost first (measured: make 58, "two fields on the rows": Blue, 2022).
        string[] Steps(Line line) => line.Path.Count == 0 ? [layout.words.TotalColumn] : [.. line.Path.Select(layout.StepText)];
        return new(series, [.. rows.Select(r => string.Join("\n", Steps(r).Reverse()))], [.. rows.Select(Steps)], values, formats, [.. rows.Select(r => layout.Rows.Lines.IndexOf(r))], [.. columns.Select(c => layout.Columns.Lines.IndexOf(c))]);

        // The line of an item that has others inside it is a total, too, where it shows values (measured: make 58, "two fields on the rows").
        static List<Line> Plain(Axis axis) => [.. axis.Lines.Where((l, i) => l.Type == "data" && l.Values && !(axis.Lines.ElementAtOrDefault(i + 1) is { Type: "data" } next && Inside(next, l)))];

        static bool Inside(Line line, Line around) => line.Path.Count > around.Path.Count && around.Path.Zip(line.Path).All(p => ReferenceEquals(p.First.Node, p.Second.Node) && p.First.Data == p.Second.Data);
    }

    string StepText(Step step) => step.Node is { } node ? ItemText(node) : DataName(step.Data);
}
