using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx.Painting;

/// <summary>What a pivot table does to one of its labels: the button before it that closes or opens what lies inside its item, and how it is moved.</summary>
/// <param name="Button">Whether the button stands there; a label among others with buttons keeps its room without one.</param>
/// <param name="Closed">Whether the item is closed: the button opens it.</param>
/// <param name="Steps">How many steps the label stands inside the outermost one of its column; -1 where its own indent moves it.</param>
/// <param name="Printed">Whether the button is printed.</param>
readonly record struct PivotLabel(bool Button, bool Closed, int Steps, bool Printed);

/// <summary>
/// The room of a button beside a label, in the pixels of what it is drawn on: before it, for it and after it, and how far
/// the labels of a compact column move with each step inwards.
/// </summary>
readonly record struct PivotButton(int Before, int Size, int After, int Step)
{
    public int Room => Before + Size + After;

    /// <summary>The button beside a text on the screen that keeps so many pixels from its cell's edges: it keeps as many more or less from both as the default font's do.</summary>
    public PivotButton Beside(int padding) => this with { Before = Before + padding - After, After = padding };

    /// <summary>How far a label is moved to the right, <paramref name="indent"/> being what its own format makes of it.</summary>
    public int Indent(PivotLabel label, int indent) => Room + (label.Steps >= 0 ? label.Steps * Step : indent);

    /// <summary>
    /// On the screen at a zoom, read from pictures of Excel with 15 default fonts at 75, 100, 130 and 200 percent
    /// (c-drill): the button comes in the sizes 7, 9, 11, 13, 15, 17 and 21 by the height of the default row, a step is an
    /// indent and a quarter of that height. With Excel's own default fonts all is to the pixel, with others within one or two.
    /// </summary>
    public static PivotButton OnScreen(Worksheet sheet, double zoom)
    {
        var font = sheet.Workbook.Styles.DefaultFont;
        var (above, below) = PrintMetrics.ScreenLine(PrintMetrics.Font(PrintMetrics.FamilyOf(font, sheet.Workbook.Styles), font.Family, font.Bold, font.Italic).Data, font);
        var line = (above + below) * zoom / 100;
        var size = line switch
        {
            < 10.2 when zoom < 100 => 5,
            < 15.4 when zoom < 100 => 7,
            < 21.5 => 9,
            < 26.7 => 11,
            < 29.3 => 13,
            < 33.3 => 15,
            < 41 => 17,
            _ => 2 * (int)(line / 4.1) + 1,
        };
        var step = Worksheet.Zoomed(sheet.IndentStep, zoom) + (int)Math.Ceiling(line / 4) - 1;
        var digit = sheet.Workbook.TextMeasurer.Shown(font.Name, font.Size, font.Bold, font.Italic, zoom, font.Family).DigitWidth;
        return new PivotButton(Math.Min((step - size + 1) / 2, (int)Math.Ceiling(2.5 * zoom / 100)), size, (digit + 3) / 4, step);
    }

    /// <summary>
    /// On paper: the button is half as high as a line of the default font and begins 8 pixels before the texts without
    /// one, its text 32 pixels after it; a step is an indent and half a button.
    /// </summary>
    public static PivotButton OnPaper(SheetDevice device)
    {
        var font = device.Sheet.Workbook.Styles.DefaultFont;
        var pixels = device.FontPixels(font.Size);
        var (ascent, descent, _) = device.Vertical(PrintMetrics.Font(device.FontName, font.Family, font.Bold, font.Italic).Data, pixels);
        var size = (ascent + descent + Scaled(8) + Math.Max(0, ascent - pixels)) / 2;
        return new PivotButton(-Scaled(8), size, Scaled(32), device.IndentStep + size / 2);

        int Scaled(int value) => PrintMetrics.Scaled(value, device.Percent);
    }
}

/// <summary>
/// What the pivot tables of a sheet show beside their cells' values: buttons that open and close items, for which the
/// labels keep room, and buttons that filter fields. Measured against Excel 16 (tests/corpus/xlsx/print/c-drill):
/// <list type="bullet">
/// <item>An item has a button where another field but the values lies inside its own, in the rows and in the columns, unless
/// the table shows none. In a column of compact labels all of them keep the button's room, and step inwards by more
/// than an indent, so that a label stands behind the button above it; a table whose steps are wider keeps its indents.
/// A member of a data model's hierarchy has one where others are below it, shown or not.</item>
/// <item>A table of which a row field has the form of an outline has no gridlines inside.</item>
/// <item>A field is filtered at its caption, compact ones together at the caption of all; a filter above the table at
/// what it shows. A table that hides its captions has no such buttons but those of its filters.</item>
/// </list>
/// </summary>
sealed class PivotLabels
{
    readonly Dictionary<long, PivotLabel> labels = [];
    readonly Dictionary<long, bool> fields = [];
    readonly HashSet<long> spaced = [];
    readonly List<RangeRef> plain = [];

    public PivotLabels(IEnumerable<PivotTable> tables)
    {
        foreach (var table in tables)
        {
            if (table.Definition.IsEmpty)
                continue;
            var frame = new PivotFrame(table);
            Captions(frame, table.TableRange);
            if (frame.Definition.RowFields.Exists(f => frame.Field(f) is { Outline: true }))
                plain.Add(frame.Body);
            if (frame.Definition.ShowDrill)
            {
                Rows(frame);
                Columns(frame);
            }
        }
    }

    public bool IsEmpty => labels.Count == 0;

    /// <summary>The cells with a button that filters a field, by their keys, and whether the field is filtered.</summary>
    public IReadOnlyDictionary<long, bool> Fields => fields;

    /// <summary>
    /// Whether a cell is as wide as one with a filter's button although it shows none: the caption of the data fields beside
    /// those of the row fields or of the column fields (measured: make p10, "tabular, two data fields on the rows", and p8,
    /// "labels merged, two data fields").
    /// </summary>
    public bool Spaced(int row, int column) => spaced.Count > 0 && spaced.Contains(Grid.Key(row, column));

    /// <summary>The ranges without gridlines inside.</summary>
    public IReadOnlyList<RangeRef> Plain => plain;

    public PivotLabel? Find(int row, int column) => labels.Count > 0 && labels.TryGetValue(Grid.Key(row, column), out var label) ? label : null;

    /// <summary>The level of the innermost field but the values: items inside it there are none.</summary>
    static int Innermost(List<int> fields) => fields.FindLastIndex(f => f >= 0);

    /// <summary>Whether an item has a button: something can be inside it.</summary>
    static bool Opens(PivotFrame frame, List<int> fields, int last, int level, int item) => fields[level] >= 0
        && (level < last || frame.Field(fields[level]) is { } field && (uint)item < (uint)field.Items.Count && field.Items[item].Children);

    static bool Closed(PivotFrame frame, List<int> fields, int level, int item) =>
        frame.Field(fields[level]) is { } field && (uint)item < (uint)field.Items.Count && !field.Items[item].ShowDetail;

    void Rows(PivotFrame frame)
    {
        var (definition, fields) = (frame.Definition, frame.Definition.RowFields);
        var last = Innermost(fields);
        // The columns in which a label has a button.
        var roomy = new HashSet<int>();
        for (var level = 0; level <= last; level++)
        {
            if (fields[level] >= 0 && (level < last || frame.Field(fields[level]) is { } field && field.Items.Exists(i => i.Children)))
                roomy.Add(frame.Places[level]);
        }
        if (roomy.Count == 0)
            return;
        for (var i = 0; i < frame.Rows.Length; i++)
        {
            var line = frame.Rows[i];
            // Labels repeated in the rows of data stand where the first one does, those in the rows of totals do not (c-pivotprint, "Repeats").
            for (var level = 0; level < Math.Min(line.First, last) && line.Kind == PivotFrame.Kind.Data; level++)
            {
                if (frame.Field(fields[level]) is { RepeatLabels: true } && frame.Places[level + 1] != frame.Places[level])
                    labels[Grid.Key(frame.Data.Row + i, frame.Body.Column + frame.Places[level])] = new PivotLabel(false, false, -1, definition.PrintDrill);
            }
            for (var level = Math.Max(0, line.First); level <= line.Level && level < fields.Count; level++)
            {
                if (line.Item(level) is not (>= 0 and var item) || !roomy.Contains(frame.Places[level]))
                    continue;
                var button = Opens(frame, fields, last, level, item);
                var compact = frame.Leaders[level] != level || level + 1 < fields.Count && frame.Leaders[level + 1] == frame.Leaders[level];
                if (button || compact)
                    labels[Grid.Key(frame.Data.Row + i, frame.Body.Column + frame.Places[level])] =
                        new PivotLabel(button, button && Closed(frame, fields, level, item), compact && definition.Indent == 0 ? level - frame.Leaders[level] : -1, definition.PrintDrill);
            }
        }
    }

    void Columns(PivotFrame frame)
    {
        var fields = frame.Definition.ColumnFields;
        var last = Innermost(fields);
        for (var i = 0; i < frame.Columns.Length && last >= 0; i++)
        {
            var line = frame.Columns[i];
            for (var level = Math.Max(0, line.First); level <= line.Level && level <= last; level++)
            {
                if (line.Item(level) is >= 0 and var item && Opens(frame, fields, last, level, item))
                    labels[Grid.Key(frame.LabelRow(level), frame.Data.Column + i)] = new PivotLabel(true, Closed(frame, fields, level, item), -1, frame.Definition.PrintDrill);
            }
        }
    }

    void Captions(PivotFrame frame, RangeRef whole)
    {
        var definition = frame.Definition;
        for (var row = whole.Row; row < frame.Body.Row; row++)
        {
            for (var column = whole.Column; column <= whole.LastColumn; column++)
            {
                if (PivotFrame.Filter(definition, whole, row, column, out var second) is >= 0 and var index && second)
                    Add(row, column, [definition.PageFields[index].Field], definition.PageFields[index].ShowsOne);
            }
        }
        if (!definition.ShowHeaders)
            return;
        // The compact fields of a column share the caption and its button.
        foreach (var place in frame.Places.Distinct())
        {
            Add(frame.Data.Row - 1, frame.Body.Column + place, definition.RowFields.Where((_, k) => frame.Places[k] == place));
            if (definition.RowFields.Where((_, k) => frame.Places[k] == place).All(f => f == -2))
                spaced.Add(Grid.Key(frame.Data.Row - 1, frame.Body.Column + place));
        }
        var columns = definition.ColumnFields;
        if (columns.Count == 0 || definition.FirstHeaderRow == 0 || Innermost(columns) < 0)
            return;
        if (frame.Field(columns[0])?.Compact ?? definition.CompactData)
            Add(frame.Body.Row, frame.Data.Column, columns);
        else
        {
            for (var k = 0; k < columns.Count; k++)
            {
                Add(frame.Body.Row, frame.Data.Column + k, [columns[k]]);
                if (columns[k] == -2)
                    spaced.Add(Grid.Key(frame.Body.Row, frame.Data.Column + k));
            }
        }

        void Add(int row, int column, IEnumerable<int> indexes, bool filtered = false)
        {
            var any = false;
            foreach (var index in indexes)
            {
                if (frame.Field(index) is not { ShowDropDown: true } field)
                    continue;
                any = true;
                filtered |= field.IsPicked || definition.FilteredFields.Contains(index);
            }
            if (any)
                fields[Grid.Key(row, column)] = filtered;
        }
    }
}
