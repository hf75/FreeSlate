using System.Globalization;
using System.Runtime.CompilerServices;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Rich;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The cells' texts as Excel prints them, measured in its PDFs at 600 pixels per inch (tests/corpus/xlsx/print/c-fonts,
/// c-rich, c-halign, c-valign, c-wrap, c-overflow and the print-metrics workbooks of fonts at sizes):
/// <list type="bullet">
/// <item>A text keeps 4 pixels and a quarter of its font's widest digit (rounded up) from the left and right edges of
/// its cell; centred, it stands 4 pixels right of the middle. Its characters are as wide as the printer's font makes
/// them, in whole pixels, and a slanted font's text takes a fifth of the font's ascent more at its end.</item>
/// <item>At the top, a baseline stands 4 pixels, the font's leading and its ascent below the cell's top. At the bottom,
/// the texts of a row share their baseline, as far above the row's bottom as the font of the row that needs it most
/// stands its baseline above its own default row's bottom: that row's height less the font's ascent, its leading and
/// 3 pixels. In the middle, a text stands between the two, by its own font.</item>
/// <item>A text wider than its cell flows over the empty cells beside it, to the right where it is aligned left, to
/// the left where it is aligned right, to both sides where it is centred, over their gridlines and borders, also
/// from cells beside the page; it is cut where a cell holds something.</item>
/// <item>A text that wraps breaks after the spaces where its next word would reach into the padding at the right, inside
/// a word too long for a line; its lines are a default row of its font apart, centred and right-aligned within the
/// padding less 2 pixels at the right. At the bottom its last line stands a pixel higher than a line alone; justified or
/// distributed up and down, the lines spread from the top's baseline to 4 pixels and the font's descent above the bottom.
/// Justified, the spaces of its lines but the last widen to fill the room; distributed, those of all lines.</item>
/// <item>Underlines lie where the font's own metrics put them, a double underline a line's width above and below that;
/// accounting underlines lie at the font's descent, under the whole cell for texts. Superscripts and subscripts print
/// at two thirds of the size, half the size higher or a fifth lower.</item>
/// </list>
/// </summary>
abstract partial class SheetPainter
{
    /// <summary>
    /// A run laid out: its font at the size it prints, and its width with what a slanted font takes more; the widths of its
    /// characters one by one where they join or combine.
    /// </summary>
    protected sealed record Laid(RichTextRun Run, string Family, int Pixels, ResolvedFont Resolved, FontWidths Widths, int Advance, int Lean, int[]? Advances = null)
    {
        public int Width => Advance + Lean;

        /// <summary>How wide each of some of its characters is.</summary>
        public int[] WidthsOf(int start, int length) => new TextSpan(Run.Text, Widths, Lean, Advances).WidthsOf(start, length);
    }

    // ---------------------------------------------------------------- how texts stand, on the printer unless a painter says otherwise

    /// <summary>The room for texts between two lines at the left and right of cells: on the printer from line to line.</summary>
    protected virtual (double From, double To) Room(double from, double to) => (from, to);

    /// <summary>Where a line between columns stands: on a sheet from right to left as far from the right as it was laid out from the left.</summary>
    protected virtual double Turned(double line) => flow.X(line);

    /// <summary>The lines left and right of cells, of the one before them and the one behind them.</summary>
    (double Left, double Right) Turned(double before, double behind) => flow.FromRight ? (Turned(behind), Turned(before)) : (before, behind);

    (double Left, double Right) Turned((double Before, double Behind) lines) => Turned(lines.Before, lines.Behind);

    /// <summary>How far the lines around a cell reach into the room of its text.</summary>
    protected virtual int Inset => 4;

    /// <summary>What the line before a cell adds to the room of texts that are fitted into it, on a sheet from right to left.</summary>
    protected virtual int Beside => 0;

    /// <summary>The half of the room beside a centred text that stands at its left.</summary>
    protected virtual double Half(double room) => Math.Floor(room / 2);

    /// <summary>How far the lines of a wrapped text may reach into the padding at the right.</summary>
    protected virtual int Slack => 2;

    /// <summary>
    /// Whether a text shrunk to fit takes ever smaller sizes until it does and keeps its padding; the printer takes the
    /// size its width calls for, and that size's padding.
    /// </summary>
    protected virtual bool ShrinksUntilItFits => false;

    /// <summary>The room a text keeps at the left and right: what the lines take and a quarter of its font's widest digit, rounded up.</summary>
    int Padding(Laid own) => Padding(own.Widths);

    /// <summary>Goes on to the text of a cell of a format: where these keep different room at their sides, how far their texts stand to the right for it.</summary>
    protected virtual double Enter(int row, int column) => 0;

    /// <summary>The room a text has across some columns to wrap in, to a fraction of a pixel; null where it goes by whole ones.</summary>
    protected virtual double? Across(int from, int to) => null;

    protected virtual int Padding(FontWidths own) => Inset + (own.DigitWidth + 3) / 4;

    /// <summary>
    /// How far the texts reach that are wider than their cells, from their left to their right end or where they are cut, by the row and the
    /// column of their cells; null where nobody asks.
    /// </summary>
    protected Dictionary<(int Row, int Column), (double Left, double Right)>? reaches;

    /// <summary>The baselines' distances from the bottoms of the page's rows, as far as they are known.</summary>
    readonly Dictionary<int, int> rowGaps = [];

    /// <summary>The texts of the page's cells, each in its cell or over the empty cells it flows into, and those flowing in from beside the page.</summary>
    protected void Texts()
    {
        Rests();
        for (var i = 0; i < rows.Length; i++)
        {
            var row = rows[i];
            if (device.RowHeight(row) == 0)
                continue;
            if (styles.HasCheckBoxes && ShowsEmptyBoxes)
                EmptyBoxes(i);
            if (sheet.Cells.Row(row) is not { Count: > 0 } line)
                continue;
            for (var j = 0; j < columns.Length; j++)
            {
                var column = columns[j];
                if (device.ColumnWidth(column) == 0)
                    continue;
                var merged = Merge(i, j);
                if (merged is { } m && (m.Row != row || m.Column != column || Spreads(m)))
                    continue;
                var from = items.Count;
                Cell(i, column, j, merged);
                Met(from, row, column, beside: false);
            }
            if (Apart)
                continue;
            // The nearest cells left and right of the page that hold something, whose texts may flow into it.
            int left = -1, right = int.MaxValue;
            for (var k = 0; k < line.Count; k++)
            {
                ref readonly var cell = ref line.Cells[k];
                if (cell.Kind == ValueKind.Empty)
                    continue;
                if (cell.Column < columns[0])
                    left = Math.Max(left, cell.Column);
                else if (cell.Column > columns[^1])
                    right = Math.Min(right, cell.Column);
            }
            var before = items.Count;
            if (left >= 0)
                Cell(i, left, -1, null);
            Met(before, row, left, beside: true);
            before = items.Count;
            if (right < int.MaxValue)
                Cell(i, right, -1, null);
            Met(before, row, right, beside: true);
        }
        Spread();
    }

    /// <summary>Takes note of what has been drawn for a cell since: its text, or what of it flows in from beside the page.</summary>
    protected virtual void Met(int from, int row, int column, bool beside)
    {
    }

    /// <summary>
    /// Whether merged cells reach over the page in a file of another program: LibreOffice lays their text out in all of them and
    /// prints on every page what lies there, where Excel takes the page's part of them for the whole.
    /// </summary>
    bool Spreads(RangeRef range) => Exact(device) && (range.Row < rows[0] || range.LastRow > rows[^1] || range.Column < columns[0] || range.LastColumn > columns[^1]);

    /// <summary>The page's parts of the texts of merged cells that reach over it.</summary>
    void Spread()
    {
        if (!Exact(device))
            return;
        for (var i = 0; i < rows.Length; i++)
        {
            for (var j = 0; j < columns.Length; j++)
            {
                if (Merge(i, j) is not { } range || !Spreads(range) || i > 0 && Merge(i - 1, j) == range || j > 0 && Merge(i, j - 1) == range)
                    continue;
                var (count, lastRow, lastColumn) = (items.Count, i, j);
                Cell(i, range.Column, j, range, spread: true);
                if (items.Count == count)
                    continue;
                while (lastRow + 1 < rows.Length && Merge(lastRow + 1, j) == range)
                    lastRow++;
                while (lastColumn + 1 < columns.Length && Merge(i, lastColumn + 1) == range)
                    lastColumn++;
                var (left, right) = Turned(xs[j], xs[lastColumn + 1]);
                var drawn = items.GetRange(count, items.Count - count);
                items.RemoveRange(count, drawn.Count);
                items.Add(new ClipItem(left * Pt, ys[i] * Pt, (right - left) * Pt, (ys[lastRow + 1] - ys[i]) * Pt, drawn));
                Met(count, range.Row, range.Column, beside: false);
            }
        }
    }

    /// <summary>Where a row of the sheet begins on the page, also one above or below it; NaN for one between print titles and the page's rows.</summary>
    double Y(int row)
    {
        if (Array.BinarySearch(rows, row) is >= 0 and var i)
            return ys[i];
        if (row > rows[0] && row < rows[^1])
            return double.NaN;
        double y = row < rows[0] ? ys[0] : ys[rows.Length];
        for (var r = row; r < rows[0]; r++)
            y -= device.RowHeight(r);
        for (var r = rows[^1] + 1; r < row; r++)
            y += device.RowHeight(r);
        return y;
    }

    /// <summary>The page's index of a sheet column, -1 for one not on the page.</summary>
    int PageColumn(int column)
    {
        var j = Array.BinarySearch(columns, column);
        return j >= 0 ? j : -1;
    }

    /// <summary>Where a sheet column begins on the page, also for columns beside it; NaN for one between print titles and the page's columns.</summary>
    double X(int column)
    {
        var j = PageColumn(column);
        if (j >= 0)
            return xs[j];
        // A long text asks for hundreds of the columns beside the page, one after the other.
        return column < columns[0] ? Beginning(column - columns[0]) : column > columns[^1] ? Beginning(columns.Length + column - columns[^1] - 1) : double.NaN;
    }

    /// <summary>The lines before and behind a sheet column; NaN for one between print titles and the page's columns.</summary>
    (double Before, double Behind) Lines(int column)
    {
        var j = PageColumn(column);
        return j >= 0 ? (xs[j], xs[j + 1]) : X(column) is var x ? (x, x + device.ColumnWidth(column)) : default;
    }

    /// <summary>
    /// Whether a text that flows on may flow into the next column, a step away: it ends with the part's columns, and where
    /// print titles end and the page's columns begin, as the columns between them do not print.
    /// </summary>
    bool Open(int next, int step) => (step > 0 ? next <= columns[^1] : next >= columns[0])
        && ((step > 0 ? next < columns[0] : next > columns[^1]) || PageColumn(next) >= 0);

    /// <summary>Whether a cell in row i of the page holds nothing a text could not flow over: no value, no part of merged cells.</summary>
    bool EmptyAt(int i, int column)
    {
        var row = rows[i];
        ref readonly var cell = ref sheet.Cells.Find(row, column);
        if (!Unsafe.IsNullRef(in cell) && cell.Kind != ValueKind.Empty || repeated != null && repeated.ContainsKey((row, column)))
            return false;
        var j = PageColumn(column);
        if (j >= 0)
            return Merge(i, j) == null;
        foreach (var range in sheet.MergedRanges)
        {
            if (range.Contains(row, column))
                return false;
        }
        return true;
    }

    /// <summary>The text of a cell in row i of the page; j is its column's index on the page, -1 for a cell beside the page.</summary>
    /// <param name="spread">Whether i and j are the first of the merged cells on the page, whose text is laid out in all of them.</param>
    void Cell(int i, int column, int j, RangeRef? merged, bool spread = false)
    {
        var row = spread ? merged!.Value.Row : rows[i];
        ref readonly var cell = ref sheet.Cells.Find(row, column);
        RepeatedLabel? repeats = null;
        if (Unsafe.IsNullRef(in cell) || cell.Kind == ValueKind.Empty && !(device.Formulas && cell.HasFormula))
        {
            // The label of a pivot table's item that goes on from the page before shows in the format of the empty cell.
            if (j < 0 || repeated == null || !repeated.TryGetValue((row, column), out var other))
                return;
            repeats = other;
            cell = ref sheet.Cells.Find(other.Row, other.Column);
            if (Unsafe.IsNullRef(in cell) || cell.Kind == ValueKind.Empty)
                return;
        }
        if (Exact(device) && sheet.Workbook.Said!.RoomAt(sheet, row, column).Room.Unprinted)
            return;
        if (j >= 0 && !spread && Value(i, j, merged, cell))
            return;
        var kind = RichShown.Kind(cell, sheet.Workbook.Culture);
        if (j < 0)
        {
            foreach (var spanned in sheet.MergedRanges)
            {
                if (spanned.Contains(row, column))
                    return;
            }
        }
        var (fromRow, fromColumn) = repeats is { } origin ? (origin.Row, origin.Column) : (row, column);
        var text = device.Formulas ? device.Written(fromRow, fromColumn) : device.Text(fromRow, fromColumn);
        if (text.Length == 0)
            return;
        var format = (j >= 0 && columns[j] == column && rows[i] == row ? Format(i, j) : null) ?? Style(row, column);
        // Where a sheet shows its formulas all but entered texts stand in one line at the left of the bottom, whatever their
        // format says, and no text flows out of its cell (measured).
        var alignment = format.Alignment;
        if (device.Formulas && (cell.HasFormula || kind != ValueKind.Text))
            alignment = alignment with { Horizontal = HorizontalAlignment.Left, Vertical = VerticalAlignment.Bottom, WrapText = false, ShrinkToFit = false, TextRotation = 0, Indent = 0 };
        var reading = Reading.Of(text, alignment);
        var guides = alignment.TextRotation == 0 && reading.Plain && kind == ValueKind.Text ? GuidesOf(fromRow, fromColumn, text) : null;
        var font = format.Font;
        var runs = Runs(fromRow, fromColumn, text, font, out var rich);
        // A color the number format names goes before that of the font, and before those of the text's parts, but not before one a
        // conditional format gives (w-draft).
        if (!device.Formulas && sheet.NamedColor(fromRow, fromColumn) is { } named && (device.Conditions.IsEmpty || device.Tables.Apply(row, column, sheet.Style(row, column)).Font.Color == font.Color))
            runs = runs.ConvertAll(r => r with { Font = r.Font with { Color = named } });
        // A text that fills its cell does not wrap, whatever else its format says; in files of other programs one that is only to be spread up and down does not (measured with LibreOffice).
        var wraps = alignment.Horizontal != HorizontalAlignment.Fill && (alignment.WrapText || alignment.Horizontal is HorizontalAlignment.Justify or HorizontalAlignment.Distributed
            || sheet.Workbook.Said == null && alignment.Vertical is VerticalAlignment.Justify or VerticalAlignment.Distributed);
        var alone = !wraps && !device.Formulas && kind == ValueKind.Text && (SheetDevice.BreaksLines(sheet.Workbook, alignment, text)
            // The tabs of a text of several looks reach to their stops, those of others that stand on one line show nothing (measured with LibreOffice).
            || Exact(device) && rich && alignment.TextRotation == 0 && alignment.Horizontal != HorizontalAlignment.Fill && text.Contains('\t'));
        if (!alone && !wraps && Exact(device) && text.Contains('\t'))
            runs = runs.ConvertAll(r => r with { Text = r.Text.Replace("\t", "", StringComparison.Ordinal) });
        wraps |= alone;
        // A line feed in a text that does not wrap shows nothing, but the text is taken for as much wider as the sign for
        // characters its font lacks: aligned right "Hello" and "you" with one between them end that much before the edge (r-align).
        var (feeds, ahead) = (0, -1);
        if (!wraps && text.AsSpan().ContainsAny('\n', '\r'))
        {
            ahead = text.AsSpan().IndexOfAny('\n', '\r');
            foreach (var run in runs)
                feeds += run.Text.AsSpan().CountAny('\n', '\r') is > 0 and var count ? count * Lay(run with { Text = "" }).Widths.Width('\n') : 0;
            runs = runs.ConvertAll(r => r with { Text = r.Text.Replace("\n", "", StringComparison.Ordinal).Replace("\r", "", StringComparison.Ordinal) });
        }
        var laid = runs.Count == 1 && MissingGlyphs.None(text) ? [Lay(runs[0])] : LayAll(runs);
        onDark = sheet.Workbook.Said != null && format.Fill is { Gradient: null, Pattern: FillPattern.Solid } fill && Docx.Layout.ParagraphLayout.DarkAsOpenDocument(Color(fill.Foreground, Ink));
        if (onDark && (rich || alignment.TextRotation == 255 || alignment.Horizontal == HorizontalAlignment.Distributed || SeveralScripts(text)))
            laid = Whitened(laid);
        // Logical values and errors stand in the middle, in files of other programs at the side of numbers (measured with LibreOffice).
        var aligned = sheet.Workbook.Said != null && kind is (ValueKind.Logical or ValueKind.Error) ? ValueKind.Number : kind;
        var horizontal = alignment.Horizontal;
        if (horizontal == HorizontalAlignment.General)
            horizontal = aligned switch
            {
                ValueKind.Number => HorizontalAlignment.Right,
                ValueKind.Logical or ValueKind.Error => HorizontalAlignment.Center,
                // In files of other programs the direction a cell says goes before that of its first letter (measured with LibreOffice).
                _ when sheet.Workbook.Said != null && alignment.ReadingOrder != 0 => alignment.ReadingOrder == 2 ? HorizontalAlignment.Right : HorizontalAlignment.Left,
                // From right to left the caption of a pivot table's field stands at the side the sheet begins at (c-drill turned round).
                _ => reading.RightLetter || flow.FromRight && format.PivotButton ? HorizontalAlignment.Right : HorizontalAlignment.Left,
            };
        // The signs of a number its column is too narrow for take its whole width, whatever its indent, and stand in the
        // middle, however it is aligned (r-align); in files of other programs they are three, aligned as the number would be.
        var signs = sheet.Workbook.Said == null && kind == ValueKind.Number && text.AsSpan().TrimStart('#').IsEmpty;
        if (signs)
            horizontal = HorizontalAlignment.Center;
        // The cell's room: its column, or the columns and rows it is merged across, as far as they are on the page.
        var (before, behind) = Lines(column);
        var (rowTop, rowBottom, final) = (ys[i], ys[i + 1], column);
        if (double.IsNaN(before))
            return;
        if (spread)
        {
            (behind, rowTop, rowBottom, final) = (Lines(merged!.Value.LastColumn).Behind, Y(row), Y(merged.Value.LastRow + 1), merged.Value.LastColumn);
            if (double.IsNaN(behind) || double.IsNaN(rowTop) || double.IsNaN(rowBottom))
                return;
        }
        else if (merged is { } range && j >= 0)
        {
            var (lastColumn, lastRow) = (j, i);
            while (lastColumn + 1 < columns.Length && Merge(i, lastColumn + 1) == range)
                lastColumn++;
            while (lastRow + 1 < rows.Length && Merge(lastRow + 1, j) == range)
                lastRow++;
            (behind, rowBottom, final) = (xs[lastColumn + 1], ys[lastRow + 1], columns[lastColumn]);
        }
        var last = horizontal == HorizontalAlignment.CenterContinuous && merged == null ? Selected(i, column, before, laid.Sum(l => l.Width), ref behind) : column;
        var (cellLeft, cellRight) = Turned(before, behind);
        (cellLeft, cellRight) = Room(cellLeft, cellRight);
        (rowTop, rowBottom) = Room(rowTop, rowBottom);
        if (alignment.TextRotation is > 0 and <= 180 && sheet.Workbook.Said is { } said)
        {
            if (j >= 0 || Math.Abs(alignment.Degrees) != 90)
                Turned(laid, reading, wraps && !alone, aligned == ValueKind.Number, alignment, said.RoomAt(sheet, row, column).Room, cellLeft, cellRight, rowTop, rowBottom, Reach);
            return;
        }
        if (Enter(row, column) is not 0 and var aside)
            (cellLeft, cellRight) = (cellLeft + aside, cellRight + aside);
        // The padding goes by the cell's own font as it prints (a superscript's smaller one).
        var own = Lay(new RichTextRun("", font));
        var padding = Padding(own);
        var label = repeats is not { } again ? device.Labels.Find(row, column)
            : again.Inset && device.Labels.Find(again.Row, again.Column) is { } first ? first with { Button = false } : null;
        // From right to left the number of a pivot table's label is too wide without room for its button, too.
        if (label != null && flow.FromRight && merged == null && horizontal == HorizontalAlignment.Right && kind == ValueKind.Number && laid.Sum(l => l.Width) > cellRight - cellLeft - 2 * padding - ButtonBeside(padding).Room)
            (signs, horizontal, label) = (true, HorizontalAlignment.Center, null);
        // On paper there are as many signs as the printer's font leaves room for.
        if (signs && (device.OnPaper || !text.AsSpan().TrimStart('#').IsEmpty))
            laid = [Lay(new RichTextRun(new string('#', Math.Clamp(((int)(cellRight - cellLeft) - 2 * padding - own.Lean) / Math.Max(1, own.Widths.Width('#')), 1, 255)), font))];
        var indent = alignment.Indent > 0 && (wraps || !signs) ? alignment.Indent * device.IndentStep : 0;
        // A pivot table's label keeps room for the button before it. In merged cells the button stands at the left, and
        // the text in what is left of them; else a text that is centred or at the right stays, and the button beside it. From
        // right to left all of that is turned round but the steps of a label at the left, plain indents (c-drill).
        var shift = 0;
        if (label != null && horizontal is not (HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous) && horizontal == HorizontalAlignment.Right == flow.FromRight)
            indent = ButtonBeside(padding).Indent(label.Value, indent);
        else if (label != null && merged != null)
            shift = ButtonBeside(padding).Room;
        else if (label is { Steps: >= 0 and var steps } && flow.FromRight && horizontal is not (HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous))
            indent = steps * device.IndentStep;
        // The icon of a data type takes the side of its cell the sheet begins at, and the text stands a padding beside it. A formula
        // that is shown has no icon but that padding too, twice then (v-formulas: 5 pixels from the line at 100 percent instead of 3).
        var written = device.Formulas && cell.HasFormula;
        var icon = !written && HasIcon(cell, format) ? IconSize(font) : 0;
        var beyond = (icon > 0 || written && HasIcon(cell, null)) && alignment.Horizontal != HorizontalAlignment.Fill ? padding - Inset : 0;
        if (icon > 0 && j >= 0 && !bare)
            TypeIcon(i, format, cellLeft, rowTop, cellRight, rowBottom, merged != null);
        var (iconLeft, iconRight) = flow.FromRight ? (0, icon) : (icon, 0);
        var vertical = alignment.Vertical;
        // Turned and stacked ones that fill their cell stand at its bottom where others are spread up and down (r-turned), slanted ones that fall at its top.
        if (alignment.TextRotation != 0 && alignment.Horizontal == HorizontalAlignment.Fill && vertical is VerticalAlignment.Justify or VerticalAlignment.Distributed)
            vertical = alignment.TextRotation is > 90 and < 180 ? VerticalAlignment.Top : VerticalAlignment.Bottom;
        if (alignment.TextRotation == 255)
        {
            // Stacked: a character a line, centred unless aligned otherwise.
            var exact = Exact(device);
            var stacked = new List<Laid>();
            foreach (var piece in laid)
            {
                var chars = piece.Run.Text;
                for (var k = 0; k < chars.Length; k++)
                {
                    var length = char.IsHighSurrogate(chars[k]) && k + 1 < chars.Length ? 2 : 1;
                    if (exact && chars[k] is '\n' or '\r')
                        continue;
                    stacked.Add(Lay(piece.Run with { Text = chars.Substring(k, length) }, piece.Pixels, piece.Family));
                    k += length - 1;
                }
            }
            if (stacked.Count > 0 && j >= 0 && exact)
                Column(stacked, wraps ? HorizontalAlignment.Left : horizontal, vertical, sheet.Workbook.Said!.RoomAt(sheet, row, column).Room, cellLeft, cellRight, rowTop, rowBottom);
            else if (stacked.Count > 0 && j >= 0)
                Stacked(stacked, wraps, alignment.Horizontal == HorizontalAlignment.General ? HorizontalAlignment.Center : Across(horizontal), vertical,
                    cellLeft, cellRight, rowTop, rowBottom, padding, alignment.Indent * device.TurnedIndentStep, ahead, merged != null);
            return;
        }
        if (alignment.TextRotation is > 0 and <= 180)
        {
            // Turned errors and logical values stand in the middle, too (w-errors).
            var middle = aligned is ValueKind.Logical or ValueKind.Error ? HorizontalAlignment.Center : HorizontalAlignment.General;
            if (j >= 0 || Math.Abs(alignment.Degrees) != 90)
                Rotated(laid, reading, wraps, aligned == ValueKind.Number, alignment with { Vertical = vertical, Horizontal = alignment.Horizontal == HorizontalAlignment.General ? middle : alignment.Horizontal }, cellLeft, cellRight, rowTop, rowBottom, padding, feeds, ahead, merged != null, SlantOf(i, j) != null, Reach);
            return;
        }
        // At the bottom of its cell a text keeps off a wide line below the row, one of more lines in a cell of its own twice as far (e-marks).
        var foot = vertical == VerticalAlignment.Bottom ? Foot(row) : 0;
        if (alignment.TextRotation == 0 && wraps)
        {
            if (j < 0 && (!alone || alignment.ShrinkToFit || merged != null))
                return;
            // Before the icon of a data type, at its right, lines at the right end two more paddings from it, and ones centred
            // across cells stand half an icon further off (v-turned at four zooms).
            var side = Lying(kind, cell.HasFormula || icon > 0, alignment, horizontal);
            if (alone && alignment.ShrinkToFit)
            {
                // The lines of a cell are shrunk together until the widest fits.
                static int Widest(List<Laid> laid) => TextLines.Break(laid.ConvertAll(l => new TextSpan(l.Run.Text, l.Widths, l.Lean, l.Advances)), int.MaxValue).Max(l => l.Width);
                var (across, widest) = (Math.Max(1, (int)(cellRight - cellLeft) - 2 * padding), Widest(laid));
                if (widest > across)
                    laid = laid.ConvertAll(l => Lay(l.Run with { Font = l.Run.Font with { Size = l.Run.Font.Size * across / widest } }, other: l.Family));
            }
            var back = iconRight == 0 ? 0 : side == HorizontalAlignment.Right ? 2 * (padding - Inset) : side == HorizontalAlignment.CenterContinuous ? icon / 2 : 0;
            Wrapped(laid, reading, side, vertical, cellLeft + iconLeft, cellRight - iconRight, rowTop, rowBottom, padding, indent, label: label, shift: shift, shared: RowGap(i), merged: merged != null, guides: guides, foot: merged == null ? 2 * foot : foot, back: back, alone: alone,
                across: Across(column, final),
                flowing: alone && merged == null && !alignment.ShrinkToFit ? Flowing : null,
                paragraphs: !alone && vertical == VerticalAlignment.Bottom && sheet.Workbook.Said is { } file && !file.RoomAt(sheet, row, column).Room.AtBottom);
            return;
        }
        var width = laid.Sum(l => l.Width);
        // On a sheet from right to left a text that fills its cell or is shrunk into it has a pixel more, that of the line
        // before it.
        var free = (int)(cellRight - cellLeft) - icon - 2 * padding + Beside;
        // Filling, the text repeats as often as it fits within the padding (c-halign's fourth row), at the right where it
        // reads from right to left; from right to left one that fits only once stands at the right, whatever it reads. An
        // indent counts once for the cell and once for each of the texts, and moves them only from the side the sheet
        // begins at (r-align: seven i of 3 pixels in 94 with an indent of 9, three with one of 18). On paper there is room
        // for it over the lines too. Beside a data type's icon there is that of the thin line the icon is larger by (v-straight).
        var filling = horizontal == HorizontalAlignment.Fill;
        if (filling && width > 0)
        {
            var times = Math.Max(1, (free + 2 * Inset + Slack - indent + (icon > 0 && !flow.FromRight ? icon - device.FontPixels(font.Size) : 0)) / (width + indent));
            // Letters that join do so from one of them to the next.
            if (laid is [{ Advances: not null, Lean: 0 } joined])
                laid = [Lay(joined.Run with { Text = string.Concat(Enumerable.Repeat(joined.Run.Text, times)) }, joined.Pixels, joined.Family)];
            else
                laid = [.. Enumerable.Repeat(laid, times).SelectMany(l => l)];
            width = laid.Sum(l => l.Width);
            if (times == 1 ? flow.FromRight : reading.FromRight)
                horizontal = HorizontalAlignment.Right;
            if (times > 1 && reading.FromRight != flow.FromRight)
                indent = 0;
        }
        // Shrunk to fit, the text takes a smaller size that fits within the padding, and the padding of that size
        // (c-wrap's A3 and B3); one that fills its cell is not shrunk (v-straight).
        if (alignment.ShrinkToFit && width > free && !filling)
        {
            var (room, full) = (free - Slack, width);
            var whole = laid;
            for (var less = 0; ; less++)
            {
                laid = [.. whole.Select(l => Lay(l.Run, Math.Max(1, (int)((long)l.Pixels * room / full) - less), l.Family, l.Lean > 0))];
                width = laid.Sum(l => l.Width);
                if (!ShrinksUntilItFits || width <= room || laid.All(l => l.Pixels == 1))
                    break;
            }
            if (!ShrinksUntilItFits)
                padding = Padding(Lay(own.Run, Math.Max(1, (int)((long)own.Pixels * room / full))));
        }
        width += feeds;
        var (leaning, off) = Leaning(laid);
        var placed = width - leaning;
        // An indent moves a centred text to the left (c-halign), one centred across a selection half as far; from right to
        // left it is laid out from the other side (r-align).
        var (within, moved) = horizontal == HorizontalAlignment.CenterContinuous ? (indent, 0) : (0, indent);
        // Centred across cells a text goes under a data type's icon, but in merged ones if it has no indent.
        var among = horizontal == HorizontalAlignment.Center || horizontal == HorizontalAlignment.CenterContinuous && merged != null && indent == 0 ? icon : 0;
        double x = horizontal switch
        {
            HorizontalAlignment.Right => cellRight - padding - placed - indent + (flow.FromRight ? -iconRight - beyond : off),
            HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous when flow.FromRight => cellRight - shift - among - Half(cellRight - cellLeft - shift - among - placed - within) - Inset - placed + moved + off / 2,
            HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous => cellLeft + shift + among + Half(cellRight - cellLeft - shift - among - placed - within) + Inset - moved + off / 2,
            // An icon of an icon set stands before a text at the left (f-icons' I3). From right to left a data type's text at
            // the left begins at the cell's very edge, as if the padding between it and the icon were taken there, and texts
            // that fill the cell begin as far from it as beside an icon at the left, and run over the one at the right (v-turned).
            _ => cellLeft + padding + indent + (j >= 0 && icons[i, j] != null ? IconSize(font) : 0) + (!flow.FromRight ? iconLeft + beyond : filling ? off + icon : off - beyond),
        };
        // In a window from right to left the indent of a text aligned generally moves it to the left once more: one at the
        // left stands as without it, one at the right twice as far from it (r-align; not on paper).
        if (flow.FromRight && !device.OnPaper && alignment.Horizontal == HorizontalAlignment.General && label == null)
            x -= indent;
        // A label its cell has no room for beside the button is cut where it begins (c-pivots).
        var beside = 0;
        if (label is { } tight && flow.FromRight && merged == null && horizontal == HorizontalAlignment.Left)
        {
            var button = ButtonBeside(padding);
            beside = button.Indent(tight, indent) - button.Before - indent;
            x = Math.Min(x, cellRight - padding - beside - placed);
        }
        // A text too wide for its cell flows over the empty cells beside it, over their gridlines and borders too; beside the
        // icon of a data type it is cut where a text would begin there.
        var (clipLeft, clipRight) = icon == 0 ? (cellLeft, cellRight) : flow.FromRight ? (cellLeft, cellRight - icon - padding + Inset) : (cellLeft + icon + padding - Inset, cellRight);
        // Where Excel takes the text for no wider than its cell, it does not cut what reaches out of it, or over the icon.
        if ((flow.FromRight || icon > 0) && placed + indent + beside <= free)
            (clipLeft, clipRight) = (Math.Min(clipLeft, x), Math.Max(clipRight, x + width));
        else if (kind == ValueKind.Text && merged == null && !device.Formulas && !alignment.ShrinkToFit && alignment.TextRotation == 0 && (device.OnPaper || !format.PivotButton)
            && (horizontal == HorizontalAlignment.CenterContinuous || horizontal is HorizontalAlignment.Left or HorizontalAlignment.Right or HorizontalAlignment.Center
                && (icon == 0 || horizontal == (flow.FromRight ? HorizontalAlignment.Right : HorizontalAlignment.Left))))
        {
            // A text centred across cells flows on from the last of them, at the side of an icon over that (v-straight).
            (clipLeft, clipRight) = Flowing(x, x + width, clipLeft, clipRight);
        }
        // How far a text that begins and ends there shows, over the empty cells beside its own.
        (double Left, double Right) Flowing(double from, double to, double left, double right)
        {
            var (leftmost, rightmost) = flow.FromRight ? (last, column) : (column, last);
            if (to > cellRight - padding && horizontal != HorizontalAlignment.Right)
            {
                for (var (c, step) = (rightmost, flow.Step); Open(c + step, step) && EmptyAt(i, c + step) && to > right - padding; c += step)
                    right = Turned(Entered(c, step)).Right;
            }
            if (from < cellLeft + padding && horizontal != HorizontalAlignment.Left)
            {
                for (var (c, step) = (leftmost, -flow.Step); Open(c + step, step) && EmptyAt(i, c + step) && from < left + padding; c += step)
                    left = Turned(Entered(c, step)).Left;
            }
            return (left, right);
        }
        // Slanted lines lie over the cells beside theirs, whatever those hold, as far as the part's columns go (r-turned).
        (double Left, double Right) Reach(double from, double to)
        {
            var (left, right) = (cellLeft, cellRight);
            if (merged != null)
                return (left, right);
            for (var (c, step) = (column, flow.Step); Open(c + step, step) && to > right; c += step)
                right = Turned(Entered(c, step)).Right;
            for (var (c, step) = (column, -flow.Step); Open(c + step, step) && from < left; c += step)
                left = Turned(Entered(c, step)).Left;
            var (first, last) = Turned(xs[0], xs[columns.Length]);
            return (Math.Max(left, first), Math.Min(right, last));
        }
        // The lines of the column a text flows into from another a step away, their edge no longer drawn.
        (double Before, double Behind) Entered(int from, int step)
        {
            if (PageColumn(Math.Max(from, from + step)) is var edge and > 0 && PageColumn(Math.Min(from, from + step)) >= 0)
                Cross(i, edge);
            return Lines(from + step);
        }
        var (partLeft, partRight) = Turned(xs[0], xs[columns.Length]);
        (clipLeft, clipRight) = (Math.Max(clipLeft, partLeft), Math.Min(clipRight, partRight));
        if (clipRight <= clipLeft)
            return;
        if (reaches != null && (x < cellLeft || x + width > cellRight))
            reaches[(row, column)] = (Math.Max(clipLeft, Math.Min(cellLeft, x)), Math.Min(clipRight, Math.Max(cellRight, x + width)));
        // A text in runs stands as a line of one that wraps does. In merged cells the baseline is that of the first row, but
        // no lower than the text's own font has it.
        var line = rich || guides != null ? device.LineOf(laid.Select(l => l.Run.Font)) : default;
        var baseline = rich || guides != null ? Baselines([(line.Height + (guides?.Height ?? 0), line.Below, line.Last)], vertical, rowTop, rowBottom, RowGap(i), merged != null, foot)[0]
            : vertical switch
            {
                VerticalAlignment.Top => rowTop + Above(font),
                VerticalAlignment.Center => Middle(font, rowTop, rowBottom, merged != null),
                _ => rowBottom - foot - BottomGap(i, font, merged != null),
            };
        var drawn = new List<SceneItem>();
        Button(label, font, padding, shift > 0 ? cellLeft + padding + shift : x, shift > 0 ? cellRight - padding - shift : x + width, baseline, drawn);
        seen = (clipLeft, clipRight);
        Draw(laid, reading, x, baseline, kind == ValueKind.Text ? (cellLeft + padding, cellRight - AccountingEnd(padding)) : null, drawn);
        seen = null;
        if (guides != null)
            Over(guides, Characters(laid, text, x), baseline - line.Height + line.Below - guides.Below, drawn);
        items.Add(new ClipItem(clipLeft * Pt, rowTop * Pt, (clipRight - clipLeft) * Pt, (rowBottom - rowTop) * Pt, drawn));
    }

    /// <summary>
    /// The last of the cells a text centred across the selection takes: the empty ones behind its own that are centred so
    /// too, also those before and behind the page (v-straight), as far as the text would not begin behind the page.
    /// </summary>
    int Selected(int i, int column, double before, int width, ref double behind)
    {
        var last = column;
        for (var enough = 2 * xs[columns.Length] - before + width; last < Grid.Columns - 1 && behind <= enough && EmptyAt(i, last + 1); last++)
        {
            var k = PageColumn(last + 1);
            var hidden = k < 0 && last + 1 > columns[0] && last + 1 < columns[^1];
            if (hidden || ((k >= 0 ? Format(i, k) : null) ?? Style(rows[i], last + 1)).Alignment.Horizontal != HorizontalAlignment.CenterContinuous)
                break;
            if (k > 0 && columns[k - 1] == last)
                Cross(i, k);
            behind = k >= 0 ? xs[k + 1] : behind + device.ColumnWidth(last + 1);
        }
        return last;
    }

    /// <summary>Draws the runs of a text in one line from a point on.</summary>
    void Draw(List<Laid> laid, Reading reading, double x, double baseline, (double From, double To)? across, List<SceneItem> drawn)
    {
        if (!reading.Plain)
        {
            Draw(Parts(laid.ConvertAll(l => (l, 0, l.Run.Text.Length)), reading.FromRight), x, baseline, across, drawn);
            return;
        }
        foreach (var piece in laid)
        {
            Draw(piece, piece.Run.Text, x, baseline, across, drawn);
            x += piece.Width;
        }
    }

    /// <summary>
    /// What the slanted runs before others make a text in several runs wider than Excel takes it for, and how far that
    /// moves it (rich): Excel measures such a text without their leans, looks how many of its characters fit into so much
    /// and puts the text as far on as the others and those leans leave: at the right the whole of it, "Slanted" and
    /// " plain" the width of the last n less the lean, so that the text reaches out of its cell; in the middle half of it,
    /// rounded down. On a sheet from right to left the same comes to a text at the left. Excel begins with it when the
    /// first such sheet is shown and then does it to every sheet until it is closed; here only those sheets have it.
    /// </summary>
    (int Leaning, int Off) Leaning(List<Laid> laid)
    {
        if (laid.Count == 1 || !flow.FromRight)
            return default;
        var last = laid.FindLastIndex(l => l.Run.Text.Length > 0);
        var leaning = 0;
        for (var k = 0; k < last; k++)
            leaning += laid[k].Run.Text.Length > 0 ? laid[k].Lean : 0;
        var lost = 0;
        for (var k = last; k >= 0 && lost < leaning; k--)
        {
            var (text, widths) = (laid[k].Run.Text, laid[k].Widths);
            for (var end = text.Length; end > 0 && lost < leaning;)
            {
                var length = char.IsLowSurrogate(text[end - 1]) && end > 1 ? 2 : 1;
                lost += widths.Width(text.AsSpan(end - length, length));
                end -= length;
            }
        }
        return (leaning, Math.Max(0, lost - leaning));
    }

    /// <summary>The side an upright text aligned to one stands at: on a sheet from right to left, unlike a text lying as usual, at the other.</summary>
    HorizontalAlignment Across(HorizontalAlignment side) => !flow.FromRight ? side
        : side switch { HorizontalAlignment.Left => HorizontalAlignment.Right, HorizontalAlignment.Right => HorizontalAlignment.Left, _ => side };

    /// <summary>The button of a pivot table's label before its text, on a sheet from right to left behind it, in the middle of a line of the text's font.</summary>
    void Button(PivotLabel? label, CellFont font, int padding, double x, double end, double baseline, List<SceneItem> drawn)
    {
        if (label is not { Button: true } shown || device.OnPaper && !shown.Printed)
            return;
        var button = ButtonBeside(padding);
        PivotButton(flow.FromRight ? end + button.After + 1 : x - button.After - button.Size, ButtonTop(font, baseline, button.Size), button.Size, shown.Closed, drawn);
    }

    PivotButton ButtonBeside(int padding) => device.OnPaper ? device.PivotButton : device.PivotButton.Beside(padding);

    /// <summary>Where a button begins that stands in the middle of a line of a font.</summary>
    double ButtonTop(CellFont font, double baseline, int size)
    {
        // The half pixel left goes below the button where the sheet is drawn at most at its own size, else above it.
        var room = LineHeight(font) - size;
        return baseline + Gap(font) - LineHeight(font) + (device.OnPaper ? Math.Floor(room / 2.0) : device.Percent <= 100 ? 1 + Math.Floor(room / 2.0) : 1 + Math.Ceiling(room / 2.0));
    }

    /// <summary>Draws the button that opens or closes an item of a pivot table: on paper a gray square in a frame of a pixel with a black sign.</summary>
    protected virtual void PivotButton(double x, double y, int size, bool closed, List<SceneItem> drawn)
    {
        Framed(x, y, size, closed, Ink, Ink, Ink, new(0.89, 0.89, 0.89), new(0.89, 0.89, 0.89), drawn);
    }

    /// <summary>
    /// A square with a minus or a plus in it, its frame a pixel wide without corners, darker at the right and bottom; the
    /// sign keeps an eighth of the room inside from the frame.
    /// </summary>
    protected void Framed(double x, double y, int size, bool plus, RgbColor light, RgbColor dark, RgbColor sign, RgbColor from, RgbColor to, List<SceneItem> drawn)
    {
        void Put(double left, double top, double width, double height, RgbColor color) =>
            drawn.Add(new RectItem(left * Pt, top * Pt, width * Pt, height * Pt, color));
        var inner = size - 2;
        if (from == to)
            Put(x + 1, y + 1, inner, inner, from);
        else
        {
            for (var i = 0; i < inner; i++)
            {
                var share = inner > 1 ? i / (inner - 1.0) : 0;
                Put(x + 1, y + 1 + i, inner, 1, new(from.R + (to.R - from.R) * share, from.G + (to.G - from.G) * share, from.B + (to.B - from.B) * share));
            }
        }
        Put(x + 1, y, inner, 1, light);
        Put(x, y + 1, 1, inner, light);
        Put(x + size - 1, y + 1, 1, inner, dark);
        Put(x + 1, y + size - 1, inner, 1, dark);
        var room = Math.Max(1, (int)Math.Round(inner / 8.0));
        Put(x + 1 + room, y + size / 2, inner - 2 * room, 1, sign);
        if (plus)
            Put(x + size / 2, y + 1 + room, 1, inner - 2 * room, sign);
    }

    /// <summary>A text that wraps in its cell (c-wrap, c-valign): broken into lines and placed line by line.</summary>
    /// <param name="flowing">Gives how far lines that begin and end there show beyond their cell, whose edges it is given; null for lines cut there.</param>
    void Wrapped(List<Laid> laid, Reading reading, HorizontalAlignment horizontal, VerticalAlignment vertical, double cellLeft, double cellRight,
        double rowTop, double rowBottom, int padding, int indent, PivotLabel? label = null, int shift = 0, int? shared = null, bool merged = false, Guides? guides = null, int foot = 0, int back = 0, bool alone = false, bool paragraphs = false, double? across = null, Func<double, double, double, double, (double Left, double Right)>? flowing = null)
    {
        // Lines that are centred or reach from side to side keep their indent at both of them (r-align).
        var behind = Fitting.BothSides(horizontal) ? indent : 0;
        var room = (int)(cellRight - cellLeft) - 2 * padding - indent - behind - shift;
        // On a sheet from right to left the spaces a line breaks after take their room at its end (c-wrap and c-valign turned
        // round), and so they do on any where a text does not simply go from left to right (orderwrap).
        var whole = flow.FromRight || !reading.Plain;
        var spans = laid.ConvertAll(l => new TextSpan(l.Run.Text, l.Widths, l.Lean, l.Advances));
        var stops = Printing.SaidSizes.Stops / Pt * device.Percent / 100;
        var lines = across is { } exact && !alone ? TextLines.Break(spans, exact - indent - behind - shift, stops)
            : alone && Exact(device) && spans.Exists(s => s.Text.Contains('\t')) ? TextLines.Break(spans, double.MaxValue, stops) : TextLines.Break(spans, alone ? int.MaxValue : whole ? room + Slack : room, whole);
        if (lines.Count == 0)
            return;
        if (onDark && lines.Count > 1)
            laid = Whitened(laid);
        // Each line is as high as its own runs make it, those of a text in one font a default row of it.
        var font = laid[0].Run.Font;
        var one = laid.Count == 1 ? device.LineOf([font]) : default;
        var heights = lines.Select((_, k) => laid.Count == 1 ? one : device.LineOf(TextLines.Runs(lines, k).Select(r => laid[r].Run.Font))).ToList();
        var baselines = Baselines(guides == null ? heights : heights.ConvertAll(h => (h.Height + guides.Height, h.Below, h.Last)), vertical, rowTop, rowBottom, shared, merged, foot,
            paragraphs ? lines : null);
        // Within the padding at the left and what is left of it at the right, from right to left the other way round.
        var inner = (int)(cellRight - cellLeft) - 2 * padding + Slack;
        var first = cellLeft + padding - (flow.FromRight ? Slack : 0);
        // The widest line stands in the middle of the cell, a half pixel left going to its right, and the others in the
        // middle of that one, where it goes to their left ("Wolfgang", "Amadeus" and "Mozart", 59, 58 and 43 pixels wide in 89,
        // begin at 15, 16 and 23; v-straight).
        int Wide(TextLine line) => line.Width + (whole ? line.After : Exact(device) ? Blanks(line) : 0);
        // In files of other programs the blanks a text ends with count where they all have room; where not, and behind the other lines, those at the
        // right count but for the last one, and those in the middle do not, there in no line of several (measured with LibreOffice).
        int Blanks(TextLine line)
        {
            if (line.After <= 0 || horizontal is not (HorizontalAlignment.Right or HorizontalAlignment.Center))
                return 0;
            if (line.Last && (horizontal == HorizontalAlignment.Right || lines.Count == 1 && laid.Count == 1) && (alone || line.Width + line.After <= (across ?? room)))
                return line.After;
            return horizontal == HorizontalAlignment.Right && line.Pieces is [.., var end] ? line.After - laid[end.Run].Widths.Width(' ') : 0;
        }
        var widest = lines.Max(Wide);
        double Middle(int width, int more = 0) => Math.Floor((inner - shift - widest + more) / 2.0) + Math.Ceiling((widest - width) / 2.0);
        var drawn = new List<SceneItem>();
        var (from, to) = (double.MaxValue, double.MinValue);
        for (var k = 0; k < lines.Count; k++)
        {
            var line = lines[k];
            var width = Wide(line);
            var baseline = baselines[k];
            var (stretch, letters, side) = Along(horizontal, line, k == lines.Count - 1, laid, reading);
            double x = side switch
            {
                _ when stretch => first + indent,
                HorizontalAlignment.Right => first + inner - width - indent,
                // Beside lines stretched over the room, the half pixel left goes to the left of these (r-align).
                HorizontalAlignment.Distributed => first + Math.Ceiling((inner - width) / 2.0),
                HorizontalAlignment.Center => first + (flow.FromRight ? 0 : shift) + Middle(width),
                // Across a selection a line stands as one in a cell does that does not wrap.
                HorizontalAlignment.CenterContinuous => first + (flow.FromRight ? 0 : shift) + Middle(width, device.OnPaper ? 5 * flow.Step : 0),
                // Justified or distributed, a line from right to left begins with its last word, the spaces after that beyond the edge.
                _ => first + indent - (horizontal is HorizontalAlignment.Justify or HorizontalAlignment.Distributed && reading is { Mixed: true, FromRight: true } ? line.After : 0),
            } - back;
            (from, to) = (Math.Min(from, x), Math.Max(to, x + width));
            if (k == 0)
            {
                // In the middle of several rows the button stands a pixel lower beside its text than elsewhere (c-drill's merged labels).
                var lower = vertical == VerticalAlignment.Center && rowBottom - rowTop > 1.5 * LineHeight(font) && !device.OnPaper && device.Percent >= 100 ? 1 : 0;
                Button(label, font, padding, shift > 0 ? cellLeft + padding + shift : x, shift > 0 ? cellRight - padding - shift : x + width, baseline + lower, drawn);
            }
            Draw(line, laid, reading, x, width, inner - indent - behind, stretch, letters, baseline, drawn);
            if (guides != null)
                Over(guides, Characters(line, laid, x, width, inner - indent - behind, stretch), baseline - heights[k].Height + heights[k].Below - guides.Below, drawn);
        }
        var (left, right) = (cellLeft, cellRight);
        if (flowing != null)
        {
            var part = Turned(xs[0], xs[columns.Length]);
            (left, right) = flowing(from, to, left, right);
            (left, right) = (Math.Max(left, part.Left), Math.Min(right, part.Right));
        }
        if (right > left)
            items.Add(new ClipItem(left * Pt, rowTop * Pt, (right - left) * Pt, (rowBottom - rowTop) * Pt, drawn));
    }

    /// <summary>
    /// The side a cell that wraps has its text at. From right to left it is the other one than it is aligned to for numbers
    /// in cells that wrap and for everything else in cells whose vertical alignment alone breaks lines; aligned generally,
    /// numbers stay at the right, and a formula's text is at the other side in either (r-align).
    /// </summary>
    HorizontalAlignment Lying(ValueKind kind, bool formula, CellAlignment alignment, HorizontalAlignment side) =>
        flow.FromRight && alignment.Horizontal switch
        {
            HorizontalAlignment.General => kind == ValueKind.Text && (formula || !alignment.WrapText),
            HorizontalAlignment.Left or HorizontalAlignment.Right => kind == ValueKind.Number == alignment.WrapText,
            _ => false,
        } ? Across(side) : side;

    /// <summary>
    /// What an alignment does to a line of a text that wraps: whether it is stretched over the room, whether its letters
    /// are and not only its spaces, and the side it stands at else. A distributed text with letters from right to left
    /// leaves its last line as it is, as a justified one does; both stretch the lines that end with a line feed (r-order).
    /// On paper Excel stretches no line of such a text: all but the last stand at the left as they are (r-align).
    /// </summary>
    (bool Stretch, bool Letters, HorizontalAlignment Side) Along(HorizontalAlignment alignment, TextLine line, bool final, List<Laid> laid, Reading reading)
    {
        if (alignment is not (HorizontalAlignment.Justify or HorizontalAlignment.Distributed))
            return (false, false, alignment);
        // From right to left the space at the end of a line of one word is stretched too, and the word stands at the left (v-turned).
        if (!reading.Mixed)
            return ((line.Spaces > 0 || flow.FromRight && line.After > 0) && (alignment == HorizontalAlignment.Distributed || !line.Last), false, alignment);
        var letters = alignment == HorizontalAlignment.Distributed && !final
            && (reading.RightLetter || ReadingOrder.First(string.Concat(line.Pieces.Select(p => laid[p.Run].Run.Text.Substring(p.Start, p.Length))), true));
        return (!final && !device.OnPaper && (letters || line.Spaces > 0), letters, final && reading.RightFirst ? HorizontalAlignment.Right : HorizontalAlignment.Left);
    }

    /// <summary>
    /// Draws a line of a text that wraps from a point on, so wide with the space at its end where that takes room, or
    /// stretched over the room there is: what is left of that is shared by the spaces between words (<see cref="Share"/>);
    /// the space that takes room at a line's end has its share too.
    /// </summary>
    void Draw(TextLine line, List<Laid> laid, Reading reading, double x, int width, double room, bool stretch, bool letters, double baseline, List<SceneItem> drawn)
    {
        if (!reading.Plain && (reading.Mixed || !stretch))
        {
            Ordered(line, laid, reading, x, room, stretch, letters, baseline, drawn);
            return;
        }
        var extra = stretch ? Math.Max(0, (int)room - width) : 0;
        var shares = line.Spaces + (width > line.Width ? 1 : 0);
        var spaces = 0;
        foreach (var piece in line.Pieces)
        {
            var run = laid[piece.Run];
            var text = run.Run.Text.Substring(piece.Start, piece.Length);
            if (!stretch)
            {
                Draw(run, text, x + piece.X, baseline, null, drawn);
                continue;
            }
            // Word by word, each space moving what follows on by its share.
            var start = 0;
            var offset = piece.X;
            for (var c = 0; c <= text.Length; c++)
            {
                if (c < text.Length && text[c] != ' ')
                    continue;
                if (c > start)
                    Draw(run, text[start..c], x + offset + Share(spaces, shares, extra), baseline, null, drawn);
                if (c < text.Length)
                {
                    offset += run.Widths.Width(text.AsSpan(start, c - start + 1));
                    spaces++;
                }
                start = c + 1;
            }
        }
    }

    /// <summary>
    /// The baselines of the lines of a text that wraps, of how high each is and how much of it lies below its baseline
    /// (lines, gaps, over): from the top one below the other; in the middle the lines that find room in the cell, the last
    /// of them perhaps in part, half of what is left above them; at the bottom those with the last as much above the
    /// baseline of the row as that stands above the line's own font's; spread over the cell, what is left shared out
    /// between them, or where nothing is left as from the top, distributed ones in a cell lower than a line as in the
    /// middle. In merged cells the last line reaches no less below its baseline than one of the default font does, and the
    /// row's baseline lies no lower than the line's own (lean, merged).
    /// </summary>
    double[] Baselines(IReadOnlyList<(int Height, int Below, int Last)> lines, VerticalAlignment vertical, double rowTop, double rowBottom, int? shared, bool merged, int foot = 0, List<TextLine>? paragraphs = null)
    {
        var at = new double[lines.Count];
        at[0] = rowTop + lines[0].Height - lines[0].Below + TopRise;
        for (var k = 1; k < at.Length; k++)
            at[k] = at[k - 1] + lines[k - 1].Below + lines[k].Height - lines[k].Below;
        var room = rowBottom - rowTop + Spare(merged);
        var total = lines.Sum(l => l.Height);
        double Move(double by)
        {
            for (var k = 0; k < at.Length; k++)
                at[k] += by;
            return by;
        }
        var spread = vertical is VerticalAlignment.Justify or VerticalAlignment.Distributed && lines.Count > 1;
        if (spread)
        {
            for (var k = 1; k < at.Length && room > total; k++)
                at[k] += Math.Floor(k * (room - total) / (at.Length - 1));
            if (vertical == VerticalAlignment.Distributed && room < lines[0].Height)
                Move(Math.Truncate((room - lines[0].Height) / 2));
        }
        else if (vertical is not (VerticalAlignment.Top or VerticalAlignment.Justify))
        {
            // The lines the cell has room for, one of them perhaps in part (c-wrap's A1, whose last word is cut off); in files of
            // other programs all of them, those at the top cut off where they do not fit, or whole paragraphs until the cell is full.
            var (shown, others) = (0, sheet.Workbook.Said != null);
            for (total = 0; shown < lines.Count && (shown == 0 || total < room || others && paragraphs?[shown - 1].Last != true); shown++)
                total += lines[shown].Height;
            if (vertical is VerticalAlignment.Center or VerticalAlignment.Distributed)
                Move(Math.Truncate((room - total) / 2));
            else
            {
                var own = lines[shown - 1].Last;
                var row = merged ? Math.Max(shared ?? own, own) : shared ?? own;
                Move(rowBottom - foot - LastLine(merged ? Math.Max(own, MergedGap) : own, row) - at[shown - 1]);
            }
        }
        return at;
    }


    /// <summary>
    /// What the first n of a line's spaces widen it by. Each takes its part of what is left for it and those after it, to the nearest pixel, half of one upwards: of four
    /// pixels for three spaces the second gets two, of five the first and the second (c-valign at 75, 100, 130 and 200 percent: ten lines of three spaces).
    /// </summary>
    static int Share(int n, int spaces, int extra)
    {
        var given = 0;
        for (var i = 0; i < n && i < spaces; i++)
            given += (2 * (extra - given) + spaces - i) / (2 * (spaces - i));
        return given;
    }

    /// <summary>
    /// A run of text from a point on the main baseline, with its underlines and strike line; accounting underlines of
    /// texts reach across the cell (<paramref name="across"/>). Of a line that does not simply go from left to right it is
    /// a part.
    /// </summary>
    protected void Draw(Laid piece, string text, double x, double baseline, (double From, double To)? across, List<SceneItem> drawn, Part? part = null)
    {
        var font = piece.Run.Font;
        var data = piece.Resolved.Data;
        var pixels = piece.Pixels;
        var color = Color(font.Color, Ink);
        // Superscripts stand half the (full) size higher, subscripts a fifth lower (c-rich's A2).
        var full = font.VerticalAlign == FontVerticalAlign.Baseline ? pixels : device.FontPixels(font.Size);
        var y = font.VerticalAlign switch
        {
            FontVerticalAlign.Superscript => baseline - Raised(full),
            FontVerticalAlign.Subscript => baseline + Lowered(full),
            _ => baseline,
        };
        var advance = part?.Width ?? (text == piece.Run.Text ? piece.Advance : piece.Widths.Width(text));
        if (text.Length > 0)
            Add(part != null ? Item(part, x, y, pixels, color, font.Bold, font.Italic) : Unhinted(Text(text, x, y, piece.Widths, piece.Resolved, pixels, color, font.Bold, font.Italic), pixels), drawn);
        var thickness = Math.Max(1, Math.Round(data.UnderlineThickness * pixels, MidpointRounding.AwayFromZero));
        void Under(double from, double to, double top, double? thick = null)
        {
            if (to > from)
                drawn.Add(new RectItem(from * Pt, top * Pt, (to - from) * Pt, (thick ?? thickness) * Pt, color));
        }
        var under = Math.Round(data.UnderlinePosition * pixels, MidpointRounding.AwayFromZero);
        var descent = device.Vertical(data, pixels).Descent;
        var (start, end) = font.Underline is UnderlineStyle.SingleAccounting or UnderlineStyle.DoubleAccounting && across is { } cell
            ? cell : (x, x + advance);
        switch (font.Underline)
        {
            case UnderlineStyle.Single:
                Under(start, end, y + under);
                break;
            case UnderlineStyle.Double:
            {
                var (first, thick) = Doubled(under, thickness, descent, false);
                Under(start, end, y + first, thick);
                Under(start, end, y + first + 2 * thick, thick);
                break;
            }
            case UnderlineStyle.SingleAccounting:
                Under(start, end, y + descent);
                break;
            case UnderlineStyle.DoubleAccounting:
            {
                var (first, thick) = Doubled(under, thickness, descent, true);
                Under(start, end, y + first, thick);
                Under(start, end, y + first + 2 * thick, thick);
                break;
            }
        }
        if (font.Strike)
        {
            var strike = Math.Max(1, Math.Round(data.StrikeoutThickness * pixels, MidpointRounding.AwayFromZero));
            var middle = y - Math.Round(data.StrikeoutPosition * pixels, MidpointRounding.AwayFromZero);
            drawn.Add(new RectItem(x * Pt, (middle - Strike(strike)) * Pt, advance * Pt, strike * Pt, color));
        }
    }

    /// <summary>
    /// Where the upper line of a double underline lies below the baseline, and how thick both are, of where a single one
    /// lies, its thickness and the font's descent; an accounting underline lies at the descent.
    /// </summary>
    protected virtual (double First, double Thickness) Doubled(double under, double thickness, int descent, bool accounting) =>
        (accounting ? descent : under - thickness, thickness);

    /// <summary>How far a strike line begins above the place its font says.</summary>
    protected virtual double Strike(double thickness) => thickness / 2;

    /// <summary>
    /// How much higher superscripts stand than the text beside them, and how much lower subscripts, of a font's full size; in files
    /// of other programs a third of it on paper (measured with LibreOffice at seven sizes).
    /// </summary>
    protected virtual int Raised(int pixels) => (int)Math.Round(pixels * (Exact(device) ? 0.33 : 0.5), MidpointRounding.AwayFromZero);

    protected virtual int Lowered(int pixels) => (int)Math.Round(pixels * (Exact(device) ? 0.33 : 0.2), MidpointRounding.AwayFromZero);

    /// <summary>
    /// A run in its font at the size it prints: two thirds of its size for superscripts and subscripts, 58 percent in files of other
    /// programs on paper, or as shrunk to fit;
    /// or in another family's (<paramref name="other"/>), as a piece of a run that ends elsewhere without the font's lean.
    /// </summary>
    Laid Lay(RichTextRun run, int? shrunk = null, string? other = null, bool leans = true)
    {
        var font = run.Font;
        var family = other ?? PrintMetrics.FamilyOf(font, styles);
        var pixels = shrunk ?? device.FontPixels(font.VerticalAlign == FontVerticalAlign.Baseline ? font.Size : font.Size * (Exact(device) ? 0.58 : 2.0 / 3));
        var resolved = styles.Faces.Font(family, font.Family, font.Bold, font.Italic);
        var widths = device.Widths(family, font.Family, pixels, font.Bold, font.Italic, shrunk ?? device.FontPixels(font.Size));
        var advances = ShapedWidths.Of(run.Text, resolved.Data, widths, pixels);
        return new Laid(run, family, pixels, resolved, widths, advances?.Sum() ?? widths.Width(run.Text), leans ? widths.Lean : 0, advances);
    }

    /// <summary>The runs of a text laid out, one whose font lacks some of its characters in pieces of one font each.</summary>
    protected List<Laid> LayAll(List<RichTextRun> runs)
    {
        var laid = new List<Laid>();
        foreach (var run in runs)
        {
            if (MissingGlyphs.Pieces(run.Text, Resolved(run.Font).Data, run.Font.Bold, run.Font.Italic, styles.Faces) is not { } pieces)
                laid.Add(Lay(run));
            else
                laid.AddRange(pieces.Select((p, k) => Lay(run with { Text = run.Text.Substring(p.Start, p.Length) }, null, p.Family, k == pieces.Count - 1)));
        }
        return laid;
    }

    protected ResolvedFont Resolved(CellFont font) => styles.Face(font);

    /// <summary>
    /// How far a font's baseline stands below the top of its cell at the least: what the line above takes, the font's
    /// leading and its ascent, at its full size.
    /// </summary>
    protected virtual int Above(CellFont font)
    {
        var (ascent, _, leading) = Vertical(font);
        return Inset + ascent + leading;
    }

    /// <summary>
    /// Where the baseline of a text in one font in the middle of its cell stands: as far below where it stands at the top
    /// as half of what a line of it leaves of the cell, a cell too low for the line so much higher.
    /// </summary>
    protected virtual double Middle(CellFont font, double rowTop, double rowBottom, bool merged) =>
        rowTop + Above(font) + Scaled(Inset) - Inset + Math.Truncate((rowBottom - rowTop + Spare(merged) - device.LineOf([font]).Height) / 2);

    /// <summary>What the room for lines in a cell has beside what lies between its lines: on paper merged cells have 8 pixels less.</summary>
    protected virtual int Spare(bool merged) => merged ? -8 : 0;

    /// <summary>What a line in merged cells takes below its baseline at the least.</summary>
    protected virtual int MergedGap => device.LineOf([styles.DefaultFont]).Last;

    /// <summary>How much lower than its height says the first line of a text that wraps stands at the top of its cell.</summary>
    protected virtual int TopRise => 1;

    /// <summary>
    /// How far above the bottom of its cell the last line of a text that wraps, or that has runs, has its baseline, of how
    /// much of the line lies below it there and where the row has the baseline its texts share: as much above that as that
    /// lies above the line's own, on the printer not below it (gaps).
    /// </summary>
    protected virtual int LastLine(int own, int shared) => Math.Max(shared, 2 * shared - own);

    /// <summary>How far from the right end of a cell an accounting underline ends.</summary>
    protected virtual int AccountingEnd(int padding) => 9;

    /// <summary>A cell font's ascent, descent and leading in pixels, at its full size.</summary>
    protected (int Ascent, int Descent, int Leading) Vertical(CellFont font) => device.Vertical(Resolved(font).Data, device.FontPixels(font.Size));

    /// <summary>The height of a default row of a font as it is drawn: the lines of wrapped text are so far apart.</summary>
    int LineHeight(CellFont font) => device.LineHeight(font);

    /// <summary>
    /// How far above the bottom of a row of its own default height a font's baseline stands: the row's height less the
    /// font's ascent, its leading and 3 pixels; more for accounting underlines (c-fonts).
    /// </summary>
    int Gap(CellFont font) => device.LineOf([font]).Below;

    /// <summary>How far above the bottom of its cell a text of one line in a font stands: on the baseline of its row, in merged cells no lower than its own.</summary>
    protected virtual int BottomGap(int i, CellFont font, bool merged) => merged ? Math.Max(RowGap(i), Gap(font)) : RowGap(i);

    /// <summary>How much higher the texts at the bottom of a row's cells stand for a wide line below the row; a merged cell goes by its first row.</summary>
    protected virtual int Foot(int row) => 0;

    /// <summary>How far above the bottom of a row its texts aligned to the bottom have the baseline they share.</summary>
    protected int RowGap(int i)
    {
        if (!rowGaps.TryGetValue(rows[i], out var gap))
            rowGaps[rows[i]] = gap = device.RowGap(rows[i]);
        return gap;
    }

    /// <summary>
    /// Whether the text being drawn stands on a dark ground in a sheet of another program. LibreOffice prints letters without a
    /// color of their own black there too, but white in the texts it lays out piece by piece: those with several looks or scripts,
    /// of several lines, spread out or stacked ones, and ones turned otherwise than by a quarter (measured with 27 grounds and 60 kinds of cells).
    /// </summary>
    bool onDark;

    /// <summary>A text whose letters without a color of their own are white.</summary>
    static List<Laid> Whitened(List<Laid> laid) => laid.ConvertAll(l => l.Run.Font.Color is null or { Kind: ColorKind.Automatic }
        ? l with { Run = l.Run with { Font = l.Run.Font with { Color = StyleColor.FromRgb(0xFFFFFF) } } } : l);

    /// <summary>Whether a text has signs of more than one of the three kinds of scripts: western ones with their digits, those of East Asia, and those from right to left or of joined letters.</summary>
    static bool SeveralScripts(string text)
    {
        var kinds = 0;
        foreach (var c in text)
            kinds |= c switch
            {
                < '0' or '\u00A0' => 0,
                < '\u0590' => char.IsLetterOrDigit(c) ? 1 : 0,
                < '\u1100' or >= '\uFB1D' and <= '\uFDFF' or >= '\uFE70' and <= '\uFEFE' => 4,
                < '\u1200' or >= '\u2E80' and <= '\uD7FF' or >= '\uF900' and <= '\uFAFF' or >= '\uFE30' and <= '\uFE4F' or >= '\uFF00' and <= '\uFFEF' => 2,
                _ => char.IsLetter(c) ? 1 : 0,
            };
        return (kinds & (kinds - 1)) != 0;
    }

    /// <summary>The runs a cell's text prints in: those of its rich text where it shows that text, else the text in the cell's font.</summary>
    List<RichTextRun> Runs(int row, int column, string text, CellFont font, out bool rich)
    {
        if (sheet.RichText(row, column) is { } own && own.Text == text)
        {
            var runs = own.Runs(font, styles.DefaultFont);
            if (runs.Count > 0)
            {
                rich = true;
                return runs;
            }
        }
        rich = false;
        return [new RichTextRun(text, font)];
    }
}
