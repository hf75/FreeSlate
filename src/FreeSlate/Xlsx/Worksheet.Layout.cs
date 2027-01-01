using System.Globalization;
using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

using CellBorder = Styles.CellBorder;

// The rows and columns of a sheet: how wide and high they are, which are hidden, how they are grouped, and merged cells.
public sealed partial class Worksheet
{
    // ---------------------------------------------------------------- widths and heights

    /// <summary>The width columns have that are given none, as the file writes it: in digits of the default font, the margins included.</summary>
    internal double DefaultWidth
    {
        get
        {
            LoadColumns();
            return double.IsNaN(defaultWidth) ? FileWidth(DefaultPixels()) : defaultWidth;
        }
    }

    internal double FileWidth(int pixels) => Math.Truncate((double)pixels / Digit * 256) / 256;

    /// <summary>The pixels of a digit of the default font, in which widths are counted.</summary>
    int Digit => Workbook.DefaultDigit;

    /// <summary>The pixels of a width in characters: the digits and the margin of the font (five pixels in Calibri 11), below one character a part of both (measured).</summary>
    int WidthPixels(double characters)
    {
        if (!(characters >= 0 && characters <= 255))
            throw new ArgumentOutOfRangeException(nameof(characters), characters, "A column is 0 to 255 characters wide.");
        return Pixels(characters, Digit);
    }

    double Characters(int pixels)
    {
        var digit = Digit;
        return Math.Truncate(Characters(pixels, digit) * 100 + 0.5) / 100;
    }

    static int Pixels(double characters, int digit) => (int)Math.Truncate((characters >= 1 ? characters * digit + Fitting.Margin(digit) : characters * (digit + Fitting.Margin(digit))) + 0.5);

    static double Characters(double pixels, int digit) => pixels >= digit + Fitting.Margin(digit) ? (pixels - Fitting.Margin(digit)) / digit : pixels / (digit + Fitting.Margin(digit));

    /// <summary>The pixels of a width as files have it: in digits of the default font, the margin among them.</summary>
    static int FilePixels(double width, int digit) => (int)Math.Truncate((256 * width + Math.Truncate(128.0 / digit)) / 256 * digit);

    /// <summary>The pixels of a column nothing is said of but how many digits it holds: so many, the margin, rounded up to eight pixels.</summary>
    internal static int BasePixels(int digits, int digit) => (digits * digit + Fitting.Margin(digit) + 7) / 8 * 8;

    /// <summary>
    /// Has the columns follow another font of the workbook's Normal style: the standard width keeps its characters, and
    /// so do the columns from the first in use to the one after the last (the first of an empty sheet); all others keep
    /// their pixels (measured). In use is a column with cells or a format, a hidden one or one in the outline. Rows are
    /// fitted anew.
    /// </summary>
    /// <param name="had">The pixels of a digit of the font before.</param>
    internal void Refont(int had)
    {
        Load();
        LoadColumns();
        var digit = Digit;
        if (digit != had)
        {
            string Kept(double width) => FileWidth(Pixels(Characters(FilePixels(width, had), had), digit)).ToString("R", CultureInfo.InvariantCulture);
            var standard = defaultWidth;
            var list = ColumnList.Read(this);
            if (list.Runs.Exists(r => r.Look.Width != null))
            {
                var used = list.Runs.Where(r => r.Look.Hidden || r.Look.Level > 0 || r.Look.Style != 0).Select(r => (r.First, r.Last)).ToList();
                if (Cells.Bounds() is { } cells)
                    used.Add((cells.Column, cells.LastColumn));
                var (first, last) = used.Count > 0 ? (used.Min(u => u.First), Math.Min(used.Max(u => u.Last) + 1, Grid.Columns - 1)) : (0, 0);
                foreach (var (from, to, look) in list.Runs.ToList())
                {
                    if (look.Width is not { } width)
                        continue;
                    // A run that only says something else of its columns has the standard width, which is written with it.
                    if (!look.Custom)
                    {
                        list.Change(from, to, l => l with { Width = null });
                        continue;
                    }
                    list.Change(from, to, l => l with { Width = FileWidth(FilePixels(width, had)) });
                    if (Math.Max(from, first) <= Math.Min(to, last))
                        list.Change(Math.Max(from, first), Math.Min(to, last), l => l with { Width = double.Parse(Kept(width), CultureInfo.InvariantCulture) });
                }
            }
            if (!double.IsNaN(standard))
                SheetSections.Defaults(this, e => e.SetAttributeValue("defaultColWidth", Kept(standard)));
            if (list.Runs.Count > 0)
                list.Write();
        }
        Refit(0, Grid.Rows - 1);
        MarkupChanged();
    }

    /// <summary>The width of a column in characters of the default font, as Excel shows it (8.43 for a column of a new sheet); 0 for a hidden one.</summary>
    public double ColumnWidth(int column)
    {
        Check(0, column);
        return Characters(ColumnPixels(column));
    }

    /// <summary>
    /// Makes columns so many characters of the default font wide (0 to 255), as Excel does: to whole pixels of the
    /// screen. 0 hides them, any other width shows hidden ones, and null gives them the sheet's standard width back.
    /// A width for more than half of the columns up to the last is the sheet's standard width from then on, as in Excel:
    /// those columns have none of their own, and columns before them that had none keep the one they had (measured).
    /// </summary>
    public void SetColumnWidth(int first, int last, double? characters)
    {
        Lines(first, last, Grid.Columns);
        Formattable("formatColumns");
        var pixels = characters is { } given ? WidthPixels(given) : 0;
        if (characters != null && pixels > 0 && Most(first, last, Grid.Columns) && pixels != DefaultPixels())
        {
            var had = FileWidth(DefaultPixels());
            if (first > 0)
                ChangeColumns(0, first - 1, look => look.Width is not null && look.Custom ? look : look with { Width = had, Custom = true });
            StandardWidth = characters.Value;
        }
        var width = characters == null || pixels == DefaultPixels() ? (double?)null : FileWidth(pixels);
        ChangeColumns(first, last, look => look with { Width = width, Custom = width != null, Hidden = width == 0, BestFit = false });
    }

    /// <summary>Makes the columns of a range ("B", "B:D") so many characters wide; null gives them the standard width back.</summary>
    public void SetColumnWidth(string columns, double? characters)
    {
        foreach (var range in ColumnRanges(columns))
            SetColumnWidth(range.Column, range.LastColumn, characters);
    }

    /// <summary>How wide a column is on paper in centimeters where the sheet prints at 100 percent, which is what Excel tells of columns in the page layout; 0 for a hidden one.</summary>
    public double ColumnCentimeters(int column)
    {
        Check(0, column);
        return Math.Round(new Printing.PrintMetrics(Workbook).Column(ColumnPixels(column)) / 600.0 * 2.54, 2);
    }

    /// <summary>Makes columns so wide that they come nearest to so many centimeters on paper: columns are whole pixels of the screen wide. 0 hides them.</summary>
    public void SetColumnCentimeters(int first, int last, double centimeters)
    {
        if (!(centimeters >= 0 && centimeters <= 200))
            throw new ArgumentOutOfRangeException(nameof(centimeters), centimeters, "A column is 0 to 255 characters wide.");
        var (metrics, wanted) = (new Printing.PrintMetrics(Workbook), centimeters / 2.54 * 600);
        var pixels = (int)Math.Round(wanted * metrics.ScreenDigit / metrics.PrinterDigit);
        pixels = Enumerable.Range(Math.Max(0, pixels - 2), 5).MinBy(p => Math.Abs(metrics.Column(p) - wanted));
        SetColumnWidth(first, last, Characters(centimeters > 0 ? Math.Max(1, pixels) : 0, Digit));
    }

    /// <summary>The width in characters of the columns that have none of their own.</summary>
    public double StandardWidth
    {
        get => Characters(DefaultPixels());
        set
        {
            Formattable("formatColumns");
            using var drawings = HeldDrawings.Of(this, null, 0);
            var pixels = WidthPixels(value);
            SheetSections.Defaults(this, e => e.SetAttributeValue("defaultColWidth", null));
            if (pixels != DefaultPixels())
                SheetSections.Defaults(this, e => e.SetAttributeValue("defaultColWidth", FileWidth(pixels).ToString("R", CultureInfo.InvariantCulture)));
        }
    }

    /// <summary>
    /// The height in points of the rows that have none of their own and hold nothing: what the default font and the formats of whole columns need, or what the sheet says for all of them.
    /// </summary>
    public double StandardHeight
    {
        get
        {
            Load();
            return new Fitting(this).UnlistedPoints;
        }
    }

    /// <summary>Whether a row follows what it holds, and was given no height by hand, nor the sheet one for all its rows.</summary>
    internal bool FollowsContent(int row)
    {
        Load();
        var fitting = new Fitting(this);
        return Cells.Row(row) is { } line ? (line.Flags & RowFlags.CustomHeight) == 0 && (!double.IsNaN(line.Height) || fitting.Follows(line)) : !fitting.SetsRows;
    }

    /// <summary>
    /// Whether lines reach to the last and are more than half of all: what they are given belongs to the sheet then, not to each of them (measured: from 8,193 columns and from
    /// 524,289 rows on, whatever the sheet holds).
    /// </summary>
    static bool Most(int first, int last, int lines) => last == lines - 1 && last - first >= lines / 2;

    /// <summary>
    /// The height of a row in points: its own, or for a row without one what its cells need (the lines of a text that
    /// wraps, a large font), as Excel fits rows by itself; 0 for a hidden row.
    /// </summary>
    public double RowHeight(int row)
    {
        Check(row, 0);
        Load();
        var line = Cells.Row(row);
        if (line != null ? (line.Flags & RowFlags.Hidden) != 0 : Cells.HidesNew)
            return 0;
        if (line != null && !double.IsNaN(line.Height))
            return line.Height;
        var fitting = new Fitting(this);
        return line != null && fitting.Follows(line) ? fitting.Row(row) * 0.75 : fitting.UnlistedPoints;
    }

    /// <summary>
    /// Makes rows so many points high (0 to 409.5). As Excel does, the sheet keeps the height in quarters of a point, and shows the whole pixels of a screen of 96 dots per inch in it. 0
    /// hides the rows, any other height shows hidden ones, and null lets their content decide again. A height for more than half of the rows up to the last is the sheet's for all
    /// its rows from then on, as in Excel: only rows that hold something are listed with it, and rows before them keep the height they had (measured).
    /// </summary>
    public void SetRowHeight(int first, int last, double? points)
    {
        Lines(first, last, Grid.Rows);
        if (points is { } given && !(given >= 0 && given <= 409.5))
            throw new ArgumentOutOfRangeException(nameof(points), points, "A row is 0 to 409.5 points high.");
        Formattable("formatRows");
        if (points < 0.075)
        {
            Hide(first, last, true);
            return;
        }
        var height = points is { } own ? Quarters(own) : double.NaN;
        var set = new Fitting(this).SetsRows;
        if (Most(first, last, Grid.Rows) && (points != null || set))
        {
            SetStandardHeight(first, points != null ? height : null);
            return;
        }
        ChangeRows(first, points == null && !set ? Math.Min(last, Cells.RowCount - 1) : last, row =>
        {
            row.Height = height;
            row.Flags = row.Flags & ~(RowFlags.CustomHeight | RowFlags.Hidden | RowFlags.Fitted) | (points != null ? RowFlags.CustomHeight : set ? RowFlags.Fitted : 0);
        });
    }

    /// <summary>
    /// Gives the sheet a height for all its rows, or takes away the one it has: rows before the first it is meant for keep what they have and are listed for it, of those from there
    /// on only the ones that hold something are, with the height as their own. All of these show.
    /// </summary>
    void SetStandardHeight(int first, double? points)
    {
        RangeEditor.Ready(this);
        using var drawings = HeldDrawings.Of(this, first, null);
        var had = new Fitting(this);
        for (var r = 0; r < first; r++)
        {
            var line = Cells.Row(r);
            if (line != null && (line.Flags & RowFlags.CustomHeight) != 0)
                continue;
            var follows = line != null ? !double.IsNaN(line.Height) || had.Follows(line) : !had.SetsRows;
            if (follows && points == null && !(line == null && Cells.HidesNew))
            {
                // Without a height of the sheet's own, such a row need not say that it follows what it holds.
                if (line != null && Cells.Edit(r) is { } own)
                {
                    (own.Height, own.Flags) = (double.NaN, own.Flags & ~RowFlags.Fitted);
                    if (own.IsBlank)
                        Cells.Drop(r);
                }
                continue;
            }
            var height = line != null && !double.IsNaN(line.Height) ? line.Height : follows ? had.Row(r) * 0.75 : had.UnlistedPoints;
            var row = Cells.EnsureRow(r);
            row.Height = height;
            row.Flags |= !follows ? RowFlags.CustomHeight : points != null ? RowFlags.Fitted : 0;
        }
        for (var r = first; r < Cells.RowCount; r++)
        {
            if (Cells.Edit(r) is not { } row)
                continue;
            row.Height = points ?? double.NaN;
            row.Flags = row.Flags & ~(RowFlags.CustomHeight | RowFlags.Hidden | RowFlags.Fitted) | (points != null ? RowFlags.CustomHeight : 0);
            if (Bare(row))
                Cells.Drop(r);
        }
        Cells.HidesNew = false;
        SheetSections.Defaults(this, e =>
        {
            e.SetAttributeValue("defaultRowHeight", (points ?? had.DefaultRow * 0.75).ToString("R", CultureInfo.InvariantCulture));
            e.SetAttributeValue("customHeight", points != null ? "1" : null);
            e.SetAttributeValue("zeroHeight", null);
        });
        Touch();
    }

    /// <summary>A height as Excel keeps it: up to the next third of a pixel, but for the few twentieths of a point it takes for none (measured).</summary>
    static double Quarters(double points)
    {
        var twentieths = (int)Math.Round(points * 20, MidpointRounding.AwayFromZero);
        var over = twentieths % 15;
        return (twentieths - over + over switch { <= 1 => 0, <= 5 => 5, <= 13 => 10, _ => 15 }) / 20d;
    }

    /// <summary>Makes the rows of a range ("2", "2:4") so many points high; null lets their content decide again.</summary>
    public void SetRowHeight(string rows, double? points)
    {
        foreach (var range in RowRanges(rows))
            SetRowHeight(range.Row, range.LastRow, points);
    }

    // ---------------------------------------------------------------- hidden

    public bool IsColumnHidden(int column)
    {
        Check(0, column);
        return Column(column) is { } run && (run.Hidden || run.HasWidth && run.Width == 0);
    }

    public bool IsRowHidden(int row)
    {
        Check(row, 0);
        Load();
        // A height of less than a pixel hides a row, too.
        return Cells.Row(row) is { } line ? (line.Flags & RowFlags.Hidden) != 0 || !double.IsNaN(line.Height) && line.Pixels == 0 : Cells.HidesNew;
    }

    public void HideColumns(int first, int last) => SetColumnsHidden(first, last, true);

    /// <summary>Shows hidden columns: with the width they had, or the standard width as their own (measured).</summary>
    public void ShowColumns(int first, int last) => SetColumnsHidden(first, last, false);

    public void HideRows(int first, int last) => SetRowsHidden(first, last, true);

    public void ShowRows(int first, int last) => SetRowsHidden(first, last, false);

    void SetColumnsHidden(int first, int last, bool hidden)
    {
        Lines(first, last, Grid.Columns);
        Formattable("formatColumns");
        var usual = DefaultWidth;
        ChangeColumns(first, last, look => hidden
            ? look.Hidden ? look : look with { Hidden = true, Width = look is { Custom: true, Width: > 0 } ? look.Width : 0, Custom = true }
            : look.Hidden || look is { Custom: true, Width: 0 } ? look with { Hidden = false, Width = look.Width is > 0 and var width ? width : usual, Custom = true } : look);
    }

    void SetRowsHidden(int first, int last, bool hidden)
    {
        Lines(first, last, Grid.Rows);
        Formattable("formatRows");
        Hide(first, last, hidden);
    }

    void Hide(int first, int last, bool hidden)
    {
        if (last == Grid.Rows - 1 && hidden != Cells.HidesNew)
        {
            // Rows to the sheet's end are not listed: the sheet says that its rows are hidden, and lists the ones that are not.
            if (hidden)
            {
                for (var r = 0; r < first; r++)
                    Cells.EnsureRow(r);
            }
            Cells.HidesNew = hidden;
            SheetSections.Defaults(this, e => e.SetAttributeValue("zeroHeight", hidden ? "1" : null));
        }
        ChangeRows(first, Cells.HidesNew == hidden ? Math.Min(last, Cells.RowCount - 1) : last,
            row => row.Flags = hidden ? row.Flags | RowFlags.Hidden : row.Flags & ~RowFlags.Hidden, keep: Cells.HidesNew);
    }

    // ---------------------------------------------------------------- outline

    /// <summary>A row's place in the outline: 0 for a row of no group, up to 7.</summary>
    public int RowOutlineLevel(int row)
    {
        Check(row, 0);
        Load();
        return Cells.Row(row)?.OutlineLevel ?? 0;
    }

    /// <summary>A column's place in the outline: 0 for a column of no group, up to 7.</summary>
    public int ColumnOutlineLevel(int column)
    {
        Check(0, column);
        return ColumnList.Read(this)[column].Level;
    }

    /// <summary>Groups rows, one level deeper than they were; there are seven levels, and Excel refuses an eighth.</summary>
    public void GroupRows(int first, int last) => ShiftRows(first, last, 1);

    public void UngroupRows(int first, int last) => ShiftRows(first, last, -1);

    public void GroupColumns(int first, int last) => ShiftColumns(first, last, 1);

    public void UngroupColumns(int first, int last) => ShiftColumns(first, last, -1);

    void ShiftRows(int first, int last, int by)
    {
        Lines(first, last, Grid.Rows);
        Unprotected();
        Refusals.Unshared(Workbook);
        if (by > 0 && Enumerable.Range(first, Math.Max(0, Math.Min(last, Cells.RowCount - 1) - first + 1)).Any(r => Cells.Row(r)?.OutlineLevel >= 7))
            throw new InvalidOperationException("An outline has no more than seven levels of groups.");
        ChangeRows(first, by > 0 ? last : Math.Min(last, Cells.RowCount - 1), row => row.OutlineLevel = (byte)Math.Clamp(row.OutlineLevel + by, 0, 7));
        SheetSections.OutlineDepth(this, rows: true);
    }

    void ShiftColumns(int first, int last, int by)
    {
        Lines(first, last, Grid.Columns);
        Unprotected();
        Refusals.Unshared(Workbook);
        var list = ColumnList.Read(this);
        if (by > 0 && list.Runs.Any(r => r.First <= last && r.Last >= first && r.Look.Level >= 7))
            throw new InvalidOperationException("An outline has no more than seven levels of groups.");
        list.Change(first, last, look => look with { Level = Math.Clamp(look.Level + by, 0, 7) });
        list.Write();
        SheetSections.OutlineDepth(this, rows: false);
    }

    /// <summary>
    /// Shows so many levels of the outline of the rows and of the columns and closes the groups below them (1 shows no
    /// group, 8 all of them); 0 leaves an outline as it is. The line that stands for a closed group is marked.
    /// </summary>
    public void ShowOutlineLevels(int rows, int columns)
    {
        if (rows is < 0 or > 8 || columns is < 0 or > 8)
            throw new ArgumentOutOfRangeException(rows is < 0 or > 8 ? nameof(rows) : nameof(columns), "An outline has eight levels.");
        Unprotected();
        using var drawings = HeldDrawings.Of(this, 0, 0);
        if (rows > 0)
        {
            var (levels, below) = (RowLevels(), SummaryBelow);
            for (var r = 0; r < levels.Length; r++)
            {
                var beside = below ? r > 0 ? levels[r - 1] : 0 : r + 1 < levels.Length ? levels[r + 1] : 0;
                if (levels[r] == 0 && beside == 0)
                    continue;
                var row = Cells.EnsureRow(r);
                row.Flags = Shown(levels[r], beside, rows, (row.Flags & RowFlags.Collapsed) != 0) is var collapsed && collapsed ? row.Flags | RowFlags.Collapsed : row.Flags & ~RowFlags.Collapsed;
                if (levels[r] > 0)
                    row.Flags = levels[r] >= rows ? row.Flags | RowFlags.Hidden : row.Flags & ~RowFlags.Hidden;
            }
            Touch();
        }
        if (columns > 0)
        {
            var list = ColumnList.Read(this);
            var levels = ColumnLevels(list);
            var (usual, right) = (DefaultWidth, SummaryRight);
            for (var c = 0; c < levels.Length; c++)
            {
                var beside = right ? c > 0 ? levels[c - 1] : 0 : c + 1 < levels.Length ? levels[c + 1] : 0;
                if (levels[c] == 0 && beside == 0)
                    continue;
                var level = levels[c];
                list.Change(c, c, look =>
                {
                    look = look with { Collapsed = Shown(level, beside, columns, look.Collapsed) };
                    return level == 0 ? look : level >= columns ? Closed(look) : Opened(look, usual);
                });
            }
            list.Write();
        }

        // Whether a line stands for a closed group: where the lines beside it lie deeper, and are closed or open now.
        static bool Shown(int level, int beside, int count, bool before) => beside > level && level < count ? beside >= count : before && !(beside > level);
    }

    static ColumnLook Closed(ColumnLook look) => look.Hidden ? look : look with { Hidden = true, Width = look is { Custom: true, Width: > 0 } ? look.Width : 0, Custom = true };

    static ColumnLook Opened(ColumnLook look, double usual) => !look.Hidden ? look : look.Width is > 0 ? look with { Hidden = false } : look with { Hidden = false, Width = null, Custom = false };

    /// <summary>The outline of the sheet's rows, or of its columns, with its groups.</summary>
    internal Painting.SheetOutline OutlineOf(bool rows) =>
        rows ? new(RowLevels(), SummaryBelow, Grid.Rows) : new(ColumnLevels(ColumnList.Read(this)), SummaryRight, Grid.Columns);

    int[] RowLevels()
    {
        Load();
        var levels = new int[Math.Min(Cells.RowCount + 1, Grid.Rows)];
        for (var r = 0; r < Cells.RowCount; r++)
            levels[r] = Cells.Row(r)?.OutlineLevel ?? 0;
        return levels;
    }

    static int[] ColumnLevels(ColumnList list)
    {
        var last = list.Runs.Where(r => r.Look.Level > 0).Select(r => r.Last).DefaultIfEmpty(-1).Max();
        return Enumerable.Range(0, Math.Min(last + 2, Grid.Columns)).Select(c => list[c].Level).ToArray();
    }

    /// <summary>
    /// Opens or closes the group a row stands for: the rows above it (below it where <see cref="SummaryBelow"/> is off)
    /// that lie deeper in the outline. Groups closed within the group stay closed when it opens.
    /// </summary>
    public void SetRowDetails(int row, bool shown)
    {
        Check(row, 0);
        Unprotected();
        var levels = RowLevels();
        if (Group(levels, row, SummaryBelow) is not { Count: > 0 } group)
            throw new InvalidOperationException($"Row {row + 1} stands for no group.");
        using var drawings = HeldDrawings.Of(this, group.Min(), null);
        var below = SummaryBelow;
        var hidden = Within(group, levels, below, r => Cells.Row(r) is { } line && (line.Flags & RowFlags.Collapsed) != 0);
        foreach (var r in group)
            Cells.EnsureRow(r).Flags = !shown || hidden.Contains(r) ? Cells.EnsureRow(r).Flags | RowFlags.Hidden : Cells.EnsureRow(r).Flags & ~RowFlags.Hidden;
        var summary = Cells.EnsureRow(row);
        summary.Flags = shown ? summary.Flags & ~RowFlags.Collapsed : summary.Flags | RowFlags.Collapsed;
        Touch();
    }

    /// <summary>Opens or closes the group a column stands for, as <see cref="SetRowDetails"/> does with rows.</summary>
    public void SetColumnDetails(int column, bool shown)
    {
        Check(0, column);
        Unprotected();
        var list = ColumnList.Read(this);
        var levels = ColumnLevels(list);
        if (Group(levels, column, SummaryRight) is not { Count: > 0 } group)
            throw new InvalidOperationException($"Column {new CellRef(0, column).ToString().TrimEnd('1')} stands for no group.");
        using var drawings = HeldDrawings.Of(this, null, group.Min());
        var hidden = Within(group, levels, SummaryRight, c => list[c].Collapsed);
        var usual = DefaultWidth;
        foreach (var c in group)
            list.Change(c, c, look => shown && !hidden.Contains(c) ? Opened(look, usual) : Closed(look));
        list.Change(column, column, look => look with { Collapsed = !shown });
        list.Write();
    }

    /// <summary>The lines of the group a line stands for, from it outwards.</summary>
    static List<int> Group(int[] levels, int line, bool after)
    {
        var (own, step) = (line < levels.Length ? levels[line] : 0, after ? -1 : 1);
        var group = new List<int>();
        for (var i = line + step; i >= 0 && i < levels.Length && levels[i] > own; i += step)
            group.Add(i);
        return group;
    }

    /// <summary>The lines of a group that lie in groups closed within it.</summary>
    static HashSet<int> Within(List<int> group, int[] levels, bool after, Func<int, bool> closed)
    {
        var hidden = new HashSet<int>();
        foreach (var line in group.Where(closed))
            hidden.UnionWith(Group(levels, line, after).Intersect(group));
        return hidden;
    }

    /// <summary>Takes the rows and columns of a range out of all groups; those that were in one are shown, however they were hidden (measured).</summary>
    public void ClearOutline(RangeRef range)
    {
        Checked(range);
        Unprotected();
        Refusals.Unshared(Workbook);
        using var drawings = HeldDrawings.Of(this, range.Row, range.Column);
        var usual = DefaultWidth;
        ChangeRows(range.Row, Math.Min(range.LastRow, Cells.RowCount - 1), row => (row.OutlineLevel, row.Flags) = (0, row.Flags & ~(row.OutlineLevel > 0 ? RowFlags.Collapsed | RowFlags.Hidden : RowFlags.Collapsed)));
        ChangeColumns(range.Column, range.LastColumn, look => (look.Level > 0 ? Opened(look, usual) : look) with { Level = 0, Collapsed = false });
        SheetSections.OutlineDepth(this, rows: true);
        SheetSections.OutlineDepth(this, rows: false);
    }

    /// <summary>Whether the row that stands for a group of rows is the one below it (as Excel has it until told otherwise), not the one above.</summary>
    public bool SummaryBelow
    {
        get => Outline("summaryBelow");
        set => SetOutline("summaryBelow", value);
    }

    /// <summary>Whether the column that stands for a group of columns is the one right of it (as Excel has it until told otherwise), not the one left.</summary>
    public bool SummaryRight
    {
        get => Outline("summaryRight");
        set => SetOutline("summaryRight", value);
    }

    static readonly string[] PropertyOrder = ["tabColor", "outlinePr", "pageSetUpPr"];

    bool Outline(string name) => SheetSections.Flag(SheetSections.Find(this, "sheetPr")?.Elements().FirstOrDefault(e => e.Name.LocalName == "outlinePr"), name, true);

    void SetOutline(string name, bool value) => SetProperty("outlinePr", name, value, true);

    /// <summary>Sets an attribute of one of the elements within the sheet's properties; an element with nothing to say goes.</summary>
    void SetProperty(string child, string name, bool value, bool usual) => SheetSections.Change(this, "sheetPr", properties =>
    {
        var element = SheetSections.Child(properties, child, PropertyOrder);
        SheetSections.Flag(element, name, value, usual);
        if (!element.HasAttributes)
            element.Remove();
    });

    // ---------------------------------------------------------------- merged cells

    /// <summary>The sheet's merged ranges.</summary>
    public IReadOnlyList<RangeRef> MergedRanges
    {
        get
        {
            LoadColumns();
            return merged!;
        }
    }

    /// <summary>The merged cells a cell is one of; null for a cell of its own.</summary>
    public RangeRef? MergedRange(int row, int column)
    {
        Check(row, column);
        return MergedAt(row, column);
    }

    /// <summary>The merged ranges by their rows, kept until an edit changes them.</summary>
    MergedLookup? mergedLookup;

    /// <summary>The merged cells a cell is one of, found as quickly in a sheet with thousands of them as in one with a few.</summary>
    internal RangeRef? MergedAt(int row, int column)
    {
        LoadColumns();
        if (merged is not { Count: > 0 } ranges)
            return null;
        if (mergedLookup is not { } lookup || !lookup.IsOf(ranges))
            mergedLookup = lookup = new MergedLookup(ranges);
        return lookup.Find(row, column);
    }

    /// <summary>
    /// Merges the cells of a range into one, or with across each of its rows for itself. As in Excel the first cell found
    /// that holds something, row by row, gives the merged cell its content and the others lose theirs; the format is that
    /// of the first cell, with the lines around the range that all cells along an edge have alike; a range that reaches
    /// into others already merged is merged with them (all measured). Refused on a protected sheet and in a table.
    /// </summary>
    public void Merge(RangeRef range, bool across = false)
    {
        Checked(range);
        Unprotected();
        Join(range, across);
    }

    /// <summary>
    /// Merges cells or takes them apart as one of the things a format says of them: a protection that allows formats allows it then, though not
    /// <see cref="Merge(RangeRef, bool)"/> and <see cref="Unmerge(RangeRef)"/> (measured: vbaexcel3/18).
    /// </summary>
    internal void SetMerged(RangeRef range, bool merged)
    {
        Checked(range);
        Formattable("formatCells");
        if (merged)
            Join(range, false);
        else
            Separate(range);
    }

    void Join(RangeRef range, bool across)
    {
        RangeEditor.Ready(this);
        Refusals.Unshared(Workbook);
        if (Workbook.Tables.Any(t => ReferenceEquals(t.Sheet, this) && t.Range.Intersects(range)))
            throw new InvalidOperationException(Refusals.Table);
        RangeEditor.Refuse(this, range, merges: false, contents: true);
        foreach (var array in Arrays.Values)
        {
            if (array.Range.Intersects(range) && !(array.Range.IsSingleCell && !array.Dynamic))
                throw new InvalidOperationException(Refusals.Array);
        }
        if (across)
        {
            for (var r = range.Row; r <= range.LastRow; r++)
                MergeOne(new RangeRef(r, range.Column, r, range.LastColumn));
        }
        else
            MergeOne(range);
    }

    /// <summary>Merges the cells of a range ("B2:C3") into one, or with across each of its rows for itself.</summary>
    public void Merge(string range, bool across = false)
    {
        foreach (var one in Ranges(range))
            Merge(one, across);
    }

    void MergeOne(RangeRef range)
    {
        var all = RangeEditor.Merges(this);
        for (var grown = true; grown;)
        {
            grown = false;
            foreach (var other in all)
            {
                if (other.Intersects(range) && !range.Contains(other))
                    (range, grown) = (range.Union(other), true);
            }
        }
        if (range.IsSingleCell)
            return;
        // The content.
        var (first, found) = (new CellRef(range.Row, range.Column), (CellRef?)null);
        for (var r = range.Row; r <= Math.Min(range.LastRow, Cells.RowCount - 1) && found == null; r++)
        {
            if (Cells.Row(r) is not { } row)
                continue;
            for (var i = row.Find(range.Column) is var at && at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn && found == null; i++)
            {
                if (row.Cells[i].Kind != ValueKind.Empty || row.Cells[i].HasFormula)
                    found = new CellRef(r, row.Cells[i].Column);
            }
        }
        if (found is { } holder)
        {
            if (holder != first)
            {
                if (Formula(holder.Row, holder.Column) is { } formula)
                    SetFormula(first.Row, first.Column, formula);
                else if (RichText(holder.Row, holder.Column) is { } rich)
                {
                    SetValue(first.Row, first.Column, this[holder.Row, holder.Column]);
                    Cells.Ensure(first.Row, first.Column).SetText(rich);
                }
                else
                    SetValue(first.Row, first.Column, this[holder.Row, holder.Column]);
            }
            foreach (var rest in RangeEditor.Outside(range, new RangeRef(first.Row, first.Column, first.Row, first.Column)))
                RangeEditor.Contents(this, rest);
            Workbook.FormulasChanged = true;
            Workbook.Touched();
        }
        // The format, and the lines all cells along an edge have alike.
        var styles = Workbook.Styles;
        var own = FormatIndex(first.Row, first.Column);
        if (range.IsWholeColumns || range.IsWholeRows)
            Restyle(range, _ => own);
        else
        {
            CellBorder Border(int r, int c) => styles.CellFormat(FormatIndex(r, c)).Border;
            BorderEdge Common(IEnumerable<BorderEdge> edges)
            {
                BorderEdge? line = null;
                foreach (var edge in edges)
                {
                    if (edge.Style == BorderStyle.None || line is { } before && before != edge)
                        return default;
                    line = edge;
                }
                return line ?? default;
            }
            var rows = Enumerable.Range(range.Row, range.Rows).ToList();
            var columns = Enumerable.Range(range.Column, range.Columns).ToList();
            var (top, bottom) = (Common(columns.Select(c => Border(range.Row, c).Top)), Common(columns.Select(c => Border(range.LastRow, c).Bottom)));
            var (left, right) = (Common(rows.Select(r => Border(r, range.Column).Left)), Common(rows.Select(r => Border(r, range.LastColumn).Right)));
            var inner = styles.EnsureBorders(own, Border(first.Row, first.Column) with { Top = default, Bottom = default, Left = default, Right = default });
            Restyle(range, _ => inner);
            Edge(range with { LastRow = range.Row }, top, (b, line) => b with { Top = line });
            Edge(range with { Row = range.LastRow }, bottom, (b, line) => b with { Bottom = line });
            Edge(range with { LastColumn = range.Column }, left, (b, line) => b with { Left = line });
            Edge(range with { Column = range.LastColumn }, right, (b, line) => b with { Right = line });
        }
        RangeEditor.Unmerge(this, range.Contains);
        RangeEditor.AddMerges(this, [range]);
        MarkupChanged();
        Touch();

        void Edge(RangeRef cells, BorderEdge line, Func<CellBorder, BorderEdge, CellBorder> with)
        {
            if (line.Style != BorderStyle.None)
                Restyle(cells, index => styles.EnsureBorders(index, with(styles.CellFormat(index).Border, line)));
        }
    }

    /// <summary>Takes apart every merged range a range touches; its cells keep their formats, and the first one the content.</summary>
    public void Unmerge(RangeRef range)
    {
        Checked(range);
        Unprotected();
        Separate(range);
    }

    void Separate(RangeRef range)
    {
        RangeEditor.Ready(this);
        Refusals.Unshared(Workbook);
        RangeEditor.Unmerge(this, range.Intersects);
        MarkupChanged();
        Touch();
    }

    public void Unmerge(string range)
    {
        foreach (var one in Ranges(range))
            Unmerge(one);
    }

    // ---------------------------------------------------------------- helpers

    void Unprotected()
    {
        RangeEditor.Ready(this);
        if (Refusals.Protection(this) != null)
            throw new InvalidOperationException(Refusals.Protected);
    }

    static void Lines(int first, int last, int count)
    {
        if (first < 0 || first >= count)
            throw new ArgumentOutOfRangeException(nameof(first), first, "The line lies off the sheet.");
        if (last < first || last >= count)
            throw new ArgumentOutOfRangeException(nameof(last), last, "The last line lies before the first or off the sheet.");
    }

    void ChangeColumns(int first, int last, Func<ColumnLook, ColumnLook> change)
    {
        RangeEditor.Ready(this);
        using var drawings = HeldDrawings.Of(this, null, first);
        var list = ColumnList.Read(this);
        list.Change(first, last, change);
        list.Write();
    }

    void ChangeRows(int first, int last, Action<OwnRow> change, bool keep = false)
    {
        RangeEditor.Ready(this);
        using var drawings = HeldDrawings.Of(this, first, null);
        // A row that says no more than that it is as high as all the sheet's rows need not be listed.
        var fitting = new Fitting(this);
        var all = fitting.SetsRows ? fitting.UnlistedPoints : double.NaN;
        for (var r = first; r <= last; r++)
        {
            change(Cells.EnsureRow(r));
            if (!keep && Cells.Row(r) is { } row && (row.IsBlank || row.Height == all && Bare(row)))
                Cells.Drop(r);
        }
        Touch();
    }

    /// <summary>Whether a row has nothing but, at most, a height of its own.</summary>
    static bool Bare(Row row) => row is { Count: 0, Style: 0, OutlineLevel: 0 } && (row.Flags & ~RowFlags.CustomHeight) == 0;

    /// <summary>Whole columns named by "B", "B:D", or the columns of cells.</summary>
    static List<RangeRef> ColumnRanges(string columns) => Ranges(string.Join(',', columns.Split(',').Select(part => part.Contains(':') || part.Any(char.IsAsciiDigit) ? part : $"{part.Trim()}:{part.Trim()}")));

    /// <summary>Whole rows named by "2", "2:4", or the rows of cells.</summary>
    static List<RangeRef> RowRanges(string rows) => Ranges(string.Join(',', rows.Split(',').Select(part => part.Contains(':') || part.Any(char.IsAsciiLetter) ? part : $"{part.Trim()}:{part.Trim()}")));
}
