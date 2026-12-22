using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

/// <summary>What a fill puts into cells, as the options of Excel's fill handle name it.</summary>
public enum FillKind
{
    /// <summary>
    /// As Excel fills on its own: runs of numbers, dates, times, texts with a number and words of a list go on, a
    /// number alone and everything else is copied; formats go along.
    /// </summary>
    Automatic,

    /// <summary>Everything is copied.</summary>
    Copy,

    /// <summary>As <see cref="Automatic"/>, and a number alone goes on by 1.</summary>
    Series,

    /// <summary>The formats alone; contents stay.</summary>
    Formats,

    /// <summary>Contents as <see cref="Automatic"/> gives them, the cells keeping their formats.</summary>
    Values,

    /// <summary>Dates by days; everything else is copied.</summary>
    Days,

    /// <summary>Dates by working days, Monday to Friday; everything else is copied.</summary>
    Weekdays,

    /// <summary>Dates by months; everything else is copied.</summary>
    Months,

    /// <summary>Dates by years; everything else is copied.</summary>
    Years,

    /// <summary>Numbers along the line that fits them best; everything else is copied.</summary>
    Linear,

    /// <summary>Numbers along the exponential curve that fits them best; everything else is copied.</summary>
    Growth,
}

public sealed partial class Worksheet
{
    /// <summary>
    /// Fills cells from others as Excel's fill handle does: the target holds the source and goes on from it down, up,
    /// to the right or to the left. The source is repeated over the cells, its runs of numbers, dates, times, texts
    /// with a number and words of a list going on (1, 2 gives 3, 4; Jan gives Feb, Mar; Item 1 gives Item 2; January
    /// 31st and February 29th give March 31st), formulas written for their new cells. Formats, merged cells,
    /// hyperlinks and sparklines go along, formats by condition and validations reach over the cells filled, a table
    /// filled below its last row grows; notes stay where they are. What cannot be written over (part of a merged range
    /// or of an array formula, a pivot table, locked cells of a protected sheet) is refused with an
    /// <see cref="InvalidOperationException"/> that leaves the workbook as it was.
    /// </summary>
    public void Fill(RangeRef source, RangeRef target, FillKind kind = FillKind.Automatic) => RangeEditor.Fill(this, Checked(source), Checked(target), kind);

    /// <summary>Fills cells by their names ("A1:A2" to "A1:A10").</summary>
    public void Fill(string source, string target, FillKind kind = FillKind.Automatic) => Fill(RangeRef.Parse(source), RangeRef.Parse(target), kind);

    /// <summary>Copies the first row of a range into its other rows (Fill Down); a range of one row takes the row above it.</summary>
    public void FillDown(RangeRef range) => RangeEditor.FillLines(this, Checked(range), down: true, onwards: true);

    /// <summary>Copies the last row of a range into its other rows (Fill Up); a range of one row takes the row below it.</summary>
    public void FillUp(RangeRef range) => RangeEditor.FillLines(this, Checked(range), down: true, onwards: false);

    /// <summary>Copies the first column of a range into its other columns (Fill Right); a range of one column takes the column to its left.</summary>
    public void FillRight(RangeRef range) => RangeEditor.FillLines(this, Checked(range), down: false, onwards: true);

    /// <summary>Copies the last column of a range into its other columns (Fill Left); a range of one column takes the column to its right.</summary>
    public void FillLeft(RangeRef range) => RangeEditor.FillLines(this, Checked(range), down: false, onwards: false);

    /// <summary>Copies the first row of a range into its other rows.</summary>
    public void FillDown(string range) => FillDown(RangeRef.Parse(range));

    /// <summary>Copies the last row of a range into its other rows.</summary>
    public void FillUp(string range) => FillUp(RangeRef.Parse(range));

    /// <summary>Copies the first column of a range into its other columns.</summary>
    public void FillRight(string range) => FillRight(RangeRef.Parse(range));

    /// <summary>Copies the last column of a range into its other columns.</summary>
    public void FillLeft(string range) => FillLeft(RangeRef.Parse(range));

    /// <summary>
    /// Fills each column of a range (each row: rows) with a series from its first cell on, as Excel's dialog Series
    /// does: linear by adding the step, growth by multiplying with it, dates by days, working days, months or years;
    /// up to the stop value where one is given. With a trend the numbers at the front of each line are fitted (by a
    /// line, or a curve for growth) and all its cells take the values of the fit. <see cref="FillKind.Automatic"/>
    /// fills as <see cref="Fill(RangeRef, RangeRef, FillKind)"/> does from the cells at the front. A line that does not
    /// begin with a number stays as it is. The cells filled take the format of the first.
    /// </summary>
    public void FillSeries(RangeRef range, FillKind kind = FillKind.Linear, double step = 1, double? stop = null, bool rows = false, bool trend = false) =>
        RangeEditor.Series(this, Checked(range), kind, step, stop, rows, trend);

    /// <summary>Fills the cells of a range by its name with series.</summary>
    public void FillSeries(string range, FillKind kind = FillKind.Linear, double step = 1, double? stop = null, bool rows = false, bool trend = false) =>
        FillSeries(RangeRef.Parse(range), kind, step, stop, rows, trend);
}
