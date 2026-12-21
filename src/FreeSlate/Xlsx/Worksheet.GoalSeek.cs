namespace FreeSlate.Xlsx;

// Goal seek (what-if analysis) as Excel's Goal Seek does it (measured: tests/corpus/xlsx/questions/whatif).
public sealed partial class Worksheet
{
    /// <summary>
    /// Changes a cell's value until a formula gives the goal, as Excel's Goal Seek does (Range.GoalSeek), trial for
    /// trial. From the value the cell has (0 where it is empty) the search looks one hundredth of it away (one
    /// hundredth where it is 0), first away from zero, then the other way, and doubles that distance until a value
    /// comes closer to the goal or crosses it. From there it follows the secant through the last two values, a step at
    /// most ten of those distances long, the length doubled whenever a step that needed more brings the formula closer.
    /// A step that brings it no closer is halved toward the last value, at most 47 times (until 52 trials are done where
    /// halving leaves the formula as it was), then doubled instead. The
    /// search stops where the formula is less than <see cref="Workbook.MaxChange"/> away from the goal (0.001 unless
    /// set) and returns true; after 100 trials without that it returns false, the cell keeping the last value tried,
    /// as in Excel. The workbook is calculated after every trial.
    /// </summary>
    /// <exception cref="InvalidOperationException">
    /// The first cell holds no formula or one that gives no number, or the changing cell holds a formula or anything
    /// but a number (Excel refuses them all).
    /// </exception>
    public bool GoalSeek(int row, int column, double goal, int changingRow, int changingColumn)
    {
        Check(row, column);
        Check(changingRow, changingColumn);
        if (Formula(row, column) == null)
            throw new InvalidOperationException("Goal seek needs a formula in the cell whose value is to reach the goal.");
        if (Formula(changingRow, changingColumn) != null)
            throw new InvalidOperationException("The cell goal seek changes must hold a value, not a formula.");
        var start = this[changingRow, changingColumn];
        if (!start.IsNumber && !start.IsEmpty)
            throw new InvalidOperationException("The cell goal seek changes must hold a number.");
        var book = Workbook;
        var tolerance = book.MaxChange;
        double? Away()
        {
            var value = this[row, column];
            return value.IsNumber ? value.Number - goal : null;
        }
        book.Calculate();
        if (Away() is not double first)
            throw new InvalidOperationException("Goal seek needs a formula that gives a number to begin with.");
        if (Math.Abs(first) < tolerance)
            return true;

        var trials = 0;
        double? Try(double x)
        {
            trials++;
            SetValue(changingRow, changingColumn, CellValue.From(x));
            book.Calculate();
            return Away();
        }
        bool Met(double? away) => away is double value && Math.Abs(value) < tolerance;
        // measured: a value is taken on where it is closer to the goal or on its other side.
        static bool Closer(double? away, double than) =>
            away is double value && (Math.Abs(value) < Math.Abs(than) || value > 0 != than > 0);

        // Every way out but the goal leaves the last value tried in the cell, as Excel does.
        var x0 = start.IsNumber ? start.Number : 0;
        var probe = x0 == 0 ? 0.01 : Math.Abs(x0) * 0.01;
        var outward = x0 >= 0 ? 1 : -1;
        double a = x0, fa = first, b = 0, fb = 0, distance = 0;
        // measured: where nothing comes closer, the distance doubles up to 2^25 times, both ways each time, away from
        // zero first (a formula that never comes closer ends at the last value tried there).
        for (var level = 0; level < 26 && distance == 0; level++)
            for (var side = 0; side < 2; side++)
            {
                var x = x0 + (side == 0 ? outward : -outward) * probe * Math.Pow(2, level);
                var away = Try(x);
                if (Met(away))
                    return true;
                if (Closer(away, first))
                {
                    (b, fb, distance) = (x, away!.Value, probe * Math.Pow(2, level));
                    break;
                }
            }
        if (distance == 0)
            return false;
        var limit = 10 * distance;
        while (trials < 100)
        {
            if (b == a || fb == fa)
                return false;
            var step = -fb / ((fb - fa) / (b - a));
            var cut = Math.Abs(step) > limit;
            if (cut)
                step = Math.CopySign(limit, step);
            var x = b + step;
            var away = Try(x);
            if (Met(away))
                return true;
            if (Closer(away, fb))
            {
                if (cut)
                    limit *= 2;
                (a, fa, b, fb) = (b, fb, x, away!.Value);
                continue;
            }
            // measured: a step that brings the formula no closer is halved toward the last value up to 47 times; where
            // halving finds nothing closer it doubles the step from there on. Halving that leaves the formula as the trial
            // before or the last value left it goes on past 47 times, and the search ends after 52 trials in all
            // (measured 52, at times 53).
            var closer = false;
            var stalled = false;
            var before = away;
            for (var halving = 0; !closer && (halving < 47 || stalled); halving++)
            {
                if (trials >= 100)
                    return false;
                x = b + Math.ScaleB(step, -halving - 1);
                away = Try(x);
                if (Met(away))
                    return true;
                closer = Closer(away, fb);
                stalled = away == before || away == fb;
                before = away;
                if (!closer && stalled && trials >= 52)
                    return false;
            }
            for (var doubling = 1; !closer; doubling++)
            {
                if (trials >= 100)
                    return false;
                x = b + Math.ScaleB(step, doubling);
                away = Try(x);
                if (Met(away))
                    return true;
                closer = Closer(away, fb);
            }
            limit = 2 * Math.Abs(x - b);
            (a, fa, b, fb) = (b, fb, x, away!.Value);
        }
        return false;
    }

    /// <summary>Goal seek with cells in A1 notation, see <see cref="GoalSeek(int, int, double, int, int)"/>.</summary>
    public bool GoalSeek(string cell, double goal, string changingCell)
    {
        var (at, changing) = (CellRef.Parse(cell), CellRef.Parse(changingCell));
        return GoalSeek(at.Row, at.Column, goal, changing.Row, changing.Column);
    }
}
