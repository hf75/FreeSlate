namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// A line fitted to points by least squares the way Excel's LINEST fits it, measured to the last digit on its whole
/// table of statistics (tests/corpus/xlsx/questions/stats/40-linest and after): with a constant, the y values and each
/// x variable are first taken less their means (plain sums over the count), and a column of ones stands before them;
/// then a QR decomposition by Householder reflections with the columns pivoted, the one with the most left of its sum of
/// squares first (the column of ones always first, the first of equal ones), and the coefficients by back substitution.
/// Which of equal ones is the first goes by the places the columns have come to: the column of ones stands behind the x
/// variables and changes places with the first of them, and every column taken with the one at its row (measured with
/// columns given twice and more, edges/18-lines-in-lines: of three equal ones the second counts, without a constant the
/// first; of B, C, C with B the greatest the last). What is left of a sum of squares is the sum less the square of each
/// row done with, not added up anew: only so the same of B, C and B + C is dropped as Excel drops.
/// </summary>
sealed class LeastSquares
{
    /// <summary>
    /// What may be left of a column's sum of squares, as a part of all of it, for the column to count: one that lies so
    /// nearly in the others is dropped, its coefficient and standard error 0, and it takes no degree of freedom
    /// (measured between 4.5259E-13 and 4.5687E-13, which holds 2^-41). A column that is zero from the start is not
    /// dropped: it takes its row and its degree of freedom with a coefficient of 0.
    /// </summary>
    static readonly double Collinear = Math.ScaleB(1.0, -41);

    /// <summary>The coefficient of each x variable, in their order; 0 for one dropped.</summary>
    public readonly double[] Slopes;

    /// <summary>The constant: the mean of y less the coefficients times the means of the x variables; 0 without one.</summary>
    public double Intercept;

    /// <summary>The standard errors of the coefficients and of the constant, where statistics were asked for.</summary>
    public readonly double[] SlopeErrors;
    public double InterceptError;

    /// <summary>The coefficient of determination, the standard error of y, the F statistic (NaN where there is none: #NUM!),
    /// the degrees of freedom and the sums of squares of the regression and of the residuals.</summary>
    public double Determination, ErrorY, F, Freedom, Regression, Residual;

    LeastSquares(int variables)
    {
        Slopes = new double[variables];
        SlopeErrors = new double[variables];
    }

    /// <summary>Fits y on the x variables (each as many values as y), with or without a constant.</summary>
    public static LeastSquares Fit(double[] y, double[][] x, bool constant, bool statistics)
    {
        int n = y.Length, k = x.Length;
        var fit = new LeastSquares(k);
        var offset = constant ? 1 : 0;
        var p = k + offset;
        var columns = new double[p][];
        var target = (double[])y.Clone();
        var meanY = 0.0;
        var meanX = new double[k];
        if (constant)
        {
            meanY = Mean(y);
            for (var i = 0; i < n; i++)
                target[i] = y[i] - meanY;
            columns[0] = new double[n];
            System.Array.Fill(columns[0], 1.0);
            for (var j = 0; j < k; j++)
            {
                meanX[j] = Mean(x[j]);
                var centered = new double[n];
                for (var i = 0; i < n; i++)
                    centered[i] = x[j][i] - meanX[j];
                columns[j + 1] = centered;
            }
        }
        else
        {
            for (var j = 0; j < k; j++)
                columns[j] = (double[])x[j].Clone();
        }
        var original = new double[p];
        for (var j = 0; j < p; j++)
            original[j] = Squares(columns[j], 0);
        var squares = (double[])original.Clone();

        // The decomposition: R row by row (by the columns' numbers), the diagonal apart, the columns in the order taken.
        var r = new double[p, p];
        var diagonal = new double[p];
        var taken = new List<(int Column, int Row)>(p);
        var remaining = new List<int>(p);
        for (var j = 0; j < p; j++)
            remaining.Add(j);
        if (constant && k > 1)
        {
            // The first x variable has changed places with the column of ones, which stood last.
            remaining.RemoveAt(1);
            remaining.Add(1);
        }
        var row = 0;
        var first = true;
        while (remaining.Count > 0)
        {
            var place = 0;
            if (!(constant && first))
            {
                var most = double.NaN;
                for (var candidate = 0; candidate < remaining.Count; candidate++)
                {
                    var left = squares[remaining[candidate]];
                    if (double.IsNaN(most) || left > most)
                        (place, most) = (candidate, left);
                }
            }
            first = false;
            var j = remaining[place];
            remaining[place] = remaining[0];
            remaining.RemoveAt(0);
            var column = columns[j];
            var rest = row < n ? Squares(column, row) : 0;
            if (row >= n || rest < original[j] * Collinear)
                continue;
            var sigma = Squares(column, row + 1);
            var mu = Math.Sqrt(Squares(column, row));
            if (mu == 0)
            {
                // A column of zeros: no reflection, but it takes its row.
                diagonal[j] = 0;
                foreach (var other in remaining)
                    r[row, other] = columns[other][row];
                taken.Add((j, row++));
                continue;
            }
            // The reflection takes the column to the side away from its value at the row, a zero there counting as
            // below zero (measured: only so is the residual of LINEST({1;2;3;5},{1,2;2,4;3,6;4,8},TRUE,TRUE) 0.3 and
            // the base of LOGEST({2,4,8,16},{1,2,3,4},TRUE,TRUE) 2, both to the last digit).
            var alpha = column[row] > 0 ? -mu : mu;
            var v0 = column[row] - alpha;
            var vv = v0 * v0 + sigma;
            foreach (var other in remaining)
                Reflect(columns[other], column, row, v0, vv);
            Reflect(target, column, row, v0, vv);
            diagonal[j] = alpha;
            foreach (var other in remaining)
            {
                r[row, other] = columns[other][row];
                squares[other] -= columns[other][row] * columns[other][row];
            }
            taken.Add((j, row++));
        }

        // The coefficients from the last column taken back to the first.
        var m = taken.Count;
        var coefficients = new double[p];
        for (var t = m - 1; t >= 0; t--)
        {
            var (j, at) = taken[t];
            var s = 0.0;
            for (var u = t + 1; u < m; u++)
                s += r[at, taken[u].Column] * coefficients[taken[u].Column];
            coefficients[j] = diagonal[j] != 0 ? (target[at] - s) / diagonal[j] : 0;
        }
        for (var j = 0; j < k; j++)
            fit.Slopes[j] = coefficients[j + offset];
        if (constant)
        {
            var b = meanY;
            for (var j = 0; j < k; j++)
                b -= fit.Slopes[j] * meanX[j];
            fit.Intercept = b;
        }
        if (!statistics)
            return fit;

        // The statistics: what the rows not taken leave of y is the residual, the rest of y's squares the regression.
        var freedom = n - row;
        var residual = 0.0;
        if (freedom > 0)
        {
            for (var i = row; i < n; i++)
                residual += target[i] * target[i];
        }
        var total = 0.0;
        for (var i = 0; i < n; i++)
        {
            var d = constant ? y[i] - meanY : y[i];
            total += d * d;
        }
        var regression = total - residual;
        fit.Residual = residual;
        fit.Regression = regression;
        fit.Freedom = freedom;
        fit.Determination = total != 0 ? regression / total : 1;
        fit.ErrorY = freedom > 0 ? Math.Sqrt(residual / freedom) : 0;
        // F has no value for a perfect fit, without degrees of freedom or without a variable (measured: #NUM!).
        var variables = row - offset;
        fit.F = freedom > 0 && residual != 0 && variables > 0 ? regression / variables / (residual / freedom) : double.NaN;

        // The standard errors from the inverse of R, column by column by back substitution: each coefficient's from
        // the squares of its row, the constant's from the covariances of the coefficients.
        var inverse = new double[m, m];
        var z = new double[m];
        for (var c = 0; c < m; c++)
        {
            for (var t = m - 1; t >= 0; t--)
            {
                var (j, at) = taken[t];
                var s = 0.0;
                for (var u = t + 1; u < m; u++)
                    s += r[at, taken[u].Column] * z[u];
                z[t] = diagonal[j] != 0 ? ((t == c ? 1 : 0) - s) / diagonal[j] : 0;
            }
            for (var t = 0; t < m; t++)
                inverse[t, c] = z[t];
        }
        for (var t = 0; t < m; t++)
        {
            var j = taken[t].Column;
            if (j < offset)
                continue;
            var d = 0.0;
            for (var u = 0; u < m; u++)
                d += inverse[t, u] * inverse[t, u];
            fit.SlopeErrors[j - offset] = freedom > 0 ? Math.Sqrt(residual * d / freedom) : 0;
        }
        if (constant && freedom > 0)
        {
            // The constant is the mean of y less the coefficients times the means of x, so its variance is that of
            // the column of ones' coefficient, plus each mean squared times its coefficient's variance, plus twice
            // each two means times their coefficients' covariance, less twice each mean times its coefficient's
            // covariance with the column of ones; added in this order, the variables in their own order, each
            // covariance the residual times the product of two rows of the inverse over the degrees of freedom
            // (measured to the last digit on 80 constants, among them nearly collinear variables where any other
            // order of adding is far off).
            var place = new int[p];
            for (var t = 0; t < m; t++)
                place[taken[t].Column] = t;
            var used = new List<int>(m);
            for (var j = 1; j < p; j++)
            {
                if (place[j] > 0)
                    used.Add(place[j]);
            }
            var variance = Covariance(inverse, m, 0, 0, residual, freedom);
            foreach (var t in used)
            {
                var mean = meanX[taken[t].Column - 1];
                variance += mean * mean * Covariance(inverse, m, t, t, residual, freedom);
            }
            for (var one = 0; one < used.Count; one++)
            {
                var meanOne = meanX[taken[used[one]].Column - 1];
                for (var two = one + 1; two < used.Count; two++)
                {
                    var meanTwo = meanX[taken[used[two]].Column - 1];
                    variance += 2.0 * (meanOne * meanTwo * Covariance(inverse, m, used[one], used[two], residual, freedom));
                }
            }
            foreach (var t in used)
                variance -= 2.0 * (meanX[taken[t].Column - 1] * Covariance(inverse, m, 0, t, residual, freedom));
            fit.InterceptError = Math.Sqrt(variance);
        }
        return fit;
    }

    /// <summary>The covariance of the coefficients taken at <paramref name="t"/> and <paramref name="s"/>: the residual
    /// times the product of their rows of R's inverse, over the degrees of freedom.</summary>
    static double Covariance(double[,] inverse, int m, int t, int s, double residual, int freedom)
    {
        var product = 0.0;
        for (var u = 0; u < m; u++)
            product += inverse[t, u] * inverse[s, u];
        return residual * product / freedom;
    }

    static double Mean(double[] values)
    {
        var sum = 0.0;
        foreach (var value in values)
            sum += value;
        return sum / values.Length;
    }

    /// <summary>The sum of the squares of a column from a row on, added in order.</summary>
    static double Squares(double[] column, int from)
    {
        var sum = 0.0;
        for (var i = from; i < column.Length; i++)
            sum += column[i] * column[i];
        return sum;
    }

    /// <summary>
    /// Applies the reflection that takes <paramref name="source"/> from <paramref name="row"/> on to a multiple of the
    /// row's unit vector to <paramref name="column"/>: its vector is v0 at the row and the source's values below it,
    /// vv its square, the factor 2·(v·a)/vv.
    /// </summary>
    static void Reflect(double[] column, double[] source, int row, double v0, double vv)
    {
        var n = column.Length;
        var dot = v0 * column[row];
        for (var i = row + 1; i < n; i++)
            dot += source[i] * column[i];
        var factor = 2.0 * dot / vv;
        column[row] -= factor * v0;
        for (var i = row + 1; i < n; i++)
            column[i] -= factor * source[i];
    }
}
