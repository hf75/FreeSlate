namespace FreeSlate.Xlsx.Calc;

// Matrices: determinants, inverses and products, the unit matrix, and the sums over the items of two arrays. Excel
// works them out on its processor's 64 binary digits and keeps each result in 53, so every step is rounded twice
// (Arithmetic): the last digits of determinants and inverses show it.
static partial class Functions
{
    static void RegisterMatrices()
    {
        Set("MDETERM", static (ref Args a) =>
        {
            if (!Matrix(ref a, 0, out var matrix, out var rows, out var columns, out var failure))
                return failure;
            return rows != columns ? Value.BadValue : Determinant(matrix, rows);
        });
        Set("MINVERSE", static (ref Args a) =>
        {
            if (!Matrix(ref a, 0, out var matrix, out var rows, out var columns, out var failure))
                return failure;
            if (rows != columns)
                return Value.BadValue;
            // A matrix with no inverse is #NUM!, and so is one whose inverse has an item beyond the largest number
            // (measured: MINVERSE({1,1E300;0,1E-10}) is #NUM! as a whole).
            var inverse = new ArrayValue(rows, rows);
            return Invert(matrix, rows, inverse.Held) ? Value.Of(inverse) : Value.BadNumber;
        });
        // The first matrix is read before the second, and both before their sizes are compared (measured:
        // MMULT({1,2,3},A20:B21) with #N/A in A20:B21 is #N/A, though three columns meet two rows).
        Set("MMULT", static (ref Args a) =>
        {
            if (!Matrix(ref a, 0, out var left, out var rows, out var inner, out var failure)
                || !Matrix(ref a, 1, out var right, out var between, out var columns, out failure))
                return failure;
            if (inner != between)
                return Value.BadValue;
            if ((long)rows * columns > ArrayValue.Largest)
                return Value.BadNumber;
            var product = new ArrayValue(rows, columns);
            var held = product.Held;
            for (var r = 0; r < rows; r++)
            {
                for (var c = 0; c < columns; c++)
                {
                    // The products added from the first on (measured: MMULT({1E20,1,-1E20},{1;1;1}) is 0,
                    // MMULT({1E20,-1E20,1},{1;1;1}) 1); an item beyond the largest number makes the whole #NUM!.
                    var sum = 0.0;
                    for (var k = 0; k < inner; k++)
                        sum = Arithmetic.Add(sum, Arithmetic.Multiply(left[r * inner + k], right[k * columns + c]));
                    if (!double.IsFinite(sum))
                        return Value.BadNumber;
                    held[r * columns + c] = Value.Of(sum);
                }
            }
            return Value.Of(product);
        });
        // The size is cut toward zero, without any room below a whole number (measured: MUNIT(2.99999999999) has two
        // rows), and must be one at least; a logical value is a number here (MUNIT(TRUE) is 1).
        Set("MUNIT", static (ref Args a) =>
        {
            var size = Math.Truncate(a.Number(0));
            if (a.Failed)
                return a.Failure;
            if (size < 1)
                return Value.BadValue;
            if (size * size > ArrayValue.Largest)
                return Value.BadNumber;
            var n = (int)size;
            var unit = new ArrayValue(n, n);
            var held = unit.Held;
            held.Fill(Value.Zero);
            for (var i = 0; i < n; i++)
                held[i * n + i] = Value.Of(1);
            return Value.Of(unit);
        });

        Set("SUMX2MY2", static (ref Args a) => SumOverPairs(ref a, static (x, y) =>
            Arithmetic.Subtract(Arithmetic.Multiply(x, x), Arithmetic.Multiply(y, y))));
        Set("SUMX2PY2", static (ref Args a) => SumOverPairs(ref a, static (x, y) =>
            Arithmetic.Add(Arithmetic.Multiply(x, x), Arithmetic.Multiply(y, y))));
        Set("SUMXMY2", static (ref Args a) => SumOverPairs(ref a, static (x, y) =>
        {
            var difference = Arithmetic.Subtract(x, y);
            return Arithmetic.Multiply(difference, difference);
        }));
    }

    /// <summary>
    /// The numbers of a matrix given to MDETERM, MINVERSE or MMULT, row by row. Anything that is no number is wrong:
    /// an error value is the result, a text (even one that reads as a number), a logical value or an empty cell
    /// #VALUE!, whichever comes first in reading order (measured: MDETERM({1,"a";#N/A,4}) is #VALUE!,
    /// MDETERM({#N/A,"a";1,4}) #N/A), and before the shape counts (MDETERM({1,#N/A,3;4,5,6}) is #N/A).
    /// </summary>
    static bool Matrix(ref Args a, int index, out double[] numbers, out int rows, out int columns, out Value failure)
    {
        numbers = [];
        (rows, columns) = (0, 0);
        if (!a.E.ToArray(a[index], out var array, out failure))
            return false;
        (rows, columns) = (array.Rows, array.Columns);
        numbers = new double[(long)rows * columns];
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                var item = array[r, c];
                if (item.Kind != Kind.Number)
                {
                    failure = item.IsError ? item : Value.BadValue;
                    return false;
                }
                numbers[r * columns + c] = item.Number;
            }
        }
        return true;
    }

    /// <summary>
    /// The row whose item in a column is the largest by size, from the given row down; the first of several as large.
    /// Excel eliminates with this row as its pivot (Gaussian elimination with partial pivoting).
    /// </summary>
    static int PivotRow(double[] matrix, int n, int k)
    {
        var pivot = k;
        for (var i = k + 1; i < n; i++)
        {
            if (Math.Abs(matrix[i * n + k]) > Math.Abs(matrix[pivot * n + k]))
                pivot = i;
        }
        return pivot;
    }

    /// <summary>
    /// The determinant as Excel works it out: Gaussian elimination with partial pivoting, each row below the pivot
    /// less its quotient by the pivot times the pivot's row, and the product of the pivots in turn, its sign changed
    /// for every exchange of rows (measured: all of 2,300 determinants of 3 to 8 rows to the last bit, among them
    /// MDETERM({1,2,3;4,5,6;7,8,9}) 6.661338147750939E-16). A pivot of zero makes it zero. The first pivot is taken as
    /// it is, however small (MDETERM(EXP(-740)) is that number); the products after it are zero below the smallest
    /// normal number.
    /// </summary>
    static double Determinant(double[] matrix, int n)
    {
        var exchanged = false;
        for (var k = 0; k < n; k++)
        {
            var pivot = PivotRow(matrix, n, k);
            if (matrix[pivot * n + k] == 0)
                return 0;
            if (pivot != k)
            {
                for (var j = k; j < n; j++)
                    (matrix[k * n + j], matrix[pivot * n + j]) = (matrix[pivot * n + j], matrix[k * n + j]);
                exchanged = !exchanged;
            }
            Eliminate(matrix, n, k, false);
        }
        var determinant = matrix[0];
        for (var k = 1; k < n; k++)
            determinant = Arithmetic.Multiply(determinant, matrix[k * n + k]);
        return exchanged ? -determinant : determinant;
    }

    /// <summary>The rows below row k less their quotient by the pivot times row k, from column k+1 on; the quotients are kept in column k if asked for.</summary>
    static void Eliminate(double[] matrix, int n, int k, bool keep)
    {
        var pivot = matrix[k * n + k];
        for (var i = k + 1; i < n; i++)
        {
            var factor = Arithmetic.Divide(matrix[i * n + k], pivot);
            if (keep)
                matrix[i * n + k] = factor;
            for (var j = k + 1; j < n; j++)
                matrix[i * n + j] = Arithmetic.Subtract(matrix[i * n + j], Arithmetic.Multiply(factor, matrix[k * n + j]));
        }
    }

    /// <summary>
    /// The inverse as Excel works it out: the matrix split into a lower and an upper triangle by the same elimination
    /// as the determinant's (an LU decomposition with partial pivoting), then each column of the unit matrix solved
    /// for, down through the lower triangle and up through the upper, each item less the products of those before it
    /// in turn and divided by the diagonal last (measured: 719 items of 18 inverses to the last bit, among them
    /// MINVERSE({1,2;3,4}) -1.9999999999999998, 0.9999999999999999, 1.4999999999999998, -0.4999999999999999).
    /// False for a pivot of zero or an item that is no finite number.
    /// </summary>
    static bool Invert(double[] matrix, int n, Span<Value> inverse)
    {
        // Which row of the matrix each row is now.
        var rows = new int[n];
        for (var i = 0; i < n; i++)
            rows[i] = i;
        for (var k = 0; k < n; k++)
        {
            var pivot = PivotRow(matrix, n, k);
            if (matrix[pivot * n + k] == 0)
                return false;
            if (pivot != k)
            {
                for (var j = 0; j < n; j++)
                    (matrix[k * n + j], matrix[pivot * n + j]) = (matrix[pivot * n + j], matrix[k * n + j]);
                (rows[k], rows[pivot]) = (rows[pivot], rows[k]);
            }
            Eliminate(matrix, n, k, true);
        }
        var solution = new double[n];
        for (var column = 0; column < n; column++)
        {
            for (var i = 0; i < n; i++)
            {
                var sum = rows[i] == column ? 1.0 : 0.0;
                for (var j = 0; j < i; j++)
                    sum = Arithmetic.Subtract(sum, Arithmetic.Multiply(matrix[i * n + j], solution[j]));
                solution[i] = sum;
            }
            for (var i = n - 1; i >= 0; i--)
            {
                var sum = solution[i];
                for (var j = i + 1; j < n; j++)
                    sum = Arithmetic.Subtract(sum, Arithmetic.Multiply(matrix[i * n + j], solution[j]));
                solution[i] = Arithmetic.Divide(sum, matrix[i * n + i]);
                if (!double.IsFinite(solution[i]))
                    return false;
            }
            for (var i = 0; i < n; i++)
                inverse[i * n + column] = Value.Of(solution[i]);
        }
        return true;
    }

    /// <summary>
    /// SUMX2MY2, SUMX2PY2 and SUMXMY2: the sum of a term of each two items at one place of two arrays, counted row by
    /// row, whatever their shapes (measured: SUMX2MY2({1,2;3,4},{1,2,3,4}) is 0). The arguments are looked at in turn,
    /// an error value given is the result, a single empty cell #VALUE! (SUMX2MY2(Z99,1/0) is #VALUE!, and so is
    /// SUMX2MY2(A1:A2,Z99)); then arrays of different counts are #N/A (SUMX2MY2(D5:F5,{1,2}) though D5:F5 holds
    /// #DIV/0!); then an error value among the items of the first array, or a range among them #NUM!, then the same of
    /// the second (SUMX2MY2(OFFSET(A1,{0;1},0),{1;2}) is #NUM!). Two items of which one is no number are passed over
    /// (a text that reads as one too); an array without any number is #DIV/0! (SUMX2MY2("2",1)), though one whose
    /// numbers all meet no number gives 0 (SUMX2MY2({1,"a"},{"b",2})).
    /// </summary>
    static Value SumOverPairs(ref Args a, Func<double, double, double> term)
    {
        var arrays = new ArrayValue[2];
        for (var i = 0; i < 2; i++)
        {
            if (!a.E.ToArray(a[i], out arrays[i], out var failure))
                return failure;
            if (a[i].Kind == Kind.Reference && a[i].Reference.IsSingleCell && arrays[i][0, 0].Kind == Kind.Empty)
                return Value.BadValue;
        }
        var (xs, ys) = (arrays[0], arrays[1]);
        if (xs.Count != ys.Count)
            return Value.NA;
        foreach (var array in arrays)
        {
            var ranges = array.HasReferences;
            for (long i = 0; i < array.Count; i++)
            {
                var item = array.At(i);
                if (item.IsError)
                    return item;
                ranges |= item.IsReference;
            }
            // Ranges among the items (OFFSET given several rows) are #NUM!, after the array's error values and
            // before the next array's (measured: SUMX2MY2(OFFSET(A1,{0;1},0),{1;#N/A}) is #NUM!).
            if (ranges)
                return Value.BadNumber;
        }
        var (anyX, anyY) = (false, false);
        var sum = 0.0;
        for (long i = 0; i < xs.Count; i++)
        {
            var (x, y) = (xs.At(i), ys.At(i));
            anyX |= x.Kind == Kind.Number;
            anyY |= y.Kind == Kind.Number;
            if (x.Kind == Kind.Number && y.Kind == Kind.Number)
                sum = Arithmetic.Add(sum, term(x.Number, y.Number));
        }
        return anyX && anyY ? Value.Of(sum) : Value.DivisionByZero;
    }
}
