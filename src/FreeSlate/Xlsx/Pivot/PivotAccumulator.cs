namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// What a summary function needs of a set of values, gathered value by value or from the sets of the items inside
/// an item. Excel's sums of subtotals and grand totals are those of the items' sums, in the order the items are shown;
/// this keeps that order.
/// </summary>
struct PivotAccumulator
{
    /// <summary>Whether a record was gathered at all (even one without a value).</summary>
    public bool Any;

    /// <summary>The values that are not blank: numbers, texts, logical values and errors (the count of Count).</summary>
    public int Count;

    /// <summary>The numbers among them (dates are numbers).</summary>
    public int Numbers;

    public double Sum;
    public double Product;
    public double Max;
    public double Min;

    /// <summary>The mean and the sum of the squares of the differences from it (for variances), merged as sets are.</summary>
    public double Mean;
    public double Squares;

    /// <summary>The first error among the values: a summary of a set with an error is that error.</summary>
    public CellError? Error;

    /// <summary>Whether the set was made of others (a subtotal): a count of one with an error is that error, a count of records counts it.</summary>
    public bool Merged;

    public void Add(PivotValue value)
    {
        Any = true;
        switch (value.Kind)
        {
            case PivotValueKind.Missing:
                return;
            case PivotValueKind.Error:
                Error ??= value.Error;
                Count++;
                return;
            case PivotValueKind.Number:
            case PivotValueKind.Date:
                var number = value.Number;
                Count++;
                if (Numbers == 0)
                {
                    (Sum, Product, Max, Min, Mean, Squares) = (number, number, number, number, number, 0);
                    Numbers = 1;
                    return;
                }
                Numbers++;
                Sum += number;
                Product *= number;
                Max = Math.Max(Max, number);
                Min = Math.Min(Min, number);
                var delta = number - Mean;
                Mean += delta / Numbers;
                Squares += delta * (number - Mean);
                return;
            default:
                Count++;
                return;
        }
    }

    /// <summary>Takes in another set's values, as if they had been gathered after this one's.</summary>
    public void Merge(in PivotAccumulator other)
    {
        if (!other.Any)
            return;
        Any = true;
        Merged = true;
        Count += other.Count;
        Error ??= other.Error;
        if (other.Numbers == 0)
            return;
        if (Numbers == 0)
        {
            (Numbers, Sum, Product, Max, Min, Mean, Squares) = (other.Numbers, other.Sum, other.Product, other.Max, other.Min, other.Mean, other.Squares);
            return;
        }
        var total = Numbers + other.Numbers;
        var delta = other.Mean - Mean;
        Squares += other.Squares + delta * delta * Numbers * other.Numbers / total;
        Mean += delta * other.Numbers / total;
        Numbers = total;
        Sum += other.Sum;
        Product *= other.Product;
        Max = Math.Max(Max, other.Max);
        Min = Math.Min(Min, other.Min);
    }

    /// <summary>The summary a function makes of the values; empty for a set without records.</summary>
    /// <param name="function">The function.</param>
    /// <param name="onlyCounts">
    /// Whether all the table's data fields count: only then are totals that count values with errors numbers. Beside a sum
    /// they are the error, though the counts of single items are not (measured: p041, p162 to p165).
    /// </param>
    public readonly CellValue Result(PivotFunction function, bool onlyCounts)
    {
        // Records without values show nothing; an error stands for the summary, but for a count of records (measured).
        if (!Any || Count == 0)
            return CellValue.Empty;
        if (Error is { } error && (Merged && !onlyCounts || function is not (PivotFunction.Count or PivotFunction.CountNumbers)))
            return error;
        return function switch
        {
            PivotFunction.Sum => Sum,
            PivotFunction.Count => Count,
            PivotFunction.CountNumbers => Numbers,
            PivotFunction.Average => Numbers == 0 ? CellError.DivisionByZero : Sum / Numbers,
            PivotFunction.Max => Numbers == 0 ? 0 : Max,
            PivotFunction.Min => Numbers == 0 ? 0 : Min,
            PivotFunction.Product => Numbers == 0 ? 0 : Product,
            PivotFunction.Var => Numbers < 2 ? CellError.DivisionByZero : Squares / (Numbers - 1),
            PivotFunction.VarP => Numbers < 1 ? CellError.DivisionByZero : Squares / Numbers,
            PivotFunction.StdDev => Numbers < 2 ? CellError.DivisionByZero : Math.Sqrt(Squares / (Numbers - 1)),
            PivotFunction.StdDevP => Numbers < 1 ? CellError.DivisionByZero : Math.Sqrt(Squares / Numbers),
            _ => Sum,
        };
    }
}

/// <summary>Values of a cache the same item: of the same kind and value, texts with letters in either case.</summary>
sealed class PivotValueComparer : IEqualityComparer<PivotValue>
{
    public static readonly PivotValueComparer Instance = new();

    public bool Equals(PivotValue a, PivotValue b)
    {
        if (a.Kind != b.Kind)
            return false;
        return a.Kind switch
        {
            PivotValueKind.Text => string.Equals(Casing.Folded(a.Text), Casing.Folded(b.Text), StringComparison.Ordinal),
            PivotValueKind.Missing => true,
            _ => a.Number.Equals(b.Number),
        };
    }

    public int GetHashCode(PivotValue value) => value.Kind switch
    {
        PivotValueKind.Text => HashCode.Combine(value.Kind, Casing.Folded(value.Text)),
        PivotValueKind.Missing => 0,
        _ => HashCode.Combine(value.Kind, value.Number),
    };
}
