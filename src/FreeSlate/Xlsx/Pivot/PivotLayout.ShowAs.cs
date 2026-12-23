namespace FreeSlate.Xlsx.Pivot;

// Values shown as Excel shows them besides their sums ("Show Values As"): shares of totals, differences from an item,
// running totals, ranks and the index. The rules for empty values and for lines above the base field are Excel's,
// measured (tests/corpus/xlsx/questions/pivot p025 to p035, p084 to p094).
sealed partial class PivotLayout
{
    /// <summary>The value of a data field where two nodes meet, by the data field's own function (no subtotal's).</summary>
    CellValue Plain(Node row, Node column, int d)
    {
        if (answers != null)
            return answers.Plain(row, column, d);
        var data = definition.DataFields[d];
        if ((uint)data.Field < (uint)cacheFields.Count && cacheFields[data.Field].IsCalculated)
            return Calculated(row, column, data.Field);
        return Combined(row, column, data.Field).Result(data.Function, onlyCounts);
    }

    /// <summary>The value of a data field where two nodes meet, shown as the data field says.</summary>
    internal CellValue Shown(Node row, Node column, int d) =>
        definition.DataFields[d].ShowAs == PivotShowAs.Normal ? Plain(row, column, d) : Shown(row, column, d, Plain(row, column, d));

    /// <summary>A value shown as the data field says: <paramref name="value"/> is the cell's own.</summary>
    CellValue Shown(Node row, Node column, int d, CellValue value)
    {
        var data = definition.DataFields[d];
        switch (data.ShowAs)
        {
            case PivotShowAs.PercentOfTotal:
                return Share(value, Plain(Rows.Root, Columns.Root, d));
            case PivotShowAs.PercentOfRow:
                return Share(value, Plain(row, Columns.Root, d));
            case PivotShowAs.PercentOfColumn:
                return Share(value, Plain(Rows.Root, column, d));
            case PivotShowAs.PercentOfParentRow:
                return Share(value, Plain(row.Parent ?? row, column, d));
            case PivotShowAs.PercentOfParentColumn:
                return Share(value, Plain(row, column.Parent ?? column, d));
            case PivotShowAs.Index:
                return Index(value, Plain(row, Columns.Root, d), Plain(Rows.Root, column, d), Plain(Rows.Root, Columns.Root, d));
        }
        // The others are taken along a base field, on whichever axis it stands; one the table does not show has none.
        var rows = Rows.Fields.Contains(data.BaseField);
        if (!rows && !Columns.Fields.Contains(data.BaseField))
            return CellError.NotAvailable;
        var (node, other) = rows ? (row, column) : (column, row);
        // The node of the base field the cell lies in; none for a line above the base field (a subtotal, the grand total).
        var below = new List<int>();
        var at = node;
        while (at != null && at.Field != data.BaseField)
        {
            below.Add(at.Place);
            at = at.Parent;
        }
        if (at?.Parent == null)
            return CellValue.Empty;
        below.Reverse();
        var siblings = at.Parent.Children;
        var index = siblings.IndexOf(at);
        CellValue At(Node sibling) => Inside(sibling, below) is { } same ? rows ? Plain(same, other, d) : Plain(other, same, d) : CellValue.Empty;
        switch (data.ShowAs)
        {
            case PivotShowAs.PercentOfParent:
                return Share(value, rows ? Plain(at, other, d) : Plain(other, at, d), emptyWhole: true);
            case PivotShowAs.RunningTotal:
            case PivotShowAs.PercentOfRunningTotal:
            {
                var sums = Running(siblings, below, other, rows, d);
                return data.ShowAs == PivotShowAs.RunningTotal ? sums[index] : Share(sums[index], sums[^1], emptyWhole: true);
            }
            case PivotShowAs.RankAscending:
            case PivotShowAs.RankDescending:
            {
                if (!value.IsNumber)
                    return value.IsError ? value : CellValue.Empty;
                var rank = 1;
                foreach (var sibling in siblings)
                {
                    var their = At(sibling);
                    if (their.IsNumber && (data.ShowAs == PivotShowAs.RankAscending ? their.Number < value.Number : their.Number > value.Number))
                        rank++;
                }
                return rank;
            }
        }
        // Difference, percent and percent difference from a base item: a fixed one, or the one before or after.
        var baseIndex = data.BaseItem switch
        {
            DataDefinition.PreviousItem => Math.Max(index - 1, 0),
            DataDefinition.NextItem => Math.Min(index + 1, siblings.Count - 1),
            _ => siblings.FindIndex(s => s.Place == data.BaseItem),
        };
        // A base item the cell's group lacks (no records of it there, or none at all) makes the value #N/A.
        if (baseIndex < 0)
            return CellError.NotAvailable;
        var isBase = baseIndex == index;
        var baseValue = isBase ? CellValue.Empty : At(siblings[baseIndex]);
        return data.ShowAs switch
        {
            PivotShowAs.Difference => isBase ? CellValue.Empty : Difference(value, baseValue),
            PivotShowAs.Percent => isBase ? value.IsEmpty ? CellValue.Empty : value.IsError ? value : 1 : Ratio(value, baseValue),
            PivotShowAs.PercentDifference => isBase ? CellValue.Empty : RatioOfDifference(value, baseValue),
            _ => value,
        };
    }

    /// <summary>The node in the same place below another node of the base field: its items' places followed down; null where it has none.</summary>
    static Node? Inside(Node node, List<int> places)
    {
        foreach (var place in places)
        {
            Node? found = null;
            foreach (var child in node.Children)
            {
                if (child.Place == place)
                {
                    found = child;
                    break;
                }
            }
            if (found == null)
                return null;
            node = found;
        }
        return node;
    }

    readonly Dictionary<(int Parent, string Below, int Other, int Data), CellValue[]> running = [];

    /// <summary>The running totals along the items of the base field (their shown values summed up, an empty one adding nothing).</summary>
    CellValue[] Running(List<Node> siblings, List<int> below, Node other, bool rows, int d)
    {
        var key = (siblings.Count > 0 ? siblings[0].Parent!.Id : -1, string.Join(',', below), other.Id, d);
        if (running.TryGetValue(key, out var known))
            return known;
        var sums = new CellValue[siblings.Count];
        CellValue sum = 0;
        for (var i = 0; i < siblings.Count; i++)
        {
            if (!sum.IsError && Inside(siblings[i], below) is { } same)
            {
                var value = rows ? Plain(same, other, d) : Plain(other, same, d);
                if (value.IsError)
                    sum = value;
                else if (value.IsNumber)
                    sum = sum.Number + value.Number;
            }
            sums[i] = sum;
        }
        running[key] = sums;
        return sums;
    }

    /// <summary>A value as a share of a whole: an empty value is none of it (0), an empty whole leaves the cell empty.</summary>
    static CellValue Share(CellValue value, CellValue whole, bool emptyWhole = false)
    {
        if (value.IsError)
            return value;
        if (whole.IsError)
            return whole;
        if (!whole.IsNumber)
            return emptyWhole || !value.IsNumber ? CellValue.Empty : CellError.DivisionByZero;
        var part = value.IsNumber ? value.Number : 0;
        if (whole.Number == 0)
            return value.IsNumber || !emptyWhole ? CellError.DivisionByZero : CellValue.Empty;
        return part / whole.Number;
    }

    /// <summary>The index: how much more a value weighs than its row's and column's totals let expect.</summary>
    static CellValue Index(CellValue value, CellValue row, CellValue column, CellValue total)
    {
        foreach (var error in (ReadOnlySpan<CellValue>)[value, row, column, total])
        {
            if (error.IsError)
                return error;
        }
        if (!row.IsNumber || !column.IsNumber || !total.IsNumber)
            return CellValue.Empty;
        var part = value.IsNumber ? value.Number : 0;
        var divisor = row.Number * column.Number;
        return divisor == 0 ? CellError.DivisionByZero : part * total.Number / divisor;
    }

    static CellValue Difference(CellValue value, CellValue against)
    {
        if (value.IsError)
            return value;
        if (against.IsError)
            return against;
        if (!value.IsNumber && !against.IsNumber)
            return CellValue.Empty;
        return (value.IsNumber ? value.Number : 0) - (against.IsNumber ? against.Number : 0);
    }

    /// <summary>A value as a share of the base item's: #NULL! where the value is empty, nothing where the base item's is.</summary>
    static CellValue Ratio(CellValue value, CellValue against)
    {
        if (value.IsError)
            return value;
        if (against.IsError)
            return against;
        if (!value.IsNumber)
            return CellError.Null;
        if (!against.IsNumber)
            return CellValue.Empty;
        return against.Number == 0 ? CellError.DivisionByZero : value.Number / against.Number;
    }

    static CellValue RatioOfDifference(CellValue value, CellValue against)
    {
        if (value.IsError)
            return value;
        if (against.IsError)
            return against;
        if (!value.IsNumber)
            return CellError.Null;
        if (!against.IsNumber)
            return CellValue.Empty;
        return against.Number == 0 ? CellError.DivisionByZero : (value.Number - against.Number) / against.Number;
    }
}
