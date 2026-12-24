using System.Text;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>A formula over the items of a pivot field, as calculated items have them: Region[East]+Region['West side'].</summary>
static class PivotFormula
{
    /// <summary>
    /// The formula with each item it names put as another text: an item stands behind its field's name in brackets, or
    /// alone; names of other characters stand between apostrophes. Null where the function given knows an item not.
    /// </summary>
    public static string? Items(string formula, Func<string?, string, string?> item) => Items(formula, (field, name, _) => item(field, name));

    /// <summary>The same, where the function gets to know as well whether an item is given by its place or its distance: a number without apostrophes, Region[1] and Region[-1].</summary>
    public static string? Items(string formula, Func<string?, string, bool, string?> item)
    {
        var text = new StringBuilder(formula.Length + 16);
        var i = 0;
        while (i < formula.Length)
        {
            var c = formula[i];
            if (c == '"')
            {
                var end = formula.IndexOf('"', i + 1);
                end = end < 0 ? formula.Length : end + 1;
                text.Append(formula, i, end - i);
                i = end;
            }
            else if (c == '\'' || c == '_' || char.IsLetter(c))
            {
                var name = Name(formula, ref i, bracket: false);
                if (i < formula.Length && formula[i] == '[')
                {
                    i++;
                    var quoted = i < formula.Length && formula[i] == '\'';
                    var inner = Name(formula, ref i, bracket: true);
                    var placed = !quoted && inner.TrimStart('+', '-') is { Length: > 0 and < 7 } digits && inner.Length - digits.Length < 2 && digits.All(char.IsAsciiDigit);
                    if (i >= formula.Length || formula[i] != ']' || item(name, inner, placed) is not { } found)
                        return null;
                    i++;
                    text.Append(found);
                    continue;
                }
                var next = i;
                while (next < formula.Length && formula[next] == ' ')
                    next++;
                if (c != '\'' && (next < formula.Length && formula[next] == '(' || name.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || name.Equals("FALSE", StringComparison.OrdinalIgnoreCase)))
                    text.Append(name);
                else if (item(null, name, false) is { } alone)
                    text.Append(alone);
                else
                    return null;
            }
            else if (c == '#' && errors.FirstOrDefault(e => string.CompareOrdinal(formula, i, e, 0, e.Length) == 0) is { } error)
            {
                // What an item left that is no more: #NAME?+Region[East].
                text.Append(error);
                i += error.Length;
            }
            else if (char.IsAsciiDigit(c) || c == '.')
            {
                // A number with its exponent: the letter in 1E+5 is no name.
                var end = i;
                while (end < formula.Length && (char.IsAsciiDigit(formula[end]) || formula[end] == '.'
                    || formula[end] is 'E' or 'e' || formula[end] is '+' or '-' && formula[end - 1] is 'E' or 'e'))
                    end++;
                text.Append(formula, i, end - i);
                i = end;
            }
            else
            {
                text.Append(c);
                i++;
            }
        }
        return text.ToString();
    }

    static readonly string[] errors = ["#NAME?", "#REF!", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!"];

    static string Name(string formula, ref int i, bool bracket)
    {
        if (i < formula.Length && formula[i] == '\'')
        {
            var quoted = new StringBuilder();
            i++;
            while (i < formula.Length)
            {
                if (formula[i] == '\'')
                {
                    if (i + 1 >= formula.Length || formula[i + 1] != '\'')
                        break;
                    i++;
                }
                quoted.Append(formula[i++]);
            }
            i = Math.Min(i + 1, formula.Length);
            return quoted.ToString();
        }
        var start = i;
        while (i < formula.Length && (bracket ? formula[i] != ']' : char.IsLetterOrDigit(formula[i]) || formula[i] is '_' or '.'))
            i++;
        return formula[start..i];
    }

    /// <summary>A field's or an item's name as a formula writes it: between apostrophes where it is no plain word.</summary>
    public static string Quoted(string name) =>
        name.Length > 0 && (char.IsLetter(name[0]) || name[0] == '_') && name.All(c => char.IsLetterOrDigit(c) || c is '_' or '.') ? name : "'" + name.Replace("'", "''", StringComparison.Ordinal) + "'";
}

// Calculated items: an item of a field a formula makes of the field's other items, cell by cell; the totals of a table
// that has some summarize the cells they stand for, the calculated ones with them (measured: p039, p134, p148, p149, p152).
sealed partial class PivotLayout
{
    /// <summary>The calculated items by their field and their place among the cache field's items: the formula, and which of them is the last where two meet.</summary>
    readonly Dictionary<(int Field, int Item), (string Formula, int Order)> itemFormulas = [];

    void ReadItemFormulas()
    {
        var main = cache.Main;
        var order = 0;
        foreach (var formula in cache.Root.Element(main + "calculatedItems")?.Elements(main + "calculatedItem") ?? [])
        {
            var reference = formula.Element(main + "pivotArea")?.Element(main + "references")?.Element(main + "reference");
            var field = reference == null ? null : PivotMarkup.Int(reference, "field");
            var item = reference?.Element(main + "x") is { } x ? PivotMarkup.Int(x, "v") ?? 0 : -1;
            if (field is { } f && item >= 0)
                itemFormulas[(f, item)] = (PivotMarkup.Decode((string?)formula.Attribute("formula")) ?? "", order++);
        }
    }

    /// <summary>Whether an item of a table field is a calculated one the cache has the formula of.</summary>
    bool IsCalculated(int field, ItemDefinition item) => item.Formula && itemFormulas.ContainsKey((field, item.Index));

    readonly Dictionary<(int Row, int Column, int Data), CellValue> withItems = [];

    /// <summary>The value of a data field where a row and a column meet, in a table with calculated items.</summary>
    CellValue ItemsValue(Node row, Node column, int d) => ItemsValue(row, column, definition.DataFields[d].Field, definition.DataFields[d].Function, d, 0);

    /// <summary>What a function makes of a field where a row and a column meet, in a table with calculated items; the values are kept under a number of the field and the function.</summary>
    CellValue ItemsValue(Node row, Node column, int summed, PivotFunction function, int number, int depth)
    {
        var key = (row.Id, column.Id, number);
        if (withItems.TryGetValue(key, out var known))
            return known;
        CellValue result;
        if (depth > MaxFormulaDepth)
            result = CellError.Reference;
        else if (row.Children.Count > 0)
            result = Total(function, row.Children.Select(child => ItemsValue(child, column, summed, function, number, depth)));
        else if (column.Children.Count > 0)
            result = Total(function, column.Children.Select(child => ItemsValue(row, child, summed, function, number, depth)));
        else
        {
            // Where calculated items of two fields meet, the one made last calculates the cell (measured: p149).
            var (chosen, order) = ((Node?)null, -1);
            foreach (var leaf in new[] { row, column })
            {
                for (var node = leaf; node != null; node = node.Parent)
                {
                    if (node.Calculated && itemFormulas[(node.Field, definition.Fields[node.Field].Items[node.Place].Index)].Order is var at && at > order)
                        (chosen, order) = (node, at);
                }
            }
            if (chosen == null)
                result = Combined(row, column, summed).Result(function, onlyCounts);
            else
            {
                withItems[key] = CellError.Reference; // an item that names itself, on any way round, is an error
                var formula = itemFormulas[(chosen.Field, definition.Fields[chosen.Field].Items[chosen.Place].Index)].Formula;
                result = Evaluate(PivotFormula.Items(formula, (field, name) =>
                {
                    if (field != null && FieldNamed(field) != chosen.Field || PlaceNamed(chosen.Field, name) is var place && place < 0)
                        return null;
                    var other = (Row: Instead(row, chosen, place), Column: Instead(column, chosen, place));
                    var value = other.Row == null || other.Column == null ? CellValue.Empty : ItemsValue(other.Row, other.Column, summed, function, number, depth + 1);
                    var text = new StringBuilder();
                    Put(text, value);
                    return text.ToString();
                }));
            }
        }
        withItems[key] = result;
        return result;
    }

    /// <summary>What a function makes of the values of the items inside an item; the tables with calculated items know no averages (measured: Excel refuses them).</summary>
    static CellValue Total(PivotFunction function, IEnumerable<CellValue> values)
    {
        double? total = null;
        foreach (var value in values)
        {
            if (value.IsError)
                return value;
            if (!value.IsNumber)
                continue;
            total = total is not { } sum ? value.Number : function switch
            {
                PivotFunction.Max => Math.Max(sum, value.Number),
                PivotFunction.Min => Math.Min(sum, value.Number),
                PivotFunction.Product => sum * value.Number,
                _ => sum + value.Number,
            };
        }
        return total is { } made ? made : CellValue.Empty;
    }

    /// <summary>The place of an item of a table field by its name in a formula; -1 for none.</summary>
    int PlaceNamed(int field, string name)
    {
        var items = definition.Fields[field].Items;
        for (var p = 0; p < items.Count; p++)
        {
            if (items[p].Type == "data" && string.Equals(Casing.Folded(PivotText.Label(ItemValue(field, items[p]), book)), Casing.Folded(name), StringComparison.Ordinal))
                return p;
        }
        return -1;
    }

    /// <summary>The leaf of an axis that is another one with an item of its way put for another of the same field; null where the table has none such.</summary>
    static Node? Instead(Node leaf, Node chosen, int place)
    {
        var below = new Stack<int>();
        var node = leaf;
        while (node != null && node != chosen)
        {
            below.Push(node.Place);
            node = node.Parent;
        }
        if (node == null)
            return leaf;
        var found = chosen.Parent!.Children.Find(c => c.Place == place);
        while (found != null && below.Count > 0)
        {
            var next = below.Pop();
            found = found.Children.Find(c => c.Place == next);
        }
        return found;
    }
}
