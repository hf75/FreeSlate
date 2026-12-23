using System.Runtime.InteropServices;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Editing;

/// <summary>Takes rows out of a list that say the same as one before them (see <see cref="Worksheet.RemoveDuplicates(RangeRef, IReadOnlyList{int}, bool)"/>).</summary>
static class Duplicates
{
    public static int Remove(Worksheet sheet, RangeRef range, IReadOnlyList<int>? columns, bool headers)
    {
        if (!sheet.HasCells)
            throw new InvalidOperationException($"{sheet.Name} is no sheet of cells.");
        Refusals.Unshared(sheet.Workbook);
        columns ??= [.. Enumerable.Range(range.Column, range.Columns)];
        if (columns.Count == 0 || columns.Any(c => c < range.Column || c > range.LastColumn))
            throw new ArgumentException("The columns compared must be some of the range's.", nameof(columns));
        sheet.Load();
        if (Sorter.Used(sheet) is not { } used)
            return 0;
        var data = new RangeRef(headers ? range.Row + 1 : range.Row, range.Column, Math.Min(range.LastRow, used.LastRow), range.LastColumn);
        if (data.Rows < 1)
            return 0;
        if (Sorter.Refuse(sheet, data, rows: true) != 1)
            throw new InvalidOperationException(Refusals.MergedSizes);

        // Every row a number that rows alike share, column by column.
        var rows = new int[data.Rows];
        foreach (var c in columns)
        {
            var values = Numbers(sheet, data, c);
            var pairs = new Dictionary<(int, int), int>();
            for (var i = 0; i < rows.Length; i++)
            {
                ref var number = ref CollectionsMarshal.GetValueRefOrAddDefault(pairs, (rows[i], values[i]), out var known);
                if (!known)
                    number = pairs.Count;
                rows[i] = number;
            }
        }
        var seen = new HashSet<int>();
        var moved = new Dictionary<int, int>();
        var gone = new List<int>();
        for (var i = 0; i < rows.Length; i++)
        {
            if (!seen.Add(rows[i]))
                gone.Add(data.Row + i);
            else if (gone.Count > 0)
                moved[data.Row + i] = data.Row + i - gone.Count;
        }
        if (gone.Count == 0)
            return 0;
        foreach (var r in gone)
            RangeEditor.Overwrite(sheet, new RangeRef(r, data.Column, r, data.LastColumn), CellClear.Contents, erase: true, notes: false);
        Sorter.Move(sheet, moved, (data.Column, data.LastColumn), rows: true);
        // Notes go with their cells, those of the rows taken out to the rows left empty at the end; no rule of the list
        // reaches over those any longer (measured).
        for (var i = 0; i < gone.Count; i++)
            moved[gone[i]] = data.LastRow - gone.Count + 1 + i;
        new SortEdit(sheet, data, rows: true, moved).Apply();
        var empty = data with { Row = data.LastRow - gone.Count + 1 };
        RangeEditor.RemoveLinks(sheet, empty);
        var cut = new Overwrite(sheet, empty);
        SheetMarkup.Rewrite(sheet, cut, new ReferenceRewriter(sheet.Workbook, cut), SheetMarkup.Kinds.Conditions | SheetMarkup.Kinds.Validations);
        RangeEditor.Done(sheet.Workbook, [sheet]);
        return gone.Count;
    }

    /// <summary>
    /// A number for each cell of a column, the same for those alike (measured): numbers with one value that show the
    /// same (1 as 1 and as 0 decimals, but not as 1.00, nor 1.4 shown as 1), texts the culture's order holds equal (capital and small letters are, "ß" and "ss" too), a logical value
    /// and its name, an error value and its English name, cells with nothing; a formula counts as its result, and an
    /// empty text is not nothing. Entities, pictures and links are alike by their contents, never like a text (measured).
    /// </summary>
    static int[] Numbers(Worksheet sheet, RangeRef data, int column)
    {
        var culture = sheet.Workbook.Culture;
        var numbers = new Dictionary<(double, string), int>();
        var texts = new Dictionary<string, List<int>>(StringComparer.Ordinal);
        Dictionary<RichValue, int>? things = null;
        var result = new int[data.Rows];
        for (var i = 0; i < result.Length; i++)
        {
            var value = sheet[data.Row + i, column];
            if (value.IsEmpty)
                continue;
            if (value.Kind == ValueKind.Number)
            {
                ref var number = ref CollectionsMarshal.GetValueRefOrAddDefault(numbers, (value.Number, sheet.Shown(value, data.Row + i, column, 1 << 15, 100)), out var known);
                if (!known)
                    number = numbers.Count;
                result[i] = number;
                continue;
            }
            if (value.Kind == ValueKind.Error && value.Rich is { Kind: not RichKind.Error } rich)
            {
                // Behind the numbers, of which there are no more than rows.
                ref var number = ref CollectionsMarshal.GetValueRefOrAddDefault(things ??= [], rich, out var known);
                if (!known)
                    number = result.Length + things.Count;
                result[i] = number;
                continue;
            }
            var text = value.Kind switch
            {
                ValueKind.Logical => culture.Logical(value.Logical),
                ValueKind.Error => Culture.EnUS.ErrorText(value.Error),
                _ => value.Text,
            };
            if (!texts.TryGetValue(text, out var places))
                texts[text] = places = [];
            places.Add(i);
        }
        // Texts are told apart by their order alone: those that stand side by side and differ are others.
        var distinct = texts.Keys.ToArray();
        Array.Sort(distinct, culture.Compare);
        var last = 0;
        for (var i = 0; i < distinct.Length; i++)
        {
            if (i == 0 || culture.Compare(distinct[i - 1], distinct[i]) != 0)
                last--;
            foreach (var place in texts[distinct[i]])
                result[place] = last;
        }
        return result;
    }
}
