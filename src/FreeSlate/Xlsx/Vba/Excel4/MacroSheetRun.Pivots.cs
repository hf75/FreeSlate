using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;
using static FreeSlate.Xlsx.Vba.MemberCalls;

namespace FreeSlate.Xlsx.Vba;

// The commands of macro sheets for pivot tables: a table by its name, or the one the active cell stands in.
sealed partial class MacroSheetRun
{
    const string PivotCommands = "PIVOT.ADD.DATA PIVOT.ADD.FIELDS PIVOT.FIELD PIVOT.FIELD.GROUP PIVOT.FIELD.UNGROUP PIVOT.FIELD.PROPERTIES PIVOT.ITEM PIVOT.ITEM.PROPERTIES PIVOT.REFRESH PIVOT.SHOW.PAGES PIVOT.TABLE.WIZARD";

    async ValueTask<VbaObject> PivotTableAsync(Arguments a, int argument) =>
        a.Has(argument) ? Part(excel.ObjectOf(Front), "PivotTables", await a.Text(argument)) : Part(ActiveCell(), "PivotTable");

    /// <summary>The names an argument gives, one or an array of them, as the members take them.</summary>
    static async ValueTask<VbaValue> NamesAsync(Arguments a, int argument)
    {
        if (!a.Has(argument))
            return VbaValue.Missing;
        var given = await a.Value(argument);
        return given.AsArray is { } all ? Listed([.. Enumerable.Range(0, all.Length).Select(all.ElementAt).Where(e => !e.IsEmpty).Select(e => (VbaValue)e.ToText())]) : given.ToText();
    }

    async ValueTask<VbaValue?> PivotCommandAsync(string name, Arguments a)
    {
        switch (name)
        {
            case "PIVOT.ADD.DATA":
                // Today's Excel refuses it always (measured).
                throw ExcelErrors.Invalid();
            case "PIVOT.ADD.FIELDS":
                await Do(await PivotTableAsync(a, 0), "AddFields", await NamesAsync(a, 1), await NamesAsync(a, 2), await NamesAsync(a, 3), await a.Flag(4));
                return true;
            case "PIVOT.FIELD":
                {
                    var field = await FieldAsync(a, 1, 0);
                    await Put(field, "Orientation", await a.Whole(2, 1));
                    if (a.Has(3) && await a.Whole(2, 1) != 0)
                        await Put(field, "Position", await a.Whole(3));
                    return true;
                }
            case "PIVOT.FIELD.PROPERTIES":
                {
                    var field = await FieldAsync(a, 1, 0);
                    var isData = field.Call("Orientation").ToInt32() == 4;
                    // A data field takes one thing at a time (measured).
                    if (isData && a.Has(2) && a.Has(4))
                        throw ExcelErrors.Invalid();
                    if (a.Has(3))
                        await Put(field, "Orientation", await a.Whole(3));
                    if (a.Has(4))
                    {
                        // The functions are bits: 1 automatic, 2 sum, 4 count, 8 average, 16 max, 32 min, and so on in the order of Subtotals (measured).
                        var bits = await a.Whole(4);
                        if (isData)
                            await Put(field, "Function", functions[Array.FindIndex(functions, 1, _ => (bits >>= 1) is 1) is > 0 and var at ? at : throw ExcelErrors.Invalid()]);
                        else
                            await Put(field, "Subtotals", Listed([.. Enumerable.Range(0, 12).Select(i => (VbaValue)((bits >> i & 1) != 0))]));
                    }
                    if (a.Has(5))
                        await Put(field, "NumberFormat", await a.Text(5));
                    if (a.Has(2))
                        await Put(field, "Name", await a.Text(2));
                    return true;
                }
            case "PIVOT.ITEM":
                {
                    var item = Part(await FieldAsync(a, 1, 0), "PivotItems", await a.Text(2));
                    if (a.Has(3))
                        await Put(item, "Position", await a.Whole(3));
                    return true;
                }
            case "PIVOT.ITEM.PROPERTIES":
                {
                    // name, field, item, new_name, position, show, active_page
                    var field = await FieldAsync(a, 1, 0);
                    var item = Part(field, "PivotItems", await a.Text(2));
                    if (a.Has(4))
                        await Put(item, "Position", await a.Whole(4));
                    if (a.Has(5))
                        await Put(item, "Visible", await a.Flag(5));
                    if (await a.Flag(6))
                        await Put(field, "CurrentPage", await a.Text(2));
                    if (a.Has(3))
                        await Put(item, "Caption", await a.Text(3));
                    return true;
                }
            case "PIVOT.REFRESH":
                await Do(await PivotTableAsync(a, 0), "RefreshTable");
                return true;
            case "PIVOT.SHOW.PAGES":
                await Do(await PivotTableAsync(a, 0), "ShowPages", a.Has(1) ? await a.Text(1) : VbaValue.Missing);
                return true;
            case "PIVOT.FIELD.GROUP":
                {
                    var cells = Selection();
                    if (a.Count == 0)
                    {
                        await Do(cells, "Group");
                        return true;
                    }
                    // Of the times seconds, minutes, hours, days, months, quarters and years, one bit each.
                    var bits = await a.Whole(3);
                    await Do(cells, "Group", a.Has(0) ? await a.Value(0) : true, a.Has(1) ? await a.Value(1) : true, a.Has(2) ? await a.Value(2) : VbaValue.Missing,
                        a.Has(3) ? Listed([.. Enumerable.Range(0, 7).Select(i => (VbaValue)((bits >> i & 1) != 0))]) : VbaValue.Missing);
                    return true;
                }
            case "PIVOT.FIELD.UNGROUP":
                await Do(Selection(), "Ungroup");
                return true;
            case "PIVOT.TABLE.WIZARD":
                {
                    // type, source, destination, name, row_grand, col_grand, save_data, apply_auto_format, auto_page
                    if (a.Count == 0)
                    {
                        _ = await PivotTableAsync(a, 3);
                        return true;
                    }
                    if (await a.Whole(0, 1) == 4)
                        throw ExcelErrors.Invalid();
                    var given = new VbaValue[9];
                    for (var i = 0; i < given.Length; i++)
                        given[i] = a.Has(i) ? i is 1 or 2 ? await a.At(i) : await a.Value(i) : VbaValue.Missing;
                    // In a table the command changes that one: it goes to the other cells, and is named anew (measured).
                    if (ActiveCell().Sheet.PivotTables.FirstOrDefault(t => t.TableRange.Contains(ActiveCell().Area.First)) is { } inside)
                    {
                        var table = Part(excel.ObjectOf(Front), "PivotTables", inside.Name);
                        if (a.Has(1))
                            await Do(table, "PivotTableWizard", given[0], given[1]);
                        if (a.Has(4))
                            await Put(table, "RowGrand", given[4]);
                        if (a.Has(5))
                            await Put(table, "ColumnGrand", given[5]);
                        if (given[2].AsObject is RangeObject to)
                            await Put(table, "Location", Addressed(to));
                        if (a.Has(3))
                            await Put(table, "Name", given[3]);
                        return true;
                    }
                    await Do(excel.ObjectOf(Front), "PivotTableWizard", given);
                    return true;
                }
            default:
                return null;
        }
    }

    /// <summary>Automatic, then sum, count, average, max, min, product, count of numbers, and the spreads: as Subtotals has them.</summary>
    static readonly int[] functions = [-4105, -4157, -4112, -4106, -4136, -4139, -4149, -4113, -4155, -4156, -4164, -4165];

    /// <summary>A field by its name; of an array of names the first alone (measured); without one the field of the active cell.</summary>
    async ValueTask<VbaObject> FieldAsync(Arguments a, int argument, int table)
    {
        if (!a.Has(argument))
            return Part(ActiveCell(), "PivotField");
        var given = await a.Value(argument);
        var name = (given.AsArray is { Length: > 0 } all ? all.ElementAt(0) : given).ToText();
        var of = await PivotTableAsync(a, table);
        // The name of a data field goes before that of the field it adds up.
        foreach (var data in All(of, "DataFields"))
        {
            if (data.Call("Name").ToText().Equals(name, StringComparison.CurrentCultureIgnoreCase))
                return data;
        }
        return Part(of, "PivotFields", name);
    }

    // ---- What there is to know

    async ValueTask<VbaValue> PivotFactAsync(string name, Arguments a)
    {
        var na = VbaValue.Error(2042);
        var number = await a.Whole(0);
        if (name == "GET.PIVOT.TABLE")
        {
            var table = await PivotTableAsync(a, 1);
            VbaValue Names(string member) => All(table, member) is { Count: > 0 } all ? Across([.. all.Select(f => f.Call("Name"))]) : na;
            return number switch
            {
                1 => table.Call("RefreshName"),
                2 => table.Call("RefreshDate"),
                3 => Names("PivotFields"),
                4 => VbaValue.Double(All(table, "PivotFields").Count),
                5 => Names("VisibleFields"),
                6 => Names("HiddenFields"),
                7 => Names("RowFields"),
                8 => Names("ColumnFields"),
                9 => Names("PageFields"),
                10 => Names("DataFields"),
                11 => Place(table, "TableRange1"),
                12 => Place(table, "TableRange2"),
                13 => Place(table, "RowRange"),
                14 => Place(table, "ColumnRange"),
                15 => Place(table, "DataLabelRange"),
                16 => Place(table, "PageRange"),
                17 => Place(table, "DataBodyRange"),
                18 => table.Call("RowGrand"),
                19 => table.Call("ColumnGrand"),
                20 => table.Call("SaveData"),
                21 => table.Call("HasAutoFormat"),
                22 => table.Call("SourceData") is { AsArray: { Length: > 0 } parts } ? parts.ElementAt(0)
                    // Cells by numbers have the letters of the language texts of this run have.
                    : table.Call("SourceData") is var source && excel.MacroSheetCells(source.ToText()) is { } cells ? cells.Sheet.Workbook.Culture.SheetName(cells.Sheet.Name) + "!" + cells.Sheet.Address(cells.Area, true, true, ReferenceStyle.R1C1, culture: Letters)
                    : source,
                _ => throw ExcelErrors.Invalid(),
            };
        }
        if (name == "GET.PIVOT.ITEM")
        {
            VbaObject item;
            try
            {
                item = a.Has(1) ? Part(await FieldAsync(a, 2, 3), "PivotItems", await a.Text(1)) : Part(ActiveCell(), "PivotItem");
                // The active cell is asked for where it is an item's name, not where it is a value of it.
                if (!a.Has(1) && Part(ActiveCell(), "PivotCell").Call("PivotCellType").ToInt32() != 1)
                    return na;
            }
            catch (VbaException) when (a.Has(1) || a.Count < 2)
            {
                return na;
            }
            if (number is < 1 or > 9)
                throw ExcelErrors.Invalid();
            return number switch
            {
                1 => VbaValue.Double(item.Call("Position").ToDouble()),
                2 => Place(item, "LabelRange"),
                3 => Place(item, "DataRange"),
                7 => item.Call("ShowDetail"),
                8 => item.Call("Visible"),
                9 => item.Call("SourceName"),
                _ => na,
            };
        }
        var field = await FieldAsync(a, 1, 2);
        var place = field.Call("Orientation").ToInt32();
        VbaValue Items(string member) => place != 4 && All(field, member) is { Count: > 0 } all ? Across([.. all.Select(f => f.Call("Name"))]) : na;
        return number switch
        {
            // The numbers of a field that lies nowhere are not listed: the least one is told (measured).
            1 or 2 when place is 0 && ((PivotFieldObject)field).Unlisted.Where(v => v.Kind is PivotValueKind.Number or PivotValueKind.Date).ToArray() is { Length: > 0 } values => VbaValue.Double(values.Min(v => v.Number)),
            1 => Items("PivotItems"),
            2 => Items("VisibleItems"),
            3 => Items("HiddenItems"),
            4 => VbaValue.Double(place),
            6 when place != 4 => VbaValue.Double(field.Call("Subtotals") is { AsArray: { } sums } ? Enumerable.Range(0, sums.Length).Select(sums.ElementAt).Select((on, i) => on.ToBoolean() ? 1 << i : 0).Sum() : 0),
            7 => VbaValue.Double(field.Call("DataType").ToInt32() switch { -4158 => 0, 2 => 2, _ => 1 }),
            8 when place == 4 => Summing(field.Call("Function").ToInt32()),
            // A field that is only summed says 0 for its cells.
            9 or 10 when place == 0 && All(Part(field, "Parent"), "DataFields").Exists(d => d.Call("SourceName").ToText() == field.Call("SourceName").ToText()) => VbaValue.Double(0),
            9 => Place(field, "DataRange"),
            10 => Place(field, "LabelRange"),
            11 or 12 => VbaValue.Double(1),
            15 => field.Call("SourceName"),
            16 when place != 0 => VbaValue.Double(field.Call("Position").ToDouble()),
            _ => na,
        };
    }

    /// <summary>What a function is called, in the user's language: "Summe".</summary>
    VbaValue Summing(int function) => Array.IndexOf(functions, function) is > 0 and var at
        ? (excel.Culture.Language.Name == "de" ? "Summe|Anzahl|Mittelwert|Max|Min|Produkt|Anzahl Zahlen|Standardabweichung (Stichprobe)|Standardabweichung (Grundgesamtheit)|Varianz (Stichprobe)|Varianz (Grundgesamtheit)"
            : "Sum|Count|Average|Max|Min|Product|Count Numbers|StdDev|StdDevp|Var|Varp").Split('|')[at - 1] : VbaValue.Error(2042);

    static VbaValue Listed(VbaValue[] values) => VbaValue.Array(VbaArray.Of(values.AsSpan()));

    static List<VbaObject> All(VbaObject owner, string member)
    {
        var all = Part(owner, member);
        return [.. Enumerable.Range(1, all.Call("Count").ToInt32()).Select(i => Part(all, "Item", i))];
    }

    /// <summary>Where cells are, "$A$5:$D$10"; #N/A where there are none.</summary>
    VbaValue Place(VbaObject owner, string member)
    {
        try
        {
            return owner.Call(member).AsObject is RangeObject cells ? cells.Sheet.Address(cells.Area, true, true, ReferenceStyle.A1, culture: Letters) : VbaValue.Error(2042);
        }
        catch (VbaException)
        {
            return VbaValue.Error(2042);
        }
    }
}
