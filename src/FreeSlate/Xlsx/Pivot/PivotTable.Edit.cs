using System.Xml.Linq;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>How the items of several fields on the rows stand to each other.</summary>
public enum PivotForm
{
    /// <summary>All fields in one column, the items of an inner field indented below those of the outer one.</summary>
    Compact,

    /// <summary>Each field in a column of its own, the items of an inner field below those of the outer one.</summary>
    Outline,

    /// <summary>Each field in a column of its own, the first item of an inner field beside the outer one's.</summary>
    Tabular,
}

// Changing a pivot table. A change is made in the table's definition, then the table is laid out anew; where something is
// refused on the way (no room on the sheet, another table in the way, a protected sheet), all is as it was before.
public sealed partial class PivotTable
{
    internal const string NoData = "The PivotTable report was saved without the underlying data: refresh it first.";
    internal const string NameTaken = "PivotTable field name already exists.";

    bool manual;

    /// <summary>
    /// Whether the sheet waits while the table changes: its definition takes each change, the cells follow when this is
    /// switched off again. Faster where several fields are placed.
    /// </summary>
    public bool ManualUpdate
    {
        get => manual;
        set
        {
            if (manual == value)
                return;
            manual = value;
            if (value)
                return;
            try
            {
                Change(() => { });
            }
            catch
            {
                manual = true;
                throw;
            }
        }
    }

    /// <summary>Whether the table is being filled with what a file of another format says of it: its cells are on the sheet already, and stay.</summary>
    bool taking;

    /// <summary>Fills the table's definition with what a file of another format says of it; nothing is laid out, the cells stay as they are.</summary>
    internal void Take(Action fill)
    {
        taking = true;
        try
        {
            fill();
        }
        finally
        {
            taking = false;
        }
        Modernize();
        Write();
    }

    /// <summary>Changes the table's definition and lays the table out.</summary>
    internal void Change(Action change)
    {
        if (taking)
        {
            change();
            Changed();
            return;
        }
        // The cache of tables on the data model lists the members all of them show: they change together.
        if (Cache.IsOnModel)
        {
            PivotChange.Run(Workbook, Cache.PivotTables, Cache, change);
            return;
        }
        if (!Cache.HasRecords && Answers == null)
            throw new InvalidOperationException(NoData);
        PivotChange.Run(Workbook, [this], Cache, change);
    }

    /// <summary>Changes the cache with the tables that share it, and lays all of them out.</summary>
    internal void ChangeCache(Action change)
    {
        var tables = Cache.PivotTables;
        if (!Cache.HasRecords && tables.Any(t => t.Answers == null))
            throw new InvalidOperationException(NoData);
        PivotChange.Run(Workbook, tables, Cache, change);
    }

    void SetFlag(string name, bool value, bool fallback) => Change(() => Root.SetAttributeValue(name, value == fallback ? null : value ? "1" : "0"));

    void SetText(string name, string? value) => Change(() => Root.SetAttributeValue(name, value == null ? null : PivotMarkup.Encode(value)));

    /// <summary>A field by its name or caption, for a change of it.</summary>
    PivotField Need(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        return Field(name) ?? throw new ArgumentException($"The pivot table has no field {name}.", nameof(name));
    }

    // ----------------------------------------------------------------------------------------------------------
    // Fields on the axes

    /// <summary>Puts a field on the rows, inside those that stand there; gives the field.</summary>
    /// <param name="name">The field's name (the header of its column in the source) or its caption.</param>
    public PivotField AddRowField(string name) => Put(name, PivotAxis.Row);

    /// <summary>Puts a field on the columns, inside those that stand there; gives the field.</summary>
    public PivotField AddColumnField(string name) => Put(name, PivotAxis.Column);

    /// <summary>Makes a field a filter above the table, below those that stand there; gives the field.</summary>
    public PivotField AddPageField(string name) => Put(name, PivotAxis.Page);

    PivotField Put(string name, PivotAxis axis)
    {
        if (IsOnModel)
            return PutEntry(name, axis);
        var field = Need(name);
        field.Orientation = axis;
        return field;
    }

    /// <summary>The field that stands for the data fields where the table has several of them.</summary>
    public PivotField ValuesField => PivotField.Values(this);

    /// <summary>Takes all fields off the table, with their filters: what is left is the place of an empty table.</summary>
    public void Clear() => Change(() =>
    {
        PivotConditions.Forget(this);
        foreach (var name in new[] { "rowFields", "rowItems", "colFields", "colItems", "pageFields", "dataFields", "formats", "chartFormats", "filters" })
            Root.Element(Main + name)?.Remove();
        // The fields forget what they said of their items, too: which were hidden or closed, and how they were sorted (measured:
        // make p8, "the table cleared").
        foreach (var field in Root.Element(Main + "pivotFields")?.Elements() ?? [])
        {
            foreach (var name in new[] { "axis", "dataField", "sortType", "measureFilter", "multipleItemSelectionAllowed" })
                field.SetAttributeValue(name, null);
            foreach (var name in new[] { "items", "autoSortScope" })
                field.Element(Main + name)?.Remove();
        }
        Changed();
        Unpick();
        Root.SetAttributeValue("dataOnRows", null);
        Root.SetAttributeValue("dataPosition", null);
        Root.SetAttributeValue("outlineData", "1");
    });

    static string List(PivotAxis axis) => axis switch { PivotAxis.Row => "rowFields", PivotAxis.Column => "colFields", _ => "pageFields" };

    /// <summary>Puts a field on an axis, at a place counted from 1 or behind the others (0), or off its axis (None); part of a change.</summary>
    internal void Place(int index, PivotAxis axis, int position = 0)
    {
        if (index == -2)
        {
            Values(axis, position);
            return;
        }
        if (Cache.IsOnModel)
        {
            PlaceEntry(Meant(Cache.Fields[index].Name).Entry, axis, position);
            return;
        }
        var before = Definition.Fields[index];
        var element = before.Element!;
        TakeOff(index);
        if (axis != PivotAxis.None)
        {
            if (Cache.Fields[index].IsCalculated)
                throw new InvalidOperationException("A calculated field can be summarized alone, not placed on the rows, the columns or the filters.");
            // Measured: make p13, "a field with a calculated item becomes a filter".
            if (axis == PivotAxis.Page && Cache.CalculatedItems.Any(i => i.Field == index))
                throw new InvalidOperationException("A field with calculated items can stand on the rows or the columns alone, not above the table.");
            ListItems(index);
            element.SetAttributeValue("axis", axis switch { PivotAxis.Row => "axisRow", PivotAxis.Column => "axisCol", _ => "axisPage" });
            Insert(axis, axis == PivotAxis.Page
                ? new XElement(Main + "pageField", new XAttribute("fld", index), new XAttribute("hier", "-1"))
                : new XElement(Main + "field", new XAttribute("x", index)), position);
            if (axis == PivotAxis.Page)
            {
                // A filter above the table knows no filters of labels or values; items hidden by hand stay so (measured: p155, p157),
                // and so does what a timeline filters.
                var dates = Slicers.SlicerSync.Fields(this, timelines: true).Contains(index) ? DateFilter(index) : null;
                RemoveFilters(index, _ => true);
                if (dates != null)
                    FilterDates(index, dates, 1);
                if (before.Items.Any(i => i.Hidden))
                    element.SetAttributeValue("multipleItemSelectionAllowed", "1");
            }
        }
        Changed();
    }

    void Insert(PivotAxis axis, XElement element, int position)
    {
        var list = PivotMarkup.Child(Root, List(axis), PivotMarkup.TableOrder);
        var at = position > 0 ? list.Elements().ElementAtOrDefault(position - 1) : null;
        if (at != null)
            at.AddBeforeSelf(element);
        else
            list.Add(element);
        list.SetAttributeValue("count", list.Elements().Count());
    }

    void TakeOff(int index)
    {
        foreach (var name in new[] { "rowFields", "colFields", "pageFields" })
        {
            var list = Root.Element(Main + name);
            var own = list?.Elements().Where(e => PivotMarkup.Int(e, name == "pageFields" ? "fld" : "x") == index).ToList();
            if (own is not { Count: > 0 })
                continue;
            own.Remove();
            Counted(Root, name, list!.Elements().Count());
        }
        if (index >= 0)
            FieldElement(index).SetAttributeValue("axis", null);
    }

    /// <summary>Puts the data fields on the rows or the columns, their field at a place among the others.</summary>
    void Values(PivotAxis axis, int position)
    {
        if (axis is not (PivotAxis.Row or PivotAxis.Column))
            throw new InvalidOperationException("The values stand on the rows or on the columns.");
        TakeOff(-2);
        Root.SetAttributeValue("dataOnRows", axis == PivotAxis.Row ? "1" : null);
        Root.SetAttributeValue("dataPosition", null);
        var fields = Root.Element(Main + List(axis))?.Elements().Count() ?? 0;
        if (position > 0 && position <= fields)
            Root.SetAttributeValue("dataPosition", PivotMarkup.Text(position - 1));
        Changed();
        PlaceValues();
    }

    /// <summary>The values field stands on its axis where there are several data fields, and nowhere else.</summary>
    void PlaceValues()
    {
        var count = Root.Element(Main + "dataFields")?.Elements().Count() ?? 0;
        var there = Definition.RowFields.Contains(-2) || Definition.ColumnFields.Contains(-2);
        if (count > 1 == there)
            return;
        if (there)
            TakeOff(-2);
        else
            Insert(Definition.DataOnRows ? PivotAxis.Row : PivotAxis.Column, new XElement(Main + "field", new XAttribute("x", "-2")), Definition.DataPosition + 1 ?? 0);
        Changed();
    }

    // ----------------------------------------------------------------------------------------------------------
    // Data fields

    /// <summary>
    /// Has the table summarize a field: its sum where all its values are numbers, else their count, unless a function is
    /// given. Without a caption the data field is named as Excel names it ("Sum of Amount").
    /// </summary>
    public PivotDataField AddDataField(string name, PivotFunction? function = null, string? caption = null)
    {
        if (IsOnModel)
            return AddModelData(name, function, caption);
        if (function == PivotFunction.DistinctCount)
            throw new InvalidOperationException("Different values are counted in PivotTable reports on the data model alone.");
        var field = Need(name);
        var place = Definition.DataFields.Count;
        Change(() => AddData(field.Index, function, caption));
        return new PivotDataField(this, place);
    }

    void AddData(int index, PivotFunction? function, string? caption)
    {
        var field = Cache.Fields[index];
        if (!field.IsDatabaseField && !field.IsCalculated)
            throw new InvalidOperationException($"{field.Name} groups the items of another field: summarize that one.");
        if (field.IsCalculated && function is not (null or PivotFunction.Sum))
            throw new InvalidOperationException("A calculated field is always a sum.");
        var words = PivotWords.For(Workbook.Culture);
        var taken = Definition.DataFields.Select(d => d.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var automatic = field.IsCalculated || Cache.IsNumeric(index) ? PivotFunction.Sum : PivotFunction.Count;
        var chosen = function ?? automatic;
        if (caption != null)
            CheckCaption(caption, null);
        else
        {
            caption = PivotSource.Unique(words.Caption(automatic, field.Name), taken);
            if (chosen != automatic)
                caption = Renamed(caption, field.Name, automatic, chosen, taken);
        }
        var element = new XElement(Main + "dataField", new XAttribute("name", PivotMarkup.Encode(caption)), new XAttribute("fld", index));
        if (chosen != PivotFunction.Sum)
            element.SetAttributeValue("subtotal", PivotDefinition.FunctionName(chosen));
        element.SetAttributeValue("baseField", "0");
        element.SetAttributeValue("baseItem", "0");
        // Sums and the like are shown as the field's own numbers are (measured: p108).
        if (FieldElement(index).Attribute("numFmtId") is { } format && chosen is not (PivotFunction.Count or PivotFunction.CountNumbers))
            element.SetAttributeValue("numFmtId", format.Value);
        var list = PivotMarkup.Child(Root, "dataFields", PivotMarkup.TableOrder);
        list.Add(element);
        list.SetAttributeValue("count", list.Elements().Count());
        FieldElement(index).SetAttributeValue("dataField", "1");
        Changed();
        PlaceValues();
        CheckCalculatedItems();
    }

    /// <summary>
    /// Lays out a table of consolidated ranges as Excel does at once: the names of the rows on the rows, those of the columns
    /// on the columns, a filter for each item of the ranges, and the sum of the values, their count where some are no numbers.
    /// </summary>
    internal void Arrange() => Change(() =>
    {
        Place(0, PivotAxis.Row);
        Place(1, PivotAxis.Column);
        for (var page = 3; page < Cache.Fields.Count && Cache.Fields[page].IsDatabaseField; page++)
            Place(page, PivotAxis.Page);
        AddData(2, Cache.Fields[2].Items.All(i => i.Kind is PivotValueKind.Number or PivotValueKind.Missing) ? PivotFunction.Sum : PivotFunction.Count, null);
    });

    /// <summary>The caption of a data field that gets another function: a name Excel gave follows, another one stays.</summary>
    internal string Renamed(string caption, string field, PivotFunction from, PivotFunction to, HashSet<string> taken)
    {
        var words = PivotWords.For(Workbook.Culture);
        var (old, now) = (words.Caption(from, field), words.Caption(to, field));
        if (!caption.StartsWith(old, StringComparison.OrdinalIgnoreCase))
            return caption;
        var made = now + caption[old.Length..];
        for (var n = 2; taken.Contains(made); n++)
            made = $"{now}{caption[old.Length..]}_{n}";
        return made;
    }

    /// <summary>A data field's caption is no other one's and no field's name.</summary>
    internal void CheckCaption(string caption, PivotDataField? own)
    {
        ArgumentNullException.ThrowIfNull(caption);
        if (caption.Trim().Length == 0 || caption.Length > 255)
            throw new ArgumentException("A name in a pivot table has 1 to 255 characters.", nameof(caption));
        var place = own?.Index ?? -1;
        if (Definition.DataFields.Where((d, i) => i != place).Any(d => string.Equals(d.Name, caption, StringComparison.OrdinalIgnoreCase))
            // On the data model a value may be called as a field is (measured: make 56, "a caption of a value as a field's").
            || !IsOnModel && Fields.Any(f => !f.SourceName.StartsWith("[Measures].", StringComparison.Ordinal) && (string.Equals(f.SourceName, caption, StringComparison.OrdinalIgnoreCase) || string.Equals(f.Caption, caption, StringComparison.OrdinalIgnoreCase))))
            throw new InvalidOperationException(NameTaken);
    }

    /// <summary>Takes a data field away, or puts it at another place among the others (counted from 1); part of a change.</summary>
    internal void MoveData(int index, int position)
    {
        var list = Root.Element(Main + "dataFields")!;
        var before = list.Elements().ToList();
        var element = before[index];
        var field = Definition.DataFields[index].Field;
        element.Remove();
        if (position > 0)
        {
            if (list.Elements().ElementAtOrDefault(position - 1) is { } at)
                at.AddBeforeSelf(element);
            else
                list.Add(element);
        }
        else if (Definition.DataFields.Where((_, i) => i != index).All(d => d.Field != field))
            FieldElement(field).SetAttributeValue("dataField", null);
        var now = list.Elements().ToList();
        Counted(Root, "dataFields", now.Count);
        Changed();
        PlaceValues();
        // What names data fields by their places follows; what asks the one that went goes with it (measured: p158).
        Renumber(f => f, (_, p) => p, [.. before.Select(e => now.IndexOf(e))]);
        Changed();
    }

    // ----------------------------------------------------------------------------------------------------------
    // Items

    /// <summary>Brings the items of a field that is sorted by itself into their order; part of a change.</summary>
    internal void SortItems(int index)
    {
        // Those of the data model come into it when it is asked.
        if (Cache.IsOnModel)
            return;
        Changed();
        Moved(index, FollowItems(Definition.Fields[index], Cache.Fields[index], null));
    }

    /// <summary>Puts an item at a place among its field's, counted from 1: the field is sorted by hand from then on.</summary>
    internal void MoveItem(int index, int place, int position)
    {
        var field = Definition.Fields[index];
        Sorted(index, PivotSortOrder.Manual, -1);
        var before = field.Items.Select(i => i.Element!).ToList();
        var order = before.Where((_, p) => p != place && field.Items[p].Type == "data").ToList();
        order.Insert(Math.Clamp(position - 1, 0, order.Count), before[place]);
        order.AddRange(before.Where((_, p) => field.Items[p].Type != "data"));
        field.Element!.Element(Main + "items")!.ReplaceNodes(order);
        Moved(index, [.. before.Select(e => order.IndexOf(e))]);
    }

    /// <summary>What names items of a field by their places follows them.</summary>
    void Moved(int index, int[] places)
    {
        Renumber(f => f, (f, p) => f != index ? p : (uint)p < (uint)places.Length ? places[p] : -1);
        Changed();
    }

    /// <summary>Sets what a field is sorted by, without bringing its items in order.</summary>
    internal void Sorted(int index, PivotSortOrder order, int data, IReadOnlyList<(int Field, int Item)>? items = null)
    {
        XElement Reference(string field, int item) => new(Main + "reference", new XAttribute("field", field), new XAttribute("count", "1"), new XAttribute("selected", "0"), new XElement(Main + "x", new XAttribute("v", item)));
        var element = FieldElement(index);
        element.SetAttributeValue("sortType", order switch { PivotSortOrder.Ascending => "ascending", PivotSortOrder.Descending => "descending", _ => null });
        PivotMarkup.Replace(element, "autoSortScope", order == PivotSortOrder.Manual || data < 0 ? null
            : new XElement(Main + "autoSortScope", new XElement(Main + "pivotArea", new XAttribute("dataOnly", "0"), new XAttribute("outline", "0"), new XAttribute("fieldPosition", "0"),
                new XElement(Main + "references", new XAttribute("count", 1 + (items?.Count ?? 0)), Reference("4294967294", data), items?.Select(i => Reference(PivotMarkup.Text(i.Field), i.Item))))), PivotMarkup.FieldOrder);
        Changed();
    }

    /// <summary>Takes the filters of a field away that a test names; part of a change.</summary>
    internal void RemoveFilters(int index, Func<string, bool> which)
    {
        if (Root.Element(Main + "filters") is not { } filters)
            return;
        filters.Elements(Main + "filter").Where(f => PivotMarkup.Int(f, "fld") == index && which((string?)f.Attribute("type") ?? "")).Remove();
        if (!filters.Elements(Main + "filter").Any(f => PivotMarkup.Int(f, "fld") == index && (f.Attribute("iMeasureFld") ?? f.Attribute("iMeasureHier")) != null))
            FieldElement(index).SetAttributeValue("measureFilter", null);
        Counted(Root, "filters", filters.Elements().Count());
        Changed();
    }

    // ----------------------------------------------------------------------------------------------------------
    // The table itself

    /// <summary>Reads the source anew and lays out this table and the others that share its cache.</summary>
    /// <exception cref="InvalidOperationException">The source is not in the workbook or no list with headers, or a table would no longer fit.</exception>
    public void Refresh() => Cache.Refresh();

    /// <summary>
    /// Puts the table at another place of its sheet: the cell its headers begin in, its filters above them (lower where
    /// they would not fit).
    /// </summary>
    public void MoveTo(string cell)
    {
        var to = CellRef.Parse(cell);
        if (!to.IsValid)
            throw new ArgumentOutOfRangeException(nameof(cell), cell, "The sheet has no such cell.");
        // The columns there keep their widths (measured: make p13, "a table moved").
        KeepsWidths = true;
        try
        {
            Change(() =>
            {
                var location = Location;
                if (to.Row + location.Rows > Grid.Rows || to.Column + location.Columns > Grid.Columns)
                    throw new InvalidOperationException(Editing.Refusals.OffSheet);
                Root.Element(Main + "location")!.SetAttributeValue("ref", new RangeRef(to.Row, to.Column, to.Row + location.Rows - 1, to.Column + location.Columns - 1).ToMarkup());
                Changed();
            });
        }
        finally
        {
            KeepsWidths = false;
        }
    }

    /// <summary>Whether the columns are not to be fitted while the table is laid out, though it does so otherwise.</summary>
    internal bool KeepsWidths { get; private set; }

    /// <summary>Takes the table off its sheet, cells and all; its records too where no other table summarizes them.</summary>
    public void Remove()
    {
        if (!OnSheet)
            throw new InvalidOperationException("The PivotTable report belongs to a chart on the data model, and goes with it.");
        if (Editing.Refusals.Protection(Sheet) != null)
            throw new InvalidOperationException(Editing.Refusals.Protected);
        Sheet.Load();
        PivotCharts.Leave(this);
        var filled = Filled;
        if (Sheet.MergedRanges.Count > 0)
            Editing.RangeEditor.Unmerge(Sheet, m => filled.Exists(f => f.Contains(m)));
        filled.ForEach(Sheet.ClearPivotCells);
        PivotConditions.Drop(this);
        PivotMaker.Take(this, cacheToo: true);
        // Slicers on the data model tell those of their members the tables have values of from the others.
        foreach (var cache in Workbook.SlicerCaches.Where(c => c.IsOnModel && c.PivotTables.Count == 0).ToList())
            cache.RenewMembers();
        Workbook.QueryTableParts.Reports();
        Sheet.MarkupChanged();
        Workbook.Edited();
    }

    /// <summary>
    /// Has the table show its rows in a form: compact, outline or tabular, the fields that stand there and those that come
    /// later alike. The form of one field alone: <see cref="PivotField.Form"/>.
    /// </summary>
    public void SetForm(PivotForm form) => Change(() =>
    {
        var (compact, outline) = (form == PivotForm.Compact ? null : "0", form == PivotForm.Tabular ? "0" : null);
        foreach (var field in Root.Element(Main + "pivotFields")?.Elements() ?? [])
        {
            field.SetAttributeValue("compact", compact);
            field.SetAttributeValue("outline", outline);
        }
        Root.SetAttributeValue("compact", compact);
        Root.SetAttributeValue("compactData", compact);
        Root.SetAttributeValue("outline", form == PivotForm.Tabular ? null : "1");
        Root.SetAttributeValue("outlineData", form == PivotForm.Tabular ? null : "1");
    });

    /// <summary>How the field that stands for the data fields shows them, where they stand on the rows.</summary>
    public PivotForm ValuesForm
    {
        get => Definition is { OutlineData: false } ? PivotForm.Tabular : Definition.CompactData ? PivotForm.Compact : PivotForm.Outline;
        set => Change(() =>
        {
            Root.SetAttributeValue("outlineData", value == PivotForm.Tabular ? null : "1");
            if (value != PivotForm.Tabular)
                Root.SetAttributeValue("compactData", value == PivotForm.Compact ? null : "0");
        });
    }

    /// <summary>
    /// Adds a field of all tables on the cache that a formula calculates from the sums of others: "Amount/Units",
    /// "'Unit price'*1.19". It is shown where a data field summarizes it (<see cref="AddDataField"/>).
    /// </summary>
    /// <exception cref="FormatException">The formula is no formula, or names something that is no field.</exception>
    public PivotField AddCalculatedField(string name, string formula)
    {
        ArgumentNullException.ThrowIfNull(formula);
        CheckCaption(name, null);
        formula = formula.Trim().TrimStart('=').Trim();
        PivotLayout.CheckFormula(formula, this);
        ChangeCache(() => Joined(Cache.AddFields(new XElement(Cache.Main + "cacheField", new XAttribute("name", PivotMarkup.Encode(name)),
            new XAttribute("numFmtId", "0"), new XAttribute("formula", PivotMarkup.Encode(formula)), new XAttribute("databaseField", "0")))));
        return Field(name)!;
    }

    /// <summary>Has all tables on the cache follow a change of its fields.</summary>
    internal void Joined(PivotRemap map)
    {
        foreach (var table in Cache.PivotTables)
            table.Follow(map);
    }

    /// <summary>Tables with calculated items know no averages, and no field summarized twice (measured: p148, p151, p153).</summary>
    internal void CheckCalculatedItems()
    {
        if (Cache.Root.Element(Cache.Main + "calculatedItems") is not { HasElements: true })
            return;
        var data = Definition.DataFields;
        if (data.Any(d => d.Function is PivotFunction.Average or PivotFunction.StdDev or PivotFunction.StdDevP or PivotFunction.Var or PivotFunction.VarP))
            throw new InvalidOperationException("Averages, standard deviations, and variances are not supported when a PivotTable report has calculated items.");
        if (data.Select(d => d.Field).Distinct().Count() < data.Count)
            throw new InvalidOperationException("Multiple data fields of the same field are not supported when a PivotTable report has calculated items.");
    }

    /// <summary>Whether the table's columns are made as wide as they need whenever it is laid out.</summary>
    public bool AutoFit
    {
        get => PivotMarkup.Flag(Root, "useAutoFormatting", false) && PivotMarkup.Flag(Root, "applyWidthHeightFormats", false);
        set => Change(() =>
        {
            Root.SetAttributeValue("useAutoFormatting", value ? "1" : null);
            if (value)
                Root.SetAttributeValue("applyWidthHeightFormats", "1");
        });
    }
}
