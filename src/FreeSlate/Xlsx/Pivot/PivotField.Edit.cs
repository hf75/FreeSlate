using System.Xml.Linq;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>How the items of a pivot field are ordered.</summary>
public enum PivotSortOrder
{
    /// <summary>In the order the table keeps, which items can be moved in (<see cref="PivotItem.Position"/>).</summary>
    Manual,
    Ascending,
    Descending,
}

public sealed partial class PivotField
{
    /// <summary>Changes the field in its table's definition.</summary>
    void Change(Action<XElement> change)
    {
        if (IsValues)
            throw new InvalidOperationException("The values field has no items: its data fields are changed one by one.");
        Table.Change(() =>
        {
            change(Table.FieldElement(Index));
            Table.Changed();
        });
    }

    void SetFlag(string name, bool value, bool fallback) => Change(e => e.SetAttributeValue(name, value == fallback ? null : value ? "1" : "0"));

    /// <summary>
    /// The axis the field stands on: setting it puts the field there, behind the others, or off the table (None). The
    /// values field stands on the rows or the columns.
    /// </summary>
    public PivotAxis Orientation
    {
        get
        {
            if (IsValues)
                return Table.Definition.DataOnRows ? PivotAxis.Row : PivotAxis.Column;
            return Definition?.Axis ?? PivotAxis.None;
        }
        set
        {
            if (value != Orientation)
                Table.Change(() => Table.Place(Index, value));
        }
    }

    /// <summary>The field's place on its axis, counted from 1, the values field counted with the others; 0 for a field on no axis.</summary>
    public int Position
    {
        get
        {
            var definition = Table.Definition;
            var index = Index;
            var list = Orientation switch
            {
                PivotAxis.Row => definition.RowFields,
                PivotAxis.Column => definition.ColumnFields,
                PivotAxis.Page => definition.PageFields.Select(p => p.Field).ToList(),
                _ => [],
            };
            return list.IndexOf(index) + 1;
        }
        set
        {
            var definition = Table.Definition;
            var count = Orientation switch { PivotAxis.Row => definition.RowFields.Count, PivotAxis.Column => definition.ColumnFields.Count, PivotAxis.Page => definition.PageFields.Count, _ => 0 };
            if (value < 1 || value > Math.Max(count, 1))
                throw new ArgumentOutOfRangeException(nameof(value), value, "The axis has no such place.");
            if (count == 0)
                throw new InvalidOperationException("The field stands on no axis.");
            if (value == Position)
                return;
            if (Orientation == PivotAxis.Page)
            {
                // A filter keeps the item it shows.
                Table.Change(() => Table.MovePage(Index, value));
                return;
            }
            Table.Change(() => Table.Place(Index, Orientation, value));
        }
    }

    /// <summary>The field's caption in the table: its own where it has one, else its name. No other field and no data field has the same.</summary>
    public string Caption
    {
        get => IsValues ? Table.Definition.DataCaption : Definition?.Caption ?? CacheField?.Caption ?? SourceName;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            if (IsValues)
            {
                Table.Change(() => Table.Root.SetAttributeValue("dataCaption", PivotMarkup.Encode(value)));
                return;
            }
            var index = Index;
            // On the data model no text gives the model's own name back, blanks are one, and another field may have the same (measured: make 56).
            if (Table.IsOnModel && value.Length <= 255)
            {
                Change(e => e.SetAttributeValue("name", value.Length == 0 ? null : PivotMarkup.Encode(value)));
                return;
            }
            if (value.Trim().Length == 0 || value.Length > 255)
                throw new ArgumentException("A name in a pivot table has 1 to 255 characters.", nameof(value));
            if (Table.Fields.Any(f => f.Index != index && (string.Equals(f.SourceName, value, StringComparison.OrdinalIgnoreCase) || string.Equals(f.Caption, value, StringComparison.OrdinalIgnoreCase)))
                || Table.DataField(value) != null)
                throw new InvalidOperationException(PivotTable.NameTaken);
            Change(e => e.SetAttributeValue("name", value == SourceName ? null : PivotMarkup.Encode(value)));
        }
    }

    // ----------------------------------------------------------------------------------------------------------
    // Subtotals and form

    /// <summary>Whether the field shows its automatic subtotal: the data fields' own summaries. Setting it takes the subtotals of functions away.</summary>
    public bool AutomaticSubtotal
    {
        get => Definition?.AutomaticOnly ?? false;
        set => SetSubtotals(value, []);
    }

    /// <summary>The functions of the field's subtotals in place of the automatic one; none for the automatic one or no subtotals at all.</summary>
    public IReadOnlyList<PivotFunction> Subtotals
    {
        get => Definition?.Subtotals ?? [];
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            SetSubtotals(value.Count > 0, value);
        }
    }

    void SetSubtotals(bool any, IReadOnlyList<PivotFunction> functions) => Change(e =>
    {
        e.SetAttributeValue("defaultSubtotal", any ? null : "0");
        foreach (var (attribute, function) in PivotDefinition.SubtotalAttributes)
            e.SetAttributeValue(attribute, functions.Contains(function) ? "1" : null);
        PivotTable.SubtotalItems(e);
    });

    /// <summary>Whether the field's subtotals stand beside its items, above what lies inside them, in compact and outline form; else below it.</summary>
    public bool SubtotalsAtTop
    {
        get => Definition?.SubtotalTop ?? true;
        set => SetFlag("subtotalTop", value, true);
    }

    /// <summary>Whether a blank line follows each item of the field.</summary>
    public bool BlankLines
    {
        get => Definition?.InsertBlankRow ?? false;
        set => SetFlag("insertBlankRow", value, false);
    }

    /// <summary>Whether the field's items are repeated beside each item inside them, in outline and tabular form.</summary>
    public bool RepeatLabels
    {
        get => Definition?.RepeatLabels ?? false;
        set => Change(e => SetRepeated(e, value));
    }

    /// <summary>Whether the field shows items for which there are no records where it stands.</summary>
    public bool ShowAllItems
    {
        get => Definition?.ShowAll ?? false;
        set => SetFlag("showAll", value, true);
    }

    /// <summary>How the field shows its items on the rows.</summary>
    public PivotForm Form
    {
        get => Definition is not { } own || own is { Outline: true, Compact: true } ? PivotForm.Compact : own.Outline ? PivotForm.Outline : PivotForm.Tabular;
        set => Change(e =>
        {
            e.SetAttributeValue("outline", value == PivotForm.Tabular ? "0" : null);
            if (value != PivotForm.Tabular)
                e.SetAttributeValue("compact", value == PivotForm.Compact ? null : "0");
        });
    }

    // ----------------------------------------------------------------------------------------------------------
    // Order

    /// <summary>How the field's items are ordered.</summary>
    public PivotSortOrder SortOrder => Definition?.SortType switch { "ascending" => PivotSortOrder.Ascending, "descending" => PivotSortOrder.Descending, _ => PivotSortOrder.Manual };

    /// <summary>The data field whose values order the items; null for the items' own order.</summary>
    public PivotDataField? SortedBy => Definition is { SortByData: >= 0 and var data } && data < Table.Definition.DataFields.Count ? new PivotDataField(Table, data) : null;

    /// <summary>
    /// Keeps the field's items in an order, new ones at their place in it: their own order, as Excel sorts a list, or the
    /// one of their values in a data field.
    /// </summary>
    public void Sort(PivotSortOrder order, PivotDataField? by = null)
    {
        if (IsValues)
            throw new InvalidOperationException("The values field cannot be sorted: its data fields are moved one by one.");
        Table.Change(() =>
        {
            Table.Sorted(Index, order, by?.Index ?? -1);
            if (order != PivotSortOrder.Manual && by == null && Definition!.Items.Count > 0)
                Table.SortItems(Index);
        });
    }

    // ----------------------------------------------------------------------------------------------------------
    // Items shown

    /// <summary>Whether items new in the source are shown where the field hides some of its items one by one.</summary>
    public bool IncludeNewItems
    {
        get => PivotMarkup.Flag(Table.FieldElement(Index), "includeNewItemsInFilter", false);
        set => SetFlag("includeNewItemsInFilter", value, false);
    }

    /// <summary>Whether several items can be chosen in the field's filter above the table. Switched off, the filter shows all items.</summary>
    public bool MultipleItems
    {
        get => Meaning is { } of ? ModelView.Read(Table, ModelFields.Of(Table.Cache)).Pages.Exists(p => p.Entry == of.Entry && p.Several) : Definition?.MultipleItemSelectionAllowed ?? false;
        set
        {
            if (value == MultipleItems)
                return;
            if (Table.IsOnModel)
            {
                Change(_ =>
                {
                    var (entry, level) = Meaning!.Value;
                    Table.Choose(entry, level, [], except: false);
                    Table.HierarchyElement(entry).SetAttributeValue("multipleItemSelectionAllowed", value ? "1" : null);
                });
                return;
            }
            Change(e =>
            {
                e.SetAttributeValue("multipleItemSelectionAllowed", value ? "1" : null);
                var chosen = ChosenPlace;
                foreach (var (item, place) in Definition!.Items.Select((i, p) => (i, p)))
                {
                    if (item.Type == "data")
                        item.Element!.SetAttributeValue("h", value && (item.Hidden || chosen >= 0 && place != chosen) ? "1" : null);
                }
                Table.PageElement(Index)?.SetAttributeValue("item", null);
            });
        }
    }

    int ChosenPlace => Table.Definition.PageFields.Find(p => p.Field == Index)?.Item ?? -1;

    /// <summary>The one item the field's filter above the table shows; null for all, or for the several chosen one by one.</summary>
    /// <exception cref="ArgumentException">The field has no item of the name.</exception>
    public string? ChosenItem
    {
        get => Table.IsOnModel ? ChosenMember : ChosenPlace is >= 0 and var place && place < Definition!.Items.Count ? new PivotItem(this, place).Name : null;
        set
        {
            if (Orientation != PivotAxis.Page)
                throw new InvalidOperationException("The field is no filter above the table.");
            if (Table.IsOnModel)
            {
                ChosenMember = value;
                return;
            }
            var place = value == null ? -1 : (Item(value) ?? throw new ArgumentException($"The field {Caption} has no item {value}.", nameof(value))).Place;
            Change(e =>
            {
                e.SetAttributeValue("multipleItemSelectionAllowed", null);
                foreach (var item in Definition!.Items)
                    item.Element!.SetAttributeValue("h", null);
                Table.PageElement(Index)!.SetAttributeValue("item", place < 0 ? null : PivotMarkup.Text(place));
            });
        }
    }

    /// <summary>Shows all items again: those hidden one by one, and those a filter keeps away.</summary>
    public void ClearFilters() => Change(e =>
    {
        if (Meaning is { } of)
        {
            Table.Choose(of.Entry, of.Level, [], except: false);
            foreach (var field in ModelRenewal.Join(Table.Cache, of.Entry))
                Table.RemoveFilters(field, _ => true);
            return;
        }
        foreach (var item in Definition!.Items)
            item.Element!.SetAttributeValue("h", null);
        Table.PageElement(Index)?.SetAttributeValue("item", null);
        Table.RemoveFilters(Index, _ => true);
    });

    /// <summary>Opens or closes all items of the field: whether they show what lies inside them.</summary>
    public void ShowDetail(bool show) => Change(_ =>
    {
        if (Table.IsOnModel)
        {
            ShowModelDetail(show);
            return;
        }
        foreach (var item in Definition!.Items.Where(i => i.Type == "data"))
            item.Element!.SetAttributeValue("sd", show ? null : "0");
    });

    // ----------------------------------------------------------------------------------------------------------
    // Calculated items and fields

    /// <summary>The formula of a calculated field; null for another one. Given another one ("Amount*2"), all tables on the cache calculate by it.</summary>
    /// <exception cref="FormatException">The formula is no formula, or names something that is no field, or the field itself.</exception>
    public string? Formula
    {
        get => CacheField?.Formula;
        set
        {
            if (CacheField is not { IsCalculated: true } own)
                throw new InvalidOperationException("Only a calculated field has a formula.");
            ArgumentNullException.ThrowIfNull(value);
            var formula = value.Trim().TrimStart('=').Trim();
            PivotLayout.CheckFormula(formula, Table);
            if (NamesItself(formula, []))
                throw new FormatException("A calculated field cannot name itself.");
            if (formula != own.Formula?.TrimStart('='))
            {
                Table.ChangeCache(() =>
                {
                    own.Element.SetAttributeValue("formula", PivotMarkup.Encode(formula));
                    Table.Cache.Write();
                });
            }
        }
    }

    /// <summary>Whether a formula names this field, or a calculated field whose formula does.</summary>
    bool NamesItself(string formula, HashSet<string> seen)
    {
        var found = false;
        PivotLayout.Substituted(formula, name =>
        {
            if (Table.Cache.Field(name) is not { } field)
                return 1;
            found |= field.Name == SourceName || field.Formula is { } inner && seen.Add(field.Name) && NamesItself(inner.TrimStart('='), seen);
            return 1;
        });
        return found;
    }

    /// <summary>
    /// Adds an item to the field that a formula calculates from the field's other items: "East+West", "2*'New York'".
    /// The totals count it with the others.
    /// </summary>
    /// <exception cref="FormatException">The formula is no formula, or names something that is no item of the field.</exception>
    public PivotItem AddCalculatedItem(string name, string formula)
    {
        ArgumentNullException.ThrowIfNull(name);
        ArgumentNullException.ThrowIfNull(formula);
        if (IsValues || CacheField is not { } field || field.IsCalculated)
            throw new InvalidOperationException("Only a field with items of its own can have a calculated one.");
        if (field.Group != null)
            throw new InvalidOperationException("You cannot add a calculated item to a grouped field.");
        // Measured: refused for a field the table does not show (make p12) and for one of its filters (make p13).
        if (Orientation is not (PivotAxis.Row or PivotAxis.Column))
            throw new InvalidOperationException("Only a field on the rows or the columns of the table can have a calculated item.");
        var cache = Table.Cache;
        Table.ChangeCache(() =>
        {
            var index = Index;
            cache.Share(index);
            foreach (var table in cache.PivotTables)
                table.CheckCalculatedItems();
            field = cache.Fields[index];
            var items = field.Items;
            if (items.Any(i => string.Equals(PivotText.Label(i, Table.Workbook), name, StringComparison.OrdinalIgnoreCase)))
                throw new InvalidOperationException("The field has an item of that name already.");
            cache.AddCalculatedItem(index, name, WrittenFormula(formula));
            Table.Joined(PivotRemap.Same(cache.Fields.Count));
            foreach (var table in cache.PivotTables)
                table.CheckCalculatedItems();
        });
        return Item(name)!;
    }

    /// <summary>The formula of a calculated item as files hold it: every item with the name of the field.</summary>
    internal string WrittenFormula(string formula)
    {
        var (field, items) = (CacheField!, CacheField!.Items);
        string Label(PivotValue value) => PivotText.Label(value, Table.Workbook);
        var written = PivotFormula.Items(formula.Trim().TrimStart('=').Trim(), (of, item) =>
            of != null && !string.Equals(of, field.Name, StringComparison.OrdinalIgnoreCase) && !string.Equals(of, Caption, StringComparison.OrdinalIgnoreCase) ? null
            : items.FirstOrDefault(i => string.Equals(Label(i), item, StringComparison.OrdinalIgnoreCase)) is { Kind: not PivotValueKind.Missing } found
                ? PivotFormula.Quoted(field.Name) + "[" + PivotFormula.Quoted(Label(found)) + "]" : null)
            ?? throw new FormatException($"The formula {formula} names something that is no item of {Caption}.");
        Table.Workbook.Evaluate("=" + PivotFormula.Items(written, (_, _) => "1"), Table.Sheet);
        return written;
    }

    /// <summary>Takes a calculated field away from all tables on the cache.</summary>
    public void Delete()
    {
        if (CacheField is not { IsCalculated: true })
            throw new InvalidOperationException("Only a calculated field can be deleted: the others are of the source.");
        Table.ChangeCache(() => Table.Joined(Table.Cache.RemoveFields([Index])));
    }
}

public sealed partial class PivotItem
{
    void Change(Action<XElement> change) => Field.Table.Change(() =>
    {
        change(Definition.Element!);
        Field.Table.Changed();
    });

    /// <summary>Whether the table shows the item. A field always shows one.</summary>
    public bool Visible
    {
        get => !Definition.Hidden;
        set
        {
            if (value == Visible)
                return;
            if (Field.Table.IsOnModel)
            {
                ShowMember(value);
                return;
            }
            if (!value && Field.Items.Count(i => i.Visible) == 1)
                throw new InvalidOperationException("A pivot field shows at least one of its items.");
            Change(e => e.SetAttributeValue("h", value ? null : "1"));
        }
    }

    /// <summary>Whether the item shows the items of the fields inside it; closed, it stands for all of them.</summary>
    public bool ShowDetail
    {
        get => Field.Table.IsOnModel ? Field.ModelDetail(Definition) : Definition.ShowDetail;
        set => Change(e =>
        {
            if (Field.Table.IsOnModel)
                Field.ShowModelDetail(Place, value);
            else
                e.SetAttributeValue("sd", value ? null : "0");
        });
    }

    /// <summary>The item's caption in place of its value; null for none.</summary>
    public string? Caption
    {
        get => Definition.Caption;
        set
        {
            if (value != null && Field.Items.Any(i => i.Place != Place && string.Equals(i.Name, value, StringComparison.OrdinalIgnoreCase)))
                throw new InvalidOperationException("The field has an item of that name already.");
            Change(e => e.SetAttributeValue("n", value == null ? null : PivotMarkup.Encode(value)));
        }
    }

    /// <summary>The item's place among the field's items, counted from 1. Moving an item ends the field's sorting.</summary>
    public int Position
    {
        get
        {
            var place = Place;
            return Field.Definition!.Items.Take(place).Count(i => i.Type == "data") + 1;
        }
        set
        {
            if (value < 1 || value > Field.Items.Count)
                throw new ArgumentOutOfRangeException(nameof(value), value, "The field has no such place.");
            Field.Table.Change(() => Field.Table.MoveItem(Field.Index, Place, value));
        }
    }

    /// <summary>The formula of a calculated item, its field's items named as Region[East]; null for another one.</summary>
    /// <exception cref="InvalidOperationException">Set for an item that is of the source.</exception>
    /// <exception cref="FormatException">Set to no formula, or to one that names something that is no item of the field.</exception>
    public string? Formula
    {
        get => IsCalculated ? Field.Table.Cache.ItemFormula(Field.Index, CacheIndex) : null;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            if (!IsCalculated)
                throw new InvalidOperationException("Only a calculated item has a formula: the others are of the source.");
            var table = Field.Table;
            var written = Field.WrittenFormula(value);
            table.ChangeCache(() =>
            {
                table.Cache.SetItemFormula(Field.Index, CacheIndex, written);
                table.Joined(PivotRemap.Same(table.Cache.Fields.Count));
            });
        }
    }

    /// <summary>
    /// The place of a calculated item's formula in the order they are solved in, over all fields of the table, counted from 1; 0 for an item that is of the source. Where two of them
    /// meet, the last one has the say.
    /// </summary>
    public int SolveOrder
    {
        get => IsCalculated ? Field.Table.Cache.CalculatedItems.TakeWhile(i => (i.Field, i.Item) != (Field.Index, CacheIndex)).Count() + 1 : 0;
        set
        {
            var table = Field.Table;
            if (!IsCalculated)
                throw new InvalidOperationException("Only calculated items are solved in an order.");
            if (value < 1 || value > table.Cache.CalculatedItems.Count())
                throw new ArgumentOutOfRangeException(nameof(value), value, "There is no such place.");
            table.ChangeCache(() =>
            {
                table.Cache.MoveItemFormula(Field.Index, CacheIndex, value);
                table.Joined(PivotRemap.Same(table.Cache.Fields.Count));
            });
        }
    }

    /// <summary>Takes a calculated item away from all tables on the cache.</summary>
    public void Delete()
    {
        if (!IsCalculated)
            throw new InvalidOperationException("Only a calculated item can be deleted: the others are of the source.");
        var table = Field.Table;
        table.ChangeCache(() => table.Joined(table.Cache.RemoveCalculatedItem(Field.Index, CacheIndex)));
    }
}

public sealed partial class PivotDataField
{
    void Change(Action<XElement> change) => Table.Change(() =>
    {
        change(Definition.Element!);
        Table.Changed();
    });

    /// <summary>The caption of the data field, as the table shows it ("Sum of Amount"); no field of the table has the same.</summary>
    public string Caption
    {
        get => Definition.Name;
        set
        {
            Table.CheckCaption(value, this);
            Change(e => e.SetAttributeValue("name", PivotMarkup.Encode(value)));
            name = value;
        }
    }

    /// <summary>How the values are summarized. A caption that names the function follows it.</summary>
    public PivotFunction Function
    {
        get => Definition.Function;
        set
        {
            var definition = Definition;
            if (value == definition.Function)
                return;
            if (Table.IsOnModel)
            {
                Table.Summarize(Index, value);
                return;
            }
            if (value == PivotFunction.DistinctCount)
                throw new InvalidOperationException("Different values are counted in PivotTable reports on the data model alone.");
            if (Table.Cache.Fields[definition.Field].IsCalculated)
                throw new InvalidOperationException("A calculated field is always a sum.");
            var taken = Table.Definition.DataFields.Where(d => d != definition).Select(d => d.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var caption = Table.Renamed(definition.Name, SourceField.SourceName, definition.Function, value, taken);
            Change(e =>
            {
                e.SetAttributeValue("subtotal", value == PivotFunction.Sum ? null : PivotDefinition.FunctionName(value));
                e.SetAttributeValue("name", PivotMarkup.Encode(caption));
                Table.Changed();
                Table.CheckCalculatedItems();
            });
            name = caption;
        }
    }

    /// <summary>The number format of the values, as cells have them ("#,##0.00"); null for the general one.</summary>
    public string? NumberFormat
    {
        get => Definition.NumberFormatId is { } id ? Table.Workbook.Styles.Code(id) : null;
        set
        {
            var id = value == null ? 0 : Table.Workbook.Styles.EnsureNumberFormat(Formats.NumberFormat.Taken(value));
            Change(e =>
            {
                e.SetAttributeValue("numFmtId", id == 0 ? null : PivotMarkup.Text(id));
                PivotFormats.Numbered(Table, Index, value);
            });
        }
    }

    /// <summary>Whether the values show as they are, or as a share of, a difference to or a rank among others (<see cref="Show(PivotShowAs, PivotField?, PivotItem?)"/>).</summary>
    public PivotShowAs ShowAs => Definition.ShowAs;

    /// <summary>The field the values are shown relative to; null for none.</summary>
    public PivotField? BaseField => Definition.ShowAs == PivotShowAs.Normal || Definition.BaseField < 0 ? null : new PivotField(Table, Definition.BaseField);

    /// <summary>The item the values are shown relative to; null for none, or where it is the one before or after.</summary>
    public PivotItem? BaseItem => BaseField is { } to && Definition.BaseItem < (to.Definition?.Items.Count ?? 0) ? new PivotItem(to, Definition.BaseItem) : null;

    /// <summary>
    /// Shows the values as they are (Normal), as shares of the totals, or relative to a field: running totals and ranks
    /// along its items, differences to and shares of one of them.
    /// </summary>
    /// <param name="kind">What is shown.</param>
    /// <param name="field">The base field, for what is shown along or relative to one.</param>
    /// <param name="item">The base item, for differences and shares.</param>
    public void Show(PivotShowAs kind, PivotField? field = null, PivotItem? item = null) => Show(kind, field, item?.Place);

    /// <summary>Shows the values as a difference to or a share of an item, named by its caption or value, of a field that need not be on an axis.</summary>
    public void Show(PivotShowAs kind, PivotField field, string item)
    {
        ArgumentNullException.ThrowIfNull(field);
        ArgumentNullException.ThrowIfNull(item);
        Table.Change(() =>
        {
            Table.ListItems(field.Index);
            Show(kind, field, (field.Item(item) ?? throw new ArgumentException($"The field {field.Caption} has no such item.", nameof(item))).Place);
        });
    }

    /// <summary>Shows the values as a difference to or a share of the item before each one.</summary>
    public void ShowToPrevious(PivotShowAs kind, PivotField field) => Show(kind, field, DataDefinition.PreviousItem);

    /// <summary>Shows the values as a difference to or a share of the item after each one.</summary>
    public void ShowToNext(PivotShowAs kind, PivotField field) => Show(kind, field, DataDefinition.NextItem);

    void Show(PivotShowAs kind, PivotField? field, int? item)
    {
        var toItem = kind is PivotShowAs.Difference or PivotShowAs.Percent or PivotShowAs.PercentDifference;
        var along = kind is PivotShowAs.RunningTotal or PivotShowAs.PercentOfRunningTotal or PivotShowAs.RankAscending or PivotShowAs.RankDescending or PivotShowAs.PercentOfParent;
        if ((toItem || along) && field == null)
            throw new ArgumentException("What is shown needs a base field.", nameof(field));
        if (toItem && item == null)
            throw new ArgumentException("What is shown needs a base item.", nameof(item));
        Change(e =>
        {
            if (toItem || along)
                Table.ListItems(field!.Index);
            PivotMarkup.SetShowAs(e, kind, toItem || along ? field!.Index : 0, toItem ? item!.Value : 0);
        });
    }

    /// <summary>The data field's place among the others, counted from 1.</summary>
    public int Position
    {
        get => Index + 1;
        set
        {
            if (value < 1 || value > Table.Definition.DataFields.Count)
                throw new ArgumentOutOfRangeException(nameof(value), value, "The table has no such place.");
            if (value != Position)
                Table.Change(() => Table.MoveData(Index, value));
        }
    }

    /// <summary>Has the table summarize the field no longer.</summary>
    public void Remove() => Table.Change(() => Table.MoveData(Index, 0));
}
