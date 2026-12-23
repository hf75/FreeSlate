using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Pivot
{
    // Pivot tables on the workbook's data model. They keep no records: what they show is asked of the model each time they are laid out, in MDX as
    // Excel asks it (measured: tests/corpus/xlsx/questions/make/41-model-pivots.txt). Their fields are the columns and hierarchies of the model's
    // tables, their data fields its measures.
    public sealed partial class PivotTable
    {
        ModelAnswers? answered;

        /// <summary>Whether the table shows the workbook's data model (<see cref="Workbook.Model"/>) rather than records of its cache.</summary>
        public bool IsOnModel => CacheOrNull is { IsOnModel: true };

        /// <summary>
        /// The query in MDX a table on the data model asks for its rows, columns, values and filters; null for a table that shows nothing yet, and
        /// for one that is not on the model.
        /// </summary>
        public string? Mdx => IsOnModel && ModelView.Read(this, ModelFields.Of(Workbook)) is { IsEmpty: false } view ? ModelQuery.Text(view) : null;

        /// <summary>Whether members of the model without any value show on the rows of the table, too, or on its columns.</summary>
        public bool ShowEmptyRows
        {
            get => Definition.ShowEmptyRow;
            set => SetFlag("showEmptyRow", value, false);
        }

        public bool ShowEmptyColumns
        {
            get => Definition.ShowEmptyColumn;
            set => SetFlag("showEmptyCol", value, false);
        }

        /// <summary>
        /// Makes formulas of a table on the data model: its labels become cube members, its values cube values that name them, and the table is one no
        /// more. The filters above it stay a table of their own, whose cells the formulas name, or become formulas too.
        /// </summary>
        /// <param name="filters">Whether the filters become formulas, too.</param>
        public void ConvertToFormulas(bool filters = false) => throw new NotSupportedException();

        /// <summary>The place among the data fields of the one a filter of values asks; -1 for a measure the table does not show.</summary>
        internal int DataOf(FilterDefinition filter) => PivotMarkup.Int(filter.Element!, "iMeasureHier") is not { } hierarchy ? filter.Data
            : Definition.DataFields.FindIndex(d => (uint)d.Field < (uint)Cache.Fields.Count && PivotMarkup.Int(Cache.Fields[d.Field].Element, "hierarchy") == hierarchy);

        internal void Answered(ModelAnswers answers) => (answered, kept) = (answers, null);

        /// <summary>What a name means in the model: "Products[Color]", "Dates[Calendar][Year]", "[Total]", the same in MDX, or the caption of a field the table shows.</summary>
        internal (ModelEntry Entry, int Level) Meant(string name)
        {
            ArgumentNullException.ThrowIfNull(name);
            var fields = ModelFields.Of(Workbook);
            return fields.Find(name) ?? (Fields.FirstOrDefault(f => string.Equals(f.Caption, name, StringComparison.OrdinalIgnoreCase)) is { } shown ? fields.Find(shown.SourceName) : null)
                ?? throw new ArgumentException($"The data model has no column, hierarchy or measure {name}.", nameof(name));
        }

        PivotField PutEntry(string name, PivotAxis axis)
        {
            var (entry, level) = Meant(name);
            if (entry.IsMeasure)
                throw new InvalidOperationException("A measure can be summarized alone, not placed on the rows, the columns or the filters.");
            var field = entry.Field(level);
            if (Fields.FirstOrDefault(f => f.SourceName == field)?.Orientation != axis)
                Change(() => PlaceEntry(entry, axis));
            return Fields.First(f => f.SourceName == field);
        }

        /// <summary>Puts a hierarchy of the model on an axis with all its levels, at a place counted from 1 or behind the others (0), or off its axis (None); part of a change.</summary>
        void PlaceEntry(ModelEntry entry, PivotAxis axis, int position = 0)
        {
            var fields = ModelRenewal.Join(Cache, entry);
            foreach (var field in fields)
                TakeOff(field);
            // Off the table a hierarchy forgets its filters; as a filter above it, those of labels and values.
            if (axis is PivotAxis.None or PivotAxis.Page)
            {
                foreach (var field in fields)
                    RemoveFilters(field, _ => true);
            }
            if (axis != PivotAxis.None)
            {
                FieldElement(fields[0]).SetAttributeValue("axis", axis switch { PivotAxis.Row => "axisRow", PivotAxis.Column => "axisCol", _ => "axisPage" });
                Insert(axis, axis == PivotAxis.Page
                    ? new XElement(Main + "pageField", new XAttribute("fld", fields[0]), new XAttribute("hier", "-1"), new XAttribute("name", PivotMarkup.Encode(entry.All)), new XAttribute("cap", "All"))
                    : new XElement(Main + "field", new XAttribute("x", fields[0])), position);
            }
            Changed();
        }

        /// <summary>
        /// Has the table show a measure of the model, "[Total]", or summarize a column, "Sales[Qty]": then the model gets a hidden measure for it,
        /// unless it has one for the same column and function.
        /// </summary>
        PivotDataField AddModelData(string name, PivotFunction? function, string? caption)
        {
            var (book, place) = (Workbook, Definition.DataFields.Count);
            var before = book.Model.Take(null);
            try
            {
                Change(() =>
                {
                    var (entry, _) = Meant(name);
                    var words = PivotWords.For(book.Culture);
                    var element = new XElement(Main + "dataField");
                    if (entry.IsMeasure)
                    {
                        if (function != null)
                            throw new InvalidOperationException($"The measure {entry.Caption} says itself what it summarizes.");
                        element.SetAttributeValue("subtotal", "count");
                    }
                    else
                    {
                        if (entry.IsMade)
                            throw new InvalidOperationException($"The hierarchy {entry.Caption} has no values to summarize: name one of its columns.");
                        var column = entry.Hierarchy!.Levels[1].Column!.Model!;
                        var chosen = function ?? (column.Type is ModelType.WholeNumber or ModelType.DecimalNumber or ModelType.Currency ? PivotFunction.Sum : PivotFunction.Count);
                        var measure = ModelFields.Summary(book, column, chosen);
                        entry = ModelFields.Of(book).Of(measure);
                        caption ??= PivotSource.Unique(words.ModelCaption(chosen, column.Name), Definition.DataFields.Select(d => d.Name).ToHashSet(StringComparer.OrdinalIgnoreCase));
                        Summarizing(element, chosen);
                    }
                    var index = ModelRenewal.Join(Cache, entry)[0];
                    if (Definition.DataFields.Exists(d => d.Field == index))
                        throw new InvalidOperationException($"The PivotTable report shows the measure {entry.Caption} already.");
                    if (caption != null)
                    {
                        CheckCaption(caption, null);
                        element.SetAttributeValue("name", PivotMarkup.Encode(caption));
                    }
                    element.SetAttributeValue("fld", index);
                    element.SetAttributeValue("baseField", "0");
                    element.SetAttributeValue("baseItem", "0");
                    element.ReplaceAttributes(element.Attributes().OrderBy(a => Array.IndexOf(["name", "fld", "subtotal"], a.Name.LocalName) is >= 0 and var at ? at : 9).ToList());
                    var list = PivotMarkup.Child(Root, "dataFields", PivotMarkup.TableOrder);
                    list.Add(element);
                    list.SetAttributeValue("count", list.Elements().Count());
                    FieldElement(index).SetAttributeValue("dataField", "1");
                    Changed();
                    PlaceValues();
                });
            }
            catch
            {
                book.Model.Restore(before);
                throw;
            }
            return new PivotDataField(this, place);
        }

        /// <summary>Has a data field say the function its measure summarizes a column by.</summary>
        void Summarizing(XElement data, PivotFunction function)
        {
            // How many different ones there are has no word of its own.
            data.SetAttributeValue("subtotal", function switch { PivotFunction.Sum => null, PivotFunction.DistinctCount => "count", _ => PivotDefinition.FunctionName(function) });
            const string uri = "{FABC7310-3BB5-11E1-824E-6D434824019B}";
            data.Elements(Main + "extLst").Elements(Main + "ext").Where(e => string.Equals((string?)e.Attribute("uri"), uri, StringComparison.OrdinalIgnoreCase)).Remove();
            data.Elements(Main + "extLst").Where(l => !l.HasElements).Remove();
            if (function != PivotFunction.DistinctCount)
                return;
            PivotMarkup.Child(data, "extLst", ["extLst"]).Add(new XElement(Main + "ext", new XAttribute("uri", uri), new XAttribute(XNamespace.Xmlns + "x15", ModelView.X15.NamespaceName),
                new XElement(ModelView.X15 + "dataField", new XAttribute("isCountDistinct", "1"))));
        }

        /// <summary>Has a data field summarize its column by another function: another measure of the model.</summary>
        internal void Summarize(int index, PivotFunction function)
        {
            var (book, data) = (Workbook, Definition.DataFields[index]);
            var before = book.Model.Take(null);
            try
            {
                Change(() =>
                {
                    var measure = ModelFields.Of(book).Find(Cache.Fields[data.Field].Name)?.Entry.Measure;
                    if (ModelFields.Summarized(measure) is not { } summed)
                        throw new InvalidOperationException("A measure says itself what it summarizes.");
                    var (element, words) = (data.Element!, PivotWords.For(book.Culture));
                    var entry = ModelFields.Of(book).Of(ModelFields.Summary(book, summed.Column, function));
                    entry = ModelFields.Of(book).Of(entry.Measure!);
                    var place = ModelRenewal.Join(Cache, entry)[0];
                    if (Definition.DataFields.Exists(d => d.Field == place))
                        throw new InvalidOperationException($"The PivotTable report shows the measure {entry.Caption} already.");
                    var given = words.ModelCaption(summed.Function, summed.Column.Name);
                    if (data.Name.StartsWith(given, StringComparison.OrdinalIgnoreCase))
                        element.SetAttributeValue("name", PivotMarkup.Encode(words.ModelCaption(function, summed.Column.Name) + data.Name[given.Length..]));
                    element.SetAttributeValue("fld", place);
                    Summarizing(element, function);
                    Changed();
                });
            }
            catch
            {
                book.Model.Restore(before);
                throw;
            }
        }

        // --------------------------------------------------------------------------------------------------------
        // Members chosen by hand

        /// <summary>What the table says of a hierarchy beside its fields (pivotHierarchy); part of a change.</summary>
        internal XElement HierarchyElement(ModelEntry entry)
        {
            var place = ModelView.Listed(Cache).FindIndex(n => string.Equals(n, entry.Unique, StringComparison.OrdinalIgnoreCase));
            var list = PivotMarkup.Child(Root, "pivotHierarchies", PivotMarkup.TableOrder);
            return list.Elements().ElementAtOrDefault(place) ?? throw new InvalidOperationException("The PivotTable report does not show the hierarchy.");
        }

        /// <summary>The unique names of the members of a level, with their captions, in the model's order.</summary>
        internal static List<MdxMember> Members(Workbook book, ModelEntry entry, int level)
        {
            var axis = book.Model.EvaluateMdx($"SELECT {{{entry.Field(level)}.AllMembers}} ON COLUMNS FROM [Model] WHERE ([Measures].[__No measures defined])").Axes[0];
            return [.. axis.Tuples.Select(t => t[0])];
        }

        /// <summary>The members that names mean: captions, keys as MDX writes them, "&amp;[Red]", or whole names, "[Products].[Color].&amp;[Red]"; "" is the blank one.</summary>
        internal static List<MdxMember> Named(Workbook book, ModelEntry entry, int level, IEnumerable<string> names)
        {
            var (members, blank, found) = (Members(book, entry, level), PivotWords.For(book.Culture).Blank, new List<MdxMember>());
            foreach (var name in names)
            {
                var member = members.Find(m => string.Equals(m.UniqueName, name, StringComparison.OrdinalIgnoreCase))
                    ?? (name.StartsWith('&') ? members.Find(m => m.UniqueName.EndsWith("." + name, StringComparison.OrdinalIgnoreCase)) : null)
                    ?? members.Find(m => string.Equals(m.Caption, name, StringComparison.OrdinalIgnoreCase))
                    ?? (name.Length == 0 || string.Equals(name, blank, StringComparison.OrdinalIgnoreCase) ? members.Find(m => m.Value.IsBlank) : null)
                    ?? members.Find(m => m.Value is { IsBlank: false, Kind: ModelValue.DateKind or ModelValue.LogicalKind } value && string.Equals(PivotText.Label(ModelRenewal.Item(m, false), book), name, StringComparison.OrdinalIgnoreCase))
                    ?? throw new ArgumentException($"The field {entry.FieldCaption(level)} has no item {name}.", nameof(names));
                if (!found.Contains(member))
                    found.Add(member);
            }
            return found;
        }
    }

    public sealed partial class PivotField
    {
        /// <summary>The hierarchy of the model the field is a level of, or its measure; null in a table that is not on the model.</summary>
        internal (ModelEntry Entry, int Level)? Meaning => Table.IsOnModel && !IsValues ? ModelFields.Of(Table.Workbook).Find(SourceName) : null;

        /// <summary>
        /// Shows the items named and no others, as the boxes in the field's list do. In a table on the data model they can be named by their
        /// captions, by their keys in MDX ("&amp;[Red]") or their whole names, also those the table does not show now. The items of a filter above the
        /// table are chosen so, too: then it lets several be chosen.
        /// </summary>
        /// <exception cref="ArgumentException">The field has no item of a name.</exception>
        public void ShowOnly(params string[] items) => Pick(items, except: false);

        /// <summary>Shows all items but those named, new ones among them.</summary>
        /// <exception cref="ArgumentException">The field has no item of a name.</exception>
        public void Hide(params string[] items) => Pick(items, except: true);

        void Pick(string[] items, bool except)
        {
            ArgumentNullException.ThrowIfNull(items);
            if (Orientation == PivotAxis.None)
                throw new InvalidOperationException("The field is on no axis of the PivotTable report.");
            if (!except && items.Length == 0)
                throw new InvalidOperationException("A pivot field shows at least one of its items.");
            if (Meaning is { } of)
            {
                var names = PivotTable.Named(Table.Workbook, of.Entry, of.Level, items).Select(m => m.UniqueName).ToList();
                Table.Change(() => Pick(of.Entry, of.Level, names, except));
                return;
            }
            var places = items.Select(i => (Item(i) ?? throw new ArgumentException($"The field {Caption} has no item {i}.", nameof(items))).Place).ToHashSet();
            if (except && Items.All(i => places.Contains(i.Place)))
                throw new InvalidOperationException("A pivot field shows at least one of its items.");
            Change(e =>
            {
                if (Orientation == PivotAxis.Page)
                {
                    e.SetAttributeValue("multipleItemSelectionAllowed", "1");
                    Table.PageElement(Index)!.SetAttributeValue("item", null);
                }
                foreach (var (item, place) in Definition!.Items.Select((i, p) => (i, p)).Where(x => x.i.Type == "data"))
                    item.Element!.SetAttributeValue("h", places.Contains(place) == except ? "1" : null);
            });
        }

        /// <summary>Notes the members chosen of a hierarchy, or those left out; part of a change.</summary>
        void Pick(ModelEntry entry, int level, List<string> names, bool except)
        {
            var element = Table.HierarchyElement(entry);
            element.Elements(Main + "members").Remove();
            foreach (var field in ModelRenewal.Join(Table.Cache, entry))
                Table.FieldElement(field).Element(Main + "items")?.Elements().Attributes("s").Remove();
            element.SetAttributeValue("includeNewItemsInFilter", except && names.Count > 0 ? "1" : null);
            if (names.Count > 0)
                element.AddFirst(new XElement(Main + "members", new XAttribute("count", names.Count), new XAttribute("level", level), names.Select(n => new XElement(Main + "member", new XAttribute("name", PivotMarkup.Encode(n))))));
            if (Table.PageElement(ModelRenewal.Join(Table.Cache, entry)[0]) is { } page)
            {
                element.SetAttributeValue("multipleItemSelectionAllowed", names.Count > 0 ? "1" : null);
                page.SetAttributeValue("name", PivotMarkup.Encode(entry.All));
                page.SetAttributeValue("cap", "All");
            }
            Table.Changed();
        }

        /// <summary>The member a filter above a table on the model shows.</summary>
        string? ChosenMember
        {
            get
            {
                var entry = Meaning!.Value.Entry;
                var page = ModelView.Read(Table, ModelFields.Of(Table.Workbook)).Pages.Find(p => p.Entry == entry);
                return page is not { Several: false } || page.Page == entry.All ? null : page.PageCaption;
            }
            set
            {
                var (entry, level) = Meaning!.Value;
                var member = value == null ? null : PivotTable.Named(Table.Workbook, entry, level, [value])[0];
                Table.Change(() =>
                {
                    Pick(entry, level, [], except: false);
                    var page = Table.PageElement(ModelRenewal.Join(Table.Cache, entry)[0])!;
                    page.SetAttributeValue("name", PivotMarkup.Encode(member?.UniqueName ?? entry.All));
                    page.SetAttributeValue("cap", PivotMarkup.Encode(member?.Caption ?? "All"));
                    Table.Changed();
                });
            }
        }

        /// <summary>Opens or closes all members of a level; part of a change.</summary>
        void ShowModelDetail(bool show)
        {
            var (entry, level) = Meaning!.Value;
            if (entry.IsMade && level < entry.Depth)
            {
                Table.FieldElement(ModelRenewal.Join(Table.Cache, entry)[level]).SetAttributeValue("allDrilled", show ? "1" : null);
                Definition!.Items.ForEach(i => i.Element!.SetAttributeValue("d", null));
                return;
            }
            var element = Table.FieldElement(Index);
            element.SetAttributeValue("defaultAttributeDrillState", show ? "1" : null);
            foreach (var item in Definition!.Items.Where(i => i.Type == "data"))
                item.Element!.SetAttributeValue("e", show ? null : "0");
        }

        /// <summary>Opens or closes a member; part of a change.</summary>
        internal void ShowModelDetail(int place, bool show)
        {
            var (entry, level) = Meaning!.Value;
            var items = Definition!.Items;
            if (!entry.IsMade || level >= entry.Depth)
            {
                items[place].Element!.SetAttributeValue("e", show ? null : "0");
                return;
            }
            // Where all are open the others stay so, now one by one.
            var next = Table.FieldElement(ModelRenewal.Join(Table.Cache, entry)[level]);
            if (PivotMarkup.Flag(next, "allDrilled", false))
            {
                if (show)
                    return;
                next.SetAttributeValue("allDrilled", null);
                foreach (var item in items.Where(i => i.Type == "data" && PivotMarkup.Flag(i.Element!, "c", false)))
                    item.Element!.SetAttributeValue("d", "1");
            }
            items[place].Element!.SetAttributeValue("d", show ? "1" : null);
        }

        /// <summary>Whether a member shows what is below it or inside it.</summary>
        internal bool ModelDetail(ItemDefinition item)
        {
            var (entry, level) = Meaning!.Value;
            if (!entry.IsMade || level >= entry.Depth)
                return PivotMarkup.Flag(item.Element!, "e", true);
            return PivotMarkup.Flag(item.Element!, "d", false) || Table.Fields.FirstOrDefault(f => f.SourceName == entry.Field(level + 1)) is { } next && PivotMarkup.Flag(Table.FieldElement(next.Index), "allDrilled", false);
        }
    }

    public sealed partial class PivotItem
    {
        /// <summary>What MDX calls the item of a table on the data model, "[Products].[Color].&amp;[Red]"; null in other tables.</summary>
        public string? UniqueName => Field.Meaning == null || Field.CacheField is not { } cached ? null : ModelView.Names(cached).ElementAtOrDefault(Definition.Index);

        void ShowMember(bool show)
        {
            var (entry, level) = Field.Meaning!.Value;
            var part = ModelView.Read(Field.Table, ModelFields.Of(Field.Table.Workbook)) is var view ? view.Rows.Concat(view.Columns).First(p => p.Entry == entry) : null;
            if (UniqueName is not { } name || show)
                return;
            if (part is { Except: false, Chosen.Count: > 0 })
                Field.ShowOnly([.. part.Chosen.Where(c => c != name)]);
            else
                Field.Hide([.. part!.Chosen, name]);
        }
    }

    public sealed partial class PivotCache
    {
        bool? onModel;

        /// <summary>Whether the cache is one of the workbook's data model: its connection is the one to the model.</summary>
        internal bool IsOnModel
        {
            get
            {
                Fresh();
                return onModel ??= (string?)SourceElement?.Attribute("type") == "external" && PivotMarkup.Int(SourceElement, "connectionId") is { } id
                    && ModelParts.ModelConnectionId(Package, Workbook.PartName) == id;
            }
        }
    }
}

namespace FreeSlate.Xlsx
{
    public sealed partial class Worksheet
    {
        /// <summary>
        /// Adds a pivot table on the workbook's data model. Its fields are named as DAX names them, a column of any of the model's tables
        /// "Products[Color]", a hierarchy "Dates[Calendar]", a measure "[Total]":
        /// <see cref="PivotTable.AddRowField"/>, <see cref="PivotTable.AddDataField"/>, which makes a hidden measure of a column, "Sum of Qty".
        /// </summary>
        /// <param name="cell">The cell the table begins in, "A3"; its filters stand above it.</param>
        /// <param name="model">The model: that of the sheet's workbook (<see cref="Workbook.Model"/>).</param>
        /// <param name="name">The table's name; null for the next one free.</param>
        /// <exception cref="InvalidOperationException">The model has no table, or something is in the way.</exception>
        public PivotTable AddPivotTable(string cell, DataModel model, string? name = null)
        {
            ArgumentNullException.ThrowIfNull(model);
            if (!ReferenceEquals(model, Workbook.Model))
                throw new ArgumentException("The data model is one of another workbook.", nameof(model));
            if (model.Tables.Count == 0)
                throw new InvalidOperationException("The data model has no table to show.");
            return PivotMaker.Add(this, CellRef.Parse(cell), null, null, name, model: true);
        }
    }
}
