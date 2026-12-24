using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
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
        public string? Mdx => IsOnModel && ModelView.Read(this, ModelFields.Of(Cache)) is { IsEmpty: false } view ? ModelQuery.Text(view) : null;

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
        /// Makes formulas of a table on the data model, as Excel's command does: its labels become cube members, CUBEMEMBER, its values CUBEVALUE,
        /// which names the labels, and the table is one no more. The filters above it stay a table of their own, whose cells the formulas name, or
        /// become formulas too. The cells keep how they stand; number formats come with the measures.
        /// </summary>
        /// <param name="filters">Whether the filters become formulas, too.</param>
        /// <exception cref="InvalidOperationException">The table is not on the data model, shows nothing, or its sheet is protected.</exception>
        public void ConvertToFormulas(bool filters = false)
        {
            if (!IsOnModel)
                throw new InvalidOperationException("Only a PivotTable report on the data model can be converted to formulas.");
            if (!OnSheet || Definition is { DataFields.Count: 0, RowFields.Count: 0, ColumnFields.Count: 0 })
                throw new InvalidOperationException("The PivotTable report shows nothing that could become formulas.");
            // By what the model says now.
            Change(() => { });
            var (sheet, styles, book) = (Sheet, Workbook.Styles, Workbook);
            var formulas = PivotLayout.Formulas(this, filters);
            var alone = !filters && Definition.PageFields.Count > 0;
            var own = Definition.DataFields.Exists(d => d.NumberFormatId != null);
            var texts = new List<(int Row, int Column, CellValue Value, int Style)>();
            foreach (var range in alone ? [Location] : Filled)
            {
                for (var r = range.Row; r <= range.LastRow; r++)
                {
                    for (var c = range.Column; c <= range.LastColumn; c++)
                    {
                        var style = sheet.StyleIndex(r, c);
                        // A format the table gave its values stays, those of the measures come with their values.
                        texts.Add((r, c, sheet[r, c], styles.EnsurePivotButton(own ? style : styles.EnsureCellFormat(style, 0), false)));
                    }
                }
            }
            if (alone)
                Change(LeaveFilters);
            else
                Remove();
            foreach (var (row, column, value, style) in texts)
            {
                if (!value.IsEmpty || style != 0)
                    sheet.SetPivotCell(row, column, value, style);
            }
            var shown = texts.ToDictionary(t => (t.Row, t.Column), t => t.Value);
            foreach (var (row, column, text, _) in formulas)
            {
                sheet.PutFormula(row, column, text);
                // The table had from the model what the formula gives: the cell shows it until the workbook calculates.
                if (shown.TryGetValue((row, column), out var value) && !value.IsEmpty)
                    sheet.Cells.Ensure(row, column).SetValue(value);
            }
            book.Edited();
        }

        /// <summary>Leaves nothing of the table but its filters, which take no cell below them (measured: make 41, "made formulas of two fields"); part of a change.</summary>
        void LeaveFilters()
        {
            PivotConditions.Forget(this);
            foreach (var name in new[] { "rowFields", "rowItems", "colFields", "colItems", "dataFields", "formats", "chartFormats", "filters" })
                Root.Element(Main + name)?.Remove();
            foreach (var field in Root.Element(Main + "pivotFields")!.Elements())
            {
                field.SetAttributeValue("dataField", null);
                if ((string?)field.Attribute("axis") != "axisPage")
                    field.SetAttributeValue("axis", null);
            }
            Root.SetAttributeValue("useAutoFormatting", null);
            Root.SetAttributeValue("dataOnRows", null);
            var location = Root.Element(Main + "location")!;
            location.SetAttributeValue("ref", Location.First.ToString());
            foreach (var name in new[] { "firstHeaderRow", "firstDataRow", "firstDataCol" })
                location.SetAttributeValue(name, "0");
            Changed();
        }

        /// <summary>The place among the data fields of the one a filter of values asks; -1 for a measure the table does not show.</summary>
        internal int DataOf(FilterDefinition filter) => PivotMarkup.Int(filter.Element!, "iMeasureHier") is not { } hierarchy ? filter.Data
            : Definition.DataFields.FindIndex(d => (uint)d.Field < (uint)Cache.Fields.Count && PivotMarkup.Int(Cache.Fields[d.Field].Element, "hierarchy") == hierarchy);

        /// <summary>Has a filter above the table let one member through, or all; part of a change.</summary>
        internal void ChoosePage(ModelEntry entry, int level, string? member, string caption)
        {
            Choose(entry, level, [], except: false);
            var page = PageElement(ModelRenewal.Join(Cache, entry)[0])!;
            page.SetAttributeValue("name", member == null ? null : PivotMarkup.Encode(member));
            page.SetAttributeValue("cap", PivotMarkup.Encode(caption));
            Changed();
        }

        internal void Answered(ModelAnswers answers) => (answered, kept) = (answers, null);

        /// <summary>Has the cache list the fields of a hierarchy's levels before the table shows it.</summary>
        internal void Join(ModelEntry entry)
        {
            if (!Fields.Any(f => f.Meaning?.Entry == entry))
                Note(() => ModelRenewal.Join(Cache, entry));
        }

        /// <summary>What a name means in the model: "Products[Color]", "Dates[Calendar][Year]", "[Total]", the same in MDX, or the caption of a field the table shows.</summary>
        internal (ModelEntry Entry, int Level) Meant(string name)
        {
            ArgumentNullException.ThrowIfNull(name);
            var fields = ModelFields.Of(Cache);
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
        internal void PlaceEntry(ModelEntry entry, PivotAxis axis, int position = 0)
        {
            CheckPlace(entry, axis);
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
                    // The list of what there is comes after the measure, which may be a new one.
                    var other = ModelFields.Summary(book, summed.Column, function);
                    var entry = ModelFields.Of(book).Of(other);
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
        // Members chosen by hand, or by slicers

        /// <summary>The members of a hierarchy the table shows alone, or those left out; none where all show.</summary>
        internal (List<string> Names, bool Except) Choice(ModelEntry entry)
        {
            var view = ModelView.Read(this, ModelFields.Of(Cache));
            if (view.Pages.Find(p => p.Entry == entry) is { Several: false } page)
                return (page.Page == entry.All ? [] : [page.Page], false);
            return view.Rows.Concat(view.Columns).Concat(view.Pages).Concat(view.Sliced).FirstOrDefault(p => p.Entry == entry) is { } part ? (part.Chosen, part.Except) : ([], false);
        }

        /// <summary>Whether slicers keep members of a hierarchy away that the table does not show.</summary>
        internal bool IsSliced(ModelEntry entry) => ModelView.Read(this, ModelFields.Of(Cache)).Sliced.Exists(p => p.Entry == entry && p.Chosen.Count > 0);

        /// <summary>The filter of dates a hierarchy has; null for none.</summary>
        internal XElement? DateFilter(ModelEntry entry) => Slicers.SlicerSync.IndexOf(Cache.Fields, entry.Field(1)) is >= 0 and var index ? DateFilter(index) : null;

        /// <summary>Notes the members chosen of a hierarchy, or those left out, whether the table shows it or not; part of a change.</summary>
        internal void Choose(ModelEntry entry, int level, List<string> names, bool except)
        {
            if (entry.Set != null)
                throw new InvalidOperationException("A set shows the members it holds: they are not filtered.");
            var element = HierarchyElement(entry);
            element.Elements(Main + "members").Remove();
            var model = ModelFields.Of(Cache);
            var fields = Cache.Fields.Where(f => model.Find(f.Name)?.Entry == entry).Select(f => f.Index).ToList();
            foreach (var field in fields)
                FieldElement(field).Element(Main + "items")?.Elements().Attributes("s").Remove();
            element.SetAttributeValue("includeNewItemsInFilter", except && names.Count > 0 ? "1" : null);
            if (names.Count > 0)
                element.AddFirst(new XElement(Main + "members", new XAttribute("count", names.Count), new XAttribute("level", level), names.Select(n => new XElement(Main + "member", new XAttribute("name", PivotMarkup.Encode(n))))));
            if (fields.Count > 0 && PageElement(fields[0]) is { } page)
            {
                element.SetAttributeValue("multipleItemSelectionAllowed", names.Count > 0 ? "1" : null);
                page.SetAttributeValue("name", PivotMarkup.Encode(entry.All));
                page.SetAttributeValue("cap", "All");
            }
            Changed();
        }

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
        internal (ModelEntry Entry, int Level)? Meaning => Table.IsOnModel && !IsValues ? ModelFields.Of(Table.Cache).Find(SourceName) : null;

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
                if (of.Entry.Set != null)
                    throw new InvalidOperationException("A set shows the members it holds: they are not filtered.");
                var names = PivotTable.Named(Table.Workbook, of.Entry, of.Level, items).Select(m => m.UniqueName).ToList();
                Table.Change(() => Table.Choose(of.Entry, of.Level, names, except));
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

        /// <summary>The member a filter above a table on the model shows.</summary>
        string? ChosenMember
        {
            get
            {
                var entry = Meaning!.Value.Entry;
                var page = ModelView.Read(Table, ModelFields.Of(Table.Cache)).Pages.Find(p => p.Entry == entry);
                return page is not { Several: false } || page.Page == entry.All ? null : page.PageCaption;
            }
            set
            {
                var (entry, level) = Meaning!.Value;
                var member = value == null ? null : PivotTable.Named(Table.Workbook, entry, level, [value])[0];
                Table.Change(() => Table.ChoosePage(entry, level, member?.UniqueName ?? entry.All, member?.Caption ?? "All"));
            }
        }

        /// <summary>Opens or closes all members of a level; part of a change.</summary>
        void ShowModelDetail(bool show)
        {
            var (entry, level) = Meaning!.Value;
            NoSet(entry);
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
        static void NoSet(ModelEntry entry)
        {
            if (entry.Set != null)
                throw new InvalidOperationException("The members of a set show what is inside them.");
        }

        internal void ShowModelDetail(int place, bool show)
        {
            var (entry, level) = Meaning!.Value;
            NoSet(entry);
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
            var part = ModelView.Read(Field.Table, ModelFields.Of(Field.Table.Cache)) is var view ? view.Rows.Concat(view.Columns).First(p => p.Entry == entry) : null;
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

        /// <summary>Whether the cache is one for slicers alone, which has no fields.</summary>
        internal bool IsSlicerData => Root.Descendants(PivotDefinition.X14 + "pivotCacheDefinition").Any(e => PivotMarkup.Flag(e, "slicerData", false));

        /// <summary>Whether the cache is one for timelines alone, which has no fields either.</summary>
        internal bool IsTimelineData => Fields.Count == 0 && !IsSlicerData && Root.Descendants(Slicers.SlicerMarkup.X15 + "pivotCacheIdVersion").Any();

        /// <summary>Writes which hierarchies and measures the model has now into a cache for slicers or timelines, and how many levels those have that are shown.</summary>
        internal void RenewSlicerData()
        {
            var before = Root.Element(Main + "cacheHierarchies");
            var fields = ModelFields.Of(Workbook);
            fields.Write(Root, []);
            var shown = IsSlicerData ? Workbook.SlicerCaches.Where(c => c.CacheId == Identifier).Select(c => c.SourceName) : Workbook.TimelineCaches.Where(c => c.CacheId == Identifier).Select(c => c.SourceName);
            foreach (var entry in shown.Select(n => fields[n]).OfType<ModelEntry>())
                Root.Element(Main + "cacheHierarchies")!.Elements().ElementAt(fields.Place(entry.Unique)).SetAttributeValue("count", entry.Depth + 1);
            foreach (var name in new[] { "dimensions", "measureGroups", "maps" })
                Root.Element(Main + name)?.Remove();
            if (before == null || !XNode.DeepEquals(before, Root.Element(Main + "cacheHierarchies")))
                Write();
        }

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
