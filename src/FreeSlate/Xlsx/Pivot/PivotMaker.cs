using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Pivot
{
    /// <summary>Makes pivot tables and their caches, and takes them away, with their parts and the relationships that name them.</summary>
    static class PivotMaker
    {
        const string Definition = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml";
        const string Table = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml";

        /// <summary>
        /// Adds a pivot table without fields yet: a new one is a place of three columns and 18 rows, as Excel shows it.
        /// </summary>
        public static PivotTable Add(Worksheet sheet, CellRef cell, string? source, PivotCache? cache, string? name, IReadOnlyList<PivotRange>? ranges = null, bool model = false)
        {
            RangeEditor.Ready(sheet);
            Refusals.Unshared(sheet.Workbook);
            if (Refusals.Protection(sheet) != null)
                throw new InvalidOperationException(Refusals.Protected);
            if (!cell.IsValid)
                throw new ArgumentOutOfRangeException(nameof(cell), cell, "The sheet has no such cell.");
            var book = sheet.Workbook;
            var package = book.Package;
            if (cache != null && !ReferenceEquals(cache.Workbook, book))
                throw new ArgumentException("The pivot cache is one of another workbook.", nameof(cache));
            if (name != null)
                CheckName(sheet, name);
            else
                name = Numbered("PivotTable", book.PivotTables.Select(t => t.Name).ToHashSet(StringComparer.OrdinalIgnoreCase));
            var made = cache == null;
            var main = XNamespace.Get(sheet.MainNamespace);
            cache ??= model ? AddModelCache(book, main) : AddCache(book, main, ranges == null
                ? new XElement(main + "cacheSource", new XAttribute("type", "worksheet"), Source(book, sheet, source!, main))
                : new XElement(main + "cacheSource", new XAttribute("type", "consolidation"), PivotCache.ConsolidationOf(book, sheet, ranges, main)));
            var root = new XElement(main + "pivotTableDefinition",
                new XAttribute("name", PivotMarkup.Encode(name)), new XAttribute("cacheId", cache.Id),
                new XAttribute("applyNumberFormats", "0"), new XAttribute("applyBorderFormats", "0"), new XAttribute("applyFontFormats", "0"),
                new XAttribute("applyPatternFormats", "0"), new XAttribute("applyAlignmentFormats", "0"), new XAttribute("applyWidthHeightFormats", "1"),
                new XAttribute("dataCaption", PivotWords.For(book.Culture).Values), new XAttribute("updatedVersion", "8"), new XAttribute("minRefreshableVersion", "3"),
                new XAttribute("useAutoFormatting", "1"), new XAttribute("itemPrintTitles", "1"), new XAttribute("createdVersion", "8"), new XAttribute("indent", "0"),
                new XAttribute("outline", "1"), new XAttribute("outlineData", "1"), new XAttribute("multipleFieldFilters", "0"),
                new XElement(main + "location", new XAttribute("ref", new RangeRef(cell, cell).ToMarkup()), new XAttribute("firstHeaderRow", "1"), new XAttribute("firstDataRow", "1"), new XAttribute("firstDataCol", "0")),
                new XElement(main + "pivotFields"),
                new XElement(main + "pivotTableStyleInfo", book.DefaultPivotStyle is { } style ? new XAttribute("name", style) : null,
                    new XAttribute("showRowHeaders", "1"), new XAttribute("showColHeaders", "1"), new XAttribute("showRowStripes", "0"), new XAttribute("showColStripes", "0"), new XAttribute("showLastColumn", "1")));
            if (model)
                PivotMarkup.SetExtension(root, "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}", "pivotTableDefinition", "calculatedMembersInFilters", "1", PivotMarkup.TableOrder);
            PivotMarkup.SetExtension(root, "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}", "pivotTableDefinition", "hideValuesRow", "1", PivotMarkup.TableOrder);
            if (model)
            {
                var (x15, x16) = (ModelView.X15, XNamespace.Get("http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout"));
                PivotMarkup.Child(root, "extLst", PivotMarkup.TableOrder).Add(
                    new XElement(main + "ext", new XAttribute("uri", "{E67621CE-5B39-4880-91FE-76760E9C1902}"), new XAttribute(XNamespace.Xmlns + "x15", x15.NamespaceName), new XElement(x15 + "pivotTableUISettings")),
                    new XElement(main + "ext", new XAttribute("uri", "{747A6164-185A-40DC-8AA5-F01512510D54}"), new XAttribute(XNamespace.Xmlns + "xpdl", x16.NamespaceName), new XElement(x16 + "pivotTableDefinition16")));
            }
            var table = NewTable(sheet, cache, root);
            try
            {
                Fields(table);
                PivotLayout.Apply([(table, null)]);
                if (cache.SourceKind == PivotSourceKind.Consolidation)
                    table.Arrange();
            }
            catch
            {
                Take(table, made);
                throw;
            }
            sheet.MarkupChanged();
            sheet.Touch();
            book.Edited();
            return table;
        }

        /// <summary>Adds the part of a table to the package, with the relationships that name it and its cache.</summary>
        static PivotTable NewTable(Worksheet sheet, PivotCache cache, XElement root)
        {
            var (book, package) = (sheet.Workbook, sheet.Workbook.Package);
            var part = SheetParts.Free(package, "/xl/pivotTables/pivotTable", ".xml");
            SheetParts.Add(package, sheet.Part!, part, PackageParts.Bytes(new XDocument(root)), book.PivotRelationship("pivotTable"), Table);
            SheetParts.Relate(package, part, cache.Part, book.PivotRelationship("pivotCacheDefinition"));
            return book.TableOf(sheet, part);
        }

        /// <summary>Lists the fields of its cache in a new table, none of them on an axis yet.</summary>
        static void Fields(PivotTable table)
        {
            var cache = table.Cache;
            var list = table.Root.Element(table.Root.Name.Namespace + "pivotFields")!;
            foreach (var field in cache.Fields)
                list.Add(table.NewField(field));
            list.SetAttributeValue("count", cache.Fields.Count);
            table.Write();
            table.Workbook.ListPivotCache(cache);
        }

        /// <summary>
        /// Adds a pivot table whose cells the sheet has already, as a file of another format says it is; its fields show their items in tabular form.
        /// </summary>
        /// <param name="place">The table's cells, without the filters above them.</param>
        /// <param name="name">What the table is called; it gets a name of Excel's where that is none.</param>
        /// <param name="fill">Puts the fields where the file has them.</param>
        public static PivotTable Put(Worksheet sheet, PivotCache cache, RangeRef place, string name, Action<PivotTable> fill)
        {
            RangeEditor.Ready(sheet);
            var book = sheet.Workbook;
            if (name.Length is 0 or > 255 || name.AsSpan().IndexOfAny('[', ']') >= 0 || sheet.PivotTable(name) != null)
                name = Numbered("PivotTable", book.PivotTables.Select(t => t.Name).ToHashSet(StringComparer.OrdinalIgnoreCase));
            var main = cache.Main;
            var table = NewTable(sheet, cache, new XElement(main + "pivotTableDefinition",
                new XAttribute("name", PivotMarkup.Encode(name)), new XAttribute("cacheId", cache.Id),
                new XAttribute("applyNumberFormats", "0"), new XAttribute("applyBorderFormats", "0"), new XAttribute("applyFontFormats", "0"),
                new XAttribute("applyPatternFormats", "0"), new XAttribute("applyAlignmentFormats", "0"), new XAttribute("applyWidthHeightFormats", "1"),
                new XAttribute("dataCaption", PivotWords.For(book.Culture).Values), new XAttribute("updatedVersion", "8"), new XAttribute("minRefreshableVersion", "3"),
                new XAttribute("useAutoFormatting", "1"), new XAttribute("itemPrintTitles", "1"), new XAttribute("createdVersion", "8"), new XAttribute("indent", "0"),
                new XAttribute("compact", "0"), new XAttribute("compactData", "0"), new XAttribute("multipleFieldFilters", "0"),
                new XElement(main + "location", new XAttribute("ref", place.ToMarkup()), new XAttribute("firstHeaderRow", "1"), new XAttribute("firstDataRow", "1"), new XAttribute("firstDataCol", "0")),
                new XElement(main + "pivotFields"),
                new XElement(main + "pivotTableStyleInfo", new XAttribute("showRowHeaders", "1"), new XAttribute("showColHeaders", "1"),
                    new XAttribute("showRowStripes", "0"), new XAttribute("showColStripes", "0"), new XAttribute("showLastColumn", "1"))));
            try
            {
                Fields(table);
                table.Take(() => fill(table));
            }
            catch
            {
                Take(table, cacheToo: false);
                throw;
            }
            sheet.MarkupChanged();
            return table;
        }

        public static string Numbered(string name, HashSet<string> taken)
        {
            for (var n = 1; ; n++)
            {
                var made = name + n.ToString(CultureInfo.InvariantCulture);
                if (!taken.Contains(made))
                    return made;
            }
        }

        public static void CheckName(Worksheet sheet, string name)
        {
            if (name.Length is 0 or > 255 || name.AsSpan().IndexOfAny('[', ']') >= 0)
                throw new ArgumentException("The name of a PivotTable report has up to 255 characters, no brackets among them.", nameof(name));
            if (sheet.PivotTable(name) != null)
                throw new InvalidOperationException("A PivotTable report with that name already exists on the destination sheet.");
        }

        /// <summary>The source a text names: a range ("Data!A1:F61"; of the sheet itself without a name before it), a table or a defined name.</summary>
        public static XElement Source(Workbook book, Worksheet sheet, string source, XNamespace main)
        {
            source = source.Trim().TrimStart('=');
            var bang = source.LastIndexOf('!');
            var named = bang < 0 ? null : source[..bang].Trim('\'').Replace("''", "'", StringComparison.Ordinal);
            if (RangeRef.TryParse(source.AsSpan(bang + 1), out var range) && (bang >= 0 || book.Tables[source] == null))
            {
                var from = named == null ? sheet : book.Sheet(named);
                if (from is not { HasCells: true })
                    throw new InvalidOperationException(PivotSource.NoReference);
                return new XElement(main + "worksheetSource", new XAttribute("ref", range.ToMarkup()), new XAttribute("sheet", from.Name));
            }
            if (PivotSource.Named(book, source, sheet) == null)
                throw new InvalidOperationException(PivotSource.NoReference);
            return new XElement(main + "worksheetSource", new XAttribute("name", source));
        }

        /// <summary>Makes a cache of the workbook's data model: it holds no records, and lists what tables on it show.</summary>
        public static PivotCache AddModelCache(Workbook book, XNamespace main)
        {
            book.SettleModel();
            var connection = Model.ModelParts.ModelConnectionId(book.Package, book.PartName) ?? throw new InvalidOperationException("The workbook has no connection to its data model.");
            // Excel does not refresh in the background any more what pivot tables hang on (measured: the attribute is there with cube functions only, and
            // gone with the first pivot table; Excel drops it too when it opens and saves a file that has both).
            if (book.Connections[Model.ModelParts.ModelConnection] is { InBackground: true } asked)
                asked.InBackground = false;
            var x14 = PivotDefinition.X14;
            var root = new XElement(main + "pivotCacheDefinition", new XAttribute("saveData", "0"), new XAttribute("refreshedDate", "0"), new XAttribute("createdVersion", "8"), new XAttribute("refreshedVersion", "8"),
                new XAttribute("minRefreshableVersion", "3"), new XAttribute("recordCount", "0"), new XAttribute("supportSubquery", "1"), new XAttribute("supportAdvancedDrill", "1"),
                new XElement(main + "cacheSource", new XAttribute("type", "external"), new XAttribute("connectionId", connection)),
                new XElement(main + "cacheFields", new XAttribute("count", "0")),
                new XElement(main + "extLst", new XElement(main + "ext", new XAttribute("uri", "{725AE2AE-9491-48be-B2B4-4EB974FC3084}"), new XAttribute(XNamespace.Xmlns + "x14", x14.NamespaceName),
                    new XElement(x14 + "pivotCacheDefinition", new XAttribute("supportSubqueryNonVisual", "1"), new XAttribute("supportSubqueryCalcMem", "1"), new XAttribute("supportAddCalcMems", "1")))));
            var part = SheetParts.Free(book.Package, "/xl/pivotCache/pivotCacheDefinition", ".xml");
            book.AddPivotCacheEntry(SheetParts.Add(book.Package, book.PartName, part, PackageParts.Bytes(new XDocument(root)), book.PivotRelationship("pivotCacheDefinition"), Definition));
            return book.CacheOf(part);
        }

        /// <summary>
        /// The cache that slicers on the data model name, or that timelines do, which has no fields; made where the workbook has none (measured:
        /// x14:pivotCacheDefinition slicerData="1" for slicers, x15:pivotCacheIdVersion for timelines, each listed among the workbook's extensions).
        /// </summary>
        public static PivotCache SlicerData(Workbook book, bool timelines)
        {
            if (book.PivotCaches.FirstOrDefault(c => c.IsOnModel && (timelines ? c.IsTimelineData : c.IsSlicerData)) is { } known)
                return known;
            var cache = AddModelCache(book, XNamespace.Get(book.Sheets[0].MainNamespace));
            var id = PivotCache.FreeIdentifier(book);
            cache.Root.SetAttributeValue("createdVersion", "3");
            cache.Root.Element(cache.Main + "cacheSource")!.Add(new XElement(cache.Main + "extLst", new XElement(cache.Main + "ext", new XAttribute("uri", "{F057638F-6D5F-4e77-A914-E7F072B9BCA8}"),
                new XAttribute(XNamespace.Xmlns + "x14", PivotDefinition.X14.NamespaceName), new XElement(PivotDefinition.X14 + "sourceConnection", new XAttribute("name", Model.ModelParts.ModelConnection)))));
            var own = cache.Root.Descendants(PivotDefinition.X14 + "pivotCacheDefinition").First();
            own.ReplaceAttributes(new[] { timelines ? null : new XAttribute("slicerData", "1"), new XAttribute("pivotCacheId", id) }.Concat(own.Attributes()).ToArray());
            if (timelines)
            {
                own.Parent!.AddAfterSelf(new XElement(cache.Main + "ext", new XAttribute("uri", "{ABF5C744-AB39-4b91-8756-CFA1BBC848D5}"), new XAttribute(XNamespace.Xmlns + "x15", Slicers.SlicerMarkup.X15.NamespaceName),
                    new XElement(Slicers.SlicerMarkup.X15 + "pivotCacheIdVersion", new XAttribute("cacheIdSupportedVersion", "6"), new XAttribute("cacheIdCreatedVersion", "7"))));
            }
            cache.RenewSlicerData();
            book.ListPivotCache(cache);
            return cache;
        }

        /// <summary>Makes a cache of a source, with its records.</summary>
        /// <param name="unnamed">What columns without a header are called (<see cref="PivotSource.Read(PivotCache, Func{int, string}?)"/>).</param>
        public static PivotCache AddCache(Workbook book, XNamespace main, XElement source, Func<int, string>? unnamed = null)
        {
            var package = book.Package;
            var root = new XElement(main + "pivotCacheDefinition", new XAttribute(XNamespace.Xmlns + "r", PivotCache.RelationshipsNamespace),
                new XAttribute(XName.Get("id", PivotCache.RelationshipsNamespace), "rId1"),
                new XAttribute("refreshedDate", "0"), new XAttribute("createdVersion", "8"), new XAttribute("refreshedVersion", "8"),
                new XAttribute("minRefreshableVersion", "3"), new XAttribute("recordCount", "0"),
                source,
                new XElement(main + "cacheFields", new XAttribute("count", "0")));
            var part = SheetParts.Free(package, "/xl/pivotCache/pivotCacheDefinition", ".xml");
            var relationship = SheetParts.Add(package, book.PartName, part, PackageParts.Bytes(new XDocument(root)), book.PivotRelationship("pivotCacheDefinition"), Definition);
            book.AddPivotCacheEntry(relationship);
            var cache = book.CacheOf(part);
            try
            {
                cache.Renew(PivotSource.Read(cache, unnamed));
            }
            catch
            {
                Take(cache);
                throw;
            }
            return cache;
        }

        /// <summary>Copies a cache with its records, for a table that is to go its own way.</summary>
        public static PivotCache Copy(PivotCache cache)
        {
            var book = cache.Workbook;
            var package = book.Package;
            var part = SheetParts.Free(package, "/xl/pivotCache/pivotCacheDefinition", ".xml");
            var relationship = SheetParts.Add(package, book.PartName, part, package.ReadBytes(cache.Part, keep: true), book.PivotRelationship("pivotCacheDefinition"), Definition);
            SheetParts.CopyRelated(package, cache.Part, part);
            book.AddPivotCacheEntry(relationship);
            var copy = book.CacheOf(part);
            // The number is the one slicers name the other by.
            copy.Identify(null);
            return copy;
        }

        /// <summary>Copies a table's definition to a sheet, under a name, to share its cache: it is laid out by the caller. Conditional formats are none of the copy's.</summary>
        public static PivotTable Copy(PivotTable table, Worksheet sheet, string name)
        {
            var book = sheet.Workbook;
            var package = book.Package;
            var root = new XElement(table.Root);
            root.SetAttributeValue("name", PivotMarkup.Encode(name));
            root.Attributes().Where(a => a.Name.LocalName == "uid").Remove();
            var part = SheetParts.Free(package, "/xl/pivotTables/pivotTable", ".xml");
            SheetParts.Add(package, sheet.Part!, part, PackageParts.Bytes(new XDocument(root)), book.PivotRelationship("pivotTable"), Table);
            SheetParts.Relate(package, part, table.Cache.Part, book.PivotRelationship("pivotCacheDefinition"));
            var copy = book.TableOf(sheet, part);
            PivotConditions.Forget(copy);
            copy.Write();
            sheet.MarkupChanged();
            return copy;
        }

        /// <summary>Has a table name another cache as its own.</summary>
        public static void Relate(PivotTable table, PivotCache cache)
        {
            var (book, package) = (table.Workbook, table.Workbook.Package);
            foreach (var relationship in package.Relationships(table.Part).Where(r => r.Is("pivotCacheDefinition")).ToList())
                SheetParts.Unrelate(package, table.Part, relationship.Id);
            SheetParts.Relate(package, table.Part, cache.Part, book.PivotRelationship("pivotCacheDefinition"));
            table.Root.SetAttributeValue("cacheId", cache.Id);
            table.Changed();
            table.Write();
        }

        /// <summary>Takes a table's parts away, its cells left as they are; its cache too where no other table summarizes it.</summary>
        public static void Take(PivotTable table, bool cacheToo)
        {
            var (book, sheet) = (table.Workbook, table.Sheet);
            var cache = table.CacheOrNull;
            if (book.Package.Relationships(sheet.Part!).FirstOrDefault(r => !r.External && string.Equals(r.Target, table.Part, StringComparison.OrdinalIgnoreCase)) is { } relationship)
            {
                Slicers.SlicerSync.Gone(table);
                SheetParts.Remove(book.Package, sheet.Part!, relationship);
            }
            book.ForgetPivot(table.Part);
            // A cache that slicers show stays in the workbook with them.
            if (cache != null && Slicers.SlicerSync.Keeps(cache))
                book.ListPivotCache(cache);
            else if (cacheToo && cache != null && cache.PivotTables.Count == 0)
                Take(cache);
        }

        /// <summary>Takes a cache away that no table summarizes.</summary>
        public static void Take(PivotCache cache)
        {
            var book = cache.Workbook;
            if (book.Package.Relationships(book.PartName).FirstOrDefault(r => !r.External && string.Equals(r.Target, cache.Part, StringComparison.OrdinalIgnoreCase)) is not { } relationship)
                return;
            SheetParts.Remove(book.Package, book.PartName, relationship);
            book.RemovePivotCacheEntry(relationship.Id);
            book.ForgetPivot(cache.Part);
        }
    }
}

namespace FreeSlate.Xlsx
{
    public sealed partial class Worksheet
    {
        /// <summary>
        /// Adds a pivot table that summarizes a range of a sheet with headers in its first row, a table or a defined name:
        /// it shows nothing until it is given fields (<see cref="PivotTable.AddRowField"/>, <see cref="PivotTable.AddDataField"/>).
        /// </summary>
        /// <param name="cell">The cell the table begins in, "A3"; its filters stand above it.</param>
        /// <param name="source">What it summarizes: "Data!A1:F61", "Data!A:F", "Sales".</param>
        /// <param name="name">The table's name; null for the next one free ("PivotTable1").</param>
        /// <exception cref="InvalidOperationException">The source is no list with headers, or something is in the way.</exception>
        public PivotTable AddPivotTable(string cell, string source, string? name = null)
        {
            ArgumentNullException.ThrowIfNull(source);
            return PivotMaker.Add(this, CellRef.Parse(cell), source, null, name);
        }

        /// <summary>
        /// Adds a pivot table that consolidates ranges: cross tables with the names of their rows in the first column and those
        /// of their columns in the first row, whose values of the same names it sums, or counts where not all of them are
        /// numbers. It stands there at once with a field for the names of the rows, one for those of the columns, and a filter
        /// for each item the ranges have.
        /// </summary>
        /// <param name="cell">The cell the table begins in, "A3"; its filters stand above it.</param>
        /// <param name="ranges">The ranges with their items: ("North!A1:D4", "North"), ("South!A1:E5", "South").</param>
        /// <param name="name">The table's name; null for the next one free.</param>
        /// <exception cref="InvalidOperationException">A range is not there, or something is in the way.</exception>
        public PivotTable AddPivotTable(string cell, IReadOnlyList<PivotRange> ranges, string? name = null)
        {
            ArgumentNullException.ThrowIfNull(ranges);
            return PivotMaker.Add(this, CellRef.Parse(cell), null, null, name, ranges);
        }

        /// <summary>Adds a pivot table that shares the records of others: a refresh of one refreshes all of them.</summary>
        public PivotTable AddPivotTable(string cell, PivotCache cache, string? name = null)
        {
            ArgumentNullException.ThrowIfNull(cache);
            return PivotMaker.Add(this, CellRef.Parse(cell), null, cache, name);
        }
    }
}
