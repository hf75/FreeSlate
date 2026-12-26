using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Slicers;

namespace FreeSlate.Xlsx.Pivot
{
    /// <summary>
    /// Makes charts on the data model that show no table of a sheet. Behind such a chart stands a pivot table that the
    /// workbook names itself, as its cache, and that the chart names in an extension (measured: PivotCache.CreatePivotChart of
    /// Excel, empty and with fields).
    /// </summary>
    static class ModelCharts
    {
        const string Table = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml";

        public static Chart Add(Worksheet sheet, ChartKind kind, string at, string? name)
        {
            var book = sheet.Workbook;
            Refusals.Unshared(book);
            Check(kind);
            var tables = book.PivotTables.Concat(book.SheetlessPivotTables).Select(t => t.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
            if (name != null)
            {
                PivotMaker.CheckName(sheet, name);
                if (tables.Contains(name))
                    throw new InvalidOperationException("A PivotTable report with that name already exists.");
            }
            name ??= PivotMaker.Numbered("PivotChartTable", tables);
            var chart = sheet.AddEmptyChart(kind, at);
            PivotCache? cache = null;
            PivotTable? table = null;
            try
            {
                cache = PivotMaker.AddModelCache(book, XNamespace.Get(sheet.MainNamespace));
                table = Add(book, cache, name);
                var (c15, file) = (ChartExtensions.C15, book.FileName is { } path ? LinkPath.Split(path).File : "Book1.xlsx");
                chart.Change(() =>
                {
                    ChartExtensions.List(chart.Root).AddFirst(new XElement(ChartXml.C + "ext", new XAttribute("uri", "{723BEF56-08C2-4564-9609-F4CBC75E7E54}"), new XAttribute(XNamespace.Xmlns + "c15", c15.NamespaceName),
                        new XElement(c15 + "pivotSource", new XElement(c15 + "name", $"[{file.Replace('[', '(').Replace(']', ')')}]{name}"), new XElement(c15 + "fmtId", new XAttribute("val", "0"))),
                        new XElement(c15 + "pivotOptions", new[] { "dropZoneFilter", "dropZoneCategories", "dropZoneData", "dropZoneSeries", "dropZonesVisible" }.Select(o => new XElement(c15 + o, new XAttribute("val", "1"))))));
                });
            }
            catch
            {
                chart.Drawing.Delete();
                if (table != null)
                    SheetlessCharts.Take(table);
                else if (cache != null)
                    PivotMaker.Take(cache);
                throw;
            }
            book.Edited();
            return chart;
        }

        /// <summary>Refuses the kinds that show no pivot table: points by two numbers, stocks and the kinds of 2016 (measured: make 58).</summary>
        public static void Check(ChartKind kind)
        {
            if (!Shows(kind))
                throw new InvalidOperationException("This kind of chart cannot show the data of a PivotTable report.");
        }

        /// <summary>Whether a chart of a kind can show a pivot table.</summary>
        public static bool Shows(ChartKind kind) => kind is not (>= ChartKind.Scatter and <= ChartKind.Bubble3D) && !ChartMarkup.IsStock(kind) && !ExtendedMarkup.Is(kind);

        /// <summary>Adds a table without fields that the workbook names itself.</summary>
        static PivotTable Add(Workbook book, PivotCache cache, string name)
        {
            var (main, x14, x15) = (cache.Main, PivotDefinition.X14, ModelView.X15);
            // As Excel has it: the cache says which connection it is of by its name, too, and has a number of its own.
            cache.Root.Element(main + "cacheSource")!.Add(new XElement(main + "extLst", new XElement(main + "ext", new XAttribute("uri", "{F057638F-6D5F-4e77-A914-E7F072B9BCA8}"),
                new XAttribute(XNamespace.Xmlns + "x14", x14.NamespaceName), new XElement(x14 + "sourceConnection", new XAttribute("name", ModelParts.ModelConnection)))));
            var own = cache.Root.Descendants(x14 + "pivotCacheDefinition").First();
            own.ReplaceAttributes(new[] { new XAttribute("pivotCacheId", PivotCache.FreeIdentifier(book)) }.Concat(own.Attributes()).ToArray());
            own.Parent!.AddAfterSelf(new XElement(main + "ext", new XAttribute("uri", "{ABF5C744-AB39-4b91-8756-CFA1BBC848D5}"), new XAttribute(XNamespace.Xmlns + "x15", x15.NamespaceName),
                new XElement(x15 + "pivotCacheIdVersion", new XAttribute("cacheIdSupportedVersion", "6"), new XAttribute("cacheIdCreatedVersion", "7"))));
            var root = new XElement(main + "pivotTableDefinition",
                new XAttribute("name", PivotMarkup.Encode(name)), new XAttribute("cacheId", cache.Id),
                new XAttribute("applyNumberFormats", "0"), new XAttribute("applyBorderFormats", "0"), new XAttribute("applyFontFormats", "0"),
                new XAttribute("applyPatternFormats", "0"), new XAttribute("applyAlignmentFormats", "0"), new XAttribute("applyWidthHeightFormats", "1"),
                new XAttribute("dataCaption", PivotWords.For(book.Culture).Values), new XAttribute("updatedVersion", "8"), new XAttribute("minRefreshableVersion", "3"),
                new XAttribute("useAutoFormatting", "1"), new XAttribute("itemPrintTitles", "1"), new XAttribute("createdVersion", "8"), new XAttribute("indent", "0"), new XAttribute("multipleFieldFilters", "0"),
                new XElement(main + "location", new XAttribute("ref", "A1:C18"), new XAttribute("firstHeaderRow", "1"), new XAttribute("firstDataRow", "1"), new XAttribute("firstDataCol", "0")),
                new XElement(main + "pivotFields", new XAttribute("count", "0")));
            const string Settings = "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}";
            PivotMarkup.SetExtension(root, Settings, "pivotTableDefinition", "calculatedMembersInFilters", "1", PivotMarkup.TableOrder);
            PivotMarkup.SetExtension(root, Settings, "pivotTableDefinition", "hideValuesRow", "1", PivotMarkup.TableOrder);
            var x16 = XNamespace.Get("http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout");
            PivotMarkup.Child(root, "extLst", PivotMarkup.TableOrder).Add(
                new XElement(main + "ext", new XAttribute("uri", "{E67621CE-5B39-4880-91FE-76760E9C1902}"), new XAttribute(XNamespace.Xmlns + "x15", x15.NamespaceName), new XElement(x15 + "pivotTableUISettings")),
                new XElement(main + "ext", new XAttribute("uri", "{747A6164-185A-40DC-8AA5-F01512510D54}"), new XAttribute(XNamespace.Xmlns + "xpdl", x16.NamespaceName), new XElement(x16 + "pivotTableDefinition16")));
            var part = SheetParts.Free(book.Package, "/xl/pivotTables/pivotTable", ".xml");
            var relationship = SheetParts.Add(book.Package, book.PartName, part, PackageParts.Bytes(new XDocument(root)), book.PivotRelationship("pivotTable"), Table);
            SheetParts.Relate(book.Package, part, cache.Part, book.PivotRelationship("pivotCacheDefinition"));
            book.ChangeExtensions(e => SlicerParts.ListChartTable(e, relationship));
            var table = book.SheetlessOf(part);
            book.ListPivotCache(cache);
            PivotLayout.Apply([(table, null)]);
            return table;
        }
    }
}

namespace FreeSlate.Xlsx
{
    public sealed partial class Worksheet
    {
        /// <summary>
        /// Adds a chart on the workbook's data model that shows no pivot table of a sheet:
        /// <c>sheet.AddPivotChart(ChartKind.Column, book.Model, "E2:L17")</c>. It is empty until the table behind it is given
        /// fields (<see cref="Chart.PivotTable"/>): the rows of the table are the chart's categories, its columns the series.
        /// </summary>
        /// <param name="model">The workbook's data model.</param>
        /// <param name="at">The cells it covers.</param>
        /// <param name="name">The name of the table behind it; null for the next one free ("PivotChartTable1").</param>
        /// <exception cref="InvalidOperationException">The model has no tables, or the kind shows no pivot tables, as points by two numbers.</exception>
        public Chart AddPivotChart(ChartKind kind, DataModel model, string at, string? name = null)
        {
            ArgumentNullException.ThrowIfNull(model);
            ArgumentNullException.ThrowIfNull(at);
            if (!ReferenceEquals(model, Workbook.Model))
                throw new ArgumentException("The data model is one of another workbook.", nameof(model));
            if (model.Tables.Count == 0)
                throw new InvalidOperationException("The data model has no table to show.");
            return ModelCharts.Add(this, kind, at, name);
        }

        /// <summary>A chart without series over cells.</summary>
        internal Chart AddEmptyChart(ChartKind kind, string at)
        {
            var range = RangeRef.Parse(at);
            var box = Area(range, new DrawingEdits.Geometry(this));
            return AddChart(kind, ChartSource.Of(this, []), range.IsSingleCell ? (box.X, box.Y, 4572000, 2743200) : box);
        }
    }

    public sealed partial class Chart
    {
        /// <summary>
        /// The pivot table the chart shows: one of a sheet, or for a chart on the data model the one behind it, which stands on
        /// no sheet (<see cref="Workbook.SheetlessPivotTables"/>); null for a chart of cells.
        /// </summary>
        public PivotTable? PivotTable => SheetlessCharts.TableOf(this);
    }
}
