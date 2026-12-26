using System.Runtime.CompilerServices;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba
{
    // The types of pivot tables, and what sheets, workbooks, cells and charts have of them.

    static partial class ExcelLibrary
    {
        static partial void AddPivotTables(VbaLibrary l)
        {
            foreach (var type in new[]
            {
                PivotTableObject.Described, PivotTablesObject.Described, PivotCacheObject.Described, PivotCachesObject.Described, PivotFieldObject.Described, PivotFieldsObject.Described, PivotItemObject.Described,
                PivotItemsObject.Described, CalculatedFieldsObject.Described, CalculatedItemsObject.Described, PivotFiltersObject.Described, PivotFilterObject.Described, PivotCellObject.Described, PivotItemListObject.Described,
                PivotLayoutObject.Described, CubeFieldsObject.Described, CubeFieldObject.Described, CalculatedMembersObject.Described, CalculatedMemberObject.Described,
                PivotAxisObject.Described, PivotLinesObject.Described, PivotLineObject.Described, PivotLineCellsObject.Described, PivotValueCellObject.Described, PivotFormulasObject.Described, PivotFormulaObject.Described,
            })
            {
                l.Add(type);
            }
            AddSlicers(l);
        }

        static partial void AddSlicers(VbaLibrary l);
    }

    sealed partial class WorksheetObject
    {
        static partial void AddPivotTables(VbaTypeBuilder<WorksheetObject> t)
        {
            t.Method("PivotTables([Index]) As Object", (o, a) => PivotTablesObject.Of(o.Sheet, a));
            t.Method("PivotTableWizard([SourceType], [SourceData], [TableDestination], [TableName], [RowGrand], [ColumnGrand], [SaveData], [HasAutoFormat], [AutoPage], [Reserved], [BackgroundQuery], [OptimizeCache], "
                + "[PageFieldOrder], [PageFieldWrapCount], [ReadData], [Connection]) As PivotTable", async (o, a) => await o.PivotAsync(a));
        }

        /// <summary>
        /// The old wizard: a new table of a source, or, where the active cell stands in a table and no source is given, a change of that one (the recorder of Excel 2003 moves a new table so).
        /// </summary>
        internal async ValueTask<VbaValue> PivotAsync(VbaArguments a)
        {
            var here = Excel.ActiveSheet == Sheet ? Sheet.PivotTableAt(Sheet.ActiveCell.Row, Sheet.ActiveCell.Column) : null;
            if (here == null && !a.Has(1) && Sheet.PivotTables is [var only])
                here = only;
            if (here != null)
            {
                var table = new PivotTableObject(here);
                await table.WizardAsync(a);
                return table;
            }
            if (!a.Has(1) && Excel.Selection is not RangeObject)
                throw ExcelErrors.MethodFailed("PivotTableWizard", "Worksheet");
            var source = a.Has(1) ? a[1] : (VbaValue)Excel.Selection!;
            var caches = new PivotCachesObject(Book);
            var cache = (PivotCacheObject)caches.Call("Add", a.Has(0) ? a[0] : 1, source).AsObject!;
            // The wizard makes tables of the oldest kind (measured: version 0).
            var made = await cache.MakeAsync(Sheet, a[2], a.Text(3), 0);
            var settings = (PivotTableObject)made.AsObject!;
            if (a.Has(4))
                settings.Let("RowGrand", a[4]);
            if (a.Has(5))
                settings.Let("ColumnGrand", a[5]);
            return made;
        }
    }

    sealed partial class WorkbookObject
    {
        static partial void AddPivotTables(VbaTypeBuilder<WorkbookObject> t)
        {
            t.Method("PivotCaches As PivotCaches", (o, _) => new PivotCachesObject(o.Book));
            t.Get("PivotTables As PivotTables", o => new SheetlessTablesObject(o.Book));
            // That of the sheet in front, but it tells nothing of the table (measured).
            t.Method("PivotTableWizard([SourceType], [SourceData], [TableDestination], [TableName], [RowGrand], [ColumnGrand], [SaveData], [HasAutoFormat], [AutoPage], [Reserved], [BackgroundQuery], [OptimizeCache], "
                + "[PageFieldOrder], [PageFieldWrapCount], [ReadData], [Connection])", async (o, a) =>
            {
                await (o.Book.ActiveSheet is { HasCells: true } sheet ? new WorksheetObject(sheet) : throw ExcelErrors.MethodFailed("PivotTableWizard", "Workbook")).PivotAsync(a);
                return VbaValue.Empty;
            });
            t.Kept("ShowPivotTableFieldList As Boolean", true);
            t.Kept("ShowPivotChartActiveFields As Boolean", false);
            AddSlicers(t);
        }

        static partial void AddSlicers(VbaTypeBuilder<WorkbookObject> t);
    }

    partial class ChartObject
    {
        /// <summary>A chart of a pivot table names it in its file: "[Book1.xlsx]Sheet2!PivotTable1".</summary>
        static partial void FindPivot(ChartObject chart, ref VbaObject? layout)
        {
            if (chart.Chart.PivotTable is { OnSheet: false } behind)
            {
                layout = new PivotLayoutObject(behind);
                return;
            }
            var root = chart.Chart.Root;
            if (root.Element(root.Name.Namespace + "pivotSource")?.Element(root.Name.Namespace + "name")?.Value is not { } name || name.LastIndexOf('!') is not (>= 0 and var bang))
                return;
            var sheet = name[(name.IndexOf(']') + 1)..bang].Trim('\'').Replace("''", "'", StringComparison.Ordinal);
            if (chart.Book.Sheet(sheet)?.PivotTable(name[(bang + 1)..]) is { } table)
                layout = new PivotLayoutObject(table);
        }
    }
}

namespace FreeSlate.Xlsx
{
    using FreeSlate.Xlsx.Vba;

    public sealed partial class ExcelApplication
    {
        /// <summary>How data fields of pivot tables are to show their values, as far as macros have said it: by the tables and the captions of the data fields.</summary>
        internal ConditionalWeakTable<PivotTable, Dictionary<string, PivotFieldObject.Wish>> PivotWishes { get; } = [];
    }
}

namespace FreeSlate.Xlsx.Pivot
{
    public sealed partial class PivotTable
    {
        /// <summary>
        /// A table a macro makes lacks what Excel's window sets for new ones (measured by the package of pivot tables: "outline" and "outlineData" are missing in
        /// the file, and properties are shown in tips). One of an older version is a classic one: in tabular form with places to drop fields on, without a
        /// style, its values in a field called Data (measured).
        /// </summary>
        /// <param name="version">Its version, as XlPivotTableVersionList numbers them; null for the engine's own.</param>
        /// <param name="cache">The version of its cache; null for the engine's own.</param>
        internal void AsMacrosMakeIt(int? version, int? cache)
        {
            if (version is < 3 and >= 0)
            {
                ClassicLayout = true;
                SetForm(PivotForm.Tabular);
                StyleName = null;
                // Several data fields stand below each other here, side by side in newer tables.
                Root.SetAttributeValue("dataOnRows", "1");
            }
            else if (version == 3)
                ShowValuesRow = true;
            if (cache is >= 0 and <= 8)
                Cache.Root.SetAttributeValue("createdVersion", cache.Value.ToString(System.Globalization.CultureInfo.InvariantCulture));
            Root.SetAttributeValue("outline", null);
            Root.SetAttributeValue("outlineData", null);
            Root.SetAttributeValue("showMemberPropertyTips", null);
            if (version is >= 0 and <= 8)
                Root.SetAttributeValue("createdVersion", version == 0 ? null : version.Value.ToString(System.Globalization.CultureInfo.InvariantCulture));
            if (IsClassic)
                Root.SetAttributeValue("dataCaption", DataWord(Workbook.Culture));
            Write();
        }

        /// <summary>Whether it is of the kind Excel 2003 and older made.</summary>
        internal bool IsClassic => !(int.TryParse((string?)Root.Attribute("createdVersion"), System.Globalization.CultureInfo.InvariantCulture, out var version) && version >= 3);

        /// <summary>What Excel 2003 called the field the data fields stand in; English for languages nobody measured.</summary>
        internal static string DataWord(Culture culture) => culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "Daten" : "Data";
    }
}
