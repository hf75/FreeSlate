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
                PivotLayoutObject.Described,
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
        async ValueTask<VbaValue> PivotAsync(VbaArguments a)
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
            var cache = (PivotCacheObject)caches.Call("Create", a.Has(0) ? a[0] : 1, source).AsObject!;
            var made = await cache.MakeAsync(Sheet, a[2], a.Text(3));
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
        /// <summary>A table a macro makes lacks what Excel's window sets for new ones (measured by the package of pivot tables: "outline" and "outlineData" are missing in the file).</summary>
        internal void AsMacrosMakeIt()
        {
            Root.SetAttributeValue("outline", null);
            Root.SetAttributeValue("outlineData", null);
            Write();
        }
    }
}
