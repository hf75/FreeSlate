using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The scenarios of a sheet.</summary>
sealed class ScenariosObject(Worksheet sheet) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<ScenariosObject>("Scenarios", t =>
    {
        t.Collection("Scenario", o => o.Sheet.Scenarios.Count, (o, index) => o.Find(index));
        t.Method("Item(Index) As Scenario", (o, a) => o.Find(a[0]));
        t.Method("Add(Name As String, ChangingCells, [Values], [Comment], [Locked], [Hidden]) As Scenario", (o, a) =>
        {
            // A name there is already and cells that are no range raise error 1004 (measured), as one without a name does.
            if (a[1].AsObject is not RangeObject cells || a[0].ToText() is not { Length: > 0 } name || o.Sheet.Scenarios[name] != null)
                throw ExcelErrors.MethodFailed("Add", "Scenarios");
            return new ScenarioObject(o.Sheet, o.Sheet.Scenarios.Add(name, cells.Areas, a.Has(2) ? ScenarioObject.Told(a[2]) : null, a.Text(3), a.Has(4) ? a[4].ToBoolean() : null, a.Flag(5, false), o.Excel.UserName));
        });
        t.Method("CreateSummary([ReportType As XlSummaryReportType], [ResultCells])", async (o, a) =>
        {
            if (a.Whole(0, 1) != 1)
                throw ExcelErrors.NotDone("The summary of scenarios as a pivot table is not done here");
            _ = o.Sheet.Scenarios.CreateSummary(a.RangeOrNull(1) is { } results ? results.Areas : []);
            await o.Excel.Affected(o.Book);
            return true;
        });
        t.Method("Merge(Source)", (o, a) =>
        {
            var source = a[0].AsObject is WorksheetObject other ? other.Sheet : o.Book.Sheet(a[0].ToText()) ?? throw ExcelErrors.MethodFailed("Merge", "Scenarios");
            o.Sheet.Scenarios.Merge(source);
            return true;
        });
        t.Inherits(Shared);
    });

    VbaValue Find(VbaValue index)
    {
        var all = Sheet.Scenarios;
        var found = index.IsText ? all[index.ToText()] : index.ToInt32() is >= 1 and var number && number <= all.Count ? all[number - 1] : null;
        return found != null ? new ScenarioObject(Sheet, found) : throw ExcelErrors.MethodFailed("Scenarios", "Worksheet");
    }

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, "Scenarios");
}

/// <summary>Values for some cells, kept under a name.</summary>
sealed class ScenarioObject(Worksheet sheet, Scenario scenario) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<ScenarioObject>("Scenario", t =>
    {
        t.Property("Name As String", o => o.Own.Name, (o, value) => o.Own.Name = value.ToText());
        t.Property("Comment As String", o => o.Own.Comment, (o, value) => o.Own.Comment = value.ToText());
        t.Property("Locked As Boolean", o => o.Own.Locked, (o, value) => o.Own.Locked = value.ToBoolean());
        t.Property("Hidden As Boolean", o => o.Own.Hidden, (o, value) => o.Own.Hidden = value.ToBoolean());
        t.Get("Index As Long", o => o.Sheet.Scenarios.ToList().FindIndex(s => s.Name == o.Own.Name) + 1);
        t.Get("ChangingCells As Range", o =>
        {
            var areas = new List<RangeRef>();
            foreach (var cell in o.Own.Cells)
                AreaLists.Add(areas, new RangeRef(cell));
            return new RangeObject(o.Sheet, areas);
        });
        // Texts, one for each cell, counted from 1 (measured).
        t.Get("Values([Index])", (o, a) =>
        {
            var values = o.Own.Values;
            return !a.Has(0) ? CellValues.List([.. values.Select(v => (VbaValue)v)]) : a[0].ToInt32() is >= 1 and var number && number <= values.Count ? values[number - 1] : throw ExcelErrors.OutOfRange();
        });
        t.Method("ChangeScenario(ChangingCells, [Values])", (o, a) =>
        {
            o.Own.Change(a[0].AsObject is RangeObject cells ? cells.Areas : throw ExcelErrors.MethodFailed("ChangeScenario", "Scenario"), a.Has(1) ? Told(a[1]) : null, o.Excel.UserName);
            return true;
        });
        t.Method("Show", async (o, _) =>
        {
            o.Own.Show();
            await o.Excel.Affected(o.Book);
            return true;
        });
        t.Method("Delete", o =>
        {
            o.Own.Delete();
            return (VbaValue)true;
        });
        t.Inherits(Shared);
    });

    /// <summary>The values a macro gives: an array, those of cells, or one.</summary>
    public static IReadOnlyList<CellValue> Told(VbaValue values)
    {
        if (values.AsObject is { } cells)
            values = cells.GetDefault();
        return values.AsArray is { } many ? [.. Enumerable.Range(0, many.Length).Select(i => CellValues.From(many.ElementAt(i)))] : [CellValues.From(values)];
    }

    /// <exception cref="VbaException">Error 424: it was deleted.</exception>
    Scenario Own => Sheet.Scenarios[scenario.Name] != null ? scenario : throw ExcelErrors.Deleted();

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, "Scenario", scenario);
}

/// <summary>The named views of a sheet: its rows filtered and sorted for whoever looks at them.</summary>
sealed class NamedViewsObject(Worksheet sheet) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<NamedViewsObject>("NamedSheetViewCollection", t =>
    {
        t.Get("Count As Long", o => o.Sheet.NamedSheetViews.Count);
        t.Each(o => o.Sheet.NamedSheetViews.Select(v => (VbaObject)new NamedViewObject(o.Sheet, v)));
        t.Method("Add(Name As String) As NamedSheetView", (o, a) => new NamedViewObject(o.Sheet, o.Sheet.NamedSheetViews.Add(a[0].ToText())));
        t.Method("EnterTemporary As NamedSheetView", o => (VbaValue)new NamedViewObject(o.Sheet, o.Sheet.NamedSheetViews.EnterTemporary()));
        t.Method("Exit", o => o.Sheet.NamedSheetViews.Exit());
        t.Method("GetActive As NamedSheetView", o => o.Sheet.NamedSheetViews.Active is { } view ? new NamedViewObject(o.Sheet, view) : throw ExcelErrors.MethodFailed("GetActive", "NamedSheetViewCollection"));
        t.Method("GetItem(Name As String) As NamedSheetView", (o, a) => o.Sheet.NamedSheetViews[a[0].ToText()] is { } view ? new NamedViewObject(o.Sheet, view) : throw ExcelErrors.MethodFailed("GetItem", "NamedSheetViewCollection"));
        t.Method("GetItemAt(Index As Long) As NamedSheetView", (o, a) => a[0].ToInt32() is >= 1 and var number && number <= o.Sheet.NamedSheetViews.Count
            ? new NamedViewObject(o.Sheet, o.Sheet.NamedSheetViews[number - 1]) : throw ExcelErrors.MethodFailed("GetItemAt", "NamedSheetViewCollection"));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, "NamedSheetViews");
}

/// <summary>One of these views.</summary>
sealed class NamedViewObject(Worksheet sheet, NamedSheetView view) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<NamedViewObject>("NamedSheetView", t =>
    {
        t.Property("Name As String", o => o.View.Name, (o, value) => o.View.Name = value.ToText());
        t.Method("Activate", o => o.View.Activate());
        t.Method("Delete", o => o.View.Delete());
        t.Method("Duplicate([Name]) As NamedSheetView", (o, a) => new NamedViewObject(o.Sheet, o.View.Duplicate(a.Text(0))));
        t.Inherits(Shared);
    });

    NamedSheetView View => view;

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, "NamedSheetView", view);
}
