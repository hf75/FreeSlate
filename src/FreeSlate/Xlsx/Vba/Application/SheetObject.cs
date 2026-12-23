using FreeSlate.Opc;
using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>A sheet of any kind: what worksheets and chart sheets have alike.</summary>
abstract class SheetObject(Worksheet sheet) : SheetPart(sheet)
{
    const string Saving = "Filename As String, [FileFormat], [Password], [WriteResPassword], [ReadOnlyRecommended], [CreateBackup], [AddToMru], [TextCodepage], [TextVisualLayout]";

    const string Exporting = "Type As XlFixedFormatType, [Filename], [Quality], [IncludeDocProperties], [IgnorePrintAreas], [From], [To], [OpenAfterPublish], [FixedFormatExtClassPtr]";

    public override object Identity => OriginSheet;

    public override bool IsSheet => true;

    public override VbaObject? Parent => new WorkbookObject(Book);

    /// <summary>Describes the members all sheets have.</summary>
    /// <param name="t">The description.</param>
    /// <param name="type">The name of the type, for errors.</param>
    public static void Describe<T>(VbaTypeBuilder<T> t, string type) where T : SheetObject
    {
        t.Get("Name As String", o => o.Sheet.Name);
        t.Let("Name As String", async (o, _, value) => await o.RenameAsync(value));
        t.Get("CodeName As String", o => o.Sheet.CodeName ?? "");
        t.Property("_CodeName As String", o => o.Sheet.CodeName ?? "", (o, value) =>
        {
            if (o.Sheet.CodeName is { } code && o.Book.Macros?[code] is { } module)
                module.Name = value.ToText();
        });
        t.Hide("_CodeName");
        t.Get("Index As Long", o => o.Sheet.Index + 1);
        t.Get("Next As Object", o => o.Beside(1));
        t.Get("Previous As Object", o => o.Beside(-1));
        t.Method("Activate", async (o, _) => await o.ActivateAsync());
        t.Method("Select([Replace])", async (o, a) => await o.Excel.SelectSheetsAsync([o.Sheet], a.Flag(0, true)));
        t.Method("Copy([Before], [After])", async (o, a) => await o.Excel.CopySheetsAsync([o.Sheet], a, type));
        t.Method("Move([Before], [After])", async (o, a) => await o.Excel.MoveSheetsAsync([o.Sheet], a, type));
        t.Method("Delete", async (o, _) => { await o.Excel.DeleteSheetsAsync([o.Sheet]); });
        t.Get("Visible As XlSheetVisibility", o => Shown.Of(o.Sheet.Visibility));
        t.Let("Visible As XlSheetVisibility", async (o, _, value) => await o.Excel.ShowSheetAsync(o.Sheet, Shown.Get(value.Kind == VbaKind.Boolean ? value.ToInt32() : value, "Visible", type)));

        // Protection.
        const string Locks = "[Password], [DrawingObjects], [Contents], [Scenarios], [UserInterfaceOnly]";
        if (type == "Worksheet")
            t.Method($"Protect({Locks}, [AllowFormattingCells], [AllowFormattingColumns], [AllowFormattingRows], [AllowInsertingColumns], [AllowInsertingRows], [AllowInsertingHyperlinks], [AllowDeletingColumns], [AllowDeletingRows], "
                + "[AllowSorting], [AllowFiltering], [AllowUsingPivotTables])", (o, a) => o.Protect(a));
        else
            t.Method($"Protect({Locks})", (o, a) => o.Protect(a));
        t.Method($"_Protect({Locks})", (o, a) => o.Protect(a));
        t.Method("Unprotect([Password])", (o, a) => o.Unprotect(a.Text(0)));
        t.Get("ProtectContents As Boolean", o => o.Sheet.IsProtected);
        t.Get("ProtectDrawingObjects As Boolean", o => o.Sheet.IsProtected && !o.Sheet.Allowances.HasFlag(SheetAllowances.EditObjects));
        t.Get("ProtectionMode As Boolean", o => o.Sheet.IsProtected && o.Excel.IsForUsersOnly(o.Sheet));

        // Printing and files.
        t.Method($"PrintOut({WindowObject.PrintParameters}{(type == "Worksheet" ? ", [IgnorePrintAreas]" : "")})", async (o, a) => { await o.Excel.PrintAsync([o.Sheet], a); });
        t.Method($"_PrintOut({WindowObject.PrintParameters})", async (o, a) => { await o.Excel.PrintAsync([o.Sheet], a); });
        t.Method("__PrintOut([From], [To], [Copies], [Preview], [ActivePrinter], [PrintToFile], [Collate])", async (o, a) => { await o.Excel.PrintAsync([o.Sheet], a); });
        t.Method("PrintPreview([EnableChanges])", async (o, _) => { await o.Excel.PreviewAsync([o.Sheet]); });
        t.Method($"ExportAsFixedFormat({Exporting}, [WorkIdentity])", async (o, a) => await o.Excel.ExportAsync([o.Sheet], a));
        t.Method($"_ExportAsFixedFormat({Exporting})", async (o, a) => await o.Excel.ExportAsync([o.Sheet], a));
        t.Get("PrintedCommentPages As Long", _ => throw ExcelErrors.CannotGet("PrintedCommentPages", type));
        t.Harmless("PrintedCommentPages");
        // SaveAs of a sheet saves its workbook; a text file has the sheet itself in it.
        t.Method($"SaveAs({Saving}, [Local])", async (o, a) => await o.SaveAsAsync(a));
        t.Method($"_SaveAs({Saving}, [Local])", async (o, a) => await o.SaveAsAsync(a));
        t.Method($"__SaveAs({Saving})", async (o, a) => await o.SaveAsAsync(a));
        t.Refused("SetBackgroundPicture", "takes a picture from a file, which is not done here");
        t.Refused("MailEnvelope", "needs a program for mail");
        t.Refused("Scripts", "belongs to web pages of old, which are not written here");

        t.Get("Tab As Tab", o => new TabObject(o.Sheet));
        t.Method("CheckSpelling([CustomDictionary], [IgnoreUppercase], [AlwaysSuggest], [SpellLang])", _ => { });
        t.Harmless("CheckSpelling");
        t.Method("Evaluate(Name)", (o, a) => o.Excel.Evaluate(o.Sheet, a[0]));
        t.Method("_Evaluate(Name)", (o, a) => o.Excel.Evaluate(o.Sheet, a[0]));
        t.Evaluate((o, name) => o.Excel.Evaluate(o.Sheet, name));
        foreach (var name in new[] { "OnDoubleClick", "OnSheetActivate", "OnSheetDeactivate" })
        {
            t.Get(name + " As String", o => o.Excel.MacroFor(o.OriginSheet, name));
            t.Let(name + " As String", (o, a, value) => o.Excel.SetMacroFor(o.OriginSheet, name, value.ToText(), o.Excel.BookOf(a.Caller)));
        }
    }

    static readonly Choices<SheetVisibility> Shown = new((SheetVisibility.Visible, -1), (SheetVisibility.Hidden, 0), (SheetVisibility.VeryHidden, 2));

    VbaValue Beside(int step)
    {
        var place = Sheet.Index + step;
        return place >= 0 && place < Book.Sheets.Count ? Excel.ObjectOf(Book.Sheets[place]) : VbaValue.Nothing;
    }

    /// <summary>Brings the sheet to the front. A hidden one stays where it is without an error (measured).</summary>
    async ValueTask ActivateAsync()
    {
        if (Sheet.Visibility == SheetVisibility.Visible)
            await Excel.ActivateAsync(Sheet);
    }

    async ValueTask RenameAsync(VbaValue value)
    {
        var name = value.ToText();
        if (name == Sheet.Name)
            return;
        Book.RenameSheet(Sheet, name);
        await Excel.Affected(Book);
    }

    async ValueTask SaveAsAsync(VbaArguments a)
    {
        await ActivateAsync();
        await Excel.SaveAsAsync(a, Book, isSheet: true);
    }

    void Protect(VbaArguments a)
    {
        var isWorksheet = Sheet.HasCells;
        // The contents are not protected where Contents is False; objects may be all the same (measured: ProtectContents False, ProtectDrawingObjects True), which files cannot say.
        if (!a.Flag(2, true))
        {
            if (Sheet.IsProtected)
                Unprotect(a.Text(0));
            Excel.SetForUsersOnly(Sheet, false);
            return;
        }
        var allow = SheetAllowances.Usual;
        if (!a.Flag(1, true))
            allow |= SheetAllowances.EditObjects;
        if (!a.Flag(3, true))
            allow |= SheetAllowances.EditScenarios;
        for (var i = 0; isWorksheet && i < Allowances.Length; i++)
        {
            if (a.Count > 5 + i && a.Flag(5 + i, false))
                allow |= Allowances[i];
        }
        // What a macro forbade of selecting cells stays forbidden.
        allow = Excel.EnabledSelection(Sheet) switch { -4142 => allow & ~SheetAllowances.Usual, 1 => allow & ~SheetAllowances.SelectLockedCells, _ => allow };
        var password = a.Text(0) is { Length: > 0 } given ? given : null;
        // A sheet that is protected already gets the other allowances, unless it has a password that this one is not.
        if (Sheet.IsProtected)
            Unprotect(password);
        Sheet.Protect(password, allow);
        Excel.SetForUsersOnly(Sheet, a.Flag(4, false));
    }

    static readonly SheetAllowances[] Allowances =
    [
        SheetAllowances.FormatCells, SheetAllowances.FormatColumns, SheetAllowances.FormatRows, SheetAllowances.InsertColumns, SheetAllowances.InsertRows, SheetAllowances.InsertHyperlinks,
        SheetAllowances.DeleteColumns, SheetAllowances.DeleteRows, SheetAllowances.Sort, SheetAllowances.AutoFilter, SheetAllowances.PivotTables,
    ];

    void Unprotect(string? password)
    {
        try
        {
            Sheet.Unprotect(password);
            Excel.SetForUsersOnly(Sheet, false);
        }
        catch (PasswordException)
        {
            throw ExcelErrors.Failed("The password is not the one the sheet is protected with.");
        }
    }
}

/// <summary>A sheet with cells.</summary>
sealed partial class WorksheetObject(Worksheet sheet) : SheetObject(sheet)
{
    public static readonly VbaType Described = VbaType.Of<WorksheetObject>("Worksheet", t =>
    {
        Describe(t, "Worksheet");
        t.Get("Type As XlSheetType", o => SheetsObject.TypeOf(o.Sheet));
        t.Get("ProtectScenarios As Boolean", o => o.Sheet.IsProtected && !o.Sheet.Allowances.HasFlag(SheetAllowances.EditScenarios));
        t.Get("Protection As Protection", o => new ProtectionObject(o.Sheet));
        t.Property("EnableSelection As XlEnableSelection", o => o.Excel.EnabledSelection(o.Sheet), (o, value) => o.Excel.SetEnabledSelection(o.Sheet, value.ToInt32()));
        t.Kept("EnableOutlining As Boolean", false);
        t.Kept("EnableAutoFilter As Boolean", false);
        t.Kept("EnablePivotTable As Boolean", false);

        // Its cells.
        t.Get("Cells As Range", o => All(o.Sheet));
        t.Get("Rows As Range", o => All(o.Sheet, RangeKind.Rows));
        t.Get("Columns As Range", o => All(o.Sheet, RangeKind.Columns));
        t.Get("Range(Cell1, [Cell2]) As Range", (o, a) => Range(o.Sheet, a, "Worksheet", isOwn: true));
        t.Get("UsedRange As Range", o => new RangeObject(o.Sheet, o.Sheet.UsedRange ?? new RangeRef(0, 0, 0, 0)));
        t.Get("Names As Names", o => new NamesObject(o.Book, o.Sheet));
        t.Property("ScrollArea As String", o => o.Excel.ScrollAreaOf(o.Sheet) is { } area ? new RangeObject(o.Sheet, area).Address() : "", (o, value) => o.SetScrollArea(value.ToText()));
        t.Get("StandardHeight As Double", o => o.Sheet.StandardHeight);
        t.Property("StandardWidth As Double", o => Math.Round(o.Sheet.StandardWidth, 2), (o, value) => o.Sheet.StandardWidth = value.ToDouble() is >= 0 and <= 255 and var width ? width : throw ExcelErrors.CannotSet("StandardWidth", "Worksheet"));
        t.Get("Outline As Outline", o => new OutlineObject(o.Sheet));
        t.Property("DisplayRightToLeft As Boolean", o => o.Sheet.View.RightToLeft, (o, value) => o.Sheet.View = o.Sheet.View with { RightToLeft = value.ToBoolean() });
        t.Property("_DisplayRightToLeft As Long", o => o.Sheet.View.RightToLeft ? -1 : 0, (o, value) => o.Sheet.View = o.Sheet.View with { RightToLeft = value.ToBoolean() });
        t.Hide("_DisplayRightToLeft");
        t.Get("CustomProperties As CustomProperties", o => new CustomPropertiesObject(o.Sheet));

        // Calculation.
        t.Method("Calculate", o => o.Excel.CalculateSheet(o.Sheet));
        t.Kept("EnableCalculation As Boolean", true);
        t.Kept("EnableFormatConditionsCalculation As Boolean", true);
        t.Get("CircularReference As Range", o => o.Excel.CircularCell(o.Sheet) is { } cell ? new RangeObject(o.Sheet, new RangeRef(cell)) : VbaValue.Nothing);
        t.Kept("TransitionExpEval As Boolean", false);
        t.Kept("TransitionFormEntry As Boolean", false);
        t.Get("ConsolidationFunction As XlConsolidationFunction", _ => -4157);
        t.Get("ConsolidationOptions", _ => Consolidated());
        t.Get("ConsolidationSources", _ => default(VbaValue));
        t.Harmless("ConsolidationFunction, ConsolidationOptions, ConsolidationSources");
        t.Method("ClearArrows", _ => { });
        t.Harmless("ClearArrows");
        t.Method("ShowDataForm", async (o, _) => { await o.Excel.Host.ShowDialog(o.Excel, 0, []); });
        t.Method("_CheckSpelling([CustomDictionary], [IgnoreUppercase], [AlwaysSuggest], [SpellLang], [IgnoreFinalYaa], [SpellScript])", _ => { });
        t.Harmless("_CheckSpelling");
        foreach (var name in new[] { "OnCalculate", "OnData", "OnEntry" })
        {
            t.Get(name + " As String", o => o.Excel.MacroFor(o.OriginSheet, name));
            t.Let(name + " As String", (o, a, value) => o.Excel.SetMacroFor(o.OriginSheet, name, value.ToText(), o.Excel.BookOf(a.Caller)));
        }
        t.Refused("SmartTags, LensGalleryRenderComplete, NamedSheetViews", "is not done here");
        AddCells(t);
        AddDrawings(t);
        AddCharts(t);
        AddPivotTables(t);
        AddQueries(t);
        AddControls(t);
        t.Raises("SelectionChange, BeforeDoubleClick, BeforeRightClick, Activate, Deactivate, Calculate, Change, FollowHyperlink, BeforeDelete");
        t.Inherits(Shared);
    });

    // Members other groups of objects describe, each in a file of its own beside its classes.

    /// <summary>What lies on cells: notes, links, filters, tables, sorting, the page and its breaks, the clipboard.</summary>
    static partial void AddCells(VbaTypeBuilder<WorksheetObject> t);

    /// <summary>Shapes, pictures and the drawing objects of old.</summary>
    static partial void AddDrawings(VbaTypeBuilder<WorksheetObject> t);

    static partial void AddCharts(VbaTypeBuilder<WorksheetObject> t);

    static partial void AddPivotTables(VbaTypeBuilder<WorksheetObject> t);

    /// <summary>Query tables, XML maps.</summary>
    static partial void AddQueries(VbaTypeBuilder<WorksheetObject> t);

    /// <summary>Controls on the sheet.</summary>
    static partial void AddControls(VbaTypeBuilder<WorksheetObject> t);

    public override VbaType Type => Described;

    /// <summary>All cells of a sheet, counted as cells, rows or columns.</summary>
    public static RangeObject All(Worksheet sheet, RangeKind kind = RangeKind.Cells) => new(sheet, [new RangeRef(0, 0, Grid.Rows - 1, Grid.Columns - 1)], kind);

    /// <summary>
    /// The cells Range(Cell1, Cell2) means on a sheet: a text that names cells ("A1:B3", "A1,C3", "Total", "Sales[Amount]"), or the rectangle between two
    /// corners, which are texts or ranges.
    /// </summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="a">The arguments.</param>
    /// <param name="type">The object that is asked, for errors.</param>
    /// <param name="isOwn">Whether the cells have to be the sheet's own: Range of a sheet finds those of no other (measured: 1004 for Sheets(2).Range("Sheet1!A1")).</param>
    public static RangeObject Range(Worksheet sheet, VbaArguments a, string type, bool isOwn = false)
    {
        var first = Corner(a[0]);
        if (!a.Has(1))
            return first;
        var last = Corner(a[1]);
        if (first.Sheet != last.Sheet)
            throw ExcelErrors.ObjectFailed("Range", type);
        return new RangeObject(first.Sheet, first.Areas.Concat(last.Areas).Aggregate((x, y) => x.Union(y)));

        RangeObject Corner(VbaValue value)
        {
            var found = value.AsObject is RangeObject cells ? cells : ExcelApplication.Of(sheet.Workbook).CellsOf(sheet, value.ToText()) ?? throw ExcelErrors.ObjectFailed("Range", type);
            return !isOwn || found.Sheet == sheet ? found : throw ExcelErrors.ObjectFailed("Range", type);
        }
    }

    void SetScrollArea(string text)
    {
        if (text.Length == 0)
            Excel.SetScrollArea(Sheet, null);
        else if (Excel.CellsOf(Sheet, text) is { Areas: [var area] } cells && cells.Sheet == Sheet)
            Excel.SetScrollArea(Sheet, area);
        else
            throw ExcelErrors.CannotSet("ScrollArea", "Worksheet");
    }

    /// <summary>What the last consolidation was asked for: nothing of it, as there was none.</summary>
    static VbaArray Consolidated()
    {
        var options = new VbaArray(VbaKind.Variant, (1, 3));
        for (var i = 1; i <= 3; i++)
            options[i] = false;
        return options;
    }
}

/// <summary>A sheet that is a chart and nothing else, until the charts have an object of their own (<see cref="ExcelApplication.MakeSheet"/>).</summary>
sealed class ChartSheetObject(Worksheet sheet) : SheetObject(sheet)
{
    public static readonly VbaType Described = VbaType.Of<ChartSheetObject>("Chart", t =>
    {
        Describe(t, "Chart");
        t.Raises("Activate, Deactivate");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}
