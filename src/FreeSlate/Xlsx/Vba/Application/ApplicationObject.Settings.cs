using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// The settings of the application. Those of the first part do something here; the others are kept, and the program is told of them: it shows what it wants to. What they are at first was measured, but
// for a few the measuring instance or its user had changed (AskToUpdateLinks, DisplayAlerts, ScreenUpdating …), which are what they are in a new Excel.
sealed partial class ApplicationObject
{
    const int xlA1 = 1, xlR1C1 = -4150;

    static void AddSettings(VbaTypeBuilder<ApplicationObject> t)
    {
        t.Property("ScreenUpdating As Boolean", o => o.Excel.ScreenUpdating, (o, value) => o.Excel.ScreenUpdating = value);
        t.Property("DisplayAlerts As Boolean", o => o.Excel.DisplayAlerts, (o, value) => o.Excel.DisplayAlerts = value);
        t.Property("EnableEvents As Boolean", o => o.Excel.EnableEvents, (o, value) => o.Excel.EnableEvents = value);
        t.Property("Interactive As Boolean", o => o.Excel.Interactive, (o, value) => o.Excel.Interactive = value);
        t.Property("Cursor As XlMousePointer", o => o.Excel.Cursor, (o, value) => o.Excel.Cursor = value.ToInt32() is (-4143 or 1 or 2 or 3) and var pointer ? pointer : throw ExcelErrors.CannotSet("Cursor", "Application"));
        // Where Excel writes the status bar itself, StatusBar is no Boolean but the word for False in the user's language: "FALSCH"; "FALSE" after a macro has set it to False, and False after "" (all measured).
        t.Property("StatusBar", o => o.Excel.StatusBar is { } text ? text : o.Kept("StatusBar", o.Excel.Culture.FalseText), (o, value) =>
        {
            var text = value.Kind == VbaKind.Boolean ? value.ToBoolean() ? "TRUE" : "" : value.ToText();
            o.Excel.KeptOf(o.KeptBy)["StatusBar"] = value.Kind == VbaKind.Boolean ? "FALSE" : false;
            o.Excel.StatusBar = text.Length == 0 ? null : text;
        });
        t.Property("Caption As String", o => o.Excel.Caption, (o, value) => o.Excel.Caption = value.ToText());
        t.Property("UserName As String", o => o.Excel.UserName, (o, value) => o.Excel.UserName = value.ToText());

        t.Property("Calculation As XlCalculation", o => o.Excel.Calculation, async (o, value) => await o.Excel.SetCalculationAsync(value.ToInt32()));
        t.Get("CalculationState As XlCalculationState", o => o.Excel.CalculationState);
        t.Property("CalculateBeforeSave As Boolean", o => o.Excel.CalculatesBeforeSaving, (o, value) => o.Excel.CalculatesBeforeSaving = value);
        t.Property("Iteration As Boolean", o => o.Excel.Iterates, (o, value) => o.Excel.Iterates = value);
        t.Property("MaxIterations As Long", o => o.Excel.MaxIterations, (o, value) => o.Excel.MaxIterations = value);
        t.Property("MaxChange As Double", o => VbaValue.Double(o.Excel.MaxChange), (o, value) => o.Excel.MaxChange = value);
        t.Property("ReferenceStyle As XlReferenceStyle", o => o.Excel.ReferenceStyle == ReferenceStyle.R1C1 ? xlR1C1 : xlA1,
            (o, value) => o.Excel.ReferenceStyle = value.ToInt32() switch { xlA1 => ReferenceStyle.A1, xlR1C1 => ReferenceStyle.R1C1, _ => throw ExcelErrors.CannotSet("ReferenceStyle", "Application") });
        t.Property("SheetsInNewWorkbook As Long", o => o.Excel.SheetsInNewWorkbook, (o, value) => o.Excel.SheetsInNewWorkbook = value.ToInt32() is >= 1 and <= 255 and var count ? count : throw ExcelErrors.CannotSet("SheetsInNewWorkbook", "Application"));
        t.Property("AutomationSecurity As MsoAutomationSecurity", o => o.Excel.AutomationSecurity, (o, value) => o.Excel.AutomationSecurity = value.ToInt32() is >= 1 and <= 3 and var security ? security : throw ExcelErrors.CannotSet("AutomationSecurity", "Application"));

        t.Property("UseSystemSeparators As Boolean", o => o.Excel.UsesSystemSeparators, (o, value) => o.Excel.UsesSystemSeparators = value);
        t.Property("DecimalSeparator As String", o => o.Excel.Separators.Decimal.ToString(), (o, value) => o.Excel.SetSeparator(value.ToText(), true));
        t.Property("ThousandsSeparator As String", o => o.Excel.Separators.Group.ToString(), (o, value) => o.Excel.SetSeparator(value.ToText(), false));
        t.Get("International([Index])", (o, a) => a.Has(0) ? InternationalSettings.Of(o.Excel.Culture, a[0].ToInt32())
            : CellValues.List([.. Enumerable.Range(1, InternationalSettings.Count).Select(i => InternationalSettings.Of(o.Excel.Culture, i))]));

        // Macros of old for what the user does.
        foreach (var name in (string[])["OnCalculate", "OnData", "OnDoubleClick", "OnEntry", "OnSheetActivate", "OnSheetDeactivate", "OnWindow"])
            t.Property(name + " As String", (o, _) => o.Excel.MacroFor(o.Excel, name), (o, a, value) => o.Excel.SetMacroFor(o.Excel, name, value.ToText(), o.Excel.BookOf(a.Caller)));

        AddKept(t);
    }

    static void AddKept(VbaTypeBuilder<ApplicationObject> t)
    {
        // What a user sees of the program, and how it helps him.
        t.Kept("DisplayFormulaBar, DisplayStatusBar, DisplayScrollBars, DisplayNoteIndicator, DisplayFunctionToolTips, DisplayFormulaAutoComplete, DisplayInsertOptions, DisplayPasteOptions, DisplayRecentFiles, ShowToolTips, ShowMenuFloaties, ShowSelectionFloaties, ShowQuickAnalysis, ShowChartTipNames, ShowChartTipValues, ShowConvertToDataType, ShowWindowsInTaskbar, EnableAnimations, EnableLivePreview, Visible, UserControl", "Boolean", true);
        t.Kept("DisplayFullScreen, DisplayClipboardWindow, DisplayDocumentActionTaskPane, DisplayDocumentInformationPanel, DisplayExcel4Menus, DisplayInfoWindow, ShowDevTools, ShowStartupDialog, EnableSound, EnableMacroAnimations, EnableTipWizard, LargeButtons, AlwaysUseClearType, HighQualityModeForGraphics, RollZoom", "Boolean", false);
        t.Kept("ColorButtons As Boolean", true);
        t.Kept("DisplayCommentIndicator As XlCommentDisplayMode", -1);
        t.Kept("CommandUnderlines As XlCommandUnderlines", 1);
        t.Kept("FormulaBarHeight As Long", 1);
        t.Kept("WindowState As XlWindowState", -4143);
        t.Kept("Left, Top", "Double", VbaValue.Double(0));
        t.Kept("Width As Double", VbaValue.Double(960));
        t.Kept("Height As Double", VbaValue.Double(540));
        t.Get("UsableWidth As Double", _ => VbaValue.Double(948));
        t.Get("UsableHeight As Double", _ => VbaValue.Double(390));

        // How entries are read, and what the keys do.
        t.Kept("AlertBeforeOverwriting, AutoFormatAsYouTypeReplaceHyperlinks, AutoPercentEntry, CellDragAndDrop, CopyObjectsWithCells, EditDirectlyInCell, EnableAutoComplete, ExtendList, FlashFill, MoveAfterReturn, TruncateLeadingZeros, TruncateLargeNumbers, ConvertNumbersWithECharacter, PivotTableSelection, ChartDataPointTrack", "Boolean", true);
        t.Kept("ConstrainNumeric, ControlCharacters, FixedDecimal, FlashFillMode, TransitionNavigKeys", "Boolean", false);
        t.Kept("MoveAfterReturnDirection As XlDirection", -4121);
        t.Kept("FixedDecimalPlaces As Long", 2);
        t.Kept("DataEntryMode As Long", -4146);
        t.Kept("CursorMovement As Long", 1);
        t.Kept("DefaultSheetDirection As Long", -5003);
        t.Kept("TransitionMenuKey As String", "/");
        t.Kept("TransitionMenuKeyAction As Long", 1);
        t.Kept("EnableCancelKey As XlEnableCancelKey", 1);
        t.Kept("CalculationInterruptKey As XlCalculationInterruptKey", 2);

        // Files, formulas and the rest.
        t.Kept("AskToUpdateLinks, EnableCheckFileExtensions, EnableLargeOperationAlert, WarnOnFunctionNameConflict, GenerateGetPivotData, MapPaperSize, PrintCommunication, MergeInstances, SaveISO8601Dates, FormatStaleValues, CSVDisplayNumberConversionWarning", "Boolean", true);
        t.Kept("CSVKeepColumnAsTextIfMultipleEntriesAreText, DeferAsyncQueries, IgnoreRemoteRequests, PromptForSummaryInfo, UseClusterConnector", "Boolean", false);
        t.Kept("AltStartupPath, ClusterConnector", "String", "");
        t.Kept("DefaultSaveFormat As XlFileFormat", 51);
        t.Kept("FeatureInstall As MsoFeatureInstall", 0);
        t.Kept("FileValidation As MsoFileValidationMode", 0);
        t.Kept("FileValidationPivot As XlFileValidationPivotMode", 0);
        t.Kept("GenerateTableRefs As XlGenerateTableRefs", 1);
        t.Kept("LargeOperationCellThousandCount As Long", 33554);
        t.Kept("ODBCTimeout As Long", 45);
        t.Kept("StandardFont As String", "Calibri");
        t.Kept("StandardFontSize As Double", VbaValue.Double(11));
        t.Kept("UILanguage As Long", 0);
        t.Property("MeasurementUnit As Long", o => o.Kept("MeasurementUnit", InternationalSettings.IsAmerican(o.Excel.Culture.RegionName) ? 0 : 1), (o, value) => o.Keep("MeasurementUnit", value.ToInt32()));
        t.Property("DefaultFilePath As String", o => o.Kept("DefaultFilePath", o.Excel.Host.Files?.Start.TrimEnd('\\') is { Length: > 2 } start ? start : @"C:\"), (o, value) => o.Keep("DefaultFilePath", value.ToText()));
        t.Harmless("MeasurementUnit, DefaultFilePath, UsableWidth, UsableHeight");
    }
}
