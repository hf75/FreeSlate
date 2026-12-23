using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

static partial class OfficeLibrary
{
    static partial void AddApplication(VbaLibrary l)
    {
        l.Add(DocumentPropertiesObject.Described, DocumentPropertyObject.Described);
        l.Add(FileDialogObject.Described, FileDialogFiltersObject.Described, FileDialogFilterObject.Described, FileDialogSelectedItemsObject.Described);
        l.Add(CommandBarsObject.Described, CommandBarObject.Described, CommandBarControlsObject.Described, CommandBarControlObject.Described, CommandBarControlObject.Button, CommandBarControlObject.ComboBox, CommandBarControlObject.Popup);
        l.Add(ComAddInsObject.Described, LanguageSettingsObject.Described, WebPageFontsObject.Described, WebPageFontObject.Described, NewFileObject.Described, AssistanceObject.Described, AssistantObject.Described);
    }
}

static partial class ExcelLibrary
{
    static partial void AddApplication(VbaLibrary l)
    {
        l.Add(ApplicationObject.Described, GlobalObject.Described, WorkbooksObject.Described, WorkbookObject.Described, SheetsObject.Described, WorksheetObject.Described, ChartSheetObject.Described);
        l.Add(WindowsObject.Described, WindowObject.Described, PanesObject.Described, PaneObject.Described, SheetViewsObject.Described, WorksheetViewObject.Described, ChartViewObject.Described);
        l.Add(NamesObject.Described, NameObject.Described, TabObject.Described, OutlineObject.Described, ProtectionObject.Described, CustomPropertiesObject.Described, CustomPropertyObject.Described);
        l.Add(WorksheetFunctionObject.Described, DialogsObject.Described, DialogObject.Described, AddInsObject.Described, AddInsObject.DescribedToo, AddInObject.Described);
        l.Add(AutoCorrectObject.Described, AutoRecoverObject.Described, ErrorCheckingOptionsObject.Described, SpellingOptionsObject.Described, MultiThreadedCalculationObject.Described, DefaultWebOptionsObject.Described,
            WebOptionsObject.Described, PivotLayoutOptionsObject.Described, DataPrivacyObject.Described, SpeechObject.Described, RealTimeObject.Described);
        l.Add(RecentFilesObject.Described, RecentFileObject.Described, WatchesObject.Described, WatchObject.Described, UsedObjectsObject.Described, OdbcErrorsObject.Described, OledbErrorsObject.Described,
            ProtectedViewWindowsObject.Described, FileExportConvertersObject.Described, SmartTagRecognizersObject.Described, QuickAnalysisObject.Described);
        l.Add(MenuBarsObject.Described, MenuBarObject.Described, MenusObject.Described, MenuObject.Described, MenuItemsObject.Described, MenuItemObject.Described, ToolbarsObject.Described, ToolbarObject.Described,
            ToolbarButtonsObject.Described, ToolbarButtonObject.Described);
    }
}
