using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

static partial class OfficeLibrary
{
    static partial void AddApplication(VbaLibrary l)
    {
        l.Add(DocumentPropertiesObject.Described, DocumentPropertyObject.Described);
    }
}

static partial class ExcelLibrary
{
    static partial void AddApplication(VbaLibrary l)
    {
        l.Add(ApplicationObject.Described, GlobalObject.Described, WorkbooksObject.Described, WorkbookObject.Described, SheetsObject.Described, WorksheetObject.Described, ChartSheetObject.Described);
        l.Add(WindowsObject.Described, WindowObject.Described, PanesObject.Described, PaneObject.Described, SheetViewsObject.Described, WorksheetViewObject.Described, ChartViewObject.Described);
        l.Add(NamesObject.Described, NameObject.Described, TabObject.Described, OutlineObject.Described, ProtectionObject.Described, CustomPropertiesObject.Described, CustomPropertyObject.Described);
    }
}
