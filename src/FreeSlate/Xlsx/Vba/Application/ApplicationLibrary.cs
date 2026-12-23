using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

static partial class ExcelLibrary
{
    static partial void AddApplication(VbaLibrary l)
    {
        l.Add(ApplicationObject.Described, GlobalObject.Described, WorkbooksObject.Described, WorkbookObject.Described, SheetsObject.Described, WorksheetObject.Described);
    }
}
