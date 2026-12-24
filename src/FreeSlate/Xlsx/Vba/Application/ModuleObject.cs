using System.Text;
using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// Module: a module of macros as Excel 5 had them, a sheet of the workbook. Modules.Add still makes one (measured), which is a module of the project; Modules has those alone that were made that way,
/// and Sheets does not count them here as it does in Excel.
/// </summary>
sealed class ModuleObject(Workbook book, VbaModule module) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<ModuleObject>("Module", t =>
    {
        t.Property("Name As String", o => o.Module.Name, (o, value) => o.Module.Name = value.ToText());
        t.Get("Index As Long", o => o.Excel.ModulesOf(o.Book).IndexOf(o.Module) + 1);
        // It is hidden so that nobody but a macro can show it (measured).
        t.Get("Visible As XlSheetVisibility", _ => 2);
        t.Get("CodeName As String", _ => throw ExcelErrors.Failed());
        t.Method("Delete", o =>
        {
            var project = o.Book.Macros!;
            project.Remove(o.Module);
            o.Excel.ProjectChanged(o.Book);
        });
        // The text of a file becomes a macro: only where macros may write macros.
        t.Method("InsertFile(Filename, [Merge])", (o, a) =>
        {
            if (!o.Excel.TrustsProjects)
                throw ExcelErrors.Failed("Macros may not work on projects of macros here.");
            var text = Encoding.Latin1.GetString(o.Excel.FileNeeded(ExcelApplication.PathOf(a, a[0].ToText()))).ReplaceLineEndings("\r\n");
            o.Module.Code = o.Module.Code.Length == 0 ? text : o.Module.Code.TrimEnd('\r', '\n') + "\r\n" + text;
            o.Excel.ProjectChanged(o.Book);
        });
        t.Inherits(Shared);
    });

    VbaModule Module => Excel.ModulesOf(Book).Contains(module) ? module : throw ExcelErrors.Deleted();

    public override VbaType Type => Described;

    public override VbaObject? Parent => new WorkbookObject(Book);

    public override object Identity => module;

    /// <summary>Modules.Add: so many new modules with the names the editor gives them; the last one.</summary>
    internal static VbaObject Add(Workbook book, int count)
    {
        if (count is < 1 or > 255)
            throw ExcelErrors.MethodFailed("Add", "Modules");
        var excel = ExcelApplication.Of(book);
        var project = book.Macros ?? book.AddMacros();
        VbaModule? made = null;
        for (var i = 0; i < count; i++)
        {
            made = project.Add(VbaModuleKind.Standard, project.FreeName(book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "Modul" : "Module", _ => false));
            excel.AddedModules.Add((book, made));
        }
        excel.ProjectChanged(book);
        return new ModuleObject(book, made!);
    }
}
