using System.Diagnostics;
using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Vba;

namespace XlsxCheck.Vba;

/// <summary>
/// The library of Excel's objects, and macros that run in a workbook, as far as Excel need not be asked again: its answers to macros are in
/// questions/vba and are compared by `vba`.
/// </summary>
public sealed partial class ExcelObjects : SmallSteps
{
    public override string Name => "vba-excel";

    public override void Run(string folder)
    {
        foreach (var steps in new[] { Library, First, Quick, Used, InFormulas, Named, Parts, Elsewhere, InCharts, Publishing, IntoCharts })
        {
            try
            {
                steps();
            }
            catch (Exception e)
            {
                Is("the steps go through", "", e.ToString());
            }
        }
    }

    void Library()
    {
        foreach (var library in new[] { ExcelLibrary.Library, OfficeLibrary.Library, ProjectLibrary.Library })
            Is($"the library {library.Name} knows all types it names", "", string.Join("; ", library.Check()));
    }

    /// <summary>A workbook with a module, in an application of its own.</summary>
    static Workbook Book(string code)
    {
        var book = Workbook.Create();
        book.AddMacros().Add(VbaModuleKind.Standard, "Module1", code);
        return book;
    }

    void First()
    {
        var book = Book("""
            Function Report(ByVal year As Long) As String
                Dim r As Long
                For r = 1 To 3
                    Cells(r, 1).Value = r * 10
                    Range("B" & r).Formula = "=A" & r & "*2"
                Next
                Range("A4") = "=SUM(B1:B3)"
                Report = ActiveSheet.Name & " " & Range("A4").Value & " " & year & " " & TypeName(Range("A1:B3").Value) & " " & Sheet1.Range("B2").Value & " " & Application.Name & " " & xlUp
            End Function
            """);
        Is("a macro on the cells of a sheet", "Sheet1 120 2026 Variant() 40 Microsoft Excel -4162", book.Macros!.Run("Module1.Report", 2026).ToText());
        Is("the workbook has what it did", 120.0, book.Sheets[0]["A4"].Number);
        Refused<VbaException>("a macro there is not", () => book.Macros.Run("Module1.Nothing"));

        // A workbook whose macro ran by itself can be opened in a program's own application, and only in one.
        var excel = new ExcelApplication();
        excel.Open(book);
        Is("the workbook is open in the application of a program", true, excel.Workbooks.Contains(book));
        Is("its macros run there", "Sheet1 120 7 Variant() 40 Microsoft Excel -4162", book.Macros.Run("Module1.Report", 7).ToText());
        Refused<InvalidOperationException>("a second application", () => new ExcelApplication().Open(book));
    }

    void Quick()
    {
        var book = Book("""
            Sub Fill()
                Dim r As Long, c As Long
                For r = 1 To 1000
                    For c = 1 To 100
                        Cells(r, c).Value = r + c
                    Next
                Next
            End Sub
            """);
        book.Macros!.Run("Fill");
        var clock = Stopwatch.StartNew();
        book.Macros.Run("Fill");
        Is($"100,000 cells in two seconds ({clock.Elapsed.TotalSeconds:0.00} s)", true, clock.Elapsed.TotalSeconds < 2);
        Is("the last of them", 1100.0, book.Sheets[0][999, 99].Number);
    }
}
