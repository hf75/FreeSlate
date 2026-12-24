using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// What the auditing commands draw on a sheet: arrows and circles.
sealed partial class WorksheetObject
{
    static void DescribeMarks(VbaTypeBuilder<WorksheetObject> t)
    {
        t.Method("ClearArrows", o =>
        {
            try
            {
                o.Sheet.ClearArrows();
            }
            catch (InvalidOperationException)
            {
                throw ExcelErrors.MethodFailed("ClearArrows", "Worksheet");
            }
        });

        // Both work on a protected sheet, too (measured).
        t.Method("CircleInvalid", o =>
        {
            o.Excel.Settle(o.Sheet.Workbook);
            o.Sheet.CircleInvalid();
        });
        t.Method("ClearCircles", o => o.Sheet.ClearCircles());
    }
}
