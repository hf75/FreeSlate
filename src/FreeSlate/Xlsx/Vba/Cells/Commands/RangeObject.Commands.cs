using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// Excel's commands on cells that work things out by themselves: filling by example.
sealed partial class RangeObject
{
    static void DescribeCommands(VbaTypeBuilder<RangeObject> t)
    {
        // Error 1004 where no rule explains the examples, and where several columns are asked for (measured).
        t.Method("FlashFill", async (o, _) =>
        {
            if (o.HasSeveral || !o.Sheet.FlashFill(o.Area))
                throw ExcelErrors.MethodFailed("FlashFill", "Range");
            await o.Excel.Affected(o.Book);
            return VbaValue.Empty;
        });
    }
}
