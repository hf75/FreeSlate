namespace FreeSlate.Xlsx.Calc;

static partial class Functions
{
    /// <summary>A sheet's AutoFilter changed: SUBTOTAL finds anew which of its hidden rows a filter hid.</summary>
    internal static void FiltersChanged(Worksheet sheet) => filters.Remove(sheet);
}
