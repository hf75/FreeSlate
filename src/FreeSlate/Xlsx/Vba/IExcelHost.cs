using FreeSlate.Vba;

namespace FreeSlate.Xlsx;

/// <summary>
/// What the program around the macros of workbooks lets them do, and what it is told of: all of <see cref="IVbaHost"/> (messages, files, the clock, other
/// programs), and what macros ask of Excel beyond the workbook. Every member refuses or does nothing until a host says otherwise.
/// </summary>
public interface IExcelHost : IVbaHost
{
    /// <summary>
    /// A macro changed a setting of the application: the name is that of the property macros know ("StatusBar", "ScreenUpdating", "Cursor", "Caption"), and
    /// the application has the new value. A program shows of it what it wants to.
    /// </summary>
    void SettingChanged(ExcelApplication application, string name)
    {
    }
}

/// <summary>A host that allows nothing.</summary>
sealed class ExcelNoHost : IExcelHost
{
    public static readonly ExcelNoHost Instance = new();
}
