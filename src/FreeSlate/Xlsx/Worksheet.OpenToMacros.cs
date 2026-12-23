namespace FreeSlate.Xlsx;

// Protection that holds for the user alone.
public sealed partial class Worksheet
{
    /// <summary>Whether macros may change what the sheet's protection keeps the user from (Protect with UserInterfaceOnly). No file keeps that.</summary>
    internal bool OpenToMacros { get; set; }

    /// <summary>Whether the protection does not count now, because a macro runs.</summary>
    internal bool IsUnguarded => OpenToMacros && ExcelApplication.Of(Workbook).IsRunning;
}
