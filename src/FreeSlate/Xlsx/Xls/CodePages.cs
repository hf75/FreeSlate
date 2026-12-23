namespace FreeSlate.Xlsx.Xls;

/// <summary>The pages of characters text files are read by, whose numbers the format keeps in ten bits ([MS-XLS] 2.4.330 TxtQry: "application-specific").</summary>
static class CodePages
{
    /// <summary>The page a record of a text file names in its flags.</summary>
    public static int Of(int flags) => (flags & 0x8000) == 0 ? 1252 : (flags >> 5 & 0x3FF) switch { 71 => 10001, _ => 1252 };
}
