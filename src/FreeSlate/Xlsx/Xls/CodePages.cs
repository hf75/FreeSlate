namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The pages of characters text files are read by, which the format keeps by numbers of Excel's own ([MS-XLS] 2.4.330
/// TxtQry: "application-specific"). Which is which was measured: Excel wrote a workbook with 142 connections, each with
/// another page, and read one with all numbers.
/// </summary>
static class CodePages
{
    /// <summary>The page at each number: 0 for none, 1 for the one Windows uses, 2 for that of its console, which is another one elsewhere.</summary>
    static readonly ushort[] Pages =
    [
        0, 0, 850, 708, 720, 28596, 10004, 1256, 775, 28594, 1257, 852, 28592, 10029, 1250, 54936, 936, 20936, 10008, 950, 20000, 20002, 10002, 10082, 866, 28595, 20866, 21866, 10007, 1251,
        28603, 21027, 863, 20106, 737, 28597, 10006, 1253, 869, 862, 38598, 28598, 10005, 1255, 20003, 1142, 1143, 1147, 1141, 1149, 1148, 1144, 1145, 1146, 1140, 1047, 20924, 861, 10079,
        57006, 57003, 57002, 57010, 57008, 57009, 57007, 57011, 57004, 57005, 20269, 20932, 10001, 932, 949, 1361, 10003, 20949, 28593, 28605, 865, 20108, 855, 437, 858, 860, 10010, 20107,
        20261, 20001, 20004, 10021, 874, 857, 28599, 10081, 1254, 10017, 65000, 65001, 20127, 1258, 20005, 850, 20105, 28591, 10000,
    ];

    /// <summary>That the page is said by such a number.</summary>
    const int Numbered = 0x8000;

    /// <summary>The page a record of a text file names in its flags; null for the usual one, 1252.</summary>
    public static int? Of(int flags) => (flags & Numbered) != 0 && (flags >> 5 & 0x3FF) is var number && number < Pages.Length && Pages[number] is not 0 and var page ? page : null;

    /// <summary>The flags that name a page. Those that have no number go by the first, as Excel writes them.</summary>
    /// <param name="page">The page; null where the text has none.</param>
    /// <param name="kind">Which system the text is from, which says the page where nothing else does: 2 for DOS.</param>
    public static int Flags(int? page, int kind)
    {
        // The last one of a page is the same everywhere.
        var number = page is > 0 and <= ushort.MaxValue ? Array.LastIndexOf(Pages, (ushort)page) : kind == 2 ? 2 : 1;
        return Numbered | Math.Max(1, number) << 5;
    }
}
