namespace XlsxCheck.Xls;

/// <summary>
/// The checks of workbooks from before Excel 97. The chosen workbooks as Excel saved them for Excel 5.0 and 95 (see
/// <see cref="OlderTruth"/>) are opened by the engine and held against the .xlsx Excel saved of the same file, as the
/// check "xls" does with newer files (and with the projects' older ones).
/// </summary>
public sealed class OlderCommand : ICheckCommand
{
    public string Name => "older";

    public string Help => """
        [filter…]         workbooks of Excel 5.0 and 95 against Excel's reading of them (--verbose, --wide)
        truth [filter…]   have Excel save the chosen workbooks as Excel 5.0/95 and hand out their sheets as Excel 2, 3 and 4
        """;

    public int Run(List<string> words, List<string> options)
    {
        if (words is ["truth", .. var filters])
            return OperatingSystem.IsWindows() ? OlderTruth.Run(filters, options.Contains("--redo")) : 1;
        var (verbose, wide) = (options.Contains("--verbose"), options.Contains("--wide"));
        return Workbooks(words, verbose, wide);
    }

    static bool Wanted(List<string> filters, string name) => filters.Count == 0 || filters.Any(f => name.Contains(f, StringComparison.OrdinalIgnoreCase));

    static int Workbooks(List<string> filters, bool verbose, bool wide)
    {
        var work = new List<(string, string, string?)>();
        foreach (var name in XlsChoice.Chosen().Where(n => Wanted(filters, n)))
        {
            var (xls, xlsx) = (OlderTruth.SavedOf(name), OlderTruth.ResavedOf(name));
            if (File.Exists(xls) && File.Exists(xlsx))
                work.Add((name, xls, xlsx));
        }
        return XlsCheck.Run("older", work, verbose, wide);
    }
}
