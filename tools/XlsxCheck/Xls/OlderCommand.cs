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
        sheets [filter…]  sheets in the formats of Excel 2, 3 and 4 (only one: 2, 3 or 4) against the same workbooks
        truth [filter…]   have Excel save the chosen workbooks as Excel 5.0/95 and hand out their sheets as Excel 2, 3 and 4
        convert old new [password]   an old file as the .xlsx the engine makes of it
        reopen folder     have Excel open the .xls files of a folder and save each as .xlsx beside it (--redo)
        opened folder     have Excel open the .xlsx files of a folder, made by "convert", and tell which it repairs
        save folder       have Excel save the .xlsx files of a folder in both older formats, and those as .xlsx again (--redo)
        controls folder   have Excel make a workbook with every control of a form there
        damage folder [rounds]   open the .xls files of a folder cut short and with bytes changed
        """;

    public int Run(List<string> words, List<string> options)
    {
        if (words is ["truth", .. var filters])
            return OperatingSystem.IsWindows() ? OlderTruth.Run(filters, options.Contains("--redo")) : 1;
        if (words is ["reopen", var folder])
            return OperatingSystem.IsWindows() ? OlderTruth.Reopen(folder, options.Contains("--redo")) : 1;
        if (words is ["opened", var converted])
            return OperatingSystem.IsWindows() ? OlderTruth.Opened(converted) : 1;
        if (words is ["save", var books])
            return OperatingSystem.IsWindows() ? OlderTruth.SaveAll(books, options.Contains("--redo")) : 1;
        if (words is ["controls", var controls])
            return OperatingSystem.IsWindows() ? OlderControls.Make(controls) : 1;
        if (words is ["damage", var damaged, .. var rounds])
            return OlderDamage.Run(damaged, rounds.Count > 0 ? int.Parse(rounds[0]) : 20);
        if (words is ["convert", var old, var made, .. var password])
        {
            File.WriteAllBytes(made, FreeSlate.Xlsx.Xls.XlsxParts.Write(FreeSlate.Xlsx.Xls.XlsFile.Read(File.ReadAllBytes(old), password.FirstOrDefault())));
            return 0;
        }
        var (verbose, wide) = (options.Contains("--verbose"), options.Contains("--wide"));
        return words is ["sheets", .. var sheets] ? OlderSheets.Run(sheets, verbose) : Workbooks(words, verbose, wide);
    }

    static bool Wanted(List<string> filters, string name) => filters.Count == 0 || filters.Any(f => name.Contains(f, StringComparison.OrdinalIgnoreCase));

    static int Workbooks(List<string> filters, bool verbose, bool wide) => XlsCheck.Run("older", Files(filters), verbose, wide);

    /// <summary>The chosen workbooks Excel saved for Excel 5.0 and 95 and as packages again.</summary>
    internal static List<(string Name, string Xls, string? Xlsx)> Files(List<string> filters)
    {
        var work = new List<(string, string, string?)>();
        foreach (var name in XlsChoice.Chosen().Where(n => Wanted(filters, n)))
        {
            var (xls, xlsx) = (OlderTruth.SavedOf(name), OlderTruth.ResavedOf(name));
            if (File.Exists(xls) && File.Exists(xlsx))
                work.Add((name, xls, xlsx));
        }
        return work;
    }
}
