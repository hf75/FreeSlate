namespace XlsxCheck.Xls.Draw;

/// <summary>The checks of what .xls files say of drawings, notes, controls and charts.</summary>
sealed class DrawCommand : ICheckCommand
{
    public string Name => "xlsdraw";

    public string Help => "xlsdraw truth [names]: Excel saves the workbooks with drawings as .xls and opens those again (artifacts/xlsdraw); --redo again; "
        + "make [names]: writes them as .xls; ask [names]: Excel opens those and saves them as .xlsx; asked [names]: that against what Excel makes of its own .xls, --kind=what, --most=N";

    public int Run(List<string> words, List<string> options)
    {
        switch (words.FirstOrDefault())
        {
            case "books":
                foreach (var name in DrawTruth.Books([.. words.Skip(1)]))
                    Console.WriteLine(name);
                return 0;
            case "truth" when OperatingSystem.IsWindows():
                return DrawTruth.Run([.. words.Skip(1)], options.Contains("--redo"));
            case "make":
                return DrawTruth.Make([.. words.Skip(1)]).Failed;
            case "ask" when OperatingSystem.IsWindows():
                return DrawTruth.Ask([.. words.Skip(1)]);
            case "asked":
                return DrawCompare.Run([.. words.Skip(1)], options);
            default:
                Console.Error.WriteLine(Help);
                return 2;
        }
    }
}
