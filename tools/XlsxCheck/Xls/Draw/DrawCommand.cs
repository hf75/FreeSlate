namespace XlsxCheck.Xls.Draw;

/// <summary>The checks of what .xls files say of drawings, notes, controls and charts.</summary>
sealed class DrawCommand : ICheckCommand
{
    public string Name => "xlsdraw";

    public string Help => "xlsdraw truth [names]: Excel saves the workbooks with drawings as .xls and opens those again (artifacts/xlsdraw); --redo again; "
        + "probes [names]: Excel makes workbooks with every kind of control; make [names]: writes them as .xls; ask [names]: Excel opens those and saves them as .xlsx, --rest only what an earlier run left; asked [names]: that against what Excel makes of its own .xls, --kind=what, --most=N; "
        + "back [names]: writes them as .xls and reads those again, both with the engine, --windows also draws both, --keep keeps the pictures, --most=N; "
        + "shoot [names]: pictures of Excel's window with those .xls and with its own, --print also of what it prints";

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
            case "probes" when OperatingSystem.IsWindows():
                return DrawProbes.Run([.. words.Skip(1)]);
            case "ask" when OperatingSystem.IsWindows():
                return DrawTruth.Ask([.. words.Skip(1)], options.Contains("--rest"));
            // Files made for one question: Excel opens each .xls of artifacts/xlsdraw/try and saves it as .xlsx beside it.
            case "try" when OperatingSystem.IsWindows():
                return DrawTruth.Convert([.. Directory.GetFiles(Path.Combine(DrawTruth.Folder, "try"), "*.xls").Where(f => words.Count == 1 || words.Skip(1).Any(w => f.Contains(w, StringComparison.OrdinalIgnoreCase))).Select(f => (f, f))], redo: true);
            case "shoot" when OperatingSystem.IsWindows():
                return DrawPictures.Run([.. words.Skip(1)], options.Contains("--print"));
            case "back":
                return DrawBack.Run([.. words.Skip(1)], options);
            case "asked":
                return DrawCompare.Run([.. words.Skip(1)], options);
            default:
                Console.Error.WriteLine(Help);
                return 2;
        }
    }
}
