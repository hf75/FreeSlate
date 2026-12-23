namespace XlsxCheck.Cube;

/// <summary>Cube functions, MDX and pivot tables over the data model: questions in tests/corpus/xlsx/questions/cube.</summary>
public sealed class CubeCommand : ICheckCommand
{
    public string Name => "cube";

    public string Help => """
        cube [names…] [--list]      the engine's answers to questions about cubes against Excel's
        cube ask [names…] [--redo]  puts questions that have no answer yet to Excel
        cube sheets [--list]  what columns of sheets become in the model, against Excel's answers; cube sheets ask asks Excel
        cube model name  the workbook with a model of questions/cube/models, for a look at it
        """;

    public int Run(List<string> words, List<string> options)
    {
        if (words.ToArray() is ["model", var name, .. var steps])
            Console.WriteLine(CubeBook.Read(name).Workbook(steps.Length == 0 ? null : steps));
        else if (words is ["ask", ..] && OperatingSystem.IsWindows())
            return CubeExcel.Ask(CubeQuestions.All(words[1..]), options.Contains("--redo"));
        else if (words is ["sheets"])
            return CubeSheets.Run(options.Contains("--list"));
        else if (words is ["sheets", "ask"] && OperatingSystem.IsWindows())
            return CubeSheets.Ask();
        else
            return CubeCheck.Run(CubeQuestions.All(words), options.Contains("--list"));
        return 0;
    }
}
