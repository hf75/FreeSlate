using XlsxCheck.Excel;

namespace XlsxCheck.Dax;

/// <summary>The language DAX over the data model: questions in tests/corpus/xlsx/questions/dax.</summary>
public sealed class DaxCommand : ICheckCommand
{
    public string Name => "dax";

    public string Help => """
        dax [filter…]    put the questions of questions/dax to the engine and hold its results against Excel's answers next
                         to them; --list names what differs
        dax ask [filter…]  put those without an answer to Excel; --redo all of them
        """;

    public int Run(List<string> words, List<string> options)
    {
        if (words.FirstOrDefault() == "ask")
        {
            if (!OperatingSystem.IsWindows())
            {
                Console.Error.WriteLine("'dax ask' needs Excel and therefore Windows.");
                return 1;
            }
            return DaxExcel.Ask(DaxQuestions.All(words.Skip(1).ToList()), options.Contains("--redo"));
        }
        return DaxCheck.Run(DaxQuestions.All(words), options.Contains("--list") || options.Contains("--verbose"));
    }
}
