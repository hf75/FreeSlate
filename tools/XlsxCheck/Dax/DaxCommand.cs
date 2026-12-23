using XlsxCheck.Excel;

namespace XlsxCheck.Dax;

/// <summary>The language DAX over the data model: questions in tests/corpus/xlsx/questions/dax.</summary>
public sealed class DaxCommand : ICheckCommand
{
    public string Name => "dax";

    public string Help => """
        dax [filter…]    put the questions of questions/dax to the engine and hold its results against Excel's answers next
                         to them; --list names what differs, --twice also calculates them one row and one cell at a time
        dax ask [filter…]  put those without an answer to Excel; --redo all of them
        dax mix [count] [seed]  calculate formulas put together by chance at once and one by one, which has to give the
                         same; with --write they are written as questions instead
        dax rename [filter…]  give all of a model other names, which may change no formula's result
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
        if (words.FirstOrDefault() == "mix")
        {
            var count = words.Count > 1 ? int.Parse(words[1], System.Globalization.CultureInfo.InvariantCulture) : 2000;
            var mix = new DaxMix(words.Count > 2 ? int.Parse(words[2], System.Globalization.CultureInfo.InvariantCulture) : 1);
            if (options.Contains("--write"))
            {
                Console.WriteLine("model star");
                foreach (var query in mix.Short(DaxBook.Read("star").Build()).Take(count))
                    Console.WriteLine("? " + query);
                return 0;
            }
            var (asked, errors, apart) = mix.Run(count, DaxBook.Read("star").Build(), Console.WriteLine);
            Console.WriteLine($"{asked} formulas put together by chance, {errors} of them errors; {apart} otherwise where each row and cell is calculated by itself, or a few cells at a time");
            return apart == 0 ? 0 : 2;
        }
        if (words.FirstOrDefault() == "rename")
            return DaxRename.Run(DaxQuestions.All(words.Skip(1).ToList()));
        return DaxCheck.Run(DaxQuestions.All(words), options.Contains("--list") || options.Contains("--verbose"), options.Contains("--twice"));
    }
}
