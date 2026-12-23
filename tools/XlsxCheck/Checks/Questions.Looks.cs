using System.Text.RegularExpressions;

namespace XlsxCheck.Checks;

// The lines of questions files that give cells a look and ask for the one they show (see
// tests/corpus/xlsx/questions/README.md): "make condition A1:A9 duplicate fill=#FFFF00" does a line of the scripts of
// questions/make on the sheet, "?looks A1:A9" asks how the cells of a range are shown.
public sealed partial class Questions
{
    [GeneratedRegex(@"^\?looks\s+(\S+)$")]
    private static partial Regex LooksLine();

    /// <summary>Reads a line that gives a look, or asks for one: true where it is one, with the step filled in.</summary>
    static bool Looking(string line, Step step, int number)
    {
        if (Keyword(line, "make") is { } made)
        {
            (step.Kind, step.Text) = (StepKind.Make, made);
            if (Make.MakeLine.Parse(made, number).Op.Length == 0)
                throw new FormatException($"Line {number}: 'make' needs a line of a script.");
            return true;
        }
        if (line[0] != '?' || LooksLine().Match(line) is not { Success: true } looks)
            return false;
        (step.Kind, step.Mode, step.Target) = (StepKind.Question, QuestionMode.Looks, looks.Groups[1].Value);
        if (!CellOrRange().IsMatch(step.Target))
            throw new FormatException($"Line {number}: '{step.Target}' is no range.");
        return true;
    }
}
