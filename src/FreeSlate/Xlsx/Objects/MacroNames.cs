using System.Globalization;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The macro an object calls as files name it and as a program sees it. Files say [0]!Go for a macro of the workbook
/// itself and [1]!Go for one of the first other workbook they name; a program sees Go and 'C:\Tools\Tools.xlsm'!Go, as
/// Excel's OnAction gives them. What Excel takes was measured with fifty texts, given to shapes, pictures, charts and
/// form controls. All of them take a name (Go, Module1.Go, _Go, Go?), one of another workbook, whose file stands before
/// the exclamation mark ('Other book.xlsm'!Go; Sheet1!Go too calls one of a file Sheet1), and a call with arguments
/// between apostrophes ('Go 1, 2'). A control takes nothing else; the others take any formula, whatever that may call
/// (with space, 1+1, A1, Go(1)). An equals sign before any of them is dropped. No object takes what is neither
/// (1x, Go 1, 2), nor a reference by numbers (R1C1).
/// </summary>
static class MacroNames
{
    /// <summary>A macro's name in a file as a program sees it.</summary>
    public static string Read(string? text, Workbook book)
    {
        if (string.IsNullOrEmpty(text) || text[0] != '[' || text.IndexOf("]!", StringComparison.Ordinal) is not (> 0 and var end) || !int.TryParse(text.AsSpan(1, end - 1), NumberStyles.None, CultureInfo.InvariantCulture, out var number))
            return text ?? "";
        var name = text[(end + 2)..];
        return number == 0 ? name : book.LinkedFile(text[1..end]) is { } file ? file + "!" + name : text;
    }

    /// <summary>A macro's name as a file has it, in the manner of the one it had before.</summary>
    /// <param name="control">Whether a form control or an embedded object calls it.</param>
    /// <exception cref="InvalidOperationException">What Excel takes for no macro.</exception>
    public static string Write(string name, string? had, Workbook book, bool control)
    {
        name = name.Trim();
        if (name.StartsWith('='))
            name = name[1..].TrimStart();
        if (name.Length == 0 || name.Length > 2 && name[0] == '\'' && name[^1] == '\'')
            return name;
        var mark = name[0] == '\'' ? name.IndexOf("'!", 1, StringComparison.Ordinal) + 1 : name.IndexOf('!');
        if (mark > 0 && FormulaParser.IsName(name[(mark + 1)..], book.Culture))
        {
            var file = name[0] == '\'' ? name[1..(mark - 1)].Replace("''", "'", StringComparison.Ordinal) : name[..mark];
            if (file.Length > 0 && file.AsSpan().IndexOfAny("[]!") < 0)
                return book.LinkedMacro(file, name[(mark + 1)..]);
        }
        else if (FormulaParser.IsName(name, book.Culture))
            // Where the workbook has macros its own are named so.
            return had?.StartsWith("[0]!", StringComparison.Ordinal) == true || string.IsNullOrEmpty(had) && book.HasProject ? "[0]!" + name : name;
        else if (!control && mark <= 0 && name.Length <= 255 && FormulaParser.TryParse(name, 0, 0) is { } parts && Mentions.Of(parts).Names.TrueForAll(n => FormulaParser.IsName(n, book.Culture)))
        {
            try
            {
                TypedRules.Check(parts.Root);
                return FormulaWriter.Write(parts, 0, 0);
            }
            catch (FormulaException)
            {
                // Something between two names that joins cells alone: Go 1, 2.
            }
        }
        throw new InvalidOperationException($"'{name}' is not the name of a macro.");
    }
}
