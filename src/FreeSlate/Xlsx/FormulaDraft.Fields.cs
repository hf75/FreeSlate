using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

// The fields of rich values in a formula being typed: =A1.Population, =A1.Mayor.[First name].
public sealed partial class FormulaDraft
{
    /// <summary>The most values whose fields are offered together.</summary>
    const int MostValues = 1000;

    /// <summary>Whether a dot after a cell begins a field rather than going on with a name (A1.x where a name is that).</summary>
    bool Fielded(int dot)
    {
        var start = dot;
        while (start > 0 && (char.IsLetterOrDigit(Text[start - 1]) || Text[start - 1] is '_' or '.'))
            start--;
        var end = dot + 1;
        while (end < Text.Length && (char.IsLetterOrDigit(Text[end]) || Text[end] is '_' or '.' or '\\' or '?'))
            end++;
        return (end >= Text.Length || Text[end] is not ('!' or '(')) && sheet.Workbook.Names.Find(Text[start..end], sheet) == null;
    }

    /// <summary>
    /// Reads a field behind a value: its dot and its name, in brackets or as letters and digits; what is not finished, too.
    /// </summary>
    bool Field(int start, out int at)
    {
        at = start;
        if (tokens[^1] is var last && !(last.Kind is FormulaTokenKind.Reference or FormulaTokenKind.Table or FormulaTokenKind.Field or FormulaTokenKind.Text or FormulaTokenKind.Error
                || last.Kind == FormulaTokenKind.Close || last.Kind == FormulaTokenKind.Operator && Text[last.Start] == '#'))
            return false;
        at++;
        if (at < Text.Length && Text[at] == '[')
        {
            for (at++; at < Text.Length && Text[at] != ']'; at++)
            {
                if (Text[at] == '\'')
                    at++;
            }
            at = Math.Min(at + 1, Text.Length);
            return true;
        }
        while (at < Text.Length && char.IsLetterOrDigit(Text[at]))
            at++;
        return true;
    }

    /// <summary>The fields of the values a field's dot stands behind, each once, as an application lists them.</summary>
    List<string> FieldsBefore(FormulaToken field)
    {
        var names = new List<string>();
        var first = tokens.IndexOf(field) - 1;
        // The value begins before its own fields, at a reference, or at the parenthesis a call opens with its function.
        while (first > 0 && (tokens[first].Kind == FormulaTokenKind.Field || tokens[first].Kind == FormulaTokenKind.Operator && Text[tokens[first].Start] == '#'))
            first--;
        if (first > 0 && tokens[first].Kind == FormulaTokenKind.Close)
        {
            if ((first = tokens[first].Partner) < 0)
                return names;
            if (tokens[first - 1].Kind == FormulaTokenKind.Function)
                first--;
        }
        if (first <= 0)
            return names;
        CellValue[,] values;
        try
        {
            values = sheet.Workbook.EvaluateArray(sheet.AsTyped(Text[tokens[first].Start..field.Start], row, column, byNumbers ? ReferenceStyle.R1C1 : ReferenceStyle.A1), sheet, row, column);
        }
        catch (Exception e) when (e is FormatException or NotSupportedException or InvalidOperationException)
        {
            return names;
        }
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var count = 0;
        foreach (var value in values)
        {
            if (value.Rich is not { } rich)
                continue;
            foreach (var one in rich.Fields)
            {
                if (one.InFormulas && one.InLists && seen.Add(one.Name))
                    names.Add(one.Name);
            }
            if (++count == MostValues)
                break;
        }
        return names;
    }
}
