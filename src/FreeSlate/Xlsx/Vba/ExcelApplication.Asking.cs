using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// What macros ask the user of Excel: values, files, a dialog. The host shows it. None of it could be measured, as Excel shows windows for it: the rules are those Microsoft documents.
public sealed partial class ExcelApplication
{
    /// <summary>
    /// Application.InputBox: a value of the kinds wanted, as the user would type it into a cell: a number, a text, a logical value, cells, an array; False where he cancels. What is of none of the kinds is asked again.
    /// </summary>
    internal async ValueTask<VbaValue> InputBoxAsync(VbaArguments a)
    {
        // Prompt, Title, Default, Left, Top, HelpFile, HelpContextID, Type
        var kinds = (ExcelAnswers)a.Whole(7, (int)ExcelAnswers.Text);
        if ((kinds & ~(ExcelAnswers.Number | ExcelAnswers.Text | ExcelAnswers.Logical | ExcelAnswers.Cells | ExcelAnswers.Error | ExcelAnswers.Array)) != 0)
            throw ExcelErrors.MethodFailed("InputBox", "Application");
        var first = a.Has(2) ? a[2].AsObject is RangeObject cells ? cells.Sheet.FormulaToLocal("=" + cells.Sheet.Address(cells.Area), default) : a[2].ToText() : "";
        var question = new ExcelQuestion(a[0].ToText(), a.Text(1, Culture.Language.Name == "de" ? "Eingabe" : "Input")!, first, kinds, a.Has(3) ? a[3].ToDouble() : null, a.Has(4) ? a[4].ToDouble() : null);
        while (true)
        {
            if (await Host.AskValue(question) is not { } typed)
                return false;
            if (Answer(typed, kinds) is { } value)
                return value;
            question = question with { Default = typed, Again = true };
        }
    }

    /// <summary>What a text the user typed is worth as one of the kinds; null where it is none of them.</summary>
    VbaValue? Answer(string typed, ExcelAnswers kinds)
    {
        var sheet = ActiveSheet is { HasCells: true } front ? front : active?.Sheets.FirstOrDefault(s => s.HasCells);
        if (kinds == ExcelAnswers.Formula)
            return FormulaOf(typed, sheet);
        if ((kinds & ExcelAnswers.Cells) != 0 && sheet != null && CellsTyped(typed, sheet) is { } cells)
            return cells;
        // A formula and an array are calculated; all else is what it would be in a cell.
        VbaValue value;
        if (typed.Length > 1 && typed[0] is '=' or '{' && sheet != null && EnglishOf(typed[0] == '=' ? typed : "=" + typed, sheet) is { } formula)
        {
            value = Evaluate(sheet, formula);
            if (value.AsObject is RangeObject range)
                value = range.GetDefault();
        }
        else
        {
            value = CellValues.Of(Culture.ReadEntry(typed, active?.Date1904 == true, Host.Now.Year, true, out _));
        }
        return value.Kind switch
        {
            VbaKind.Array when (kinds & ExcelAnswers.Array) != 0 => value,
            VbaKind.Double when (kinds & ExcelAnswers.Number) != 0 => value,
            VbaKind.Boolean when (kinds & ExcelAnswers.Logical) != 0 => value,
            VbaKind.Boolean when (kinds & ExcelAnswers.Number) != 0 => VbaValue.Double(value.ToBoolean() ? 1 : 0),
            VbaKind.Double when (kinds & ExcelAnswers.Logical) != 0 => value.ToDouble() != 0,
            VbaKind.Error when (kinds & ExcelAnswers.Error) != 0 => value,
            _ when (kinds & ExcelAnswers.Text) != 0 => typed,
            VbaKind.Empty when (kinds & ExcelAnswers.Number) != 0 => VbaValue.Double(0),
            _ => null,
        };
    }

    /// <summary>A formula the user typed, in English with the names of cells in letters: "=SUM(A1:A3)"; a text or a number becomes one.</summary>
    static VbaValue? FormulaOf(string typed, Worksheet? sheet)
    {
        if (typed.StartsWith('='))
            return sheet == null ? typed : EnglishOf(typed, sheet) is { } formula ? formula : null;
        return double.TryParse(typed, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out _) ? "=" + typed : "=\"" + typed.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"";
    }

    static string? EnglishOf(string typed, Worksheet sheet)
    {
        try
        {
            return sheet.FormulaFromLocal(typed, default);
        }
        catch (FormatException)
        {
            return null;
        }
    }

    RangeObject? CellsTyped(string typed, Worksheet sheet) => EnglishOf(typed.StartsWith('=') ? typed : "=" + typed, sheet) is { } text ? CellsOf(sheet, text[1..]) : null;

    // ---- Files

    /// <summary>GetOpenFilename: the whole path of a file the user chooses, an array of paths where he may choose several, False where he cancels. Nothing is opened.</summary>
    internal async ValueTask<VbaValue> OpenNameAsync(VbaArguments a)
    {
        // FileFilter, FilterIndex, Title, ButtonText, MultiSelect
        var filters = FiltersOf(a.Text(0), "GetOpenFilename");
        var several = a.Flag(4, false);
        var chosen = await Host.ChooseFiles(new ExcelFileQuestion(ExcelFileChoice.Open, a.Text(2, "")!, "", filters, Math.Clamp(a.Whole(1, 1), 1, filters.Count) - 1, several, a.Text(3, "")!));
        if (chosen is not { Count: > 0 })
            return false;
        return several ? CellValues.List([.. chosen.Select(c => VbaValue.Text(c))]) : chosen[0];
    }

    /// <summary>GetSaveAsFilename: the path the user chooses to save something under; False where he cancels. Nothing is saved.</summary>
    internal async ValueTask<VbaValue> SaveNameAsync(VbaArguments a)
    {
        // InitialFilename, FileFilter, FilterIndex, Title, ButtonText
        var filters = FiltersOf(a.Text(1), "GetSaveAsFilename");
        var first = a.Text(0) ?? (active is { } book ? NameOf(book) : "");
        var chosen = await Host.ChooseFiles(new ExcelFileQuestion(ExcelFileChoice.Save, a.Text(3, "")!, first, filters, Math.Clamp(a.Whole(2, 1), 1, filters.Count) - 1, false, a.Text(4, "")!));
        return chosen is [var path, ..] ? path : false;
    }

    /// <summary>The kinds of files a macro names: "Texts (*.txt),*.txt,Pictures,*.png;*.gif".</summary>
    static List<(string, string)> FiltersOf(string? text, string method)
    {
        if (text == null)
            return [("All Files (*.*)", "*.*")];
        var parts = text.Split(',');
        if (parts.Length % 2 != 0)
        {
            // Patterns alone are taken as their own names.
            return parts.Length == 1 && parts[0].Contains('*') ? [(parts[0].Trim(), parts[0].Trim())] : throw ExcelErrors.MethodFailed(method, "Application");
        }
        var filters = new List<(string, string)>();
        for (var i = 0; i < parts.Length; i += 2)
            filters.Add((parts[i].Trim(), parts[i + 1].Trim()));
        return filters;
    }

    /// <summary>FindFile: the user chooses workbooks, which are opened. False where he cancels.</summary>
    internal async ValueTask<VbaValue> FindFileAsync()
    {
        if (await Host.ChooseFiles(new ExcelFileQuestion(ExcelFileChoice.Open, "", "", [("Excel (*.xl*)", "*.xl*"), ("All Files (*.*)", "*.*")])) is not { Count: > 0 } chosen)
            return false;
        foreach (var path in chosen)
            await OpenAsync(path);
        return true;
    }
}
