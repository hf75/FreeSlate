using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

// What programs give cells, as Excel takes it from macros: a text for what it says in English (United States), whatever the language of the workbook, or as
// its user would type it; dates and amounts of money with a format of theirs. All of it measured from Excel 16 in German, whose macros write English.
public sealed partial class Worksheet
{
    /// <summary>The longest text a cell holds: Excel cuts what a program gives beyond it (measured).</summary>
    const int LongestText = 32767;

    /// <summary>How a text or a formula a program gives a cell is meant.</summary>
    /// <param name="Culture">The language it is written in: English as a rule, the workbook's for what is written as a user would type it.</param>
    /// <param name="Style">How its formulas name cells.</param>
    /// <param name="Dynamic">Whether a formula is one of today, whose several values spill; else it takes one value where it stands, as those of old did.</param>
    internal readonly record struct Given(Culture Culture, ReferenceStyle Style, bool Dynamic);

    /// <summary>
    /// Gives a cell a text as a program does: a formula, a number with the format its notation brings, a logical value, an error value or text. A cell of the
    /// text format takes everything as text, the empty text too.
    /// </summary>
    internal void Give(int row, int column, string text, in Given given)
    {
        if (text.Length > LongestText)
            text = text[..LongestText];
        if (text.StartsWith('\''))
        {
            Quote(row, column, text[1..]);
            return;
        }
        var kind = KindAt(row, column);
        if (kind == FormatKind.Text)
        {
            SetValue(row, column, CellValue.From(text));
            return;
        }
        if (text.Length == 0)
        {
            SetValue(row, column, CellValue.Empty);
            return;
        }
        text = Assigned(text, given.Culture);
        if (IsGivenFormula(text))
        {
            GiveFormula(row, column, ReadGiven(text, row, column, given), given.Dynamic);
            return;
        }
        var dates = kind == FormatKind.General || Style(row, column).NumberFormat(Workbook.Culture).IsDateTime;
        var value = ReadGiven(text, given.Culture, dates, out var shape);
        SetValue(row, column, value);
        if (given.Culture.EntryFormat(shape) is { } code)
            Bring(row, column, kind, Brought(shape), code, given.Culture);
    }

    /// <summary>
    /// A text entered on a macro sheet that gives a name a value, without an equals sign before it: width=5. Excel shows it that way (measured); here it becomes =SET.NAME("width",5),
    /// which does the same. The text itself where it is no such thing.
    /// </summary>
    string Assigned(string text, Culture culture)
    {
        if (Kind != SheetKind.Macro || text.IndexOf('=') is not (> 0 and var sign) || sign == text.Length - 1 || !Xlsx.Formulas.MacroSheetText.Name(text.AsSpan(0, sign).TrimEnd()))
            return text;
        return $"={Languages.MacroNames.ShownName("SET.NAME", culture)}(\"{text[..sign].TrimEnd()}\"{culture.ListSeparator}{text[(sign + 1)..]})";
    }

    /// <summary>Whether a text a program gives is a formula: an equals sign begins it, and something follows (measured: "=" alone and " =1" are texts).</summary>
    internal static bool IsGivenFormula(string text) => text.Length > 1 && text[0] == '=';

    /// <summary>
    /// Gives a cell a day or a time as a program does: with the format of a date, of a date and a time, or of a time alone, where the cell has the general
    /// format or a built-in one for another kind of number; as the text of it in a cell of the text format.
    /// </summary>
    internal void GiveDate(int row, int column, double days)
    {
        var kind = KindAt(row, column);
        var (time, date) = (days % 1 != 0 || days < 1, days >= 1);
        if (kind == FormatKind.Text)
        {
            var code = date ? time ? "m/d/yyyy  h:mm:ss AM/PM" : "m/d/yyyy" : "h:mm:ss AM/PM";
            SetValue(row, column, NumberFormat.Parse(code).Format(days, Culture.EnUS).Text);
            return;
        }
        SetValue(row, column, days);
        Bring(row, column, kind, date ? FormatKind.Date : FormatKind.Time, date ? time ? "m/d/yyyy h:mm" : "m/d/yyyy" : "h:mm:ss AM/PM", Culture.EnUS);
    }

    /// <summary>Gives a cell an amount of money as a program does: with two places, and with the format of money as <see cref="GiveDate"/> says.</summary>
    internal void GiveMoney(int row, int column, decimal amount)
    {
        const string money = "$#,##0.00_);($#,##0.00)";
        amount = Math.Round(amount, 2, MidpointRounding.AwayFromZero);
        var kind = KindAt(row, column);
        SetValue(row, column, kind == FormatKind.Text ? NumberFormat.Parse(money).Format((double)amount, Culture.EnUS).Text : (double)amount);
        Bring(row, column, kind, FormatKind.Currency, money, Culture.EnUS);
    }

    /// <summary>Gives a cell the format its new content brings, where it has the general one, the text format, or a built-in one for another kind of number.</summary>
    void Bring(int row, int column, FormatKind kind, FormatKind brought, string code, Culture culture)
    {
        if (kind is FormatKind.General or FormatKind.Text || kind >= FormatKind.Currency && brought >= FormatKind.Currency && brought != kind)
            PutNumberFormat(row, column, ReferenceEquals(culture, Workbook.Culture) ? code : NumberFormat.FiledAmerican(code, Workbook.Culture) ?? code);
    }

    /// <summary>
    /// A formula a program gives, in the notation of files as it stands in a cell: other cells take it from there by <see cref="GiveFormula"/>.
    /// </summary>
    /// <exception cref="FormatException">It is none.</exception>
    internal Formula ReadGiven(string text, int row, int column, in Given given)
    {
        var style = given.Style;
        try
        {
            return Read(style, given);
        }
        catch (FormatException) when (style == ReferenceStyle.A1 && ReadsByNumbers(text, row, column, given.Culture))
        {
            return Read(ReferenceStyle.R1C1, given);
        }

        Formula Read(ReferenceStyle style, in Given given)
        {
            // One of old has no at signs: it takes one value wherever it may.
            var dynamic = given.Dynamic;
            return new Formula(Typed(text, row, column, _ => dynamic, out _, given.Culture, false, style), row, column);
        }
    }

    /// <summary>Gives a cell a formula a program gave it or another cell, whose references move with it, and the format it brings.</summary>
    internal void GiveFormula(int row, int column, Formula formula, bool dynamic)
    {
        var kind = KindAt(row, column);
        var text = "=" + FormulaText.At(formula, row, column);
        if (kind == FormatKind.Text)
        {
            SetValue(row, column, CellValue.From(FormulaLocal(formula, row, column)));
            return;
        }
        if (dynamic && FormulaText.Parts(formula) is { } typed)
        {
            // As typed by a user: of the older kind where Excel shows the same formula for one.
            SetTyped(row, column, "=" + FormulaWriter.Show(typed, row, column, Culture.EnUS), ReferenceStyle.A1, Culture.EnUS);
        }
        else
            SetFormula(row, column, text);
        if (FormulaText.Parts(formula) is { } parts)
            TakeFormat(row, column, parts.Root, kind);
    }

    static string FormulaLocal(Formula formula, int row, int column) =>
        "=" + (FormulaText.Parts(formula) is { } parts ? FormulaWriter.Show(parts, row, column, Culture.EnUS) : FormulaText.At(formula, row, column));

    /// <summary>
    /// What a text is a program gives, no formula. The sign of the user's own currency may stand before or behind a number written in English and brings no
    /// format (measured: "€5" and "5.00€" are 5, "5,00 €" is a text).
    /// </summary>
    CellValue ReadGiven(string text, Culture culture, bool dates, out EntryShape shape)
    {
        var year = (Workbook.Clock?.Invoke() ?? DateTime.Now).Year;
        var value = culture.ReadEntry(text, Workbook.Date1904, year, dates, out shape);
        if (!value.IsText || ReferenceEquals(culture, Workbook.Culture) || shape != EntryShape.None || Workbook.Culture.CurrencySymbol is not { Length: > 0 } sign || !text.Contains(sign, StringComparison.Ordinal))
            return value;
        var rest = text.AsSpan().Trim(' ');
        rest = rest.StartsWith(sign, StringComparison.Ordinal) ? rest[sign.Length..] : rest.EndsWith(sign, StringComparison.Ordinal) ? rest[..^sign.Length] : default;
        if (rest.Trim(' ') is not { Length: > 0 } number || culture.ReadEntry(number.ToString(), Workbook.Date1904, year, true, out var plain) is not { IsNumber: true } amount || plain != EntryShape.None)
            return value;
        return amount;
    }

    /// <summary>What kind of format a cell has, looked up once for each code.</summary>
    FormatKind KindAt(int row, int column)
    {
        var code = Style(row, column).NumberFormatCode;
        if (code == "General")
            return FormatKind.General;
        kinds ??= [];
        if (!kinds.TryGetValue(code, out var kind))
            kinds[code] = kind = EntryKind(code, Workbook.Culture);
        return kind;
    }

    Dictionary<string, FormatKind>? kinds;
}
