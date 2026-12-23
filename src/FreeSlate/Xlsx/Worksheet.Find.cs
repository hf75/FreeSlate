using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Rich;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>Where a text is looked for.</summary>
public enum FindIn
{
    /// <summary>What was entered: the formulas, and constants as the formula bar shows them ("Formulas" in Excel's dialog).</summary>
    Contents,
    /// <summary>What the cells show, in their number formats.</summary>
    Values,
    /// <summary>The texts of the cells' notes.</summary>
    Notes,
    /// <summary>What was written in the cells' threads of comments, replies too.</summary>
    Comments,
}

/// <summary>How a text is looked for in a sheet, as Excel's Find and Replace has it.</summary>
public sealed record FindOptions
{
    /// <summary>Where the text is looked for; replacing always works on what was entered.</summary>
    public FindIn In { get; init; }

    /// <summary>Whether the text must be all a cell has, not a part of it.</summary>
    public bool WholeCell { get; init; }

    /// <summary>Whether capital and small letters differ.</summary>
    public bool MatchCase { get; init; }

    /// <summary>Whether the cells are gone through column by column instead of row by row.</summary>
    public bool ByColumns { get; init; }

    /// <summary>Whether the cells are gone through from the end.</summary>
    public bool Backwards { get; init; }

    /// <summary>The cells looked at; the whole sheet where null.</summary>
    public RangeRef? Range { get; init; }

    /// <summary>What the format of a cell must satisfy too; with an empty text, every cell whose format does is found.</summary>
    public Func<CellFormat, bool>? Format { get; init; }

    /// <summary>
    /// The language and the notation the texts are in, those looked for, those the cells are taken to have and those they are given: the workbook's where null.
    /// Excel's macros find and replace in English whatever the language of the workbook (measured: 0.5 and TRUE, not 0,5 and WAHR).
    /// </summary>
    public Culture? Culture { get; init; }
}

// Finding and replacing texts, and what the formula bar shows of a cell (measured from Excel 16:
// tests/corpus/xlsx/questions/replace).
public sealed partial class Worksheet
{
    /// <summary>
    /// What Excel's formula bar shows of a cell and a user edits, in the workbook's language: the formula, its cells
    /// named as the workbook shows them (<see cref="Workbook.ReferenceStyle"/>); a number
    /// with all its digits, a percentage as one, a date or time in the system's form with the time to the second; a
    /// logical value or an error value by its name; a text, with the apostrophe in front where one keeps it a text.
    /// <see cref="Enter(int, int, string)"/> takes it back.
    /// </summary>
    public string EntryText(int row, int column)
    {
        Check(row, column);
        Load();
        var text = FormulaLocal(row, column) ?? Entered(row, column) ?? "";
        return !HasFormula(row, column) && this[row, column].IsText && Style(row, column).QuotePrefix ? "'" + text : text;
    }

    /// <inheritdoc cref="EntryText(int, int)"/>
    public string EntryText(string cell)
    {
        var place = CellRef.Parse(cell);
        return EntryText(place.Row, place.Column);
    }

    /// <summary>What was entered in a cell, without the apostrophe before a text; null for a cell with nothing, or only what an array's formula puts there.</summary>
    internal string? Entered(int row, int column, Culture? notation = null)
    {
        var culture = notation ?? Workbook.Culture;
        if (Shown(row, column, culture, braces: false, signs: notation == null) is { } formula)
            return formula;
        var value = this[row, column];
        if (value.IsEmpty || Filling(row, column) != null)
            return null;
        // An entity or a link by its text, a picture by its alternative text (measured from Range.Formula).
        if (value.Rich is { Kind: not (RichKind.FormattedNumber or RichKind.Annotated or RichKind.Error) } rich)
            return RichShown.Text(rich, culture, Workbook.Date1904);
        return value.Kind switch
        {
            ValueKind.Number => EntryNumber(value.Number, Style(row, column).NumberFormat(culture), culture, Workbook.Date1904),
            ValueKind.Logical => culture.Logical(value.Logical),
            ValueKind.Error => culture.ErrorText(value.Error),
            _ => value.Text,
        };
    }

    /// <summary>
    /// A number as the formula bar shows it in a cell's format: with up to 15 digits and as many places as 21 characters
    /// hold, else with an exponent; as a percentage where the format is one; in the format of a date or a time the
    /// system's short date and its time with seconds, the date where there is one or the format shows one, the time
    /// where there is one or the format does. The time is rounded to a second, the date stays (measured).
    /// </summary>
    internal static string EntryNumber(double value, NumberFormat format, Culture culture, bool date1904)
    {
        const int Room = 21;
        if (format.SystemSection is { } section && value >= 0 && value < (date1904 ? 2957004 : 2958466))
        {
            var day = Math.Floor(value);
            var shows = section.SystemDate ? (Date: true, Time: false) : section.SystemTime ? (Date: false, Time: true)
                : (Date: section.Tokens.Any(t => t.Kind is TokenKind.Year or TokenKind.Month or TokenKind.Day or TokenKind.Era or TokenKind.EraYear or TokenKind.Buddhist),
                    Time: section.Tokens.Any(t => t.Kind is TokenKind.Hour or TokenKind.Minute or TokenKind.Second or TokenKind.ElapsedHours or TokenKind.ElapsedMinutes or TokenKind.ElapsedSeconds));
            var date = day > 0 || shows.Date || !shows.Time ? NumberFormat.BuiltIn(14, culture).Format(CellValue.From(day), culture, date1904).Text : null;
            if (value == day && !shows.Time)
                return date!;
            var seconds = Math.Round((value - day) * 86400, MidpointRounding.AwayFromZero) % 86400;
            var time = NumberFormat.Parse(culture.Words.LongTime).Format(CellValue.From(seconds / 86400), culture).Text;
            return date == null ? time : date + "  " + time;
        }
        var chosen = format.NumberSections is { Length: > 0 } sections ? sections[value < 0 && sections.Length > 1 ? 1 : 0] : null;
        return chosen?.Percents > 0 ? culture.General(double.Parse((value * 100).ToString("E14", System.Globalization.CultureInfo.InvariantCulture), System.Globalization.CultureInfo.InvariantCulture), Room) + "%"
            : culture.General(value, Room);
    }

    /// <summary>
    /// Finds the next cell with a text, as Excel's Find does it: behind the cell <paramref name="after"/> (or from the
    /// first cell on), and at the end from the beginning on again. In the text ? stands for any character, * for any
    /// characters and ~ before one of them for the character itself. An empty text finds cells with nothing among those
    /// in use. Capital and small letters are alike unless the options say otherwise.
    /// <para>
    /// What was entered is found in hidden rows too, but not in those a filter hides; what the cells show is found in
    /// none of them.
    /// </para>
    /// </summary>
    /// <returns>The cell; null where there is none.</returns>
    public CellRef? Find(string text, CellRef? after = null, FindOptions? options = null) => new Finder(this, text, options ?? new()).Next(after);

    /// <summary>Finds all cells with a text (see <see cref="Find"/>), in the order the options name.</summary>
    public IReadOnlyList<CellRef> FindAll(string text, FindOptions? options = null) => new Finder(this, text, options ?? new()).All();

    /// <summary>
    /// Replaces a text in what was entered in the cells, as Excel's Replace All does it: every place in a cell, the
    /// wildcards of <see cref="Find"/> taking as few characters as they can, but all that are left at the end of the
    /// text looked for. The cell takes the new text as if it was typed: "x5 %" without its x is the number 0.05, a
    /// formula is entered anew, that of an array for all its cells; a text with an apostrophe stays a text. A cell that
    /// would get a formula Excel does not take stays as it is. An empty text looked for fills the cells with nothing
    /// among those in use.
    /// </summary>
    /// <returns>How many cells were changed.</returns>
    /// <exception cref="InvalidOperationException">The sheet is protected and one of the cells locked.</exception>
    public int Replace(string text, string replacement, FindOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(replacement);
        return new Finder(this, text, (options ?? new()) with { In = FindIn.Contents, ByColumns = false, Backwards = false }).Replace(replacement);
    }
}
