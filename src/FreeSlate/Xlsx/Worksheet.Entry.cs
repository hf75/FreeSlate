using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

// Text typed into a cell as Excel takes it when the entry is confirmed: a formula, a number with the format its notation
// brings, a logical value, an error value or text (measured from Excel 16 in German, XlsxCheck entries).
public sealed partial class Worksheet
{
    /// <summary>
    /// Takes a text as a user types it into a cell of Excel in the workbook's language and confirms it. A formula
    /// ("=SUMME(A1:A3)") is taken as <see cref="SetFormulaLocal(int, int, string, ReferenceStyle?, Culture?)"/> takes it. A number may be written
    /// with separators of thousands, a percent sign, the currency, an exponent, as a fraction ("1 1/2"), a date or a
    /// time ("1.5.2026", "Mai 2026", "12:30"); the culture's logical values and the error values of old are those. An
    /// apostrophe in front keeps the rest a text, and the cell's format keeps the apostrophe's mark. A cell of the
    /// text format takes everything as text; an empty text empties the cell. Tables take what is typed right below or
    /// beside them, and a formula typed into a column of theirs is that of the whole column
    /// (<see cref="Workbook.ExtendTables"/>, <see cref="Workbook.FillTableFormulas"/>).
    /// <para>
    /// The way a number is written brings a number format, which the cell gets where its format is the general one,
    /// or one of Excel's built-in formats for another kind of number: "5 %" makes a date's cell one of percentages.
    /// Formats of the user's own and Excel's plain number formats stay, and a plain number changes no format.
    /// </para>
    /// </summary>
    /// <exception cref="FormatException">The text is a formula Excel does not take.</exception>
    /// <exception cref="InvalidOperationException">The sheet is protected and the cell locked.</exception>
    public void Enter(int row, int column, string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        if (!CanEdit(row, column))
            throw new InvalidOperationException(Refusals.Protected);
        EnterOnly(row, column, text);
        if (HasFormula(row, column))
            Workbook.Typed(this, row, column);
        else
            Widen(new RangeRef(row, column, row, column));
    }

    /// <summary>Takes a typed text and leaves the column as wide as it is.</summary>
    internal void EnterOnly(int row, int column, string text)
    {
        if (Workbook.Tables.Count == 0)
            Typed(row, column, text);
        else
            TableEditor.Type(this, row, column, text, () => Typed(row, column, text));
    }

    /// <summary>Takes a typed text by what the cell's format says of it.</summary>
    void Typed(int row, int column, string text)
    {
        if (text.StartsWith('\''))
            Quote(row, column, text[1..]);
        else if (EntryKind(Style(row, column), Workbook.Culture) == FormatKind.Text)
            SetValue(row, column, text.Length == 0 ? CellValue.Empty : CellValue.From(text));
        else
            Take(row, column, text);
    }

    /// <summary>Gives a cell a text an apostrophe keeps one: the mark stays with the cell's format, also for what is typed later without an apostrophe (measured).</summary>
    internal void Quote(int row, int column, string text)
    {
        SetValue(row, column, CellValue.From(text));
        ref var cell = ref Formatted(row, column);
        cell.Style = Workbook.Styles.EnsureCellFormat(cell.Style, Style(row, column).NumberFormatId, quotePrefix: true);
    }

    /// <summary>
    /// Takes a text for what it says, whatever the cell's format: also in a cell of the text format, as Excel enters
    /// what it makes by replacing and by splitting texts (measured: "1-2-3" is a date there, with a date's format).
    /// </summary>
    /// <param name="file">Whether the text is read from a file or a page: "€ 5" is [$€-2] #,##0 there (measured).</param>
    internal void Take(int row, int column, string text, bool file = false)
    {
        var culture = Workbook.Culture;
        var format = Style(row, column);
        var kind = EntryKind(format, culture);
        if (Editing.LotusEntry.Begins(text) && LotusEntry && TakeLotus(row, column, text))
            return;
        text = Assigned(text, culture);
        if (text.Length > 1 && text[0] == '=')
        {
            TakeFormat(row, column, text, SetTyped(row, column, text, Workbook.ReferenceStyle, culture));
            return;
        }
        if (text.Length == 0)
        {
            SetValue(row, column, CellValue.Empty);
            return;
        }
        // "1/2" is a date where the cell shows numbers as they are or as dates and times, a fraction elsewhere.
        var dates = kind is FormatKind.General or FormatKind.Text || format.NumberFormat(culture).IsDateTime;
        var year = (Workbook.Clock?.Invoke() ?? DateTime.Now).Year;
        var value = culture.ReadEntry(text, Workbook.Date1904, year, dates, out var shape, file);
        // Where formulas are typed as Lotus 1-2-3 had them, 1/2/2020 and 10:30 are no dates and times but texts, and so is +1,000 (measured).
        if ((text[0] == '+' || Brought(shape) is FormatKind.Date or FormatKind.Time) && LotusEntry)
            (value, shape) = (CellValue.From(text), EntryShape.None);
        SetValue(row, column, value);
        if (culture.EntryFormat(shape) is not { } code)
            return;
        var brought = Brought(shape);
        if (kind is FormatKind.General or FormatKind.Text || kind >= FormatKind.Currency && brought >= FormatKind.Currency && brought != kind)
            PutNumberFormat(row, column, code);
    }

    /// <summary>What a cell would hold if it took a text for what it says there; a text that is no formula.</summary>
    internal CellValue Taken(int row, int column, string text)
    {
        var (culture, format) = (Workbook.Culture, Style(row, column));
        var dates = EntryKind(format, culture) is FormatKind.General or FormatKind.Text || format.NumberFormat(culture).IsDateTime;
        return text.Length == 0 ? CellValue.Empty : culture.ReadEntry(text, Workbook.Date1904, (Workbook.Clock?.Invoke() ?? DateTime.Now).Year, dates, out _);
    }

    /// <summary>Takes a formula typed as Lotus 1-2-3 had them (<see cref="LotusEntry"/>); false for a text that is none.</summary>
    /// <exception cref="FormatException">The text begins with an equals sign and is no formula.</exception>
    bool TakeLotus(int row, int column, string text)
    {
        if (Editing.LotusEntry.Read(this, row, column, text) is not { } formula)
            return text[0] == '=' ? throw new FormatException($"'{text}' is no formula Excel takes.") : false;
        // Cells are named by letters here, however the workbook shows them (not measured).
        ReferenceStyle style;
        try
        {
            style = SetTyped(row, column, formula, ReferenceStyle.A1, Workbook.Culture);
        }
        catch (FormatException) when (text[0] != '=')
        {
            return false;
        }
        TakeFormat(row, column, formula, style);
        return true;
    }

    /// <summary>
    /// Gives a cell the number format a formula typed into it brings along (<see cref="BroughtFormat"/>), where the
    /// cell's own is the general one or one of Excel's built-in formats for another kind of number (measured); and the
    /// look of a link where the formula makes one.
    /// </summary>
    void TakeFormat(int row, int column, string formula, ReferenceStyle style)
    {
        if (!WorkbookPython.IsTyped(formula))
            TakeFormat(row, column, TypedFormula.Read(formula, row, column, Workbook.Culture, true, style == ReferenceStyle.R1C1).Root, EntryKind(Style(row, column), Workbook.Culture));
    }

    /// <summary>The same for a formula that was read, and a cell whose kind of format is known.</summary>
    void TakeFormat(int row, int column, Node root, FormatKind kind)
    {
        var culture = Workbook.Culture;
        if (BroughtFormat.IsLink(root) && Workbook.Styles.EnsureNamedStyle("Hyperlink", culture) is { } link)
            Restyle(new RangeRef(row, column, row, column), index => Workbook.Styles.EnsureNamed(index, link));
        if (BroughtFormat.Of(this, row, column, root) is not { } code)
            return;
        if (kind is FormatKind.General || kind >= FormatKind.Currency && Brought(code, culture) is var brought && brought != FormatKind.Fixed && brought != kind)
            PutNumberFormat(row, column, code);
    }

    /// <inheritdoc cref="Enter(int, int, string)"/>
    public void Enter(string cell, string text)
    {
        var place = CellRef.Parse(cell);
        Enter(place.Row, place.Column, text);
    }

    /// <summary>What is being typed into a cell, read as far as it goes: what a formula bar needs to color a formula and to help with it.</summary>
    public FormulaDraft Draft(int row, int column, string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        Check(row, column);
        return new FormulaDraft(this, row, column, text);
    }

    /// <inheritdoc cref="Draft(int, int, string)"/>
    public FormulaDraft Draft(string cell, string text)
    {
        var place = CellRef.Parse(cell);
        return Draft(place.Row, place.Column, text);
    }

    /// <summary>
    /// Kinds of number formats as typing into a cell treats them. Those from Currency on are Excel's built-in formats
    /// of a kind, which a number typed in the way of another kind replaces.
    /// </summary>
    enum FormatKind
    {
        General,
        Text,
        /// <summary>A plain number format of Excel's (0, #,##0.00) or any of the user's own: what is typed changes it not.</summary>
        Fixed,
        Currency,
        Accounting,
        Percent,
        Scientific,
        Fraction,
        Date,
        Time,
    }

    /// <summary>
    /// What kind of format a cell has: by the built-in format it is, the culture's currency and accounting formats
    /// known by their codes, which its Excel writes as codes of their own (measured: German Excel writes the currency
    /// format "5 €" brings as #,##0\ "€";[Red]\-#,##0\ "€", which is the built-in format 6 there).
    /// </summary>
    static FormatKind EntryKind(CellFormat format, Culture culture) => EntryKind(format.NumberFormatCode, culture);

    static FormatKind EntryKind(string code, Culture culture)
    {
        var id = NumberFormat.BuiltInId(code);
        // The formats of money are Excel's with the sign of the culture, too; a date written as the culture writes it
        // (dd.mm.yyyy in German) is the user's own.
        if (id < 0 && culture.Words.BuiltInCode(NumberFormat.ToLocal(code, culture)) is { } american && NumberFormat.BuiltInId(american) is (>= 5 and <= 8 or >= 41 and <= 44) and var money)
            id = money;
        return id switch
        {
            0 => FormatKind.General,
            49 => FormatKind.Text,
            >= 5 and <= 8 => FormatKind.Currency,
            9 or 10 => FormatKind.Percent,
            11 or 48 => FormatKind.Scientific,
            12 or 13 => FormatKind.Fraction,
            >= 14 and <= 17 or 22 => FormatKind.Date,
            >= 18 and <= 21 or >= 45 and <= 47 => FormatKind.Time,
            >= 41 and <= 44 => FormatKind.Accounting,
            _ => FormatKind.Fixed,
        };
    }

    /// <summary>The kind of a format a formula brings, one of the user's own by what it shows; Fixed for one that replaces no format.</summary>
    static FormatKind Brought(string code, Culture culture)
    {
        if (EntryKind(code, culture) is not FormatKind.Fixed and var kind)
            return kind;
        var format = NumberFormat.Parse(code);
        return format.IsDateTime && format.NumberSections[0].ShowsDate ? BroughtFormat.IsDate(code) ? FormatKind.Date : FormatKind.Time
            : format.IsText ? FormatKind.Text
            : format.Has(TokenKind.Percent) ? FormatKind.Percent
            : format.Has(TokenKind.Exponent) ? FormatKind.Scientific
            : format.Has(TokenKind.Slash) ? FormatKind.Fraction
            : FormatKind.Fixed;
    }

    /// <summary>The kind of format a typed number brings; Fixed for one that replaces no format.</summary>
    static FormatKind Brought(EntryShape shape) => shape switch
    {
        EntryShape.Currency or EntryShape.CurrencyDecimals => FormatKind.Currency,
        EntryShape.Percent or EntryShape.PercentDecimals => FormatKind.Percent,
        EntryShape.Scientific => FormatKind.Scientific,
        EntryShape.Fraction or EntryShape.FractionWide => FormatKind.Fraction,
        EntryShape.Date or EntryShape.DayMonthYear or EntryShape.DayMonth or EntryShape.MonthYear or EntryShape.DateTime
            or EntryShape.SignedDate or EntryShape.SignedMonth or EntryShape.SignedDay or EntryShape.EraDate or EntryShape.EraSigned => FormatKind.Date,
        EntryShape.Time or EntryShape.TimeSeconds or EntryShape.TimeHalf or EntryShape.TimeHalfSeconds or EntryShape.Hours or EntryShape.Tenths
            or EntryShape.SignedTime or EntryShape.SignedTimeSeconds or EntryShape.SignedHalf or EntryShape.SignedHalfSeconds => FormatKind.Time,
        _ => FormatKind.Fixed,
    };
}
