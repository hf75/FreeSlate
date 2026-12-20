namespace FreeSlate.Xlsx.Calc;

/// <summary>
/// A workbook's calculation: what formulas are calculated with (the culture, the date system, the clock) and the
/// state of the calculation (which cells are to be calculated anew, which are being calculated).
/// </summary>
sealed partial class Calculator
{
    public Calculator(Workbook book)
    {
        Book = book;
        Now = DateTime.Now;
    }

    public readonly Workbook Book;

    public Culture Culture => Book.Culture;

    public bool Date1904 => Book.Date1904;

    /// <summary>The moment the calculation counts as now: NOW and TODAY give it, and a date written without a year is of its year.</summary>
    public DateTime Now;

    /// <summary>A text as the number it reads as ("1,5", "5 %", "1.5.2020", "12:30"), where it reads as one.</summary>
    public bool TryNumber(string text, out double number) => Culture.TryParseNumber(text, Date1904, Now.Year, out number);
}
