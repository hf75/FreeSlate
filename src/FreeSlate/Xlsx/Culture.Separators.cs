namespace FreeSlate.Xlsx;

public sealed partial class Culture
{
    static readonly Dictionary<(Culture, char, char), Culture> separated = [];

    /// <summary>
    /// The same culture with other separators for numbers: what a user has who wrote his own into Excel's options in place of the system's. All else, dates and lists and words, stays. Where the
    /// list separator would be the same as the decimal separator, a semicolon stands for it, as in a region that has it so.
    /// </summary>
    /// <param name="decimalSeparator">What separates a number's whole part from its fraction.</param>
    /// <param name="groupSeparator">What groups the digits by thousands.</param>
    /// <exception cref="ArgumentException">A digit or a sign of numbers is no separator, nor do both work as one.</exception>
    public Culture WithSeparators(char decimalSeparator, char groupSeparator)
    {
        if (decimalSeparator == groupSeparator || IsPartOfNumber(decimalSeparator) || IsPartOfNumber(groupSeparator))
            throw new ArgumentException("The separators of numbers are two different characters, neither digits nor signs.");
        if (decimalSeparator == DecimalSeparator && groupSeparator == GroupSeparator)
            return this;
        lock (separated)
        {
            if (!separated.TryGetValue((this, decimalSeparator, groupSeparator), out var culture))
            {
                separated[(this, decimalSeparator, groupSeparator)] = culture = new Culture(Name, RegionName, Language, decimalSeparator, groupSeparator,
                    ListSeparator == decimalSeparator ? ';' : ListSeparator, CurrencySymbol, DayFirst, Months, ShortMonths) { Region = Region, ParameterNames = ParameterNames };
            }
            return culture;
        }

        static bool IsPartOfNumber(char c) => char.IsAsciiLetterOrDigit(c) || c is '+' or '-' or '%' or '(' or ')' || char.IsControl(c);
    }
}
