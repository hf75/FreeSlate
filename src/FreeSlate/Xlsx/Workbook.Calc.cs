using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Calc;

namespace FreeSlate;

public sealed partial class Workbook
{
    Calculator? calculator;
    Culture culture = Culture.EnUS;

    /// <summary>The workbook's calculation.</summary>
    internal Calculator Calculator => calculator ??= new Calculator(this);

    /// <summary>
    /// The language and country the workbook is calculated for: how texts read as numbers and dates, what the logical
    /// values are called, the order of texts. Excel takes this from the user's settings; the engine calculates for
    /// English (United States) unless told otherwise.
    /// </summary>
    public Culture Culture
    {
        get => culture;
        set => culture = value ?? throw new ArgumentNullException(nameof(value));
    }
}
