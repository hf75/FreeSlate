namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The list Excel keeps of number formats: first the 36 built-in ones in an order of their own, then those of the
/// workbook. Differential formats, in .xls files as in .xlsx ones, name a number format by its place there, not by the
/// number cells know it by (measured with a rule for each: the short date, 14 for cells, is 19; the percentage, 9, is 13).
/// </summary>
static class FormatPlaces
{
    /// <summary>The place of a workbook's first own format.</summary>
    public const int Own = 36;

    /// <summary>The numbers of the built-in formats by their places.</summary>
    static ReadOnlySpan<byte> Numbers =>
        [0, 1, 2, 3, 4, 37, 38, 39, 40, 5, 6, 7, 8, 9, 10, 11, 48, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 47, 49, 46, 42, 41, 44, 43];

    /// <summary>The number of the built-in format at a place; -1 where none is.</summary>
    public static int Number(int place) => (uint)place < Own ? Numbers[place] : -1;

    /// <summary>The place of a built-in format; -1 for a number that is none's.</summary>
    public static int Place(int number) => number is >= 0 and <= 255 ? Numbers.IndexOf((byte)number) : -1;
}
