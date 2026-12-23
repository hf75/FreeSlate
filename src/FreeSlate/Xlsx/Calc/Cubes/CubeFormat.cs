using System.Collections.Concurrent;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Calc.Cubes;

/// <summary>
/// The format a cube gives a value, as a cell in General shows it. Excel knows a few of the words measures may have for formats, and takes other
/// texts for the code they are; those it cannot read say nothing (measured with 66 formats, tests/corpus/xlsx/questions/cube/07-looks.txt).
/// </summary>
/// <param name="Code">The code; null where it is one of Excel's own by number, or none.</param>
/// <param name="Id">The number in the list of formats a file means by fi; -1 for none.</param>
readonly record struct CubeFormat(string? Code, int Id)
{
    /// <summary>What says nothing: the cell shows the value as it is.</summary>
    public static readonly CubeFormat None = new(null, -1);

    /// <summary>
    /// The built-in formats (numFmtId) in the order in which files number them for cubes: that of Excel's own list of formats, with the scientific ones
    /// side by side and those for money and accounts among them (measured with a file that has every number from 0 to 59).
    /// </summary>
    static readonly int[] places = [0, 1, 2, 3, 4, 37, 38, 39, 40, 5, 6, 7, 8, 9, 10, 11, 48, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 47, 49, 46, 42, 41, 44, 43];

    /// <summary>The four from place 5 on, as a German Excel has them here.</summary>
    static readonly string[] listed = ["#,##0;-#,##0", "#,##0;[Red]-#,##0", "#,##0.00;-#,##0.00", "#,##0.00;[Red]-#,##0.00"];

    static readonly ConcurrentDictionary<string, CubeFormat> read = new(StringComparer.Ordinal);

    /// <summary>What a format a measure has comes to in a cell.</summary>
    public static CubeFormat Of(string format)
    {
        if (read.TryGetValue(format, out var known))
            return known;
        var made = format switch
        {
            "" or "Standard" => new CubeFormat(null, 0),
            "Percent" => new CubeFormat(null, 14),
            "Short Date" => new CubeFormat(null, 19),
            "Short Time" => new CubeFormat("hh:mm", -1),
            _ => IsCode(format) ? new CubeFormat(format, -1) : None,
        };
        // Files may say anything: no more is kept than measures have.
        if (read.Count < 4096)
            read[format] = made;
        return made;
    }

    static bool IsCode(string format) => format != "General" && HasOwnLetters(format) && NumberFormat.TryParse(format, out _);

    /// <summary>
    /// Whether the letters of a code are those codes have. Files may have others too, which are shown as they stand; of a cube Excel takes no such format:
    /// Fixed, Medium Date, pieces and hh:mm:ss tt show the value as General does, and so does a code with a color (measured).
    /// </summary>
    static bool HasOwnLetters(string format)
    {
        for (var i = 0; i < format.Length; i++)
        {
            switch (format[i])
            {
                case '[':
                    return false;
                case '"':
                    i = format.IndexOf('"', i + 1) is >= 0 and var end ? end : format.Length;
                    break;
                case '\\' or '_' or '*':
                    i++;
                    break;
                case 'A' or 'a' when format.AsSpan(i).StartsWith("AM/PM", StringComparison.OrdinalIgnoreCase):
                    i += 4;
                    break;
                case 'A' or 'a' when format.AsSpan(i).StartsWith("A/P", StringComparison.OrdinalIgnoreCase):
                    i += 2;
                    break;
                case var c when char.IsLetter(c) && !"dDmMyYhHsSeEgGbB".Contains(c):
                    return false;
            }
        }
        return true;
    }

    /// <summary>The number of the built-in format (numFmtId) it is; null for a code, and for one that says nothing.</summary>
    public int? BuiltIn => (uint)Id < (uint)places.Length ? places[Id] : null;

    /// <summary>The number format it is; null where it says nothing beside General.</summary>
    public NumberFormat? Shown(Culture culture)
    {
        if (Code != null)
            return NumberFormat.TryParse(Code, out var format) ? format : null;
        return Id switch
        {
            // Without the space the built-in formats keep free for a currency sign in cells (measured in German; other languages have theirs).
            >= 5 and <= 8 when culture.Name.StartsWith("de", StringComparison.Ordinal) => NumberFormat.Parse(listed[Id - 5]),
            > 0 when Id < places.Length => NumberFormat.BuiltIn(places[Id], culture),
            _ => null,
        };
    }
}
