namespace FreeSlate.Xlsx.Slicers;

/// <summary>What Excel writes on slicers: in German as measured, in all other languages in English, whose words are not measured.</summary>
readonly record struct SlicerWords(string OutOfDate, string Refresh)
{
    public static SlicerWords For(Culture culture) => culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? new("Veraltet", "AKTUALISIEREN") : new("Out of date", "Refresh");
}
