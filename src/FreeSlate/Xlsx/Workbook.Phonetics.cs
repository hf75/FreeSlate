namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>
    /// Whether windows and pages show the phonetic guides of the cells marked for it (<see cref="Xlsx.Worksheet.ShowPhonetic(Xlsx.RangeRef, bool)"/>),
    /// with rows high enough for them. Excel does where Japanese, Chinese or Korean is among the languages it edits in,
    /// and else shows none; so it is false until a program says otherwise. How they stand follows ECMA-376 (Part 1, 18.4.3
    /// and 18.18.56); the Excel this engine was measured with shows none to compare with.
    /// </summary>
    public bool DrawsPhonetics { get; set; }
}
