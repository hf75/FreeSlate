using FreeSlate.Xlsx;

namespace FreeSlate.Vba;

sealed partial class VbaRegion
{
    /// <summary>
    /// The order of two texts: by their codes, or, with Option Compare Text, as the user's language orders them, letters in either case
    /// alike.
    /// </summary>
    public int Compare(string a, string b, bool text) => text ? culture.Compare(a, b) : string.CompareOrdinal(a, b);

    /// <summary>Whether two texts of one length are the same with Option Compare Text.</summary>
    public bool Same(ReadOnlySpan<char> a, ReadOnlySpan<char> b) => culture.SameStretch(a, b);

    /// <summary>A text in small letters (LCase), one for one.</summary>
    public string Lower(string text) => Casing.Lower(text);

    /// <summary>A text in capital letters (UCase): "ß" stays, for there is no single letter for it.</summary>
    public string Upper(string text) => Casing.Upper(text);
}
