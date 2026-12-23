namespace FreeSlate.Xlsx;

public sealed partial class Culture
{
    /// <summary>One text for all that are the same where texts are compared (see <see cref="Same"/>), for keeping them by it in a table.</summary>
    internal static string Alike(string text) => Casing.Folded(Spelled(text));

    /// <summary>A text with the letters that stand for two written out and accents joined to their letters; the case stays.</summary>
    internal static string Spelled(string text) => Composed(Written(text));
}
