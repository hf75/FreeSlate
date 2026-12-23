using System.Globalization;

namespace FreeSlate.Mashup;

/// <summary>Finds texts in texts, character by character or as a comparer has it.</summary>
sealed class TextSearch
{
    readonly CompareInfo? words;
    readonly CompareOptions options;
    readonly StringComparison plain;

    TextSearch(StringComparison plain) => this.plain = plain;

    TextSearch(CompareInfo words, CompareOptions options) => (this.words, this.options) = (words, options);

    static readonly TextSearch Exact = new(StringComparison.Ordinal), Loose = new(StringComparison.OrdinalIgnoreCase);

    /// <summary>The search a comparer stands for; exact where none is given.</summary>
    public static TextSearch Of(Call call, int parameter) => call[parameter] switch
    {
        MNull => Exact,
        LibraryFunction { Name: "Comparer.Ordinal" } => Exact,
        LibraryFunction { Name: "Comparer.OrdinalIgnoreCase" } => Loose,
        CultureComparer comparer => new TextSearch(comparer.Words, comparer.Options),
        var other => throw MException.Expression("Texts are searched only with the comparers of the library.", other),
    };

    public (int Start, int Length) First(string text, string part, int from)
    {
        if (words == null)
            return (text.IndexOf(part, from, plain), part.Length);
        var at = words.IndexOf(text.AsSpan(from), part, options, out var length);
        return (at < 0 ? -1 : at + from, length);
    }

    /// <summary>All places, one behind the other: none begins in another.</summary>
    public IEnumerable<int> All(string text, string part)
    {
        for (var from = 0; from <= text.Length;)
        {
            var (at, length) = First(text, part, from);
            if (at < 0)
                yield break;
            yield return at;
            from = at + Math.Max(length, 1);
        }
    }

    public bool Starts(string text, string part) => words?.IsPrefix(text, part, options) ?? text.StartsWith(part, plain);

    public bool Ends(string text, string part) => words?.IsSuffix(text, part, options) ?? text.EndsWith(part, plain);
}

/// <summary>A function that compares texts as a region orders words (<c>Comparer.FromCulture</c>).</summary>
sealed class CultureComparer(MFunctionType signature, CompareInfo words, CompareOptions options) : MFunction
{
    public CompareInfo Words => words;
    public CompareOptions Options => options;

    public override MFunctionType Signature => signature;

    public override MValue Invoke(params MValue[] arguments)
    {
        arguments = Checked(arguments);
        return arguments[0] is MText a && arguments[1] is MText b ? MNumber.Of(Math.Sign(words.Compare(a.Text, b.Text, options))) : MNumber.Of(Math.Sign(Order.Compare(arguments[0], arguments[1])));
    }
}
