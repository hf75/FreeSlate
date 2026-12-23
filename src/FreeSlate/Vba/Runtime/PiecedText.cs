namespace FreeSlate.Vba;

/// <summary>
/// A long text of which the statement Mid changed a part: programs that have much to join make room first and write into it. It stands in pieces, and the texts before and after a change
/// share those that are the same, so that a change takes as long as the piece it is in, not as the whole text. The text's string is made when something reads all of it.
/// </summary>
sealed class PiecedText
{
    /// <summary>Shorter texts are copied, which is as quick.</summary>
    const int Least = 8192;

    /// <summary>How many characters a piece has, the last one aside.</summary>
    const int Size = 2048;

    readonly char[][] pieces;
    string? read;

    PiecedText(char[][] pieces, int length) => (this.pieces, Length) = (pieces, length);

    public int Length { get; }

    public string Characters => read ??= Part(0, Length);

    /// <summary>Some characters of it.</summary>
    public string Part(int from, int count) => string.Create(count, (pieces, from), static (to, all) =>
    {
        for (var at = all.from; to.Length > 0;)
        {
            var piece = all.pieces[at / Size].AsSpan(at % Size);
            piece = piece[..Math.Min(piece.Length, to.Length)];
            piece.CopyTo(to);
            to = to[piece.Length..];
            at += piece.Length;
        }
    });

    /// <summary>A text with other characters from a place on, as many as are given; its length stays.</summary>
    public static object Change(object? text, int from, ReadOnlySpan<char> put)
    {
        var length = OddText.Length(text);
        if (length < Least)
        {
            var there = OddText.Of(text).AsSpan();
            return string.Concat(there[..from], put, there[(from + put.Length)..]);
        }
        var pieces = text is PiecedText known ? [.. known.pieces] : Cut(OddText.Of(text));
        for (var at = from; put.Length > 0;)
        {
            char[] piece = [.. pieces[at / Size]];
            var count = Math.Min(piece.Length - at % Size, put.Length);
            put[..count].CopyTo(piece.AsSpan(at % Size));
            pieces[at / Size] = piece;
            put = put[count..];
            at += count;
        }
        return new PiecedText(pieces, length);
    }

    static char[][] Cut(string text)
    {
        var pieces = new char[(text.Length + Size - 1) / Size][];
        for (var i = 0; i < pieces.Length; i++)
            pieces[i] = text.AsSpan(i * Size, Math.Min(Size, text.Length - i * Size)).ToArray();
        return pieces;
    }
}
