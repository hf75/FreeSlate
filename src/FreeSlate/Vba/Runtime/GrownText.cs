namespace FreeSlate.Vba;

/// <summary>
/// A text that grows piece by piece: "s = s &amp; x" in a loop. Its characters stand in a buffer with room behind them, which the longer texts made of it share, so that a loop takes as long as
/// what it joins, not each time as the whole text. What a buffer holds of a text never changes; the text's string is made when something reads it.
/// </summary>
sealed class GrownText
{
    /// <summary>Shorter texts are copied, which is as quick; longer ones than the second number no string can be.</summary>
    const int Least = 512, Most = 0x3FFFFFDF;

    readonly Buffer buffer;
    string? read;

    GrownText(Buffer buffer, int length) => (this.buffer, Length) = (buffer, length);

    public int Length { get; }

    public string Characters => read ??= new string(buffer.Characters, 0, Length);

    /// <summary>Some characters of it.</summary>
    public string Part(int from, int count) => new(buffer.Characters, from, count);

    /// <summary>Joins a piece to a text that is likely to grow further.</summary>
    public static object? Join(object? text, object? more)
    {
        if (text is OddText || more is OddText)
            return VbaOperators.Join(text, more);
        var piece = OddText.Of(more);
        var length = OddText.Length(text);
        var total = (long)length + piece.Length;
        if (total is < Least or > Most)
            return string.Concat(OddText.Of(text), piece);
        // The room behind a text belongs to the first that takes it: of "t = s: s = s & x: t = t & y" the second begins a buffer of its own.
        if (text is GrownText { buffer: var shared } && total <= shared.Characters.Length && Interlocked.CompareExchange(ref shared.Used, (int)total, length) == length)
        {
            piece.CopyTo(0, shared.Characters, length, piece.Length);
            return new GrownText(shared, (int)total);
        }
        var made = new Buffer((int)Math.Min(total * 2, Most)) { Used = (int)total };
        if (text is GrownText grown)
            grown.buffer.Characters.AsSpan(0, length).CopyTo(made.Characters);
        else
            OddText.Of(text).CopyTo(0, made.Characters, 0, length);
        piece.CopyTo(0, made.Characters, length, piece.Length);
        return new GrownText(made, (int)total);
    }

    sealed class Buffer(int size)
    {
        public readonly char[] Characters = new char[size];

        /// <summary>How many characters the longest text in it has.</summary>
        public int Used;
    }
}
