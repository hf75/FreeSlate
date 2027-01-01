using System.Text;

namespace FreeSlate.Pdf;

// ISO 32000, 14.9.3 to 14.9.5. Preserve the two ends of a
// substitution when structure order differs from painting order.
enum TextKind { Plain, Actual, Alternate, Expansion }

readonly record struct MarkedText(string Value, TextKind First, TextKind Last)
{
    public IReadOnlyList<PdfTextLanguageRange>? Languages { get; init; }
    public MarkedText(string value, TextKind kind = TextKind.Plain) : this(value, kind, kind) { }
    public static bool Break(TextKind left, TextKind right) =>
        left == TextKind.Expansion || right == TextKind.Expansion ||
        left == TextKind.Alternate && right == TextKind.Alternate;
}

sealed class TextFlow
{
    const int TextLimit = 16_000_000;
    readonly StringBuilder buffer = new();
    readonly List<(int At,int Skip,TextKind Kind)> boundaries = [];
    readonly List<(int At,string? Language)> languages = [];
    TextKind last;

    public readonly record struct Mark(int At, int Count, TextKind Last, int Languages);
    public Mark Position => new(buffer.Length, boundaries.Count, last, languages.Count);
    public int Length => buffer.Length;
    public override string ToString() => buffer.ToString();

    public TextFlow Clone()
    {
        var result = new TextFlow { last = last };
        result.buffer.Append(buffer);
        result.boundaries.AddRange(boundaries);
        result.languages.AddRange(languages);
        return result;
    }

    void Language(int start,string? language)
    {
        if (string.Equals(languages.Count==0 ? null : languages[^1].Language,language,StringComparison.OrdinalIgnoreCase)) return;
        if (languages.Count > 65536) throw new InvalidDataException("Page language changes limit.");
        languages.Add((start,language));
    }

    // Chinese and Japanese have no spaces between words. Their characters are often spread over the line.
    internal static bool Unspaced(char c) => c is >= '\u2e80' and <= '\u9fff' or >= '\uf900' and <= '\ufaff' or >= '\uff00' and <= '\uffef' or
        >= '\ud840' and <= '\ud8bf';

    /// <summary>Whether a gap in front of these characters separates two words.</summary>
    public bool Joins(string value)
    {
        if (buffer.Length == 0 || value.Length == 0 || char.IsWhiteSpace(buffer[^1]) || char.IsWhiteSpace(value[0])) return false;
        char before = char.IsLowSurrogate(buffer[^1]) && buffer.Length > 1 ? buffer[^2] : buffer[^1];
        return !Unspaced(before) || !Unspaced(value[0]);
    }

    public void Add(string value, bool line = false, TextKind kind = TextKind.Plain, string? language = null, bool gap = false)
    {
        int start = buffer.Length;
        bool space = !line && start != 0 && value.Length != 0 && (gap || MarkedText.Break(last,kind)) &&
            !char.IsWhiteSpace(buffer[^1]) && !char.IsWhiteSpace(value[0]);
        int skip = line && start != 0 ? Environment.NewLine.Length : space ? 1 : 0;
        if (value.Length > TextLimit-start-skip || boundaries.Count > 1_000_000)
            throw new InvalidDataException("Page text limit.");
        if (skip > 0 || kind != TextKind.Plain) boundaries.Add((start,skip,kind));
        if (space) buffer.Append(' ');
        else if (skip != 0) buffer.AppendLine();
        if (value.Length != 0) Language(buffer.Length,language);
        buffer.Append(value);
        if (value.Length != 0 || skip != 0) last = kind;
    }

    public void Replace(Mark mark,string value,TextKind kind,string? language = null,
                        List<PdfTextLanguageRange>? overrides = null)
    {
        // 14.9.4. Only the letters are replaced: what began on a line of its own or behind a gap still does.
        int skip = boundaries.Count > mark.Count && boundaries[mark.Count] is var own && own.At == mark.At && (value.Length == 0 || !char.IsWhiteSpace(value[0])) ? own.Skip : 0;
        buffer.Length = mark.At+skip;
        boundaries.RemoveRange(mark.Count,boundaries.Count-mark.Count);
        last = mark.Last;
        if (skip != 0)
        {
            boundaries.Add((mark.At,skip,kind));
            last = kind;
        }
        languages.RemoveRange(mark.Languages,languages.Count-mark.Languages);
        Add(value,kind:kind,language:language);
        if (overrides != null)
            foreach (var run in overrides) Language(Length-value.Length+run.Start,run.Language);
    }

    public MarkedText Capture(Mark mark,ref int budget)
    {
        int start = mark.At;
        var first = TextKind.Plain;
        if (boundaries.Count > mark.Count && boundaries[mark.Count].At == start)
        {
            // Omit only the separator inserted between runs, never a
            // literal leading CR or LF from a mapped code or replacement.
            start += boundaries[mark.Count].Skip;
            first = boundaries[mark.Count].Kind;
        }
        int length = Length-start;
        if ((budget += length) > TextLimit) throw new InvalidDataException("Marked text limit.");
        return new(buffer.ToString(start,length),first,length == 0 ? first : last)
            { Languages = LanguageRanges(start,mark.Languages) };
    }

    public IReadOnlyList<PdfTextLanguageRange>? LanguageRanges(int start = 0,int changes = 0)
    {
        if (languages.Count == 0 || start >= Length) return null;
        List<PdfTextLanguageRange>? ranges = null;
        for (int i = Math.Max(0,changes-1); i < languages.Count; i++)
        {
            if (languages[i].Language is not { } language) continue;
            int left = Math.Max(start,languages[i].At);
            int right = i+1 == languages.Count ? Length : languages[i+1].At;
            if (right > left) (ranges ??= []).Add(new(left-start,right-left,language));
        }
        return ranges;
    }

    public void Reverse(List<string> run, int length)
    {
        buffer.Length -= length;
        for (int i = run.Count-1; i >= 0; i--) buffer.Append(run[i]);
    }
}
