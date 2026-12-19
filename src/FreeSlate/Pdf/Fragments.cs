using System.Globalization;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A parameter in document order. Page numbers start at one.
/// Annotation and attachment indices start at zero. Numeric arguments keep
/// the order and units defined by Annex O, including zoom as a percentage.</summary>
public sealed record PdfFragmentStep(string Parameter, int? Page)
{
    public bool Resolved { get; init; }
    public PdfDestination? Destination { get; init; }
    public int? AnnotationIndex { get; init; }
    public int? AttachmentIndex { get; init; }
    public string? EmbeddedFragment { get; init; }
    public string? FormDataUri { get; init; }
    public int? MatchStart { get; init; }
    public int? MatchLength { get; init; }
    public IReadOnlyList<double>? Values { get; init; }
    /// <summary>View in displayed page points. Relative parameters retain null axes.</summary>
    public PdfViewTarget? Target { get; init; }
    /// <summary>A temporary view overlay, never written into the PDF.</summary>
    public PdfViewBox? Highlight { get; init; }
}

public sealed partial class PdfDocument
{
    /// <summary>ISO 32000-2 Annex O. Resolve a fragment, with an optional leading
    /// hash, against this document. Returns ordered requests for the caller.
    /// No file is opened, downloaded or imported. The ef step ends this document's
    /// sequence and preserves the remaining fragment for its target.</summary>
    public IReadOnlyList<PdfFragmentStep> ResolveFragment(string fragment, CancellationToken cancellationToken = default) =>
        FragmentSteps(fragment,null,cancellationToken);

    /// <summary>Resolve the fragment against the page chosen by the host after
    /// processing the document's opening action. Relative views keep that
    /// page. A comment identifier still requires an explicit page parameter.
    /// No actions run and no form data is imported.</summary>
    public IReadOnlyList<PdfFragmentStep> OpeningFragment(string fragment, int page,
        CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        Page(page);
        return FragmentSteps(fragment,null,cancellationToken,page);
    }

    IReadOnlyList<PdfFragmentStep> FragmentSteps(string fragment, Action<string>? import,
        CancellationToken cancellationToken,int initialPage = 1)
    {
        cancellationToken.ThrowIfCancellationRequested();
        ObjectDisposedException.ThrowIf(disposed, this);
        ArgumentNullException.ThrowIfNull(fragment);
        if (fragment.Length > 65_536) throw new InvalidDataException("PDF fragment size limit.");
        if (fragment.StartsWith('#')) fragment = fragment[1..];
        if (fragment.Length == 0) return [];
        var result = new List<PdfFragmentStep>();
        var utf8 = new UTF8Encoding(false, true);
        int? selected = null;
        long work = 16_000_000;
        void Charge(int units = 1)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if ((work -= units) < 0) throw new InvalidDataException("PDF fragment inspection limit.");
        }
        // Split delimiters before decoding. A percent-escaped ampersand or
        // comma belongs to its argument. A plus sign is a literal plus.
        byte[] Bytes(string raw)
        {
            byte[] data = utf8.GetBytes(raw);
            int length = 0;
            for (int i = 0; i < data.Length; i++)
            {
                if (data[i] != '%') data[length++] = data[i];
                else
                {
                    if (i + 2 >= data.Length || !byte.TryParse(data.AsSpan(i + 1, 2), NumberStyles.AllowHexSpecifier,
                        CultureInfo.InvariantCulture, out byte decoded)) throw new FormatException("Invalid URI escape.");
                    data[length++] = decoded;
                    i += 2;
                }
            }
            return length == data.Length ? data : data[..length];
        }
        byte[] NumericBytes(string raw)
        {
            var bytes = Bytes(raw);
            if (bytes.AsSpan().Contains((byte)0)) throw new FormatException("Invalid numeric argument.");
            return bytes;
        }
        double Number(string raw)
        {
            if (!double.TryParse(NumericBytes(raw), NumberStyles.AllowDecimalPoint | NumberStyles.AllowLeadingSign,
                CultureInfo.InvariantCulture, out double n) || !double.IsFinite(n))
                throw new FormatException("Invalid fragment coordinate.");
            return n;
        }
        int? FirstContent(PdfStructureElement? item)
        {
            Charge();
            return item?.FirstContentPage;
        }
        int Word(string text, string word)
        {
            // UTF-16 offsets match Text(page). Reject partial hits inside a
            // longer word, including combining sequences and surrogate pairs.
            static bool Member(string s, int i)
            {
                if (i < 0 || i >= s.Length) return false;
                if (i > 0 && char.IsLowSurrogate(s[i])) i--;
                return Rune.TryGetRuneAt(s,i,out var rune) &&
                    (Rune.IsLetterOrDigit(rune) || Rune.GetUnicodeCategory(rune) is UnicodeCategory.NonSpacingMark
                        or UnicodeCategory.SpacingCombiningMark or UnicodeCategory.EnclosingMark
                        or UnicodeCategory.ConnectorPunctuation);
            }
            int next = 0;
            while (next <= text.Length-word.Length)
            {
                int index = text.IndexOf(word,next,StringComparison.OrdinalIgnoreCase);
                if (index < 0) break;
                Charge(word.Length);
                if ((!Member(word,0) || !Member(text,index-1)) &&
                    (!Member(word,word.Length-1) || !Member(text,index+word.Length))) return index;
                next = index+1;
            }
            return -1;
        }
        PdfFragmentStep Search(string list)
        {
            if (list.Length < 3 || list[0] != '"' || list[^1] != '"')
                throw new FormatException("The search argument requires quoted words.");
            var words = list[1..^1].Split(' ', StringSplitOptions.RemoveEmptyEntries);
            if (words.Length == 0 || words.Length > 128 || words.Any(w => w.Contains('"')))
                throw new FormatException("Invalid search words.");
            for (int number = 1; number <= PageCount; number++)
            {
                Charge();
                string text = Text(number);
                int start = -1, length = 0;
                foreach (var word in words)
                {
                    Charge(text.Length);
                    int pos = Word(text,word);
                    if (pos >= 0 && (start < 0 || pos < start)) (start, length) = (pos, word.Length);
                }
                if (start < 0) continue;
                selected = number;
                return new("search", number) { Resolved = true, MatchStart = start, MatchLength = length };
            }
            return new("search", selected);
        }

        for (int start = 0; start < fragment.Length;)
        {
            Charge();
            if (result.Count >= 256) throw new InvalidDataException("PDF fragment parameter limit.");
            int end = fragment.IndexOf('&', start);
            if (end < 0) end = fragment.Length;
            int equal = fragment.IndexOf('=', start, end - start);
            if (equal <= start) throw new FormatException("Expected a PDF fragment parameter and value.");
            string key = utf8.GetString(Bytes(fragment[start..equal]));
            string raw = fragment[(equal + 1)..end];
            start = end + 1;
            if (string.IsNullOrEmpty(key) || key.Any(char.IsControl))
                throw new FormatException("Invalid PDF fragment parameter.");
            var step = new PdfFragmentStep(key, selected);
            switch (key)
            {
                case "page":
                    if (!int.TryParse(NumericBytes(raw), NumberStyles.None, CultureInfo.InvariantCulture, out int page) || page <= 0)
                        throw new FormatException("Expected a positive page number.");
                    if (page <= PageCount)
                    {
                        selected = page;
                        step = step with { Page = page, Resolved = true };
                    }
                    break;
                case "nameddest":
                    var bytes = Bytes(raw);
                    var destination = ResolveDestination(bytes) ?? ResolveDestination(Encoding.Latin1.GetString(bytes));
                    if (destination != null)
                    {
                        selected = destination.Page;
                        step = step with { Resolved = true, Page = selected, Destination = destination };
                    }
                    break;
                case "structelem":
                    selected = FirstContent(Tagged.Ids.GetValueOrDefault(Convert.ToHexString(Bytes(raw)))) ?? 1;
                    step = step with { Resolved = true, Page = selected };
                    break;
                case "comment":
                    if (selected is not int current) break;
                    string comment = utf8.GetString(Bytes(raw));
                    var annotations = file.Array(Page(current).Page.Get("Annots"));
                    for (int i = 0; i < annotations.Length; i++)
                    {
                        Charge();
                        if (file.Resolve(file.Dictionary(annotations[i])?.Get("NM")) is not byte[] id) continue;
                        Charge(id.Length);
                        if (file.Text(id) != comment) continue;
                        step = step with { Resolved = true, AnnotationIndex = i };
                        break;
                    }
                    break;
                case "ef":
                    var name = Bytes(raw);
                    foreach (var member in Inventory.Members)
                    {
                        Charge();
                        if (member.Key.Length != name.Length) continue;
                        Charge(name.Length);
                        if (!member.Key.AsSpan().SequenceEqual(name)) continue;
                        if (member.Entry.Indices.Count != 0)
                            step = step with { Resolved = true, AttachmentIndex = member.Entry.Indices[0] };
                        break;
                    }
                    result.Add(step with { EmbeddedFragment = start < fragment.Length ? fragment[start..] : null });
                    return result.AsReadOnly();
                case "view":
                    var items = raw.Split(',');
                    string mode = utf8.GetString(Bytes(items[0]));
                    if (DestinationLength(mode) != items.Length + 1) throw new FormatException("Invalid destination arguments.");
                    var values = new object?[items.Length + 1];
                    values[1] = mode;
                    for (int i = 1; i < items.Length; i++)
                        if (!Bytes(items[i]).AsSpan().SequenceEqual("null"u8)) values[i + 1] = Number(items[i]);
                    if (View(values, selected ?? initialPage) is not { } view || view.Zoom < 0)
                        throw new FormatException("Invalid view coordinates.");
                    step = step with { Resolved = true, Destination = view };
                    break;
                case "zoom" or "viewrect" or "highlight":
                    var parts = raw.Split(',');
                    if (key == "zoom" ? parts.Length is not (1 or 3) : parts.Length != 4)
                        throw new FormatException("Wrong number of fragment coordinates.");
                    var numbers = parts.Select(Number).ToArray();
                    if (key == "zoom" && numbers[0] <= 0) throw new FormatException("Expected positive zoom.");
                    step = step with { Resolved = true, Values = Array.AsReadOnly(numbers) };
                    break;
                case "search": step = Search(utf8.GetString(Bytes(raw))); break;
                case "fdf":
                    string uri = utf8.GetString(Bytes(raw));
                    if (uri.Length == 0 || uri.Any(char.IsControl) || !Uri.TryCreate(uri, UriKind.RelativeOrAbsolute, out _))
                        throw new FormatException("Invalid form data URI.");
                    import?.Invoke(uri);
                    step = step with { FormDataUri = uri, Resolved = import != null };
                    break;
            }
            result.Add(DisplayStep(step,initialPage));
        }
        return result.AsReadOnly();
    }
}
