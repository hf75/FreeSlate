using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Caller declaration for a PDF being wrapped. The original
/// basename is private input for collision checks. It is never serialized.</summary>
public sealed class PdfPayloadSourceName
{
    internal string? Original { get; }
    internal ReadOnlyMemory<byte> OriginalBytes { get; }

    PdfPayloadSourceName(string? original,ReadOnlyMemory<byte> bytes=default) =>
        (Original,OriginalBytes)=(original,bytes);

    static string Validate(string originalBaseName)
    {
        if (!CollectionNames.Valid(originalBaseName) || string.IsNullOrWhiteSpace(originalBaseName) ||
            originalBaseName.Any(char.IsControl))
            throw new ArgumentException("Expected an original basename without a path.",nameof(originalBaseName));
        return originalBaseName;
    }

    /// <summary>The known original basename, including its extension, without a path.</summary>
    public static PdfPayloadSourceName Named(string originalBaseName) => new(Validate(originalBaseName));

    /// <summary>Also supply the original basename's exact bytes in the
    /// producer's name tree encoding. Section 7.9.6 permits an implementation-
    /// specific encoding. No local code page is assumed. The bytes are copied.</summary>
    public static PdfPayloadSourceName Named(string originalBaseName,ReadOnlySpan<byte> originalBytes)
    {
        if (originalBytes.Length is <1 or >65536)
            throw new ArgumentOutOfRangeException(nameof(originalBytes));
        return new(Validate(originalBaseName),originalBytes.ToArray());
    }

    /// <summary>Use only when the payload never had a source filename.</summary>
    public static PdfPayloadSourceName Nameless { get; }=new(null);
}

// Table 32. Public names must be independent of the original filename.
// Reject recognizable copies and encodings. This can neither identify an
// undeclared source nor prove the provenance of a caller-selected alias.
sealed class PayloadNames
{
    readonly HashSet<string> originals=[];
    readonly List<byte[]> spellings=[];
    readonly ReadOnlyMemory<byte> declaredBytes;
    readonly HashSet<string> sources=[];
    readonly HashSet<string> encoded=[];
    readonly HashSet<string> hex=[];

    // Alternate interpretations of binary keys can contain U+FFFE, which
    // Windows normalization rejects. Replace it in the heuristic view only.
    static string Fold(string name)=>CollectionNames.Fold(name.Replace('\ufffe','\ufffd').Normalize(NormalizationForm.FormKC));
    static string Portable(string name)=>new(name.Select(c=>c is >= ' ' and <= '~' ? c : '_').ToArray());

    static string Compact(string folded)
    {
        var result=new StringBuilder();
        foreach (Rune rune in folded.Normalize(NormalizationForm.FormKD).EnumerateRunes())
            if (Rune.IsLetterOrDigit(rune)) result.Append(rune);
        return result.ToString();
    }

    internal PayloadNames(Stream input,PdfPayloadSourceName? declared)
    {
        if (input is FileStream file && Path.IsPathFullyQualified(file.Name))
            Observe(Path.GetFileName(file.Name));
        if (declared?.Original is { } original) Observe(original);
        declaredBytes=declared?.OriginalBytes ?? default;
        if (declaredBytes.Length>=4) Encoded(declaredBytes.Span);
    }

    void Observe(string original)
    {
        if (original.Length==0 || !originals.Add(original)) return;
        foreach (var encoding in new[] { Encoding.UTF8,Encoding.BigEndianUnicode,Encoding.Unicode })
            spellings.Add(encoding.GetBytes(original));
        sources.Add(Fold(original));
        sources.Add(Fold(Portable(original)));
        sources.Add(Fold(Portable(original.Normalize())));
        AddEncodings(original);
        AddEncodings(Path.GetFileNameWithoutExtension(original));

        void AddEncodings(string name)
        {
            if (name.Length<4) return;
            foreach (var encoding in new[] { Encoding.UTF8,Encoding.BigEndianUnicode,Encoding.Unicode })
                Encoded(encoding.GetBytes(name));
        }
    }

    void Encoded(ReadOnlySpan<byte> bytes)
    {
        hex.Add(Convert.ToHexString(bytes));
        string value=Convert.ToBase64String(bytes).TrimEnd('=');
        encoded.Add(value);
        encoded.Add(value.Replace('+','-').Replace('/','_'));
    }

    bool Matches(string name)
    {
        if (originals.Any(original=>name.Contains(original,StringComparison.Ordinal))) return true;
        string alias=Fold(name);
        string body=alias.EndsWith(".pdf",StringComparison.Ordinal) ? alias[..^4] : alias;
        string compact=Compact(body);
        foreach (string source in sources)
        {
            if (alias==source || (source.Length>4 ? alias : body).Contains(source,StringComparison.Ordinal))
                return true;
            string stem=Path.GetFileNameWithoutExtension(source);
            if (stem.Length>0 && (body==stem || stem.Length>=3 && body.Contains(stem,StringComparison.Ordinal)))
                return true;
            string key=Compact(stem);
            if (key.Length>0 && (compact==key || key.Length>=3 && compact.Contains(key,StringComparison.Ordinal)))
                return true;
        }
        return hex.Any(value=>name.Contains(value,StringComparison.OrdinalIgnoreCase)) ||
            encoded.Any(value=>name.Contains(value,StringComparison.Ordinal));
    }

    internal bool RepeatsSource(string name)
    {
        // Decode nested escapes without applying form-data '+' substitutions.
        for (int i=0;i<16;i++)
        {
            if (Matches(name)) return true;
            if (!name.Contains('%')) return false;
            string next=Uri.UnescapeDataString(name);
            if (next==name) return false;
            name=next;
        }
        // A deeper encoding is not evidence that an alias is independent.
        return Matches(name) || name.Contains('%') && Uri.UnescapeDataString(name)!=name;
    }

    // EC3 #214. EmbeddedFiles keys are byte strings and need not carry a
    // Unicode signature. A text-only projection can lose a complete spelling
    // embedded in a binary prefix or suffix. Keep exact matches separate from
    // the heuristic search for transformations.
    internal bool ContainsOriginal(byte[] bytes,string text)
    {
        string? raw=bytes is [0xfe,0xff,..] or [0xef,0xbb,0xbf,..] ? PdfFile.DecodePdfDoc(bytes) : null;
        return ContainsDeclaredBytes(bytes) ||
            originals.Any(original=>text.Contains(original,StringComparison.Ordinal) ||
                raw?.Contains(original,StringComparison.Ordinal)==true) ||
            spellings.Any(spelling=>bytes.AsSpan().IndexOf(spelling)>=0);
    }

    bool ContainsDeclaredBytes(ReadOnlySpan<byte> bytes) =>
        !declaredBytes.IsEmpty && bytes.IndexOf(declaredBytes.Span)>=0;

    bool Exposes(string publicName) => RepeatsSource(publicName) ||
        !declaredBytes.IsEmpty && ContainsDeclaredBytes(PdfFile.TextBytes(publicName));

    internal bool LooksDerived(byte[] bytes,string text)
    {
        if (RepeatsSource(text)) return true;
        // The text projection already respects a Unicode signature. A
        // reversed signature must not be interpreted as a second name.
        if (bytes is [0xfe,0xff,..] or [0xef,0xbb,0xbf,..]) return false;
        if (bytes is [0xff,0xfe,..]) return RepeatsSource(Encoding.Unicode.GetString(bytes.AsSpan(2)));
        if (bytes.AsSpan().IndexOfAnyInRange((byte)128,byte.MaxValue)>=0 &&
            RepeatsSource(Encoding.UTF8.GetString(bytes))) return true;
        if (bytes.Length%2==0 && bytes.AsSpan().Contains((byte)0))
            return RepeatsSource(Encoding.BigEndianUnicode.GetString(bytes)) ||
                RepeatsSource(Encoding.Unicode.GetString(bytes));
        return false;
    }

    internal string Independent()
    {
        // Use the same length and alphabet for every origin. In particular
        // the presence of a suffix must not reveal that the private name was
        // a substring of ".pdf". Private data can only veto a collision.
        for (int attempt=0;attempt<256;attempt++)
        {
            string key=RandomNumberGenerator.GetString("0123456789abcdefghijklmnopqrstuvwxyz",32);
            if (!Exposes(key)) return key;
        }
        throw new InvalidDataException("Unable to select an independent public file name.");
    }

    internal string Choose(string? fileName)
    {
        if (fileName!=null)
        {
            if (!CollectionNames.Valid(fileName) || !fileName.EndsWith(".pdf",StringComparison.OrdinalIgnoreCase) ||
                fileName.Length<=4 || fileName.Any(c=>char.IsControl(c) || char.GetUnicodeCategory(c)==UnicodeCategory.Format))
                throw new ArgumentException("Expected a PDF attachment name without a path.",nameof(fileName));
            if (Exposes(fileName) || Exposes(Portable(fileName)))
                throw new ArgumentException("Choose a public alias independent of the original file name.",nameof(fileName));
            return fileName;
        }

        if (ContainsDeclaredBytes(".pdf"u8) || originals.Any(s=>".pdf".Contains(s,StringComparison.Ordinal))) return Independent();
        if (sources.Count!=0 && !Exposes("payload.pdf")) return "payload.pdf";
        for (int attempt=0;attempt<16;attempt++)
        {
            string independent=RandomNumberGenerator.GetHexString(24,lowercase:true)+".pdf";
            if (!Exposes(independent)) return independent;
        }
        throw new InvalidDataException("Unable to select an independent public file name.");
    }

    internal string Fallback(string name,bool automatic,string handler)
    {
        // 7.11.3 recommends the handler in F. Keep the chosen Unicode
        // alias for the name tree and never use a private handler as a name.
        if (automatic && name.EndsWith(".pdf",StringComparison.Ordinal) && handler is "Standard" or "Adobe.PubSec")
        {
            string labelled=name[..^4]+"."+handler+".pdf";
            if (!Exposes(labelled)) return labelled;
        }
        return Portable(name);
    }
}
