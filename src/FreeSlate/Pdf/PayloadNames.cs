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

    PdfPayloadSourceName(string? original) => Original=original;

    /// <summary>The known original basename, including its extension, without a path.</summary>
    public static PdfPayloadSourceName Named(string originalBaseName)
    {
        if (!CollectionNames.Valid(originalBaseName) || string.IsNullOrWhiteSpace(originalBaseName) ||
            originalBaseName.Any(char.IsControl))
            throw new ArgumentException("Expected an original basename without a path.",nameof(originalBaseName));
        return new(originalBaseName);
    }

    /// <summary>Use only when the payload never had a source filename.</summary>
    public static PdfPayloadSourceName Nameless { get; }=new(null);
}

// Table 32. Public names must be independent of the original filename.
// Reject recognizable copies and encodings. This can neither identify an
// undeclared source nor prove the provenance of a caller-selected alias.
sealed class PayloadNames
{
    readonly HashSet<string> sources=[];
    readonly HashSet<string> encoded=[];
    readonly HashSet<string> hex=[];

    static string Fold(string name)=>CollectionNames.Fold(name.Normalize(NormalizationForm.FormKC));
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
    }

    void Observe(string original)
    {
        if (original.Length==0) return;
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

        void Encoded(byte[] bytes)
        {
            hex.Add(Convert.ToHexString(bytes));
            string value=Convert.ToBase64String(bytes).TrimEnd('=');
            encoded.Add(value);
            encoded.Add(value.Replace('+','-').Replace('/','_'));
        }
    }

    bool Matches(string name)
    {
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

    internal string Independent()
    {
        // Even a very short full source name must not occur in a public
        // key. Omit the optional suffix if it alone would contain that name.
        string suffix=sources.Any(s=>".pdf".Contains(s,StringComparison.Ordinal)) ? "" : ".pdf";
        for (int attempt=0;attempt<256;attempt++)
        {
            string key=RandomNumberGenerator.GetString("0123456789abcdefghijklmnopqrstuvwxyz",32)+suffix;
            if (!sources.Any(s=>key.Contains(s,StringComparison.Ordinal)) && !RepeatsSource(key)) return key;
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
            if (RepeatsSource(fileName) || RepeatsSource(Portable(fileName)))
                throw new ArgumentException("Choose a public alias independent of the original file name.",nameof(fileName));
            return fileName;
        }

        if (sources.Count!=0 && !RepeatsSource("payload.pdf")) return "payload.pdf";
        for (int attempt=0;attempt<16;attempt++)
        {
            string independent=RandomNumberGenerator.GetHexString(24,lowercase:true)+".pdf";
            if (!RepeatsSource(independent)) return independent;
        }
        throw new InvalidDataException("Unable to select an independent public file name.");
    }

    internal string Fallback(string name,bool automatic,string handler)
    {
        // 7.11.3 recommends the handler in F. Keep the chosen Unicode
        // alias for the name tree and never use a private handler as a name.
        if (automatic && handler is "Standard" or "Adobe.PubSec")
        {
            string labelled=name[..^4]+"."+handler+".pdf";
            if (!RepeatsSource(labelled)) return labelled;
        }
        return Portable(name);
    }
}
