using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Inert 7.12 declaration. A matching Table 1 does not verify use of the extension.</summary>
public sealed record PdfDeveloperExtension(string Prefix, string BaseVersion, int? ExtensionLevel,
    string? ExtensionRevision, string? DocumentationUrl, bool InArray)
{
    /// <summary>Canonical signed decimal digits when ExtensionLevel exceeds the Int32 range.
    /// Provide exactly one of the two representations when writing a declaration.</summary>
    public string? WideExtensionLevel { get; init; }
    public string Registration => PdfDeveloperRegistry.Lookup(Prefix);
    public string? KnownSpecification { get; internal init; }
    public bool? MatchesKnownDeclaration { get; internal init; }
}

public sealed partial class PdfDocument
{
    /// <summary>Developer dictionaries in catalog order. Keep multiple extensions under one prefix.</summary>
    public IReadOnlyList<PdfDeveloperExtension> DeveloperExtensions
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            return DeclaredExtensions(file);
        }
    }

    internal static IReadOnlyList<PdfDeveloperExtension> DeclaredExtensions(PdfFile file)
    {
        var results = new List<PdfDeveloperExtension>();
        if (file.Catalog.Get("Extensions") is not Dict container) return results;
        int budget = 65536;
        foreach (var (prefix, value) in container)
        {
            if (prefix == "Type") continue;
            bool array = value is object?[];
            foreach (var item in value as object?[] ?? [value])
            {
                if (--budget < 0) throw new InvalidDataException("PDF developer extension limit.");
                if (item is not Dict d) continue;
                results.Add(ExtensionInfo(file, prefix, array, d));
            }
        }
        return results.AsReadOnly();
    }

    internal static int IsoExtensionYear(int level) => level switch
    {
        32001 or 32002 => 2022, 32003 => 2023, 32004 => 2024,
        _ => throw new ArgumentOutOfRangeException(nameof(level))
    };
    internal static string IsoExtensionName(int level) => $"ISO/TS {level}:{IsoExtensionYear(level)}";

    internal static PdfDeveloperExtension ExtensionInfo(PdfFile file, string prefix, bool array, Dict d)
    {
        var basis = d.Get("BaseVersion") as string ?? "";
        int? level = file.IntegerValue(d.Get("ExtensionLevel"), int.MinValue) && d.Get("ExtensionLevel") is double n ? (int)n : null;
        string? url = d.Get("URL") is byte[] data ? Encoding.Latin1.GetString(data) : null;
        string? revision = d.Get("ExtensionRevision") is byte[] raw ? file.Text(raw) : null;
        var entry = new PdfDeveloperExtension(prefix, basis, level, revision, url, array)
            { WideExtensionLevel=file.WideLevel(d.Get("ExtensionLevel")) };
        // Clause 4 and Table 1 of the four supplied technical specifications.
        // A different edition or an unrecognized level stays unverified.
        if (prefix == "ISO_" && level is >= 32001 and <= 32004)
        {
            int year = IsoExtensionYear(level.Value);
            entry = entry with
            {
                KnownSpecification = IsoExtensionName(level.Value),
                MatchesKnownDeclaration = file.Version == "2.0" && basis == "2.0" &&
                    (level < 32003 || array) && d.Get("Type") is "DeveloperExtensions" &&
                    revision == $":{year}" && url == $"https://www.iso.org/standard/{45874 + level - 32001}.html"
            };
        }
        return entry;
    }
}
