using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Local evidence of older registrations absent from the shipped public
/// snapshot. Supply decoded PDF name bytes as one char per byte, without a leading
/// slash or PDF escaping. Exact type and legacy tag names have distinct scopes.
/// Only the current revision uses this input. The application is responsible for
/// verifying its provenance with the registry operator.</summary>
public sealed class PdfNameRegistrations
{
    readonly HashSet<string> prefixes, types, legacyTags;
    internal bool HasPrefix(string prefix) => prefixes.Contains(prefix);
    internal bool HasType(string name) => types.Contains(name);
    internal bool HasLegacyTag(string tag) => legacyTags.Contains(tag);

    public PdfNameRegistrations(IEnumerable<string>? developerPrefixes = null,
        IEnumerable<string>? dictionaryTypes = null, IEnumerable<string>? legacyMarkedTags = null)
    {
        int remaining = 4096, bytes = 1 << 20;
        prefixes = Names(developerPrefixes,true);
        types = Names(dictionaryTypes,false);
        legacyTags = Names(legacyMarkedTags,false);

        HashSet<string> Names(IEnumerable<string>? source, bool prefix)
        {
            var set = new HashSet<string>(StringComparer.Ordinal);
            if (source == null) return set;
            foreach (var name in source)
            {
                if (--remaining < 0 || name == null || name.Length == 0 || (bytes -= name.Length) < 0 ||
                    prefix && name.Length != 4 || name.StartsWith("XX",StringComparison.Ordinal) ||
                    name.AsSpan().IndexOfAnyExceptInRange((char)1,(char)255) >= 0 || !set.Add(name))
                    throw new ArgumentException("Invalid, duplicate or excessive PDF name registrations.");
            }
            return set;
        }
    }
}

/// <summary>Origin of a classification, aggregated without retaining private names.
/// Occurrences count distinct private payload dictionaries or observed legacy tag
/// operands. The counts do not establish ownership or the meaning of an extension.</summary>
public sealed record PdfNameRegistrationCheck(string Context, string Basis, int Occurrences);

sealed class RegistrationAudit
{
    internal PdfNameRegistrations? Supplement;
    readonly Dictionary<(string Context,string Basis),int> uses = [];

    internal string Prefix(string prefix)
    {
        string known=PdfDeveloperRegistry.Lookup(prefix);
        return known=="Unverified" && Supplement?.HasPrefix(prefix)==true ? "CallerPrefix" : known;
    }

    internal string Registered(string name, bool modern, bool tag)
    {
        if (tag ? Supplement?.HasLegacyTag(name)==true : Supplement?.HasType(name)==true) return "CallerName";
        string kind=PdfDeveloperRegistry.Classify(name,modern);
        if (!tag && kind=="Third") return "Private";
        return kind=="Second" ? Prefix(name[..4]) : "Unverified";
    }

    internal void Record(string context,string basis)
    {
        var key=(context,basis);
        uses[key]=uses.GetValueOrDefault(key)+1;
    }

    internal PdfNameRegistrationCheck[] Snapshot() => uses.Select(row =>
        new PdfNameRegistrationCheck(row.Key.Context,row.Key.Basis,row.Value)).ToArray();
}

public sealed partial class PdfDocument
{
    /// <summary>Validate using additional registrations supplied by the caller.
    /// No registry service is contacted. A missing entry remains unverified.</summary>
    public static PdfValidationReport ValidateWithRegisteredNames(Stream stream, PdfNameRegistrations registrations,
        string? password = null, X509Certificate2? recipient = null, CancellationToken cancellationToken = default,
        IEnumerable<PdfExternalStream>? externalStreams = null)
    {
        ArgumentNullException.ThrowIfNull(stream);
        ArgumentNullException.ThrowIfNull(registrations);
        cancellationToken.ThrowIfCancellationRequested();
        var external=externalStreams==null ? null : ExternalInputs(externalStreams);
        return ValidateFile(checks =>
        {
            checks.Registrations.Supplement=registrations;
            return ReadSource(stream,password,recipient,checks,external);
        },password,recipient,cancellationToken,true,null);
    }
}
