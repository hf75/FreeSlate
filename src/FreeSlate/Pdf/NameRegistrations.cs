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
    readonly HashSet<string> prefixes, types, legacyTags, deniedTypes, deniedTags, payloadKeys;

    /// <summary>Report an incomplete check for a private type or legacy tag
    /// without applicable registration evidence. Absence from a list alone
    /// cannot establish that the name is unregistered.</summary>
    public bool RequireEvidence { get; init; }

    /// <summary>For nonstandard dictionary types and PDF 1.7 marked tags,
    /// require an exact positive or negative record in that role. A prefix
    /// alone identifies a namespace and leaves this additional check open.</summary>
    public bool RequireExactNames { get; init; }

    /// <summary>Also locate Type entries outside the known schema and private
    /// payload roots. A key whose role is ambiguous leaves this check incomplete.
    /// User-supplied dictionary roles imply this option.</summary>
    public bool InspectAllTypes { get; init; }

    /// <summary>Optionally bind all evidence to one complete PDF byte sequence.
    /// The digest prevents accidental reuse across files or revisions. It
    /// does not verify who issued a registration or a role assignment.</summary>
    public PdfRegistrationSource? Source { get; init; }

    internal bool IsPayloadKey(string key) => payloadKeys.Contains(key);
    internal bool Denied(string name,bool tag) => (tag ? deniedTags : deniedTypes).Contains(name);
    internal bool HasPrefix(string prefix) => prefixes.Contains(prefix);
    internal bool HasType(string name) => types.Contains(name);
    internal bool HasLegacyTag(string tag) => legacyTags.Contains(tag);

    internal void ApplyTo(PdfFile file, PdfDiagnostics checks)
    {
        // Relative xref offsets can give the parser a slice beginning at
        // the header. Evidence binds to the enclosing input in that case too.
        if (Source is { } source && !source.Matches(file.Original.Span))
        {
            checks.Add("7.3.7","RegistrationSourceMismatch",
                "The supplied registration evidence belongs to a different PDF byte sequence.","Limitation");
            // Discard both positive and negative decisions but keep the
            // requested level of checking on the actual document.
            checks.Registrations.Supplement=new PdfNameRegistrations
            {
                RequireEvidence=RequireEvidence,
                RequireExactNames=RequireExactNames,
                InspectAllTypes=InspectAllTypes || source.Roles.Length!=0
            };
        }
        else checks.Registrations.Supplement=this;
    }

    public PdfNameRegistrations(IEnumerable<string>? developerPrefixes = null,
        IEnumerable<string>? dictionaryTypes = null, IEnumerable<string>? legacyMarkedTags = null)
        : this(developerPrefixes,dictionaryTypes,legacyMarkedTags,null,null) { }

    /// <summary>Supply exact negative decisions in their own namespace. A
    /// decision on a specific name takes precedence over a registered prefix.
    /// Positive and negative assertions for the same name are inconsistent.</summary>
    public PdfNameRegistrations(IEnumerable<string>? developerPrefixes,
        IEnumerable<string>? dictionaryTypes, IEnumerable<string>? legacyMarkedTags,
        IEnumerable<string>? deniedDictionaryTypes, IEnumerable<string>? deniedLegacyMarkedTags)
        : this(developerPrefixes,dictionaryTypes,legacyMarkedTags,deniedDictionaryTypes,deniedLegacyMarkedTags,null) { }

    /// <summary>Identify additional private payloads by their decoded extension
    /// keys on typed dictionaries. A key designates where to inspect data.
    /// It supplies no evidence for names within the payload.</summary>
    public PdfNameRegistrations(IEnumerable<string>? developerPrefixes,
        IEnumerable<string>? dictionaryTypes, IEnumerable<string>? legacyMarkedTags,
        IEnumerable<string>? deniedDictionaryTypes, IEnumerable<string>? deniedLegacyMarkedTags,
        IEnumerable<string>? privateDataKeys)
    {
        int remaining = 4096, bytes = 1 << 20;
        prefixes = Names(developerPrefixes,true);
        types = Names(dictionaryTypes,false);
        legacyTags = Names(legacyMarkedTags,false);
        deniedTypes = Names(deniedDictionaryTypes,false);
        deniedTags = Names(deniedLegacyMarkedTags,false);
        payloadKeys = Names(privateDataKeys,false);
        if (types.Overlaps(deniedTypes) || legacyTags.Overlaps(deniedTags))
            throw new ArgumentException("Conflicting PDF name registration evidence.");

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
        if (Supplement?.Denied(name,tag)==true) return "CallerDenied";
        if (tag ? Supplement?.HasLegacyTag(name)==true : Supplement?.HasType(name)==true) return "CallerName";
        string kind=PdfDeveloperRegistry.Classify(name,modern);
        if (!tag && kind=="Third") return "Private";
        return kind=="Second" ? Prefix(name[..4]) : "Unverified";
    }

    internal void Record(string context,string basis,PdfDiagnostics report)
    {
        bool legacy=context=="LegacyMarkedTag";
        string clause=legacy ? "14.6.1" : "7.3.7";
        if (basis=="CallerDenied")
            report.Add(clause,legacy ? "MarkedTagRegistrationDenied" : "DictionaryRegistrationDenied",
                "The caller supplied an explicit negative registration decision for this name and role.");
        else if (Supplement is { } policy && (policy.RequireExactNames && basis is not ("Standard" or "CallerName") ||
                 policy.RequireEvidence && basis is "Unverified" or "DocumentRole" or "Private" or "KnownProfile"))
            report.Add(clause,legacy ? "MarkedTagRegistrationUnknown" : "DictionaryRegistrationUnknown",
                policy.RequireExactNames ? "An exact registration record is unavailable for this name and role." :
                "Registration evidence is unavailable for this name and role.","Limitation");
        Count(context,basis);
    }

    internal void Count(string context,string basis)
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
            var file=ReadSource(stream,password,recipient,checks,external);
            registrations.ApplyTo(file, checks);
            return file;
        },password,recipient,cancellationToken,true,null);
    }
}
