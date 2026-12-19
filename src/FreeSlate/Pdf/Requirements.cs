using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Declared processor requirement. Handlers are names only. No script is read or executed.</summary>
public sealed record PdfRequirement(string Kind, string? Version, bool HasExtensionDictionary,
    int? Penalty, IReadOnlyList<string> Handlers, int? ObjectNumber)
{
    public string? ExtensionPrefix { get; init; }
    internal IReadOnlyList<string> ScriptNames { get; init; } = [];
    internal bool UsesCurrentEncryption { get; init; }
}

public sealed record PdfRequirementResult(PdfRequirement Requirement, string Support, int AppliedPenalty)
{
    /// <summary>The processor can check the declared requirement. This need not mean
    /// that its capabilities are sufficient. Named alternatives then stay disabled.</summary>
    public bool CanCheck { get; init; }
}
public sealed record PdfRequirementAssessment(IReadOnlyList<PdfRequirementResult> Results, int TotalPenalty,
    bool CanPresent);

public sealed partial class PdfDocument
{
    IReadOnlyList<PdfRequirement>? requirements;

    /// <summary>ISO 32000, 12.11. The declaration describes the author's expectations.
    /// Its presence does not imply the processor meets them.</summary>
    public IReadOnlyList<PdfRequirement> Requirements => requirements ??= ReadRequirements();

    PdfRequirementAssessment? assessment;
    /// <summary>Evaluate built-in capabilities. Partial support cannot satisfy a requirement.
    /// For PDF 2.0 the default penalty is 100. No handler is run.</summary>
    public PdfRequirementAssessment RequirementAssessment => assessment ??= Assess();

    void RequirePresentation()
    {
        if (!RequirementAssessment.CanPresent)
            throw new NotSupportedException("Document requirements exceed the supported presentation penalty.");
    }

    // RH identifies a named document action. Resolve once by name, then skip
    // the same action through aliases, Next and field triggers too. Never
    // inspect a program while deciding whether to suppress its dispatch.
    HashSet<Dict>? suppressedHandlers;
    bool SuppressRequirementHandler(Dict action) =>
        (suppressedHandlers ??= ResolveRequirementHandlers()).Contains(action);

    HashSet<Dict> ResolveRequirementHandlers()
    {
        var result = new HashSet<Dict>();
        if (Version != "2.0") return result;
        var declared = new HashSet<string>(StringComparer.Ordinal);
        var suppress = new HashSet<string>(StringComparer.Ordinal);
        foreach (var item in RequirementAssessment.Results)
            foreach (string key in item.Requirement.ScriptNames)
            {
                declared.Add(key);
                if (item.CanCheck) suppress.Add(key);
            }
        if (declared.Count == 0) return result;
        foreach (var (key, raw) in file.NamedEntries("JavaScript",1024))
        {
            string name = file.Text(key);
            if (file.Dictionary(raw) is not { Stream:null } action || file.Name(action.Get("S")) != "JavaScript")
                continue;
            declared.Remove(name);
            if (suppress.Contains(name)) result.Add(action);
        }
        if (declared.Count != 0)
            file.Violation("12.11.5","RequirementTarget","A named handler does not identify a document-level JavaScript action.");
        return result;
    }

    static string RequirementSupport(string kind,bool currentEncryption) => kind switch
    {
        "OCInteract" => "Supported",
        "Encryption" when currentEncryption => "Supported",
        "Encryption" => "Unverified",
        "OCAutoStates" or "AcroFormInteract" or "Navigation" or "Markup" or "Multimedia" or
        "Action" or "Attachment" or "Collection" or "DigSigValidation" or "RichMedia" or
        "SeparationSimulation" => "Partial",
        "EnableJavaScripts" => "Disabled",
        "3DMarkup" or "U3D" or "PRC" or "AttachmentEditing" or "CollectionEditing" or "DigSig" or
        "DigSigMDP" or "Geospatial2D" or "Geospatial3D" or "DPartInteract" or "Transitions" => "Partial",
        _ => "Unknown"
    };

    bool ValidSignatureProfile(Dict profile) =>
        file.Resolve(profile.Get("Type")) is null or "Sig" or "DocTimeStamp" &&
        file.Resolve(profile.Get("Filter")) is string { Length:>0 } &&
        file.Resolve(profile.Get("SubFilter")) is null or string { Length:>0 } &&
        file.Resolve(profile.Get("Contents")) is byte[] { Length:>0 };

    bool ValidEncryptionProfile(Dict profile) =>
        file.Resolve(profile.Get("Filter")) is string { Length:>0 } &&
        file.Resolve(profile.Get("SubFilter")) is null or string { Length:>0 } &&
        file.Resolve(profile.Get("V")) is object v && file.IsInteger(v) && v is 1d or 2d or 4d or 5d or 6d &&
        file.Resolve(profile.Get("CF")) is null or Dict { Stream:null };

    PdfRequirementAssessment Assess()
    {
        var results = new List<PdfRequirementResult>();
        int total = 0;
        foreach (var item in Requirements)
        {
            string support = RequirementSupport(item.Kind,item.UsesCurrentEncryption);
            bool known = support is not ("Unknown" or "Unverified");
            if (item.HasExtensionDictionary) support = "UnverifiedExtension";
            else if (item.Version != null && item.Kind is not ("U3D" or "PRC") &&
                     item.Version is not ("1.0" or "1.1" or "1.2" or "1.3" or "1.4" or "1.5" or "1.6" or "1.7" or "2.0"))
                support = "UnsupportedVersion";
            int penalty = Version != "2.0" || support == "Supported" ? 0 : item.Penalty ?? 100;
            results.Add(new(item, support, penalty)
            {
                CanCheck = known && !item.HasExtensionDictionary && (Version == "2.0" || item.Kind == "EnableJavaScripts")
            });
            total += penalty;
        }
        return new(results.AsReadOnly(), total, total <= 100);
    }

    static bool ValidVersion(string text, string kind)
    {
        if (text.Length > 128) return false;
        var parts = text.Split('.');
        if (parts.Length < 2 || parts.Any(part => part.Length == 0 || !part.All(char.IsAsciiDigit))) return false;
        return kind switch
        {
            "U3D" or "PRC" => parts.Length == 3,
            _ => parts.Length == 2
        };
    }

    IReadOnlyList<PdfRequirement> ReadRequirements()
    {
        bool modern = Version == "2.0";
        string clause = modern ? "12.11" : "12.10";
        if (file.Resolve(file.Catalog.Get("Requirements")) is not { } value) return [];
        if (value is not object?[] items)
        {
            file.Violation(clause, "RequirementArray", "Requirements must be an array.");
            return [];
        }
        var result = new List<PdfRequirement>();
        int budget = 65536, nameBytes = 16_777_216;
        var profiles = new Dictionary<Dict,bool>();
        bool CurrentEncryption(Dict dictionary)
        {
            if (!profiles.TryGetValue(dictionary,out bool match))
                profiles[dictionary] = match = file.UsesEncryption(dictionary);
            return match;
        }
        bool ValidDeveloper(Dict developer) =>
            developer.Get("BaseVersion") is string basis && PdfFile.IsVersion(basis) &&
            file.IsInteger(developer.Get("ExtensionLevel"));

        bool ValidateDevelopers(object?[] many)
        {
            if ((budget -= many.Length) < 0) throw new InvalidDataException("PDF requirement extension limit.");
            return many.All(item => item is Dict { Stream:null } d && ValidDeveloper(d));
        }

        foreach (var item in items)
        {
            if (--budget < 0) throw new InvalidDataException("PDF requirement limit.");
            if (file.Dictionary(item) is not { Stream: null } d)
            {
                file.Violation(clause, "RequirementDictionary", "Expected a requirement dictionary.");
                continue;
            }
            var kind = file.Name(d.Get("S"));
            if (kind.Length == 0 || d.ContainsKey("Type") && file.Name(d.Get("Type")) != "Requirement" ||
                !modern && kind != "EnableJavaScripts")
                file.ContentViolation(clause, "RequirementType", "Invalid requirement type for this edition.", d.Number);
            object? version = file.Resolve(d.Get("V"));
            if (version is not (null or string or Dict { Stream: null }) || !modern && version != null ||
                version is string v && !ValidVersion(v, kind) ||
                version is Dict ext && (kind is "U3D" or "PRC" || ext.Count != 1 ||
                    !PdfDeveloperRegistry.ValidPrefix(ext.Keys.First()) || ext.Values.First() switch
                    {
                        Dict { Stream:null } developer => !ValidDeveloper(developer),
                        object?[] { Length:>0 } many => !ValidateDevelopers(many),
                        _ => true
                    }))
                file.ContentViolation(clause, "RequirementVersion", "Invalid minimum technology version or extension dictionary.", d.Number);
            var encryption = file.Resolve(d.Get("Encrypt"));
            if (kind == "Encryption" ? encryption is not Dict { Stream:null } descriptor || !ValidEncryptionProfile(descriptor) : encryption != null)
                file.ContentViolation(clause, "RequirementEncryption", "Expected an encryption dictionary on an Encryption requirement.", d.Number);
            if (file.Resolve(d.Get("DigSig")) is { } signature &&
                (signature is not Dict { Stream:null } profile || !ValidSignatureProfile(profile) ||
                 kind is not ("DigSig" or "DigSigValidation" or "DigSigMDP")))
                file.ContentViolation(clause, "RequirementSignature", "Expected a signature dictionary on a signature requirement.", d.Number);
            int? penalty = null;
            if (file.Resolve(d.Get("Penalty")) is { } weight)
            {
                if (modern && weight is double p && p is >= 0 and <= 100 && file.IsInteger(weight))
                    penalty = (int)p;
                else file.ContentViolation(clause, "RequirementPenalty", "Penalty is a PDF 2.0 integer between 0 and 100.", d.Number);
            }
            var handlers = new List<string>();
            var names = new List<string>();
            var rh = file.Resolve(d.Get("RH"));
            if (!modern && rh != null)
                file.ContentViolation(clause, "RequirementLegacyHandler", "RH cannot be used in PDF 1.7.", d.Number);
            object?[] entries = rh as object?[] ?? (rh == null ? [] : [rh]);
            foreach (var entry in entries)
            {
                if (--budget < 0) throw new InvalidDataException("PDF requirement handler limit.");
                if (file.Dictionary(entry) is not { Stream: null } handler ||
                    handler.ContainsKey("Type") && file.Name(handler.Get("Type")) != "ReqHandler" ||
                    file.Name(handler.Get("S")) is not { Length: > 0 } action)
                {
                    file.ContentViolation(clause, "RequirementHandler", "Expected a requirement handler with an S name.", d.Number);
                    continue;
                }
                if (action is not ("JS" or "NoOp"))
                {
                    if (!modern)
                        file.ContentViolation(clause, "RequirementHandler", "Expected a JS or NoOp requirement handler.", d.Number);
                    continue;
                }
                if (file.Resolve(handler.Get("Script")) is { } script)
                {
                    if (action != "JS" || script is not byte[] name)
                        file.ContentViolation(clause, "RequirementScript", "Script must name a document-level JS action.", d.Number);
                    else
                    {
                        if ((nameBytes -= name.Length+1) < 0) throw new InvalidDataException("PDF requirement names limit.");
                        names.Add(file.Text(name));
                    }
                }
                handlers.Add(action);
            }
            result.Add(new(kind, version as string, version is Dict, penalty, handlers.AsReadOnly(), d.Number)
            {
                ScriptNames = names.AsReadOnly(),
                ExtensionPrefix = (version as Dict)?.Keys.FirstOrDefault(),
                UsesCurrentEncryption = encryption is Dict { Stream:null } dictionary && CurrentEncryption(dictionary)
            });
        }
        return result.AsReadOnly();
    }
}
