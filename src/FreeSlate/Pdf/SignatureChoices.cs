using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Choices declared by an unsigned field, for a signing application.
/// A match is a preference or a necessary condition, never a trust decision.
/// The signature writer checks the actual proposal and signed bytes separately.</summary>
public sealed class PdfSignatureChoices
{
    internal PdfSignatureChoices(PdfFile file, Dict? seed)
    {
        object? Entry(string key) => file.Resolve(seed?.Get(key));
        int flags = (int)file.Num(seed?.Get("Ff"));
        Handler = Entry("Filter") as string;
        RequireHandler = Handler != null && (flags & 1) != 0;
        RequireEncoding = Entry("SubFilter") != null && (flags & 2) != 0;
        int budget = 1_048_576;
        IReadOnlyList<string> Options(string key, bool text)
        {
            if (Entry(key) is not object?[] values) return [];
            if (values.Length > 65536) throw new InvalidDataException("Too many signing choices.");
            var list = new List<string>(values.Length);
            foreach (var item in values)
            {
                var value = file.Resolve(item);
                if (text ? value is not byte[] : value is not string)
                    throw new InvalidDataException("Invalid signing choice.");
                if ((budget -= (value is byte[] data ? data.Length : ((string)value!).Length)+1) < 0)
                    throw new InvalidDataException("Excessive signing choice text.");
                list.Add(text ? file.Text(value) : (string)value!);
            }
            return list.AsReadOnly();
        }
        Encodings = Options("SubFilter",false);
        Reasons = Options("Reasons",true);
        RequireReasonSelection = (flags & 8) != 0;
        OmitReason = RequireReasonSelection && (Entry("Reasons") == null || Reasons is ["."]);
        LockDocument = Entry("LockDocument") switch { "true" => true, "false" => false, _ => null };
        RequireLockChoice = LockDocument.HasValue && (flags & 128) != 0;
        if (Entry("AppearanceFilter") is byte[] { Length: <=65536 } name)
            AppearanceName = file.Text(name);
        RequireAppearance = Entry("AppearanceFilter") != null && (flags & 256) != 0;
        if (Entry("Cert") is Dict { Stream:null } cert &&
            file.Resolve(cert.Get("URLType")) is null or "Browser" &&
            file.Resolve(cert.Get("URL")) is byte[] { Length: >0 and <=65519 } bytes &&
            bytes.All(c => c is >32 and <127 && c!='\\') &&
            Uri.TryCreate(Encoding.ASCII.GetString(bytes),UriKind.Absolute,out var address) &&
            address.Scheme is "http" or "https" && address.UserInfo.Length == 0 &&
            address.IsWellFormedOriginalString()) browser = address;
    }

    readonly Uri? browser;
    public string? Handler { get; }
    public bool RequireHandler { get; }
    public IReadOnlyList<string> Encodings { get; }
    public bool RequireEncoding { get; }
    public IReadOnlyList<string> Reasons { get; }
    public bool RequireReasonSelection { get; }
    public bool OmitReason { get; }
    public bool? LockDocument { get; }
    public bool RequireLockChoice { get; }
    public string? AppearanceName { get; }
    public bool RequireAppearance { get; }

    /// <summary>Return the first compatible encoding in document order, or
    /// the provider's first choice if none matches and the list is optional.</summary>
    public string? SelectEncoding(string handler, params string[] offered)
    {
        ArgumentException.ThrowIfNullOrEmpty(handler);
        ArgumentNullException.ThrowIfNull(offered);
        if (offered.Length > 65536 || offered.Any(string.IsNullOrEmpty))
            throw new ArgumentException("Expected a list of supported encodings.", nameof(offered));
        if (RequireHandler && handler != Handler) return null;
        var available = offered.ToHashSet(StringComparer.Ordinal);
        return Encodings.FirstOrDefault(available.Contains) ?? (RequireEncoding ? null : offered.FirstOrDefault());
    }

    /// <summary>Return a proposed web address only if no matching credential
    /// was found. Show the complete destination and require a user gesture
    /// before opening it. This method never opens or resolves the address.</summary>
    public Uri? EnrollmentAddress(bool hasMatchingCredential) => hasMatchingCredential ? null : browser;
}

public sealed partial class PdfDocument
{
    /// <summary>Get unsigned field preferences without opening a browser,
    /// contacting a timestamp service or looking up local identities.</summary>
    public PdfSignatureChoices? SignatureChoices(string field)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        if (!AccessRights.CanFillForms || !AccessRights.CanCopy) return null;
        _ = DisplayFields;
        if (bindings.GetValueOrDefault(field) is not { } entry || entry.Field.Type != "Sig" ||
            (entry.Field.Flags & 1) != 0 || file.FieldAttribute(entry.Owner,"V") != null ||
            !SignatureRestrictions.CanSignField(field)) return null;
        return new PdfSignatureChoices(file, file.Dictionary(entry.Owner.Get("SV")));
    }
}
