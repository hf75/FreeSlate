using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A transform declared in a signature or its signed field lock. Fields
/// are fully qualified names, with a nonterminal name including its descendants.</summary>
public sealed record PdfSignatureTransform(int SignatureIndex, string Field, int? Revision, string Method,
    int? PermissionLevel, string? Action, IReadOnlyList<string> Fields, IReadOnlyList<string> UsageRights,
    bool Enforced, bool RestrictUsageChanges)
{
    internal bool AllowsUsage(string kind) =>
        Method != "UR" || !RestrictUsageChanges || UsageRights.Contains(kind) ||
        kind == "Form.FillIn" && UsageRights.Contains("Form.Import") ||
        kind == "EF.Create" && UsageRights.Contains("EF.Import") ||
        kind is "Annots.Create" or "Annots.Modify" && UsageRights.Contains("Annots.Import");

    internal bool Locks(string name)
    {
        if (Method != "FieldMDP") return false;
        bool included = Fields.Any(n => name == n || name.StartsWith(n + ".", StringComparison.Ordinal));
        return Action == "All" || (Action == "Include" ? included : Action == "Exclude" ? !included : true);
    }
}

public sealed record PdfSignatureRestrictions(IReadOnlyList<PdfSignatureTransform> Transforms,
    IReadOnlyList<string> Findings, int? EffectivePermission)
{
    bool Allows(string name, string kind) =>
        EffectivePermission != 1 && !Transforms.Any(r => r.Enforced && r.Locks(name) || !r.AllowsUsage(kind));

    /// <summary>Ordinary form filling under the active signature restrictions.</summary>
    public bool CanChangeField(string name) => Allows(name, "Form.FillIn");

    /// <summary>Signing has a separate usage right from ordinary form filling.
    /// The security handler, field flags and seed values still apply.</summary>
    public bool CanSignField(string name) => Allows(name, "Signature.Modify");
}

public sealed partial class PdfDocument
{
    readonly List<Dict?> signatureOwners = [];
    PdfSignatureRestrictions? restrictions, declaredRestrictions;
    PdfSignatureRestrictions DeclaredRestrictions => declaredRestrictions ??= ReadRestrictions();

    /// <summary>Restrictions on local edits, including earlier signed field locks
    /// and certification permissions even if removed from the current save.</summary>
    public PdfSignatureRestrictions SignatureRestrictions => restrictions ??= EffectiveRestrictions();

    public bool CanFillField(string name)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        if (!AccessRights.CanFillForms) return false;
        _ = DisplayFields;
        return bindings.GetValueOrDefault(name) is { } binding && CanFill(binding.Field) && XfaEditable(name) &&
            SignatureRestrictions.CanChangeField(name);
    }

    // A usage rights signature belongs to Perms instead of a normal field.
    // Also examine orphan DocMDP entries so damage cannot hide a constraint.
    void ReadPermissionSignatures()
    {
        if (file.Dictionary(file.Catalog.Get("Perms")) is not { } permissions) return;
        foreach (string key in new[] { "DocMDP", "UR3", "UR" })
        {
            if (file.Dictionary(permissions.Get(key)) is not { Stream: null } signature ||
                signatures.Contains(signature)) continue;
            signatureOwners.Add(null);
            signatureNames.Add(key);
            signatures.Add(signature);
        }
    }

    PdfSignatureRestrictions ReadRestrictions()
    {
        var records = Signatures;
        var permissions = file.Dictionary(file.Catalog.Get("Perms"));
        bool modern = Version == "2.0";
        List<PdfSignatureTransform> rules = [];
        HashSet<string> errors = [];
        int remaining = 100_000;
        void Step()
        {
            file.ValidationToken.ThrowIfCancellationRequested();
            if (--remaining < 0) throw new InvalidDataException("Signature transform limit.");
        }
        string permissionsClause = modern ? "12.8.6" : "12.8.4";
        bool unresolved = false;
        void Error(string code, string message)
        {
            errors.Add(code);
            bool permission = code is "PermissionsDictionary" or "DocMDPReference" or "UsageRightsReference";
            unresolved |= permission;
            file.Violation(permission ? permissionsClause : "12.8.2", code, message);
        }
        // Every permission handler has a say in an operation. Unrecognized
        // extensions leave the decision open and cannot silently grant access.
        if (permissions != null)
            foreach (var (key, value) in permissions)
            {
                Step();
                if (key is "DocMDP" or "UR3" or "UR" || file.Resolve(value) == null) continue;
                unresolved = true;
                errors.Add("PermissionHandlerUnavailable");
                file.Diagnostics?.Add(permissionsClause, "PermissionHandlerUnavailable",
                    "An additional permission handler has no local implementation.", "Limitation");
                break;
            }
        if (file.Resolve(file.Catalog.Get("Perms")) is not (null or Dict { Stream: null }))
            Error("PermissionsDictionary", "Expected a permissions dictionary.");
        var docMdp = file.Dictionary(permissions?.Get("DocMDP"));
        var usage = file.Dictionary(permissions?.Get("UR3") ?? permissions?.Get("UR"));
        if (permissions?.Get("DocMDP") is { } reference &&
            (reference is not Reference || docMdp is not { Stream: null }))
            Error("DocMDPReference", "Perms must reference a certification signature indirectly.");
        if (permissions?.Get("UR3") != null && permissions.Get("UR") != null ||
            (permissions?.Get("UR3") ?? permissions?.Get("UR")) != null && usage is not { Stream: null })
            Error("UsageRightsReference", "Expected a single usage rights signature.");
        int certifications = 0;
        int? firstApproval = null, certification = null, enforcedLevel = null;
        int? firstOrdinary = null, usageRevision = null;
        int boundCert = 0;
        bool boundUsage = false;
        HashSet<string>? qualified = null, partial = null;
        bool Qualified(string name)
        {
            if (name.StartsWith('.') || name.EndsWith('.') || name.Contains("..", StringComparison.Ordinal)) return false;
            if (qualified == null)
            {
                qualified = new(StringComparer.Ordinal);
                partial = new(StringComparer.Ordinal);
                foreach (var (node, full) in fieldNames)
                {
                    Step();
                    qualified.Add(full);
                    if (file.Resolve(node.Get("T")) is byte[] part) partial.Add(file.Text(part));
                }
            }
            // EC3 #33. A recipient's leaf name cannot identify a known
            // nested field. Do not infer the existence of future fields.
            return qualified.Contains(name) || !partial!.Contains(name);
        }

        for (int i = 0; i < records.Count; i++)
        {
            Step();
            var signature = records[i];
            var d = signatures[i];
            var owner = signatureOwners[i];
            var signedLock = file.Dictionary(owner?.Get("Lock"));
            int? revision = signature.CoveredRevision;
            bool matchedDoc = d == docMdp, matchedUsage = d == usage;
            if (matchedUsage && (d.Get("Type") is not (null or "Sig") ||
                d.Get("Filter") is not string { Length: > 0 } || d.Get("SubFilter") is "ETSI.RFC3161" ||
                d.Values.Any(value => value is Reference) || modern && (d.Get("AF") != null || d.Get("Metadata") != null)))
                Error("UsageRightsSignature", "A usage rights signature needs a valid direct signature dictionary.");
            bool doc = false, field = false, user = false;
            int? level = null;
            PdfSignatureTransform? values = null;
            PdfSignatureTransform FieldRule(Dict source, int? permission)
            {
                string action = file.Name(source.Get("Action"));
                if (action is not ("All" or "Include" or "Exclude"))
                    Error("FieldMDPAction", "Expected All, Include or Exclude.");
                var names = new HashSet<string>(StringComparer.Ordinal);
                if (file.Resolve(source.Get("Fields")) is object?[] items)
                {
                    foreach (var item in items)
                    {
                        Step();
                        if (file.Resolve(item) is not byte[] data || file.Text(data) is not { Length: > 0 } name)
                            Error("FieldMDPFields", "A locked field needs a nonempty text name.");
                        else
                        {
                            if (file.Validating) file.CheckedText(data);
                            if (modern && revision == Revisions.Count && !Qualified(name))
                                Error("FieldMDPName", "A FieldMDP list needs fully qualified field names.");
                            names.Add(name);
                        }
                    }
                }
                else if (action is "Include" or "Exclude" || source.Get("Fields") != null)
                    Error("FieldMDPFields", "A partial field lock requires a field name array.");
                return new(i, signature.Field, revision, "FieldMDP", permission, action,
                    names.Order(StringComparer.Ordinal).ToList().AsReadOnly(), [], true, false);
            }
            int? Permission(Dict source, bool required)
            {
                object? raw = file.Resolve(source.Get("P"));
                // EC3 #152 changes DocMDP to integer. A signed field lock
                // still uses the separate number entry in table 236.
                if (raw is double p && p is 1 or 2 or 3 && (!modern || !required || file.IsInteger(raw)))
                    return (int)p;
                if (source.Get("P") != null)
                {
                    Error("SignaturePermission", "Expected permission level 1, 2 or 3.");
                    return 1;
                }
                return required ? 2 : null;
            }
            var references = file.Array(d.Get("Reference"));
            foreach (var item in references)
            {
                Step();
                if (file.Dictionary(item) is not { Stream: null } definition)
                {
                    Error("TransformReference", "Expected a signature reference dictionary.");
                    continue;
                }
                if (file.Resolve(definition.Get("Type")) is not (null or "SigRef"))
                    Error("TransformType", "Expected a signature reference of Type SigRef.");
                string method = file.Name(definition.Get("TransformMethod"));
                var parameters = file.Dictionary(definition.Get("TransformParams"));
                if (definition.Get("TransformParams") != null && parameters is not { Stream: null } ||
                    file.Resolve(parameters?.Get("Type")) is not (null or "TransformParams"))
                    Error("TransformParameters", "Invalid signature transform parameters.");
                parameters ??= new Dict();
                object? version = file.Resolve(parameters.Get("V"));
                // EC3 #117 makes DigestMethod optional and deprecated in table 256.
                if (Version == "1.5" && definition.Get("DigestMethod") == null)
                    Error("TransformDigest", "PDF 1.5 signature references require a DigestMethod.");
                switch (method)
                {
                    case "DocMDP":
                        if (doc || owner == null) Error("CertificationField", "A certification signature must belong to one field.");
                        if (version is not (null or "1.2"))
                            Error("TransformVersion", "Expected DocMDP version 1.2.");
                        doc = true;
                        if (matchedDoc) boundCert++;
                        certifications++;
                        certification = revision;
                        level = Permission(parameters, true);
                        rules.Add(new(i, signature.Field, revision, method, level, null, [], [], matchedDoc, false));
                        break;
                    case "FieldMDP":
                        if (field) Error("DuplicateFieldMDP", "Repeated FieldMDP transform in one signature.");
                        if (version is not "1.2")
                            Error("TransformVersion", "Expected FieldMDP version 1.2.");
                        if (signedLock != null && parameters == signedLock && definition.Get("TransformParams") is Reference)
                            Error("FieldMDPParameters", "Copy the signed lock entries into separate FieldMDP parameters.");
                        if (definition.Get("Data") is not Reference target || file.Resolve(target) == null)
                            Error("FieldMDPData", "FieldMDP requires an indirect Data target.");
                        field = true;
                        values = FieldRule(parameters, null);
                        rules.Add(values);
                        break;
                    case "UR":
                        if (!matchedUsage || user || owner != null)
                            Error("UsageRightsReference", "A usage rights signature belongs exclusively to the permissions dictionary.");
                        boundUsage |= matchedUsage;
                        user = true;
                        if (version is not (null or "2.2")) Error("TransformVersion", "Unknown usage rights version.");
                        if (file.Resolve(parameters.Get("P")) is not (null or bool) ||
                            file.Resolve(parameters.Get("Msg")) is not (null or byte[]))
                            Error("UsageRightsParameters", "Expected a Boolean P and a text message.");
                        if (file.Validating && file.Resolve(parameters.Get("Msg")) is byte[] message)
                            file.CheckedText(message);
                        var rights = new HashSet<string>();
                        void Rights(string group, params string[] permitted)
                        {
                            if (file.Resolve(parameters.Get(group)) is not { } raw) return;
                            if (raw is not object?[] list)
                            {
                                Error("UsageRightsNames", "Expected a usage rights array.");
                                return;
                            }
                            foreach (var right in list)
                            {
                                Step();
                                if (file.Resolve(right) is not string name || !permitted.Contains(name))
                                    Error("UsageRightsNames", $"Unrecognized usage right in {group}.");
                                else rights.Add(group + "." + name);
                            }
                        }
                        Rights("Document", "FullSave");
                        Rights("Annots", "Create", "Delete", "Modify", "Copy", "Import", "Export", "Online", "SummaryView");
                        Rights("Form", "Add", "Delete", "FillIn", "Import", "Export", "SubmitStandalone", "SpawnTemplate",
                            "BarcodePlaintext", "Online");
                        Rights("Signature", "Modify");
                        Rights("EF", "Create", "Delete", "Modify", "Import");
                        if (!modern && permissions?.Get("UR3") == null &&
                            rights.Overlaps(["Annots.Online", "Annots.SummaryView", "Form.BarcodePlaintext", "Form.Online"]))
                            Error("UsageRightsKey", "These PDF 1.6 annotation and form grants require the UR3 entry.");
                        if (rights.Overlaps(["Annots.Create", "Annots.Delete", "Annots.Modify", "Annots.Import"]) ||
                            permissions?.Get("UR3") == null && rights.Overlaps(["Form.Add", "Form.Delete", "Form.FillIn",
                                "Form.Import", "Form.SpawnTemplate", "Signature.Modify", "EF.Create", "EF.Delete", "EF.Modify",
                                "EF.Import"])) rights.Add("Document.FullSave");
                        rules.Add(new(i, signature.Field, revision, method, null, null, [],
                            rights.Order(StringComparer.Ordinal).ToList().AsReadOnly(), false, file.Resolve(parameters.Get("P")) is true));
                        break;
                    default:
                        Error("TransformMethod", "Unrecognized signature transform.");
                        break;
                }
            }
            if (revision is int number)
            {
                if (matchedUsage) usageRevision = number;
                else
                {
                    firstOrdinary = Math.Min(number, firstOrdinary ?? number);
                    // EC3 #55 includes document timestamps in the certification order.
                    if (!doc && owner != null)
                        firstApproval = Math.Min(number, firstApproval ?? number);
                }
            }
            if (doc && matchedDoc) enforcedLevel = Math.Min(enforcedLevel ?? 3, level ?? 1);
            if (signedLock != null)
            {
                int? signedLevel = modern ? Permission(signedLock, false) : null;
                if (signedLevel.HasValue) enforcedLevel = Math.Min(enforcedLevel ?? 3, signedLevel.Value);
                var locked = FieldRule(signedLock, signedLevel);
                if (values == null || locked.Action != values.Action || !locked.Fields.SequenceEqual(values.Fields))
                {
                    Error("FieldMDPLock", "A signed field lock must be reflected in the FieldMDP transform.");
                    // Keep both restrictions when a damaged copy disagrees with the original.
                    rules.Add(locked);
                }
                else if (signedLevel != null) rules[rules.IndexOf(values)] = values with { PermissionLevel = signedLevel };
            }
        }
        // EC3 #218. A reference array may also carry a FieldMDP, but
        // the catalog certification must select exactly one DocMDP.
        if (docMdp != null && boundCert != 1)
        {
            Error("DocMDPReference", "The referenced certification signature needs exactly one DocMDP transform.");
            enforcedLevel = 1;
        }
        if (usage != null && !boundUsage)
            Error("UsageRightsReference", "The referenced usage rights signature must have a UR transform.");
        if (certifications > 1 || firstApproval <= certification)
            Error("CertificationOrder", "Only one certification signature is permitted, before approvals and document timestamps.");
        if (modern && firstOrdinary <= usageRevision)
            Error("UsageRightsOrder", "Apply the usage rights signature before other signatures.");
        return new(rules.AsReadOnly(), errors.Order(StringComparer.Ordinal).ToList().AsReadOnly(), unresolved ? 1 : enforcedLevel);
    }

    PdfSignatureChangeReport? checkedChanges;
    bool? rangeInSource;
    bool HasPossibleSignedHistory => Revisions.Count > 1 &&
        (file.Catalog.Get("Perms") != null || signatures.Count > 0 || (rangeInSource ??= ContainsRange(file.Source.Span)));

    static bool ContainsRange(ReadOnlySpan<byte> data)
    {
        while (!data.IsEmpty)
        {
            int at = data.IndexOf((byte)'/');
            if (at < 0) return false;
            data = data[(at + 1)..];
            if (data.Length < 9) break;
            if (data.StartsWith("ByteRange"u8)) return true;
            if (data[0] is not ((byte)'B' or (byte)'#')) continue;
            int pos = 0;
            bool matched = true;
            foreach (byte value in "ByteRange"u8)
            {
                if (pos >= data.Length) { matched = false; break; }
                if (data[pos] == value) pos++;
                else if (data[pos] == '#' && pos + 2 < data.Length && Lexer.Hex(data[pos+1]) == value >> 4 &&
                    Lexer.Hex(data[pos+2]) == (value & 15)) pos += 3;
                else { matched = false; break; }
            }
            if (matched) return true;
        }
        return false;
    }

    // Reopen encrypted saves while the caller-supplied key or password is
    // available. Do not retain credentials for a subsequent edit or UI query.
    PdfDocument PrepareSignedHistory(string? password, System.Security.Cryptography.X509Certificates.X509Certificate2? recipient)
    {
        if (file.IsEncrypted && HasPossibleSignedHistory)
            checkedChanges = CheckSignatureChanges(password, recipient, file.ValidationToken);
        return this;
    }

    PdfSignatureRestrictions EffectiveRestrictions()
    {
        var current = DeclaredRestrictions;
        if (!HasPossibleSignedHistory) return current;
        var history = checkedChanges ??= CheckSignatureChanges(cancellationToken: file.ValidationToken);
        int? level = current.EffectivePermission;
        var all = current.Transforms.ToList();
        foreach (var original in history.Transforms.Where(t => t.Enforced))
        {
            if (original.PermissionLevel is int p) level = Math.Min(level ?? p, p);
            if (!all.Any(t => t.Enforced && t.Revision == original.Revision && t.Field == original.Field &&
                t.Method == original.Method && t.Action == original.Action && t.PermissionLevel == original.PermissionLevel &&
                t.Fields.SequenceEqual(original.Fields)))
                all.Add(original);
        }
        // An inconclusive reconstruction must not unlock an earlier field.
        if (history.Status == "NotVerified") level = 1;
        return new(all.AsReadOnly(), current.Findings, level);
    }
}
