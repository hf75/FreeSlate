using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    PdfFile.SignatureSlot PrepareSignature(ObjectPlan plan, FieldBinding binding, PdfSignatureRequest request,
        bool stamp, PadesSigningRules policies, CancellationToken token)
    {
        var owner = binding.Owner;
        if (binding.Field.Type != "Sig" || binding.Owners.Length != 1 ||
            file.FieldAttribute(owner, "V") != null || owner.Number == null)
            throw new InvalidOperationException("Expected one empty indirect signature field.");
        var restrictions = SignatureRestrictions;
        bool modern = Version == "2.0";
        string kind = stamp ? "DocumentTimestamp" : "Signature.Modify";
        if (!AccessRights.CanFillForms || (binding.Field.Flags & 1) != 0 ||
            !stamp && !restrictions.CanSignField(request.Field) ||
            restrictions.Transforms.Any(rule => !TransformAllows(rule, kind, request.Field, modern)))
            throw new UnauthorizedAccessException("Signing this field would violate existing permissions.");
        if (HasPossibleSignedHistory && CheckSignatureChanges(cancellationToken: token).Status is "Forbidden" or "NotVerified")
            throw new InvalidOperationException("A verified, permitted signature history is required.");
        if (request.CertificationLevel.HasValue && Signatures.Count != 0)
            throw new InvalidOperationException("The document already has a signature.");
        if (stamp && binding.Widgets.Append(owner).Any(item => file.Resolve(item.Get("AP")) != null ||
            file.Numbers(item.Get("Rect")).Any(n => n != 0)))
            throw new InvalidOperationException("A document timestamp needs an invisible signature field.");
        var form = file.Dictionary(file.Catalog.Get("AcroForm")) ?? throw new InvalidDataException("Missing AcroForm.");
        var properties = new Dict
        {
            ["Type"] = stamp ? "DocTimeStamp" : "Sig",
            ["Filter"] = request.Handler,
            ["SubFilter"] = request.SubFilter
        };
        void Claim(string key, string? value)
        {
            if (value == null) return;
            if (value.Length > 32767) throw new ArgumentOutOfRangeException(nameof(request), "Signature text is too long.");
            properties[key] = PdfFile.TextBytes(value);
        }
        Claim("Reason", request.Reason);
        Claim("Location", request.Location);
        Claim("ContactInfo", request.ContactInfo);
        if (request.SigningTime is { } time)
        {
            if (time.Ticks % TimeSpan.TicksPerSecond != 0)
                throw new ArgumentException("Expected whole seconds in the signing time.", nameof(request));
            properties["M"] = InfoStamp(time.UtcDateTime);
        }

        var references = new List<object?>();
        void Transform(string name, Dict parameters)
        {
            parameters["Type"] = "TransformParams";
            parameters["V"] = "1.2";
            var definition = new Dict { ["Type"] = "SigRef", ["TransformMethod"] = name,
                ["TransformParams"] = parameters, ["Data"] = file.ReferenceTo(file.Catalog) };
            if (!modern) definition["DigestMethod"] = "SHA256";
            references.Add(definition);
        }

        if (request.CertificationLevel is int permission)
            Transform("DocMDP", new Dict { ["P"] = permission });
        int? lockLevel = null;
        if (file.Dictionary(owner.Get("Lock")) is { } fieldLock)
        {
            if (stamp) throw new InvalidOperationException("A document timestamp cannot carry a field lock.");
            if (modern && file.Resolve(fieldLock.Get("P")) is double level)
            {
                if (level is not (1 or 2 or 3) ||
                    level > Math.Min(restrictions.EffectivePermission ?? 3, request.CertificationLevel ?? 3))
                    throw new UnauthorizedAccessException("A signature field lock may only tighten document permissions.");
                lockLevel = (int)level;
            }
            string action = file.Name(fieldLock.Get("Action"));
            var parameters = new Dict { ["Action"] = action };
            if (file.Resolve(fieldLock.Get("Fields")) is object?[] fields)
            {
                if (fields.Length > 100_000) throw new InvalidDataException("Excessive field lock list.");
                var names = new object?[fields.Length];
                for (int i = 0; i < fields.Length; i++)
                {
                    token.ThrowIfCancellationRequested();
                    names[i] = file.Resolve(fields[i]) as byte[] ?? throw new InvalidDataException("Expected a field lock name.");
                }
                parameters["Fields"] = names;
            }
            Transform("FieldMDP", parameters);
        }
        if (references.Count != 0)
        {
            properties["Reference"] = references.ToArray();
            properties["V"] = 1;
        }
        CheckSigningSeed(owner, request, lockLevel, policies, token);
        if (!stamp) PrepareSignatureAppearance(plan, binding, request, token);

        var slot = new PdfFile.SignatureSlot(properties, request.Capacity);
        var signature = plan.Add(slot);
        plan.Patch(owner)["V"] = signature;
        Dict EditCatalogChild(string name, Dict? original)
        {
            if (original?.Number != null) return plan.Patch(original);
            var child = ObjectPlan.Copy(original);
            plan.Patch(file.Catalog)[name] = child;
            return child;
        }
        if (request.CertificationLevel.HasValue)
        {
            EditCatalogChild("Perms", file.Dictionary(file.Catalog.Get("Perms")))["DocMDP"] = signature;
            PrepareAttestation(plan, request.LegalAttestation, token);
        }
        if (file.Resolve(form.Get("SigFlags")) is not 3.0)
            EditCatalogChild("AcroForm", form)["SigFlags"] = 3;
        return slot;
    }

    // Reject known mismatches before requesting a signature. The full signed
    // revision is reopened to check the actual digest, certificate, timestamp
    // and seed evidence against the same rules as an imported signature.
    void CheckSigningSeed(Dict owner, PdfSignatureRequest request, int? lockLevel, PadesSigningRules policies,
        CancellationToken token)
    {
        if (file.Dictionary(owner.Get("SV")) is not { } seed) return;
        policies.CheckSelection(file, seed, request.PadesPolicyId);
        int flags = (int)file.Num(seed.Get("Ff"));
        bool modern = Version == "2.0";
        bool Required(int bit) => (flags & bit) != 0;
        object? Entry(string key) => file.Resolve(seed.Get(key));
        IEnumerable<object?> Entries(object?[] values)
        {
            foreach (var raw in values)
            {
                token.ThrowIfCancellationRequested();
                yield return file.Resolve(raw);
            }
        }
        static void Reject() => throw new InvalidOperationException("The signature field seed cannot be satisfied.");
        if ((flags & ~(modern ? 511 : 127)) != 0) Reject();
        if (Required(1) && !policies.Supersedes("Filter") && Entry("Filter") is string handler &&
            request.Handler != handler) Reject();
        if (Required(2) && !policies.Supersedes("SubFilter") && Entry("SubFilter") is object?[] subfilters &&
            !Entries(subfilters).OfType<string>().Contains(request.SubFilter, StringComparer.Ordinal)) Reject();
        if (Required(4) && Entry("V") is double v && v is not (1 or 2) && (!modern || v != 3)) Reject();
        if (Required(8) && !policies.Supersedes("Reasons"))
        {
            var reasons = Entry("Reasons") as object?[];
            bool omit = reasons == null || reasons is [var dot] && file.Text(dot) == ".";
            if (omit ? request.Reason != null : request.Reason == null ||
                !Entries(reasons!).OfType<byte[]>().Any(value => file.Text(value) == request.Reason)) Reject();
        }
        if (Required(16) && Entry("LegalAttestation") is object?[] choices)
        {
            string? existing = file.Resolve(file.Dictionary(file.Catalog.Get("Legal"))?.Get("Attestation")) is byte[] text
                ? file.Text(text) : null;
            string? statement = request.LegalAttestation ?? existing;
            if (statement == null || !Entries(choices).OfType<byte[]>().Any(value => file.Text(value) == statement))
                Reject();
        }
        if (file.Resolve(file.Dictionary(seed.Get("MDP"))?.Get("P")) is double p && (request.CertificationLevel ?? 0) != p)
            Reject();
        if (Required(128) && Entry("LockDocument") is string expected && expected is "true" or "false" &&
            (request.CertificationLevel == 1 || lockLevel == 1) != (expected == "true")) Reject();
        if (Required(256) && Entry("AppearanceFilter") is { } filter &&
            (filter is not byte[] bytes || request.Appearance?.Name != file.Text(bytes)))
            throw new NotSupportedException("The seed requires an application-specific signature appearance.");
    }
}
