using System.Security.Cryptography.X509Certificates;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>Validate the complete candidate before writing any bytes. Supply the
    /// reopening credential for an encrypted source. No credential is stored with
    /// the edit. The caller retains the certificate and the destination.
    /// A valid but unverified extension is retained and reported as a limitation.</summary>
    public PdfValidationReport WriteCheckedIncrementalCopy(Stream output, PdfRevisionEdit edit, string? password = null,
        X509Certificate2? recipient = null, CancellationToken cancellationToken = default)
        => WriteSave(output,edit,true,password,recipient,cancellationToken)!;

    PdfValidationReport? WriteSave(Stream output,PdfRevisionEdit edit,bool verify,string? password,
        X509Certificate2? recipient,CancellationToken token,bool rejectDeprecated=false)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        CheckNewOutput(output);
        ArgumentNullException.ThrowIfNull(edit);
        byte[] suffix = IncrementalSuffix(edit,token);
        token.ThrowIfCancellationRequested();
        PdfValidationReport? report = null;
        if (verify || edit.TargetVersion != null && edit.TargetVersion != Version || edit.ExtensionUpdates is { Count:>0 })
        {
            // A new declaration can change the interpretation of untouched
            // objects. Reopen the result in isolation under its own catalog.
            var candidate = new byte[checked(file.Original.Length+suffix.Length)];
            file.Original.Span.CopyTo(candidate);
            suffix.CopyTo(candidate,file.Original.Length);
            var result = ValidateFile(checks=>new PdfFile(candidate,password,recipient,
                diagnostics:checks,external:file.ExternalInputs),password,recipient,token,true,null);
            report = result;
            // 7.6.6 and EC3 #184 require the deprecated Length entry on
            // crypt filters. Keep its advisory and validate the handler's
            // units below. This exception does not cover encryption.Length.
            if (rejectDeprecated && result.EffectiveVersion == "2.0" &&
                result.DeprecatedFeatures.FirstOrDefault(f =>
                    f is not { Role: "CryptFilter" or "CryptFilterPublicKey", Key: "Length" }) is { } deprecated)
                throw new InvalidDataException("A PDF 2.0 revision contains a deprecated feature at " +
                    deprecated.Role + "/" + deprecated.Key + ".");
            // These advisories depend on decoded signature data or
            // relationships between objects, beyond keyed graph entries.
            if (rejectDeprecated && result.EffectiveVersion == "2.0" &&
                result.Issues.Concat(result.PortabilityAdvice).FirstOrDefault(i =>
                    i.Code is "DeprecatedSignature" or "GroupedLinks" or "SignatureDigestDeprecated" or
                        "ArtworkResources") is { } advice)
                throw new InvalidDataException("A PDF 2.0 revision contains a deprecated feature (" + advice.Code + ").");
            // Do not mistake a structurally valid declaration for proof that
            // an external developer's extension is used correctly. Preserve
            // the limitation in the returned report.
            // An author can target capabilities this reader lacks. Keep the
            // actual verdict in the returned report, including refusal to
            // present. Do not waive malformed declarations or page failures.
            var structural = result with { Issues = result.Issues.Where(i =>
                i.Severity != "Limitation" || !(i.Code == "UnverifiedExtension" ||
                edit.Requirements != null && i.Code is "DocumentRequirement" or "DocumentPresentation")).ToArray() };
            if (!structural.Completed || structural.Outcome != "NoViolationsDetected" ||
                result.EffectiveVersion != (edit.TargetVersion ?? Version) ||
                result.RevisionCount != Revisions.Count + (suffix.Length == 0 ? 0 : 1))
            {
                var cause = structural.Issues.FirstOrDefault(i=>i.Severity is "Error" or "Limitation");
                throw new InvalidDataException("Unable to validate the proposed PDF revision. " +
                    (cause?.Code ?? "Check version and revision boundaries."));
            }
        }
        token.ThrowIfCancellationRequested();
        output.Write(file.Original.Span);
        if (suffix.Length != 0) output.Write(suffix);
        return report;
    }

    void DeclareVersion(ObjectPlan plan,string target,IReadOnlyList<PdfDeveloperExtension>? replacements,
        CancellationToken token)
    {
        RequireDocumentChange();
        if (!VersionCompatibility.Supported || target is not ("1.4" or "1.5" or "1.6" or "1.7" or "2.0") ||
            string.CompareOrdinal(target,Version)<0)
            throw new ArgumentException("Expected a supported catalog version no lower than the current version.");
        var changes = plan.Patch(file.Catalog);
        if (target != Version) changes["Version"]=target;
        if (replacements is not { Count:>0 }) return;
        bool modern=target=="2.0";
        if (!modern && target!="1.7") throw new ArgumentException("Developer extensions require PDF 1.7 or later.");
        if (replacements.Count>65535 || replacements.Any(x=>x==null))
            throw new ArgumentException("Invalid extension collection.");
        var original=file.Catalog.Get("Extensions");
        if (original is not (null or Dict { Stream:null }))
            throw new InvalidDataException("The extensions dictionary must be direct.");
        var extensions=ObjectPlan.Copy(original as Dict);
        extensions["Type"]="Extensions";
        foreach (var group in replacements.GroupBy(d=>d.Prefix,StringComparer.Ordinal))
        {
            token.ThrowIfCancellationRequested();
            string name=group.Key;
            if (!PdfDeveloperRegistry.ValidPrefix(name))
                throw new ArgumentException("Expected a four-byte developer prefix.");
            bool array=group.First().InArray || group.Count()>1;
            if (array && !modern) throw new ArgumentException("PDF 1.7 permits one developer dictionary per prefix.");
            var values=new List<object?>();
            foreach (var spec in group)
            {
                token.ThrowIfCancellationRequested();
                values.Add(DeveloperDeclaration(spec,target));
            }
            extensions[name]=array ? values.ToArray() : values[0];
        }
        changes["Extensions"]=extensions;
    }

    Dict DeveloperDeclaration(PdfDeveloperExtension spec,string target)
    {
        bool modern=target=="2.0";
        if (spec.BaseVersion is not { Length:3 } basis ||
            !PdfFile.IsVersion(basis) || string.CompareOrdinal(basis,target)>0 ||
            !modern && string.CompareOrdinal(basis,VersionCompatibility.Header)>0)
            throw new ArgumentException("Invalid extension level or base version.");
        var record=new Dict
        {
            ["Type"]="DeveloperExtensions", ["BaseVersion"]=basis, ["ExtensionLevel"]=file.WrittenLevel(spec)
        };
        if (modern)
        {
            if (spec.DocumentationUrl is not { Length:>0 and <=65535 } url ||
                url.Any(c=>c>127) || !PdfFile.IsFileUrl(Encoding.ASCII.GetBytes(url)))
                throw new ArgumentException("Expected an encoded extension documentation URL.");
            record["URL"]=Encoding.ASCII.GetBytes(url);
            if (spec.ExtensionRevision is string revision)
                record["ExtensionRevision"]=PdfFile.TextBytes(revision);
        }
        else if (spec.ExtensionRevision != null || spec.DocumentationUrl != null)
            throw new ArgumentException("Extension revision and URL entries require PDF 2.0.");
        return record;
    }
}
