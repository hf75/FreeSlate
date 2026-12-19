using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>Controls the active presentation of selected legacy features
    /// in an effective PDF 2.0 document. The original objects remain intact.</summary>
    [Flags]
    public enum Pdf20ReadingPolicy
    {
        Compatibility = 0,
        /// <summary>Keep stored PDF pages and appearances. Ignore XFA data,
        /// NeedAppearances, Sound, Movie, alternate slideshows and the 3D
        /// stream Resources name tree. Screen renditions, RichMedia and 3D
        /// remain available.</summary>
        IgnoreLegacyFormsAndMedia = 1,
        /// <summary>Use XMP for non-date document properties. Preserve raw
        /// Info inspection and the two permitted document dates.</summary>
        IgnoreLegacyDocumentInfo = 2,
        /// <summary>Ignore ViewArea, ViewClip, PrintArea and PrintClip.</summary>
        IgnoreLegacyPagePreferences = 4,
        /// <summary>Ignore ExtGState TR and TR2. Soft-mask TR and the current
        /// halftone's TransferFunction remain independent.</summary>
        IgnoreLegacyTransferFunctions = 8,
        /// <summary>Ignore Launch platform dictionaries and old platform
        /// filenames in ImportData. Preserve portable F and UF entries.</summary>
        IgnorePlatformActionTargets = 16,
        /// <summary>Omit stored traps and plate groupings from active
        /// production. Retain the original metadata for inspection and
        /// decline OPI replacement proofs and stored trap selection.</summary>
        IgnoreLegacyPrepress = 32,
        /// <summary>Use only UF and F for embedded file data. Preserve
        /// file metadata while declining platform-only payloads and
        /// historical Mac resource forks.</summary>
        IgnorePlatformFileData = 64,
        /// <summary>For PDF 2.0 require a complete, successful validation
        /// before returning a document. Decline recognized deprecations
        /// except required reader behavior and enable the supported
        /// suppression flags. Requires a supported version and fixed bytes.</summary>
        RejectKnownDeprecations = 128,
        /// <summary>Combine the supported presentation and action policies.</summary>
        IgnoreSelectedDeprecations = IgnoreLegacyFormsAndMedia | IgnoreLegacyDocumentInfo |
            IgnoreLegacyPagePreferences | IgnoreLegacyTransferFunctions | IgnorePlatformActionTargets |
            IgnoreLegacyPrepress | IgnorePlatformFileData
    }

    /// <summary>Controls deprecation handling in the checked PDF writers.</summary>
    public enum Pdf20WritingPolicy
    {
        Compatibility,
        /// <summary>Reject the whole PDF 2.0 candidate, including preserved
        /// entries, if validation recognizes a deprecated feature. The
        /// mandatory crypt filter Length is reported and validated.</summary>
        RejectKnownDeprecations
    }

    public sealed partial class PdfDocument
    {
        /// <summary>Open with a presentation policy. Physical feature checks
        /// such as HasXfa continue to protect signing and other edit paths.</summary>
        public static PdfDocument Open(Stream stream, string? password, Pdf20ReadingPolicy policy)
            => Open(stream, password, policy, default);

        public static PdfDocument Open(Stream stream, string? password, Pdf20ReadingPolicy policy,
            CancellationToken cancellationToken)
            => OpenWithPolicy(stream, password, null, policy, cancellationToken);

        public static PdfDocument Open(string path, string? password, Pdf20ReadingPolicy policy)
            => Open(path, password, policy, default);

        public static PdfDocument Open(string path, string? password, Pdf20ReadingPolicy policy,
            CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            using var stream = File.OpenRead(path);
            return Open(stream, password, policy, cancellationToken);
        }

        public static PdfDocument OpenWithCertificate(Stream stream, X509Certificate2 certificate,
            Pdf20ReadingPolicy policy) => OpenWithCertificate(stream, certificate, policy, default);

        public static PdfDocument OpenWithCertificate(Stream stream, X509Certificate2 certificate,
            Pdf20ReadingPolicy policy, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(certificate);
            return OpenWithPolicy(stream, null, certificate, policy, cancellationToken);
        }

        /// <summary>Apply a presentation policy to a document with caller-supplied
        /// external bytes. The policy never grants access to a file or URI.
        /// Strict preflight requires fixed inputs, including before edition detection.</summary>
        public static PdfDocument OpenWithExternalStreams(Stream stream, IEnumerable<PdfExternalStream> inputs,
            Pdf20ReadingPolicy policy, string? password = null, X509Certificate2? recipient = null)
            => OpenWithExternalStreams(stream, inputs, policy, password, recipient, default);

        public static PdfDocument OpenWithExternalStreams(Stream stream, IEnumerable<PdfExternalStream> inputs,
            Pdf20ReadingPolicy policy, string? password, X509Certificate2? recipient,
            CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(inputs);
            return OpenWithPolicy(stream, password, recipient, policy, cancellationToken, inputs);
        }

        static PdfDocument OpenWithPolicy(Stream stream, string? password, X509Certificate2? certificate,
            Pdf20ReadingPolicy policy, CancellationToken token, IEnumerable<PdfExternalStream>? inputs = null)
        {
            ArgumentNullException.ThrowIfNull(stream);
            if ((policy & ~(Pdf20ReadingPolicy.IgnoreSelectedDeprecations | Pdf20ReadingPolicy.RejectKnownDeprecations)) != 0)
                throw new ArgumentOutOfRangeException(nameof(policy));
            token.ThrowIfCancellationRequested();
            var external = inputs == null ? null : ExternalInputs(inputs);
            if ((policy & Pdf20ReadingPolicy.RejectKnownDeprecations) != 0) RequireFixedInputs(external);
            var source = ReadSource(stream, password, certificate, null, external);
            return PreparePolicyDocument(source, password, certificate, policy, token)
                .PrepareSignedHistory(password, certificate);
        }

        static void RequireFixedInputs(Dictionary<Reference, ExternalInput>? inputs)
        {
            // A callback could return a different content program on a later
            // decode. Freezing it would also violate the file's volatility flag.
            if (inputs != null && inputs.Values.Any(v => v.Acquire != null))
                throw new NotSupportedException("Deprecation preflight requires fixed external stream bytes.");
        }

        static PdfDocument PreparePolicyDocument(PdfFile source, string? password, X509Certificate2? certificate,
            Pdf20ReadingPolicy policy, CancellationToken token = default)
        {
            // Inspect the same private bytes with separate caches and ordinary
            // diagnostic semantics. No actions, scripts or host callbacks run.
            // Retain the requested policy for children, even in a 1.7 parent.
            if ((policy & Pdf20ReadingPolicy.RejectKnownDeprecations) != 0)
            {
                if (!source.VersionCompatibility.Supported)
                    throw new NotSupportedException("Deprecation preflight requires a supported PDF declaration.");
                if (source.Version == "2.0")
                {
                    RequireFixedInputs(source.ExternalInputs);
                    var report = ValidateFile(checks => source.ForDeprecationCheck(checks, password, certificate),
                        password, certificate, token, true, null);
                    if (report.EffectiveVersion != source.Version)
                        throw new InvalidDataException("Unable to confirm the effective PDF edition.");
                    CheckDeprecations(report, reading: true);
                    policy |= Pdf20ReadingPolicy.IgnoreSelectedDeprecations;
                }
            }
            token.ThrowIfCancellationRequested();
            source.ReadingPolicy = policy;
            return new PdfDocument(source, initializeXfa: !source.IgnoreLegacyFormsAndMedia);
        }

        // Keep the inspection APIs independent of production decisions.
        // In particular, edit and signature guards inspect the physical page.
        internal bool IgnoreLegacyPrepress => file.Suppresses(Pdf20ReadingPolicy.IgnoreLegacyPrepress);
        internal IReadOnlyList<PdfPageSeparation> ActiveSeparations(int page) =>
            IgnoreLegacyPrepress ? [] : PageSeparations(page);
        internal IReadOnlyList<PdfTrapNetwork> ActiveTraps(int page) =>
            IgnoreLegacyPrepress ? [] : TrapNetworks(page);

        /// <summary>Validate the complete bytes produced by any PDF writer
        /// before committing a self-contained file to an empty destination.
        /// The producer remains responsible for authorization and signatures.
        /// A failed or incomplete check leaves the destination untouched.</summary>
        public static PdfValidationReport WriteCheckedOutput(Pdf20WritingPolicy policy, Stream output,
            ReadOnlyMemory<byte> candidate, string? password = null, X509Certificate2? recipient = null,
            CancellationToken cancellationToken = default)
        {
            if (!Enum.IsDefined(policy)) throw new ArgumentOutOfRangeException(nameof(policy));
            CheckNewOutput(output);
            cancellationToken.ThrowIfCancellationRequested();
            if (candidate.Length is 0 or > 256 * 1024 * 1024)
                throw new InvalidDataException("Invalid proposed PDF output size.");
            // The caller may own a mutable buffer. Validate and emit the
            // same snapshot, including any earlier revisions and signatures.
            var snapshot = candidate.ToArray();
            var report = ValidateFile(checks => new PdfFile(snapshot, password, recipient, diagnostics: checks),
                password, recipient, cancellationToken, true, null);
            if (policy == Pdf20WritingPolicy.RejectKnownDeprecations) CheckDeprecations(report);
            if (report.Recovered || report.Outcome != "NoViolationsDetected")
                throw new InvalidDataException("Unable to validate the proposed PDF output. " +
                    (report.Issues.FirstOrDefault(i => i.Severity is "Error" or "Limitation")?.Code ??
                        "Check revision structure."));
            cancellationToken.ThrowIfCancellationRequested();
            output.Write(snapshot);
            return report;
        }

        static void CheckDeprecations(PdfValidationReport result, bool reading = false)
        {
            if (result.EffectiveVersion != "2.0") return;
            // 7.6.6 and EC3 #184 require the deprecated Length entry on
            // crypt filters. Keep its advisory and validate the handler's
            // units independently. This exception does not cover encryption.Length.
            // The reader must also select the first recognized blend mode
            // (11.6.3) and apply the Korea1 Unicode mapping (9.10.2).
            // Neither exception permits creating these entries in a new file.
            bool Required(PdfDeprecatedFeature f) =>
                f is { Role: "CryptFilter" or "CryptFilterPublicKey", Key: "Length" } ||
                reading && f is ({ Role: "GraphicsStateParameter", Key: "BM", Value: null } or
                    { Role: "CIDSystemInfo", Key: "Ordering", Value: "Korea1" });
            if (result.DeprecatedFeatures.FirstOrDefault(f => !Required(f)) is { } deprecated)
                throw new InvalidDataException("A PDF 2.0 revision contains a deprecated feature at " +
                    deprecated.Role + "/" + deprecated.Key + ".");
            // These advisories depend on decoded signature data or
            // relationships between objects, beyond keyed graph entries.
            if (result.Issues.Concat(result.PortabilityAdvice).FirstOrDefault(i =>
                    i.Code is "DeprecatedSignature" or "GroupedLinks" or "SignatureDigestDeprecated" or
                        "ArtworkResources") is { } advice)
                throw new InvalidDataException("A PDF 2.0 revision contains a deprecated feature (" + advice.Code + ").");
            // Ordinary revision checks can preserve some reported limitations.
            // An opt-in strict check never interprets missing evidence as success.
            if (result.Recovered || result.Outcome != "NoViolationsDetected" ||
                result.HistoricalFiles.Any(f => !f.Completed))
                throw new InvalidDataException("Unable to complete PDF 2.0 deprecation preflight. " +
                    (result.Issues.FirstOrDefault(i => i.Severity is "Error" or "Limitation")?.Code ??
                        "Check revision structure."));
        }

        /// <summary>Apply a policy to the reopened candidate before writing
        /// any bytes. An upgrade is checked under its new effective version.</summary>
        public PdfValidationReport WriteCheckedIncrementalCopy(Pdf20WritingPolicy policy, Stream output,
            PdfRevisionEdit edit, string? password = null, X509Certificate2? recipient = null,
            CancellationToken cancellationToken = default)
        {
            if (!Enum.IsDefined(policy)) throw new ArgumentOutOfRangeException(nameof(policy));
            return WriteSave(output, edit, true, password, recipient, cancellationToken,
                policy == Pdf20WritingPolicy.RejectKnownDeprecations)!;
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        // Selected before opening the first page. Shared across interpreters
        // for the same document, including print, hit testing and deferred reads.
        internal Pdf20ReadingPolicy ReadingPolicy { get; set; }
        internal PdfFile ForDeprecationCheck(PdfDiagnostics checks, string? password, X509Certificate2? certificate) =>
            new(OriginalBytes, password, certificate, diagnostics: checks, external: external);
        internal bool Suppresses(Pdf20ReadingPolicy policy) =>
            (ReadingPolicy & policy) != 0 && Version == "2.0";
        internal bool IgnorePlatformFileData => Suppresses(Pdf20ReadingPolicy.IgnorePlatformFileData);

        // Table 44 (1.7) and Table 43 (2.0). Preserve each consumer's
        // compatibility order. Physical inventories retain all original keys.
        static readonly string[] PortableFileKeys = ["UF", "F"];
        static readonly string[] AllFileKeys = ["UF", "F", "Unix", "DOS", "Mac"];
        static readonly string[] AllMediaKeys = ["UF", "F", "DOS", "Mac", "Unix"];
        internal IReadOnlyList<string> FileKeys(bool media = false, bool physical = false) =>
            !physical && IgnorePlatformFileData ? PortableFileKeys : media ? AllMediaKeys : AllFileKeys;

        internal bool IgnoreLegacyFormsAndMedia => Suppresses(Pdf20ReadingPolicy.IgnoreLegacyFormsAndMedia);
        internal bool IgnoreLegacyMedia(string subtype) =>
            IgnoreLegacyFormsAndMedia && subtype is "Movie" or "Sound";

        internal string? IgnoredLegacyAnnotation(Dict annotation)
        {
            if (!Suppresses(Pdf20ReadingPolicy.IgnoreLegacyFormsAndMedia | Pdf20ReadingPolicy.IgnoreLegacyPrepress))
                return null;
            var subtype = Name(annotation.Get("Subtype"));
            if (subtype == "TrapNet" && Suppresses(Pdf20ReadingPolicy.IgnoreLegacyPrepress)) return subtype;
            return IgnoreLegacyMedia(subtype) ? subtype : null;
        }
    }
}
