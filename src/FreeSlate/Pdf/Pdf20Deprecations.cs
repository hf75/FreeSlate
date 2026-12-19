using System.Security.Cryptography.X509Certificates;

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
        /// <summary>Combine the supported presentation and action policies.</summary>
        IgnoreSelectedDeprecations = IgnoreLegacyFormsAndMedia | IgnoreLegacyDocumentInfo |
            IgnoreLegacyPagePreferences | IgnoreLegacyTransferFunctions | IgnorePlatformActionTargets |
            IgnoreLegacyPrepress | IgnorePlatformFileData
    }

    /// <summary>Controls deprecation handling in the checked revision writer.</summary>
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
            => OpenWithPolicy(stream, password, null, policy);

        public static PdfDocument Open(string path, string? password, Pdf20ReadingPolicy policy)
        {
            using var stream = File.OpenRead(path);
            return OpenWithPolicy(stream, password, null, policy);
        }

        public static PdfDocument OpenWithCertificate(Stream stream, X509Certificate2 certificate,
            Pdf20ReadingPolicy policy)
        {
            ArgumentNullException.ThrowIfNull(certificate);
            return OpenWithPolicy(stream, null, certificate, policy);
        }

        static PdfDocument OpenWithPolicy(Stream stream, string? password, X509Certificate2? certificate,
            Pdf20ReadingPolicy policy)
        {
            ArgumentNullException.ThrowIfNull(stream);
            if ((policy & ~Pdf20ReadingPolicy.IgnoreSelectedDeprecations) != 0)
                throw new ArgumentOutOfRangeException(nameof(policy));
            var source = ReadSource(stream, password, certificate, null);
            // Nested documents can have a different effective version.
            // Retain the requested policy and decide separately at each level.
            source.ReadingPolicy = policy;
            return new PdfDocument(source, initializeXfa: !source.IgnoreLegacyFormsAndMedia)
                .PrepareSignedHistory(password, certificate);
        }

        // Keep the inspection APIs independent of production decisions.
        // In particular, edit and signature guards inspect the physical page.
        internal bool IgnoreLegacyPrepress => file.Suppresses(Pdf20ReadingPolicy.IgnoreLegacyPrepress);
        internal IReadOnlyList<PdfPageSeparation> ActiveSeparations(int page) =>
            IgnoreLegacyPrepress ? [] : PageSeparations(page);
        internal IReadOnlyList<PdfTrapNetwork> ActiveTraps(int page) =>
            IgnoreLegacyPrepress ? [] : TrapNetworks(page);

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
