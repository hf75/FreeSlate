using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A finding from one implemented check. Page numbers start at 1. ObjectNumber refers to the current revision.</summary>
public sealed record PdfValidationIssue(string Clause, string Code, string Message, string Severity,
    int? Page, int? ObjectNumber, int? ByteOffset);

/// <summary>Attempts to report a finding after the current revision's retention
/// limit. Repeated attempts count separately. Additional categories beyond the
/// first 128 are grouped as Other by severity.</summary>
public sealed record PdfOmittedIssueGroup(string Clause, string Code, string Severity, int Count,
    int? FirstPage, int? FirstObjectNumber);

/// <summary>File structure in an earlier prefix. Object numbers and offsets refer to
/// that prefix. No prior content programs, actions or scripts are run.</summary>
public sealed record PdfHistoricalFileReport(int Number, int? ByteLength, string? HeaderVersion,
    string? EffectiveVersion, int ObjectsExamined, bool Recovered, int OmittedIssues,
    IReadOnlyList<PdfValidationIssue> Issues)
{
    public bool Completed => !Recovered && OmittedIssues == 0 && !Issues.Any(x => x.Severity == "Limitation");
    public string Outcome => Issues.Any(x => x.Severity == "Error") ? "ViolationsFound" :
        !Completed ? "Incomplete" : "NoViolationsDetected";
}

/// <summary>Diagnostic results for one input. No finding is a statement of ISO certification.</summary>
public sealed record PdfValidationReport(string? HeaderVersion, string? EffectiveVersion,
    int ObjectsExamined, int PageCount, int PagesExamined, bool Recovered, int OmittedIssues,
    IReadOnlyList<PdfValidationIssue> Issues)
{
    public int RevisionCount { get; init; }
    public int IssueCapacity { get; init; } = PdfDiagnostics.IssueCapacity;
    public IReadOnlyList<PdfOmittedIssueGroup> OmittedIssueGroups { get; init; } = [];
    /// <summary>Fingerprint of an explicitly supplied proof profile, if any.</summary>
    public string? CmykProofProfileSha256 { get; init; }
    public IReadOnlyList<PdfLocalFontCheck> LocalFonts { get; init; } = [];
    public PdfXfaInspection? Xfa { get; init; }
    public PdfFilterInspection? Filters { get; init; }
    public PdfImageInspection? Images { get; init; }
    public PdfMeasurementInspection? Measurements { get; init; }
    public PdfAnnotationInspection? Annotations { get; init; }
    public PdfAttachmentInspection? Attachments { get; init; }
    public IReadOnlyDictionary<string,int> ContentOperators { get; init; } = new Dictionary<string,int>();
    public IReadOnlyList<PdfContentProgramSummary> ContentPrograms { get; init; } = [];
    public int HeaderByteOffset { get; init; }
    public int VersionRolesExamined { get; init; }
    public int VersionEntriesExamined { get; init; }
    public IReadOnlyList<PdfDeprecatedFeature> DeprecatedFeatures { get; init; } = [];
    public IReadOnlyList<PdfExtensionFeature> ExtensionFeatures { get; init; } = [];
    public IReadOnlyList<PdfExtensionCheck> ExtensionChecks { get; init; } = [];
    public IReadOnlyList<PdfDeveloperName> DeveloperNames { get; init; } = [];
    public int DeveloperNamesOmitted { get; init; }
    public IReadOnlyList<PdfNameRegistrationCheck> NameRegistrationChecks { get; init; } = [];
    /// <summary>Earlier structural checks in chronological order. ValidateRevision
    /// inspects a single save, so this collection is empty in its result.</summary>
    public IReadOnlyList<PdfHistoricalFileReport> HistoricalFiles { get; init; } = [];
    /// <summary>First example of each portability concern. Advice never
    /// counts against the issue budget or changes the outcome of validation.</summary>
    public IReadOnlyList<PdfValidationIssue> PortabilityAdvice { get; init; } = [];
    public string Outcome => Issues.Any(x => x.Severity == "Error") ||
        OmittedIssueGroups.Any(x => x.Severity == "Error") ? "ViolationsFound" :
        !Completed ? "Incomplete" : "NoViolationsDetected";
    public bool Completed => !Issues.Any(x => x.Severity == "Limitation") &&
        OmittedIssues == 0 && PagesExamined == PageCount && PageCount > 0;
    public string Scope => "Implemented file, object, structure and page checks only. No ISO conformance verdict.";
}

sealed class PdfDiagnostics
{
    internal FreeSlate.Fonts.FontLocator? Fonts { get; set; }
    internal List<PdfLocalFontCheck> LocalFonts { get; } = [];
    // The catalog can upgrade a 1.x header. Wait for that decision before
    // diagnosing a literal brace seen while loading the trailer or catalog.
    bool pendingNameBrace;
    public void NameBrace()
    {
        if (Effective == null) pendingNameBrace = true;
        else if (Effective == "1.7")
            Add("7.3.5", "NameDelimiter", "A brace in a PDF 1.7 name must be hex escaped.");
    }

    public void SetEdition(string version)
    {
        Effective = version;
        if (pendingNameBrace) NameBrace();
        if (pendingIdentifiers != null)
        {
            var owner = ObjectNumber;
            foreach (var (header,number) in pendingIdentifiers)
            {
                ObjectNumber = number;
                IdentifierSpelling(header);
            }
            ObjectNumber = owner;
            pendingIdentifiers = null;
        }
    }

    // EC3 #379 is a rule for object identifiers, including the pair
    // preceding R. Ordinary integer operands retain the broader grammar.
    // The catalog (or its incoming reference) can itself change the edition.
    Dictionary<bool,int?>? pendingIdentifiers;
    public void IdentifierSpelling(bool header)
    {
        if (Effective == null)
            (pendingIdentifiers ??= []).TryAdd(header,ObjectNumber);
        else if (Effective=="2.0")
            Add("7.3.10",header ? "ObjectNumber" : "ReferenceSyntax",
                "Use unpadded decimal digits without a sign for object and generation numbers.");
        else Advise("IdentifierSpelling","Prefer unpadded decimal object identifiers without signs.",
            clause:"7.3.10");
    }

    public CancellationToken Cancellation { get; init; }
    // Large tagged documents can require one distinct finding for every
    // table or figure. Keep a bound on both report and deduplication state.
    internal const int IssueCapacity = 8192;
    internal int Capacity { get; init; } = IssueCapacity;
    internal PdfColorProfile? CmykProofProfile { get; init; }
    readonly Dictionary<(string Clause, string Code, string Severity), (int Count, int? Page, int? ObjectNumber)> omittedGroups = [];
    readonly List<PdfValidationIssue> issues = [];
    readonly HashSet<PdfValidationIssue> seen = [];
    readonly Dictionary<string, PdfValidationIssue> advice = [];
    public void Advise(string code, string message, int? number = null, string clause = "C.2")
    {
        if (!advice.ContainsKey(code))
            advice.Add(code, new(clause, code, message, "Advice", Page, number ?? ObjectNumber, null));
    }
    // A cross-reference stream can be read before the catalog upgrades
    // the header version. Assign the edition-specific clause at reporting.
    public void RecoveryAdvice(string code, string message, int offset)
    {
        if (!advice.ContainsKey(code))
            advice.Add(code, new("C.4", code, message, "Advice", Page, ObjectNumber, offset));
    }
    public int? Page, ObjectNumber;
    public int HeaderByteOffset;
    public string? Header, Effective;
    public int Objects, Pages, Rendered, Omitted, RevisionCount;
    public bool Recovered;
    public readonly List<PdfHistoricalFileReport> History = [];
    public readonly List<PdfExtensionCheck> ExtensionChecks = [];
    public readonly FilterStatistics Filters = new();
    public readonly ImageStatistics Images = new();
    public PdfMeasurementInspection? Measurements;
    public PdfAnnotationInspection? Annotations;
    public PdfAttachmentInspection? Attachments;
    public readonly ContentStatistics Programs = new();
    public PdfXfaInspection? Xfa;
    public int RolesExamined, VersionEntriesExamined;
    public PdfDeprecatedFeature[] DeprecatedFeatures = [];
    public PdfExtensionFeature[] ExtensionFeatures = [];
    public PdfDeveloperName[] DeveloperNames = [];
    public int DeveloperNamesOmitted;
    public readonly RegistrationAudit Registrations = new();

    public void Add(string clause, string code, string message, string severity = "Error", int? offset = null)
    {
        // Processor limitations are addressed in different chapters in the two editions.
        if (clause == "6.3" && severity == "Limitation" && (Effective ?? Header)?.StartsWith("1.") == true)
            clause = "2.2";
        if (issues.Count == Capacity)
        {
            if (Omitted == int.MaxValue) return;
            Omitted++;
            var key = (clause, code, severity);
            if (omittedGroups.Count >= 128 && !omittedGroups.ContainsKey(key))
                key = ("", "Other", severity);
            omittedGroups[key] = omittedGroups.TryGetValue(key, out var group)
                ? (group.Count + 1, group.Page, group.ObjectNumber) : (1, Page, ObjectNumber);
            return;
        }
        var issue = new PdfValidationIssue(clause, code, message.Length <= 640 ? message : message[..640],
            severity, Page, ObjectNumber, offset);
        if (seen.Add(issue)) issues.Add(issue);
    }

    // A processing budget can be reached while reading the directory itself.
    // Apply the same distinction before recovery and when recording the result.
    // Match a separate word so errors about delimiters stay syntax errors.
    internal static bool IsProcessingLimit(Exception ex) => ex is NotSupportedException ||
        ContainsWord(ex.Message,"limit") || ContainsWord(ex.Message,"budget");

    static bool ContainsWord(ReadOnlySpan<char> text,ReadOnlySpan<char> word)
    {
        while (!text.IsEmpty)
        {
            int at=text.IndexOf(word,StringComparison.OrdinalIgnoreCase);
            if (at<0) return false;
            int end=at+word.Length;
            if ((at==0 || !char.IsLetterOrDigit(text[at-1])) &&
                (end==text.Length || !char.IsLetterOrDigit(text[end]))) return true;
            text=text[end..];
        }
        return false;
    }

    public void Failure(Exception ex)
    {
        if (ex is UnauthorizedAccessException or CryptographicException)
            Add("7.6", "CredentialsRequired", "Could not open protected data with the supplied credentials.", "Limitation");
        else if (IsProcessingLimit(ex))
            Add("6.3", "ProcessingLimit", ex.Message, "Limitation");
        else if (ex is InvalidDataException or EndOfStreamException)
            Add("7", "InvalidData", ex.Message);
        else Add("6.3", "ProcessingFailed", ex.Message, "Limitation");
    }

    public static bool CanReport(Exception ex) => ex is InvalidDataException or NotSupportedException or
        EndOfStreamException or UnauthorizedAccessException or CryptographicException or ArithmeticException or
        ArgumentException or FormatException or IndexOutOfRangeException or InvalidOperationException;

    public PdfValidationReport Report() => new(Header, Effective, Objects, Pages, Rendered, Recovered, Omitted, issues.AsReadOnly())
        { RevisionCount = RevisionCount, Xfa = Xfa, Filters = Filters.Summary(), Images = Images.Summary(), Measurements = Measurements, Annotations = Annotations, Attachments = Attachments, HistoricalFiles = History.AsReadOnly(), ContentPrograms = Programs.Summary(),
          HeaderByteOffset = HeaderByteOffset, VersionRolesExamined = RolesExamined, VersionEntriesExamined = VersionEntriesExamined,
          LocalFonts = LocalFonts.AsReadOnly(),
          IssueCapacity = Capacity, CmykProofProfileSha256 = CmykProofProfile is { } profile
              ? Convert.ToHexString(SHA256.HashData(profile.Encoding)) : null,
          OmittedIssueGroups = omittedGroups.Select(g => new PdfOmittedIssueGroup(
              g.Key.Clause, g.Key.Code, g.Key.Severity, g.Value.Count, g.Value.Page, g.Value.ObjectNumber)).ToArray(),
          ContentOperators = Programs.Operators.AsReadOnly(),
          DeprecatedFeatures = Programs.OldFill is { } fill ? [..DeprecatedFeatures,fill] : DeprecatedFeatures,
          ExtensionFeatures = ExtensionFeatures,
          DeveloperNames = DeveloperNames, DeveloperNamesOmitted = DeveloperNamesOmitted,
          NameRegistrationChecks = Registrations.Snapshot(),
          ExtensionChecks = ExtensionChecks.AsReadOnly(), PortabilityAdvice = advice.Values
              .Select(a => a.Clause == "C.4" && (Effective ?? Header) != "2.0" ? a with { Clause = "C.2" } : a)
              .ToArray() };
}

public sealed partial class PdfDocument
{
    /// <summary>Check an input independently of ordinary rendering. Includes indexed objects not used by a visible page.
    /// No actions, external references or scripts are run. Does not verify certificate trust or claim full ISO coverage.</summary>
    public static PdfValidationReport Validate(string path, string? password = null, CancellationToken cancellationToken = default)
    {
        using var stream = File.OpenRead(path);
        return Validate(stream, password, cancellationToken);
    }

    /// <summary>Read from the current position. The caller retains the stream.</summary>
    public static PdfValidationReport Validate(Stream stream, string? password = null, CancellationToken cancellationToken = default)
        => ValidateCore(stream, password, null, cancellationToken);

    public static PdfValidationReport ValidateWithCertificate(Stream stream, X509Certificate2 certificate,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(certificate);
        return ValidateCore(stream, null, certificate, cancellationToken);
    }

    static PdfValidationReport ValidateCore(Stream stream, string? password, X509Certificate2? certificate,
        CancellationToken token, bool checkVersionChain = true, Dictionary<Reference,ExternalInput>? external = null,
        Action<PdfDocument>? inspect = null)
    {
        ArgumentNullException.ThrowIfNull(stream);
        return ValidateFile(checks=>ReadSource(stream,password,certificate,checks,external),
            password,certificate,token,checkVersionChain,inspect);
    }

    static PdfValidationReport ValidateFile(Func<PdfDiagnostics,PdfFile> read,string? password,
        X509Certificate2? certificate,CancellationToken token,bool checkVersionChain,Action<PdfDocument>? inspect,
        PdfValidationOptions? options = null)
    {
        token.ThrowIfCancellationRequested();
        var result = new PdfDiagnostics
        {
            Cancellation = token,
            Fonts = options?.Fonts,
            Capacity = options?.IssueCapacity ?? PdfDiagnostics.IssueCapacity,
            CmykProofProfile = options?.CmykProofProfile
        };
        bool inspecting = false;
        try
        {
            var file = read(result);
            result.RevisionCount = file.Revisions.Count;
            PdfDocument? OpenPages()
            {
                try { return new PdfDocument(file).PrepareSignedHistory(password,certificate); }
                catch (Exception ex) when (PdfDiagnostics.CanReport(ex))
                {
                    result.Failure(ex);
                    result.Page = result.ObjectNumber = null;
                    result.Add("7.7.3","PageTreeUnavailable",
                        "The page layout could not be constructed. Continuing with independent file checks.","Limitation");
                    return null;
                }
            }
            using var doc = OpenPages();
            if (doc != null) doc.ProofProfile = options?.CmykProofProfile;
            result.Pages = doc?.PageCount ?? 0;
            var reported = new HashSet<string>();
            void Read(Action read)
            {
                token.ThrowIfCancellationRequested();
                try { read(); }
                catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { result.Failure(ex); }
                if (reported.Count == file.Warnings.Count) return;
                foreach (var warning in file.Warnings)
                    if (reported.Add(warning) && warning != "Rebuilt damaged cross-reference index")
                        result.Add("6.3", "ReaderWarning", warning, "Limitation");
            }
            Read(() => file.CheckIndexedObjects(token));
            if (checkVersionChain) Read(() => file.CheckVersionChain(password, certificate, token));
            if (doc == null)
            {
                Read(() => file.CheckLookupTrees(token));
                Read(file.CaptureExtensionChecks);
                return result.Report();
            }
            Read(() => doc.CheckLinearization(result));
            Read(() => file.CheckFormFields(token));
            Read(() => doc.ValidateSignatures(result, token));
            Read(() => doc.CheckAppliedSeeds(result,token));
            Read(() => doc.ValidateAttestation(result));
            Read(() => _ = doc.SignatureRestrictions);
            Read(() => _ = doc.DocumentSecurityStore);
            Read(() => doc.ValidateSignedChanges(result, password, certificate, token));
            Read(() => file.CheckEditions(token));
            Read(() => file.CheckAnnotations(token));
            Read(() => doc.ValidateTraps(result));
            Read(() => doc.ValidateIntents(result));
            Read(doc.CheckParts);
            Read(doc.CheckWebCapture);
            Read(doc.CheckPageSeparations);
            Read(doc.CheckBoundaryStyles);
            Read(() => file.CheckNavigation(doc,token));
            // Register hidden page templates before checking their local resources.
            Read(() => file.CheckLookupTrees(token));
            // Reference XObjects may contain direct file specifications.
            Read(() => file.CheckGraphicsResources(doc.PageCount > 0 ? doc.Page(1) : null, token));
            // Record the actual AF and MCAF scopes before applying conditional stream rules.
            Read(() =>
            {
                foreach (var attachment in doc.Attachments)
                {
                    token.ThrowIfCancellationRequested();
                    if (attachment.HasThumbnail) _ = doc.AttachmentThumbnail(attachment.Index);
                }
            });
            Read(() => file.CheckAttachments(token));
            Read(() => doc.CheckMetadata(result, token));
            Read(() => file.CheckFunctions(token));
            Read(() => file.CheckHalftones(token));
            Read(() => file.CheckDctImages(token));
            Read(() => file.CheckImageObjects(token));
            Read(() => file.CheckMeasurements(token));
            Read(() => _ = doc.Structure);
            if (doc.HasXfa) Read(() => doc.CheckXfaPackets(result, token));
            Read(() => _ = doc.Fields);
            if (doc.HasXfa) Read(() => doc.CheckXfaBindings(result, token));
            Read(() => _ = doc.Collection);
            Read(() => _ = doc.ViewerPreferences);
            Read(() => _ = doc.Articles);
            Read(() => _ = doc.DocumentActions);
            Read(() =>
            {
                _ = doc.ResolveRequirementHandlers();
                foreach (var item in doc.RequirementAssessment.Results)
                {
                    if (item.Support == "Supported") continue;
                    var requirement = item.Requirement;
                    result.ObjectNumber = requirement.ObjectNumber;
                    result.Add(doc.Version == "2.0" ? "12.11" : "12.10", "DocumentRequirement",
                        $"Requirement /{requirement.Kind} is {item.Support}. Applied penalty {item.AppliedPenalty}. Validation does not execute handlers.", "Limitation");
                }
                result.ObjectNumber = null;
                if (!doc.RequirementAssessment.CanPresent)
                    result.Add("12.11.6", "DocumentPresentation", "Unmet requirements exceed 100 points. Only diagnostic checks continue.", "Limitation");
            });
            Read(() => _ = doc.Title);
            for (int i = 1; i <= doc.PageCount && !file.DecodeBudgetExceeded; i++)
            {
                result.Page = i;
                result.ObjectNumber = doc.Page(i).Page.Number;
                Read(() => _ = doc.PageThumbnail(i));
                Read(() => _ = doc.PageActions(i));
                var page = doc.Page(i);
                file.BeginPageResources(page);
                bool rendered = false, appearances = false;
                Read(() =>
                {
                    doc.ReadPage(i);
                    file.StructureItems?.Finish(page.Page);
                    result.Rendered++;
                    rendered = true;
                });
                Read(() =>
                {
                    doc.CheckOtherAppearances(i, token);
                    appearances = true;
                });
                Read(() => file.EndPageResources(page,rendered && appearances));
            }
            result.Page = result.ObjectNumber = null;
            if (file.DecodeBudgetExceeded)
                result.Add("6.3", "DecodeBudget", "Further content checks stopped at the document decode budget.", "Limitation");
            else if (doc.PageCount > 0) Read(() => file.CheckUnusedForms(doc.Page(1), doc.fonts, token));
            if (!file.DecodeBudgetExceeded) Read(() => file.CheckUnusedFontMappings(token));
            if (!file.DecodeBudgetExceeded) Read(() => file.CheckFilterData(token));
            Read(file.CaptureExtensionChecks);
            // The private visitor may collect child inputs before disposal. Keep
            // caller credential callbacks out of the parent validation result.
            inspecting = true;
            inspect?.Invoke(doc);
        }
        catch (Exception ex) when (!inspecting && PdfDiagnostics.CanReport(ex)) { result.Failure(ex); }
        return result.Report();
    }
}
