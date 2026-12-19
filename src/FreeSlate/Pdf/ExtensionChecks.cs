using System.Collections.Frozen;
using System.Text.Json;
using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>Assessment of one developer declaration or a used ISO extension that
    /// lacks a declaration. Ordinals are one based. No document URLs are returned.
    /// Counts refer to parameter checks, cryptographic operations and failures.
    /// They make no statement about a certificate's trust or a signer's identity.</summary>
    public sealed record PdfExtensionCheck(int? Ordinal, string Prefix, string Registration, int? ExtensionLevel,
        string? Specification, bool? MatchesKnownDeclaration, int ParameterChecks, int VerifiedUses,
        int FailedUses, int IncompleteUses)
    {
        public string? WideExtensionLevel { get; init; }
        public string Usage => FailedUses != 0 ? "Failed" : IncompleteUses != 0 ? "Incomplete" :
            VerifiedUses != 0 ? "Verified" : ParameterChecks != 0 ? "ParametersChecked" :
            Specification == null ? "Unknown" : "NoObservedUse";
    }

    /// <summary>Case-sensitive four-byte prefix lookup in the shipped Adobe snapshot.
    /// Older registrations can be private. No name or file is sent to a registry.</summary>
    public static partial class PdfDeveloperRegistry
    {
        static readonly FrozenSet<string> prefixes = Load();

        static FrozenSet<string> Load()
        {
            using var stream = typeof(PdfDeveloperRegistry).Assembly.GetManifestResourceStream("PdfDeveloperPrefixes.json")
                ?? throw new InvalidOperationException("Missing PDF developer prefix snapshot.");
            using var doc = JsonDocument.Parse(stream);
            return doc.RootElement.GetProperty("prefixes").EnumerateArray().Select(e=>e.GetString()!)
                .ToFrozenSet(StringComparer.Ordinal);
        }

        public static string Lookup(string prefix)
        {
            ArgumentNullException.ThrowIfNull(prefix);
            if (prefix.Length != 4 || prefix.Any(c=>c > 255)) return "InvalidLengthOrEncoding";
            return prefixes.Contains(prefix) ? "PublicListing" : "Unverified";
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        sealed class UseCounts
        {
            internal int Parameters, Verified, Failed, Incomplete;
        }
        readonly Dictionary<int,UseCounts> extensionUses = [];

        // Record the feature at the point of use, independently of whether
        // the catalog declared it. Do not infer use from ExtensionLevel.
        internal void ExtensionOperation(int level, bool? verified = null, bool incomplete = false)
        {
            if (diagnostics == null) return;
            if (!extensionUses.TryGetValue(level, out var item)) extensionUses[level] = item = new();
            if (incomplete) item.Incomplete++;
            else if (verified == true) item.Verified++;
            else if (verified == false) item.Failed++;
            else item.Parameters++;
        }

        internal void CaptureExtensionChecks()
        {
            if (extensionUses.Count == 0 && Catalog.Get("Extensions") == null) return;
            var report = diagnostics!;
            int ordinal = 0;
            var present = new HashSet<int>();
            foreach (var declaration in PdfDocument.DeclaredExtensions(this))
            {
                report.Cancellation.ThrowIfCancellationRequested();
                ordinal++;
                int? level = declaration.ExtensionLevel;
                var prefix = declaration.Prefix;
                UseCounts? uses = null;
                if (prefix == "ISO_" && level.HasValue)
                {
                    present.Add(level.Value);
                    extensionUses.TryGetValue(level.Value, out uses);
                }
                report.ExtensionChecks.Add(new(ordinal, prefix.Length == 4 ? prefix : "",
                    report.Registrations.Prefix(prefix), level, declaration.KnownSpecification, declaration.MatchesKnownDeclaration,
                    uses?.Parameters ?? 0,uses?.Verified ?? 0,uses?.Failed ?? 0,uses?.Incomplete ?? 0)
                    { WideExtensionLevel=declaration.WideExtensionLevel });
            }
            foreach (var (level, counts) in extensionUses.OrderBy(p=>p.Key))
            {
                if (present.Contains(level)) continue;
                report.ExtensionChecks.Add(new(null,"ISO_",report.Registrations.Prefix("ISO_"),level,
                    PdfDocument.IsoExtensionName(level), false,
                    counts.Parameters,counts.Verified,counts.Failed,counts.Incomplete));
            }
        }
    }
}
