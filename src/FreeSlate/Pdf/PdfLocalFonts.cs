using System.Security.Cryptography.X509Certificates;
using System.Text;
using FreeSlate.Fonts;
using FreeSlate.Text;

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        /// <summary>Open with caller-selected local fonts, including in-memory faces.
        /// Embedded PDF programs retain priority. The caller owns the stream and certificate.</summary>
        public static PdfDocument OpenWithFonts(Stream stream, FontLocator fonts,
            string? password = null, X509Certificate2? certificate = null) =>
            OpenWithFonts(stream, fonts, password, certificate, null);

        /// <summary>Open with the chosen local font inventory and caller-provided
        /// encoded data for external streams. No PDF path or URI is opened.</summary>
        public static PdfDocument OpenWithFonts(Stream stream, FontLocator fonts,
            string? password, X509Certificate2? certificate, IEnumerable<PdfExternalStream>? externalStreams)
        {
            ArgumentNullException.ThrowIfNull(stream);
            ArgumentNullException.ThrowIfNull(fonts);
            var external = externalStreams == null ? null : ExternalInputs(externalStreams);
            var file = ReadSource(stream, password, certificate, null, external);
            file.SuppliedFonts = fonts;
            return new PdfDocument(file).PrepareSignedHistory(password, certificate);
        }
    }

    /// <summary>Evidence for a local face verified against PDF or standard metrics.
    /// Counts include repeated draws. Advances are in thousandths of an em.
    /// Matching metrics do not establish outline or font-file identity.</summary>
    public sealed class PdfLocalFontCheck(string name, string family, string source)
    {
        public string Name { get; } = name;
        public string Family { get; } = family;
        public string Source { get; } = source;
        public string Reference { get; internal init; } = "Declared";
        public string? StandardFace { get; internal init; }
        public int? ObjectNumber { get; internal init; }
        /// <summary>Used local glyphs whose unmodified advances match.</summary>
        public long Checked { get; internal set; }
        /// <summary>Separate count of local outlines transformed to the independently
        /// measured standard glyph box. Raw discrepancies remain in the maximum.</summary>
        public long FittedToStandardBox { get; internal set; }
        public int? FirstFittedCode { get; internal set; }
        public long Unverified { get; internal set; }
        public int? FirstUnverifiedCode { get; internal set; }
        /// <summary>Inkless spaces positioned exclusively by MissingWidth
        /// despite a different local advance. Excluded from Checked.</summary>
        public long BlankSpaceOverrides { get; internal set; }
        public double MaximumAdvanceDifference { get; internal set; }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal FontLocator? SuppliedFonts { get; set; }
        internal FontLocator LocalFonts => SuppliedFonts ?? Diagnostics?.Fonts ?? FontLocator.Default;
    }

    sealed partial class PdfFont
    {
        readonly FontLocator locator;
        readonly bool localSymbol;

        // A Windows Symbol font stores Adobe Symbol slots in the F000 page.
        // Resolve by the glyph name, even when Differences moves it. This
        // changes the selected outline only, never the extraction string.
        int SymbolCode(string? proc)
        {
            if (!localSymbol || face == null || string.IsNullOrEmpty(proc)) return -1;
            int slot = Array.IndexOf(PdfFontTables.Symbol, proc);
            if (slot < 0) return -1;
            uint id = face.GlyphFor(0xf000 + slot);
            return id != 0 && (slot == 32 || face.Outline(id).Length > 0) ? 0xf000 + slot : -1;
        }

        readonly string? standardModel;
        readonly PdfLocalFontCheck? localCheck;
        readonly string? substitution;
        internal static FontLocator Bundled => bundledFonts.Value;
        static readonly Lazy<FontLocator> bundledFonts = new(() =>
            new FontLocator([], [Path.Combine(AppContext.BaseDirectory, "Pdf", "Fonts")]));

        IEnumerable<FontFace> FamilyFaces(string family)
        {
            var installed = locator.Faces(family);
            if (locator != FontLocator.Default || OperatingSystem.IsBrowser()) return installed;
            return installed.Concat(bundledFonts.Value.Faces(family));
        }

        static string OriginalFamily(string stem) =>
            MetricTwins.Families.FirstOrDefault(x => x.Replace(" ", "").Equals(stem, StringComparison.OrdinalIgnoreCase)) ?? stem;

        // Keep ownership document-local. In particular a memory face's path
        // is an identifier, never a fallback file name if its bytes are missing.
        static FontData? OpenLocal(FontFace f)
        {
            if (f.Embedded != null)
                return f.Embedded.Value is { Length: > 0 } bytes ? new FontData(bytes, f.Path, f.Family) : null;
            return f.Variations is { Count: > 0 } axes ? new FontData(f.Path, f.Family, f.Index, axes) :
                new FontData(f.Path, f.Family, f.Index);
        }

        (FontData? Data, FontFace? Face, string Source) ResolveLocal(string? name, IEnumerable<string> families,
            bool bold, bool italic)
        {
            if (name is { Length: > 0 and <= 256 })
                foreach (var exact in locator.NamedFaces(name))
                    if (OpenLocal(exact) is { } data) return (data, exact, "LocalName");
            foreach (var family in families.Where(f => f.Length is > 0 and <= 256).Distinct(StringComparer.OrdinalIgnoreCase))
            {
                int Rank(FontFace f) => (f.Bold == bold ? 2 : 0) + (f.Italic == italic ? 1 : 0);
                foreach (var f in FamilyFaces(family).OrderByDescending(Rank))
                    if (OpenLocal(f) is { } data) return (data, f, "Family");
                foreach (var twin in MetricTwins.Of(family))
                    foreach (var f in FamilyFaces(twin.Family).OrderByDescending(Rank))
                    {
                        using var data = OpenLocal(f);
                        if (data != null)
                            return (data.StandingFor(MetricTwins.Metrics(family, f.Bold, f.Italic), twin), f, "MetricTwin");
                    }
            }
            return (null, null, "Missing");
        }

        void CheckLocalAdvance(int code, string? proc, string scalar, FontData? drawing, uint glyph, double width, bool fitted)
        {
            if (localCheck == null || checkingSimple == null || face == null) return;
            var check = localCheck;
            int value = scalar.Length == 0 ? -1 : scalar.EnumerateRunes().First().Value;
            int mapped = localSymbol && SymbolCode(proc) is >= 0 and var symbol ? symbol : value;
            bool known = widths.ContainsKey(code) || PdfFontTables.StandardWidth(Name,proc) >= 0;
            if (known && drawing == face && glyph != 0 && value >= 0 && scalar.Length == new Rune(value).Utf16SequenceLength &&
                face.HasGlyph(mapped) && face.GlyphFor(mapped) == glyph && face.UnitsPerEm > 0)
            {
                double difference = Math.Abs(width - face.GlyphAdvance(glyph) * 1000.0 / face.UnitsPerEm);
                if (double.IsFinite(difference))
                {
                    check.MaximumAdvanceDifference = Math.Max(check.MaximumAdvanceDifference, difference);
                    if (difference <= 1.000001)
                    {
                        check.Checked++;
                        return;
                    }
                    if (fitted)
                    {
                        if (check.FittedToStandardBox++ == 0)
                        {
                            check.FirstFittedCode = code;
                            checkingSimple.Diagnostics?.Advise("StandardGlyphFit",
                                "A substitute with a different advance was fitted to the standard glyph box.",
                                Definition.Number, "9.8.1");
                        }
                        return;
                    }
                    // Table 109 places codes outside the interval using MissingWidth.
                    // For a verified, inkless space that fully determines placement.
                    // Retain the discrepancy separately from matched advances.
                    if (code == 32 && proc == "space" && value == 32 && widths.Count != 0 &&
                        !widths.ContainsKey(code) && face.Outline(glyph).Length == 0)
                    {
                        if (check.BlankSpaceOverrides++ == 0)
                            checkingSimple.Diagnostics?.Advise("MissingWidth",
                                "An inkless space is positioned by MissingWidth. The local advance differs.",
                                Definition.Number, "9.8.1");
                        return;
                    }
                }
            }
            if (check.Unverified++ == 0)
            {
                check.FirstUnverifiedCode = code;
                checkingSimple.Warnings.Add(substitution!);
            }
        }
    }
}
