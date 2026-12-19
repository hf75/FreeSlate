using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>Annex I. Compatibility describes the version declaration only.
    /// RequirementAssessment reports individual document requirements separately.</summary>
    public sealed record PdfVersionCompatibility(string Status, string? Header, string? Catalog)
    {
        public bool Supported => Status == "Supported";
    }

    public sealed partial class PdfDocument
    {
        public PdfVersionCompatibility VersionCompatibility => file.VersionCompatibility;
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        public PdfVersionCompatibility VersionCompatibility { get; }

        // Accept an unknown version for the purpose of attempting to read.
        // Do not assume compatibility based on a three-byte prefix (2.01, 10.0).
        // A non-numeric name is never copied into this diagnostic.
        static PdfVersionCompatibility Compatibility(ReadOnlySpan<byte> header, object? catalog)
        {
            static (string? Value,string Status) Describe(string? s)
            {
                if (s == null || s.Length is <3 or >63) return (null,"Unrecognized");
                if (IsVersion(s)) return (s,"Supported");
                int dot = s.IndexOf('.');
                if (dot<=0 || dot==s.Length-1 ||
                    s.AsSpan(0,dot).IndexOfAnyExceptInRange('0','9')>=0 ||
                    s.AsSpan(dot+1).IndexOfAnyExceptInRange('0','9')>=0)
                    return (null,"Unrecognized");
                var major = s.AsSpan(0,dot).TrimStart('0');
                var minor = s.AsSpan(dot+1).TrimStart('0');
                if (major.Length > 1 || major is [> '2']) return (s,"NewerMajor");
                if (major is ['2'] && minor.Length>0) return (s,"NewerMinor");
                return (s,"Unrecognized");
            }

            var text = header[..Math.Min(header.Length,64)];
            int length = text.IndexOfAny((byte)10,(byte)13);
            var first = Describe(length>0 ? System.Text.Encoding.ASCII.GetString(text[..length]) : null);
            var upgrade = catalog == null ? (Value:(string?)null, Status:"Supported") : Describe(catalog as string);
            var status = first.Status == "NewerMajor" || upgrade.Status == "NewerMajor" ? "NewerMajor" :
                first.Status == "NewerMinor" || upgrade.Status == "NewerMinor" ? "NewerMinor" :
                first.Status != "Supported" ? first.Status : upgrade.Status;
            return new(status,first.Value,upgrade.Value);
        }
    }
}
