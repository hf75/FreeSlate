using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial record PdfMediaPlan
{
    internal static bool ValidMediaUrl(string value) =>
        value.Length is > 0 and <= 65535 && value.All(char.IsAscii) &&
        PdfFile.IsFileUrl(Encoding.ASCII.GetBytes(value)) && Uri.TryCreate(value,UriKind.Absolute,out _);

    /// <summary>Resolve an address from the selected medium as data only.
    /// The medium's own base takes precedence over BU and the host-supplied
    /// document URL. No address is visited or authorised by this method.</summary>
    public string? ResolveMediaReference(string reference,string? mediaBase = null)
    {
        ArgumentNullException.ThrowIfNull(reference);
        if (!ReferenceSyntax(reference)) return null;
        if (ValidMediaUrl(reference)) return reference;
        if (mediaBase != null && !ReferenceSyntax(mediaBase)) return null;
        var basis = BaseUrl;
        if (mediaBase != null) basis = ValidMediaUrl(mediaBase) ? mediaBase : Combine(basis,mediaBase);
        return Combine(basis,reference);

        static bool ReferenceSyntax(string raw)
        {
            if (raw.Length > 65535) return false;
            for (int i = 0; i < raw.Length; i++)
            {
                char c = raw[i];
                if (char.IsAsciiLetterOrDigit(c) || "-._~:/?#[]@!$&'()*+,;=".Contains(c)) continue;
                if (c != '%' || i + 2 >= raw.Length || !char.IsAsciiHexDigit(raw[i+1]) ||
                    !char.IsAsciiHexDigit(raw[i+2])) return false;
                i += 2;
            }
            return raw.IndexOf('#') == raw.LastIndexOf('#');
        }

        static string? Combine(string? origin,string relative)
        {
            if (origin == null || !ValidMediaUrl(origin)) return null;
            int first = relative.IndexOfAny([':','/','?','#']);
            // An unaccepted absolute reference cannot become a relative one.
            if (first >= 0 && relative[first] == ':') return null;
            if (!Uri.TryCreate(new Uri(origin),relative,out var result)) return null;
            return ValidMediaUrl(result.AbsoluteUri) ? result.AbsoluteUri : null;
        }
    }
}
